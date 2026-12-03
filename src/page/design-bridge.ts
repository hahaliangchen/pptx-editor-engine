import { describeLayout, fillLayout, layoutIssues } from "../design/layout-fill";
import { normalizeNewContentAnnotations, templateSemanticPermissionError, templateSemanticProposal, type NewNodeAnnotation, type TemplateSemanticProposal, type TemplateSemanticEdit } from "../design/template-semantics";
import { effectivePurpose, effectiveLock } from "../design/template-policy";
import { nodeText, cloneDesign } from "../design/model";
import { PageFillQueue } from "./page-fill-queue";
import type { DesignDocument } from "../design/model";
import { projectPage } from "../design/projection";
import type { DesignRequest } from "../design/service-core";
import type { ToolResult } from "../api/tools";
import { normalizeInlineSvgElement, parseDesignHtml } from "../design/html-document";
import { editHtmlSource } from "../design/html-edits";

export interface DesignViewer {
  snapshotPptx(): Promise<Blob>;
  hasActiveInteraction?(): boolean;
  loadPptx(buffer: ArrayBuffer): Promise<unknown>;
  getCurrentSlideIndex(): number;
  getSlidesCount(): number;
  selectSlide(index: number): Promise<unknown>;
}
export interface DesignBridgeOptions {
  /** Acknowledge a merged page batch before any page returns saved:true. */
  persist?: () => Promise<number>;
  mode?: "generation" | "template-authoring";
  convertInlineSvg?: (svg: string) => Promise<{ viewBox: [number, number, number, number]; shapesXml: string }>;
  resolveNativeAsset?: (path: string) => Promise<{ viewBox: [number, number, number, number]; shapesXml: string } | undefined>;
  /** Display these exact changes to the template author; never auto-approve model proposals. */
  confirmSemanticChanges?: (proposal: TemplateSemanticProposal) => Promise<boolean>;
}
export type DesignConverter = (request: DesignRequest) => Promise<DesignDocument>;
interface PreparedFill {annotationCleanups?: NewNodeAnnotation[]; page: number; pageId: string; generation: number; next: DesignDocument; changed: boolean; notes: string[]; contentComplete: boolean}
export function base64Bytes(value: string): Uint8Array {
  const decoded = atob(value), bytes = new Uint8Array(decoded.length);
  for (let i = 0; i < decoded.length; i++) bytes[i] = decoded.charCodeAt(i);
  return bytes;
}
export async function blobBase64(blob: Blob): Promise<string> {
  const bytes = new Uint8Array(await blob.arrayBuffer());
  let text = "";
  for (let i = 0; i < bytes.length; i += 32768) text += String.fromCharCode(...bytes.subarray(i, i + 32768));
  return btoa(text);
}

/** Ephemeral design view. Only PPTX is saved; every manual edit invalidates old HTML. */
export class DesignBridge {
  private epoch = 0;
  private captured = -1;
  private design?: DesignDocument;
  private loading = false;
  private dirty = false;
  private running = false;
  private disposed = false;
  private refreshTimer?: ReturnType<typeof setTimeout>;
  private syncing?: Promise<DesignDocument>;
  private html = new Map<string, string>();
  private editGeneration = 0;
  private fills = new PageFillQueue<PreparedFill, ToolResult>(values => this.commitFills(values));
  constructor(private viewer: DesignViewer, private convert: DesignConverter,
    private resolveAsset?: (path: string) => Promise<string>, private options: DesignBridgeOptions = {}) {}
  edited(): void {
    if (this.loading || this.disposed) return;
    this.epoch++; this.editGeneration++; this.html.clear();
    this.scheduleRefresh();
  }
  /** Called on edit completion too: typing may have flushed while still active. */
  scheduleRefresh(): void {
    if (this.disposed || this.loading || this.captured === this.epoch) return;
    clearTimeout(this.refreshTimer);
    this.refreshTimer = setTimeout(() => {
      if (this.running || this.viewer.hasActiveInteraction?.()) return;
      void this.refresh().catch(() => { /* Remain stale; get_design reports/retries the failure. */ });
    }, 0);
  }
  async refresh(): Promise<void> { await this.current(); }
  /** A stale projection is never exposed, including while an async refresh runs. */
  peekHtml(page: number): string | undefined {
    if (this.captured !== this.epoch || this.disposed || this.viewer.hasActiveInteraction?.()) return undefined;
    const id = this.design?.pages[page - 1]?.id;
    return id ? this.html.get(id) : undefined;
  }
  dispose(): void { this.disposed = true; this.fills.dispose(); this.reset(); }
  get pending(): boolean { return this.dirty; }
  saved(): void { this.dirty = false; }
  reset(): void { clearTimeout(this.refreshTimer); this.html.clear(); this.design = undefined; this.captured = -1; this.epoch++; this.editGeneration++; this.dirty = false; }

  private project(design: DesignDocument): void {
    const projection = JSON.parse(JSON.stringify(design)) as DesignDocument;
    for (const page of projection.pages) for (const node of page.nodes) if (node.appearance.src) node.appearance.src = `design-asset:${encodeURIComponent(node.id)}`;
    this.html = new Map(projection.pages.map(page => [page.id, projectPage(projection, page.id)]));
  }

  /** Keep a read's HTML and node metadata on the same immutable snapshot even
   * when another page finishes installing between async continuations. */
  private pageHtml(design: DesignDocument, pageId: string): string {
    if (design === this.design && this.html.has(pageId)) return this.html.get(pageId)!;
    const projection = cloneDesign(design);
    for (const page of projection.pages) for (const node of page.nodes) if (node.appearance.src) node.appearance.src = `design-asset:${encodeURIComponent(node.id)}`;
    return projectPage(projection, pageId);
  }

  private async current(): Promise<DesignDocument> {
    if (this.disposed) throw new Error("PAGE_CLOSED: design bridge disposed");
    if (this.viewer.hasActiveInteraction?.()) throw new Error("EDITOR_BUSY: 请完成当前输入或拖动后再读取设计");
    if (this.design && this.captured === this.epoch) return this.design;
    if (this.syncing) {
      try { await this.syncing; } catch { /* A concurrent manual edit may invalidate that snapshot. */ }
      return this.current();
    }
    const epoch = this.epoch;
    const work = (async () => {
      const pptxBase64 = await blobBase64(await this.viewer.snapshotPptx());
      const design = await this.convert({ operation: "sync", pptxBase64, design: this.design });
      if (this.disposed) throw new Error("PAGE_CLOSED: design bridge disposed");
      // Even an undo back to identical pixels invalidates a previously-issued HTML edit.
      design.revision = Math.max(design.revision, (this.design?.revision ?? -1) + 1);
      this.project(design);
      this.design = design; this.captured = epoch;
      return design;
    })();
    this.syncing = work;
    try { return await work; }
    finally {
      this.syncing = undefined;
      if (epoch !== this.epoch && !this.disposed) this.scheduleRefresh();
    }
  }

  /** Human author form operation, deliberately absent from the AI tool schema. */
  async updateTemplateSemantics(page: number, edits: TemplateSemanticEdit[]): Promise<ToolResult> {
    try {
      if (this.options.mode !== "template-authoring") throw new Error("TEMPLATE_PERMISSION: not a template authoring editor");
      if (this.running) throw new Error("Design conversion is already running");
      const design = await this.current(), selected = design.pages[page - 1];
      if (!selected) throw new Error("Invalid page number");
      const html = parseDesignHtml(this.html.get(selected.id)!);
      const editedIds = new Set(edits.map(e => e.nodeId).filter(Boolean));
      for (const edit of edits) {
        const element = edit.nodeId ? Array.from(html.querySelectorAll<HTMLElement>("[data-id]")).find(n=>n.dataset.id===edit.nodeId) : html.body;
        if (!element) throw new Error(`Unknown template node: ${edit.nodeId}`);
        const wasComponent = element.getAttribute("data-purpose") === "component";
        const attrs: Record<string,string> = edit.nodeId ? {purpose:"data-purpose",note:"data-note",slot:"data-slot"} : {role:"data-page-role",layoutName:"data-layout-name",note:"data-page-note",fill:"data-page-fill"};
        for (const [key,attr] of Object.entries(attrs)) if (key in edit) {
          const value = (edit as unknown as Record<string,string>)[key];
          if (value) element.setAttribute(attr,value); else element.removeAttribute(attr);
        }
        // Promoting a group to a reusable component automatically relaxes conservative fixed defaults on its members.
        if (edit.nodeId && edit.purpose === "component" && !wasComponent && element.dataset.kind === "group") {
          for (const desc of Array.from(element.querySelectorAll<HTMLElement>("[data-id]"))) {
            if (!editedIds.has(desc.dataset.id) && desc.getAttribute("data-purpose") === "fixed") {
              desc.setAttribute("data-purpose", "content");
            }
          }
        }
      }
      return this.execute("apply_html", {expected_revision:design.revision,html:"<!doctype html>"+html.documentElement.outerHTML}, true);
    } catch(error) { return {ok:false,content:[{type:"text",text:error instanceof Error?error.message:String(error)}]}; }
  }
  /** Human author form operation: wrap sibling objects in a new group (reusable component, layout block, or plain group). */
  async groupTemplateNodes(page: number, nodeIds: string[], slot?: string, purpose?: TemplateSemanticEdit["purpose"]): Promise<ToolResult> {
    try {
      if (this.options.mode !== "template-authoring") throw new Error("TEMPLATE_PERMISSION: not a template authoring editor");
      if (this.running) throw new Error("Design conversion is already running");
      const design = await this.current(), selected = design.pages[page - 1];
      if (!selected) throw new Error("Invalid page number");
      if (nodeIds.length < 2) throw new Error("选择两个以上的元素再编组");
      const nodeModels = nodeIds.map(id => selected.nodes.find(n => n.id === id));
      if (nodeModels.some(n => n?.metadata?.backdrop || n?.hidden)) throw new Error("母版底图或隐藏对象不能编组");
      // Unlock any fixed members (e.g. conservative image/asset defaults) in-place before rebuilding them inside the new group.
      const prelimHtml = parseDesignHtml(this.html.get(selected.id)!);
      const prelimById = new Map(Array.from(prelimHtml.querySelectorAll<HTMLElement>("[data-id]")).map(n => [n.dataset.id!, n]));
      const prelimMembers = nodeIds.map(id => { const el = prelimById.get(id); if (!el) throw new Error(`Unknown template node: ${id}`); return el; });
      const prelimParent = prelimMembers[0].parentElement!;
      if (prelimMembers.some(el => el.parentElement !== prelimParent)) throw new Error("只能把同一层的元素编成一组");
      const lockedToRelax = prelimMembers
        .flatMap(el => [el, ...Array.from(el.querySelectorAll<HTMLElement>("[data-id]"))])
        .filter(el => el.getAttribute("data-purpose") === "fixed" || el.hasAttribute("data-locked"))
        .map(el => selected.nodes.find(n => n.id === el.dataset.id))
        .filter((n): n is NonNullable<typeof n> => !!n && !n.metadata?.backdrop && !n.hidden);
      if (lockedToRelax.length > 0) {
        const unlocked = await this.updateTemplateSemantics(page, lockedToRelax.map(n => ({ nodeId: n.id, purpose: "content", note: n.note, slot: n.slot })));
        if (!unlocked.ok) return unlocked;
      }

      const activeDesign = await this.current(), activePage = activeDesign.pages[page - 1];
      const html = parseDesignHtml(this.html.get(activePage.id)!);
      const byId = new Map(Array.from(html.querySelectorAll<HTMLElement>("[data-id]")).map(n => [n.dataset.id!, n]));
      const members = nodeIds.map(id => { const el = byId.get(id); if (!el) throw new Error(`Unknown template node: ${id}`); return el; });
      const parent = members[0].parentElement!;
      const targetPurpose = purpose ?? (slot && /^.+#\d+$/.test(slot) ? "content" : slot ? "component" : "content");
      const px = (el: HTMLElement, key: "left" | "top" | "width" | "height") => parseFloat(el.style[key]) || 0;
      const left = Math.min(...members.map(el => px(el, "left"))), top = Math.min(...members.map(el => px(el, "top")));
      const right = Math.max(...members.map(el => px(el, "left") + px(el, "width"))), bottom = Math.max(...members.map(el => px(el, "top") + px(el, "height")));
      const group = html.createElement("div");
      // New objects are named after their id: keep the names the author sees, unique on the page.
      const replaced = new Set(members.flatMap(el => [el, ...Array.from(el.querySelectorAll<HTMLElement>("[data-id]"))]).map(el => el.dataset.id!));
      const taken = new Set([...byId.keys(), ...activePage.nodes.filter(n => !replaced.has(n.id)).map(n => n.name)]);
      const fresh = (name: string) => { let id = `new:${name}`; for (let n = 2; taken.has(id); n++) id = `new:${name}-${n}`; taken.add(id); return id; };
      group.dataset.id = fresh(slot?.replace(/#\d+$/, "") || (targetPurpose === "component" ? "卡片组件" : "组合")); group.dataset.kind = "group";
      group.setAttribute("style", `position:absolute;left:${left}px;top:${top}px;width:${right - left}px;height:${bottom - top}px`);
      // Paint order: the block sits where its lowest member was, members keep their own order.
      const ordered = Array.from(parent.children).filter(el => members.includes(el as HTMLElement)) as HTMLElement[];
      parent.insertBefore(group, ordered[0]);
      const kept = new Map<string, Pick<TemplateSemanticEdit, "purpose" | "note" | "slot">>();
      for (const el of ordered) {
        el.style.left = `${px(el, "left") - left}px`; el.style.top = `${px(el, "top") - top}px`;
        for (const node of [el, ...Array.from(el.querySelectorAll<HTMLElement>("[data-id]"))]) {
          node.dataset.id = fresh((node.dataset.name || node.dataset.id!).replace(/^new:/, ""));
          const childPurpose = node.dataset.purpose === "reference" ? "reference" : "content";
          kept.set(node.dataset.id, { purpose: childPurpose, note: node.dataset.note, slot: node.dataset.slot });
          for (const attr of ["data-purpose", "data-note", "data-slot", "data-locked"]) node.removeAttribute(attr);
        }
        group.appendChild(el);
      }
      const before = new Set(activePage.nodes.map(n => n.id));
      const grouped = await this.execute("apply_html", { expected_revision: activeDesign.revision, html: "<!doctype html>" + html.documentElement.outerHTML }, true);
      if (!grouped.ok) return grouped;
      const created = (await this.current()).pages[page - 1].nodes.filter(n => !before.has(n.id));
      const named = (id: string) => created.find(n => n.name === id);
      const block = named(group.dataset.id);
      if (!block) throw new Error("组合已创建，但没有找到新组合；请选中它后再设置组件属性");
      const edits: TemplateSemanticEdit[] = Array.from(kept).flatMap(([id, value]) => { const node = named(id); return node ? [{ nodeId: node.id, purpose: value.purpose ?? "content", note: value.note, slot: value.slot }] : []; });
      edits.unshift({ nodeId: block.id, purpose: targetPurpose, ...(slot ? { slot } : {}) });
      return edits.length ? this.updateTemplateSemantics(page, edits) : grouped;
    } catch(error) { return {ok:false,content:[{type:"text",text:error instanceof Error?error.message:String(error)}]}; }
  }
  /** Human author form operation: ungroup a group back into independent sibling elements. */
  async ungroupTemplateNode(page: number, nodeId: string): Promise<ToolResult> {
    try {
      if (this.options.mode !== "template-authoring") throw new Error("TEMPLATE_PERMISSION: not a template authoring editor");
      if (this.running) throw new Error("Design conversion is already running");
      const design = await this.current(), selected = design.pages[page - 1];
      if (!selected) throw new Error("Invalid page number");
      const prelimHtml = parseDesignHtml(this.html.get(selected.id)!);
      const prelimGroup = Array.from(prelimHtml.querySelectorAll<HTMLElement>("[data-id]")).find(n => n.dataset.id === nodeId);
      if (!prelimGroup || prelimGroup.dataset.kind !== "group") throw new Error("选中的元素不是组合");
      const lockedInGroup = [prelimGroup, ...Array.from(prelimGroup.querySelectorAll<HTMLElement>("[data-id]"))]
        .filter(el => el.getAttribute("data-purpose") === "fixed" || el.hasAttribute("data-locked"))
        .map(el => selected.nodes.find(n => n.id === el.dataset.id))
        .filter((n): n is NonNullable<typeof n> => !!n && !n.metadata?.backdrop && !n.hidden);
      if (lockedInGroup.length > 0) {
        const unlocked = await this.updateTemplateSemantics(page, lockedInGroup.map(n => ({ nodeId: n.id, purpose: "content", note: n.note, slot: n.slot })));
        if (!unlocked.ok) return unlocked;
      }
      const activeDesign = await this.current(), activePage = activeDesign.pages[page - 1];
      const html = parseDesignHtml(this.html.get(activePage.id)!);
      const byId = new Map(Array.from(html.querySelectorAll<HTMLElement>("[data-id]")).map(n => [n.dataset.id!, n]));
      const group = byId.get(nodeId);
      if (!group || group.dataset.kind !== "group") throw new Error("选中的元素不是组合");
      const parent = group.parentElement!;
      const px = (el: HTMLElement, key: "left" | "top") => parseFloat(el.style[key]) || 0;
      const gx = px(group, "left"), gy = px(group, "top");
      const replaced = new Set([group, ...Array.from(group.querySelectorAll<HTMLElement>("[data-id]"))].map(el => el.dataset.id!));
      const taken = new Set([...byId.keys(), ...activePage.nodes.filter(n => !replaced.has(n.id)).map(n => n.name)]);
      const fresh = (name: string) => { let id = `new:${name}`; for (let n = 2; taken.has(id); n++) id = `new:${name}-${n}`; taken.add(id); return id; };
      const kept = new Map<string, Pick<TemplateSemanticEdit, "purpose" | "note" | "slot">>();
      for (const child of Array.from(group.children) as HTMLElement[]) {
        child.style.left = `${px(child, "left") + gx}px`;
        child.style.top = `${px(child, "top") + gy}px`;
        for (const node of [child, ...Array.from(child.querySelectorAll<HTMLElement>("[data-id]"))]) {
          node.dataset.id = fresh((node.dataset.name || node.dataset.id!).replace(/^new:/, ""));
          if (node.dataset.purpose || node.dataset.note || node.dataset.slot) {
            const p = node.dataset.purpose as TemplateSemanticEdit["purpose"];
            kept.set(node.dataset.id, { purpose: p && p !== "component" ? p : "content", note: node.dataset.note, slot: node.dataset.slot });
          }
          for (const attr of ["data-purpose", "data-note", "data-slot", "data-locked"]) node.removeAttribute(attr);
        }
        parent.insertBefore(child, group);
      }
      group.remove();
      const before = new Set(activePage.nodes.map(n => n.id));
      const ungrouped = await this.execute("apply_html", { expected_revision: activeDesign.revision, html: "<!doctype html>" + html.documentElement.outerHTML }, true);
      if (!ungrouped.ok) return ungrouped;
      const created = (await this.current()).pages[page - 1].nodes.filter(n => !before.has(n.id));
      const named = (id: string) => created.find(n => n.name === id);
      const edits: TemplateSemanticEdit[] = Array.from(kept).flatMap(([id, value]) => { const node = named(id); return node ? [{ nodeId: node.id, purpose: value.purpose ?? "content", note: value.note, slot: value.slot }] : []; });
      return edits.length ? this.updateTemplateSemantics(page, edits) : ungrouped;
    } catch(error) { return {ok:false,content:[{type:"text",text:error instanceof Error?error.message:String(error)}]}; }
  }
  async run(name: string, args: any): Promise<ToolResult> {
    if (name === 'edit_html' && !this.options.persist) {
      try {
        const design = await this.current(), page = design.pages[args?.page - 1];
        if (!Number.isInteger(args?.page) || !page) throw new Error('Invalid page number');
        const html = this.editedPageHtml(design, args.page, args.edits);
        return await this.run('apply_html', {html, content_complete: args?.content_complete});
      } catch (error) { return {ok:false,content:[{type:'text',text:error instanceof Error ? error.message : String(error)}]}; }
    }
    if ((name === 'fill_layout' || name === 'apply_html' || name === 'edit_html') && this.options.persist) {
      try {
        const page = name !== 'apply_html' ? args?.page : (await this.current()).pages.findIndex(p=>p.id===parseDesignHtml(args?.html ?? '', true).body.dataset.pageId)+1;
        return await this.fills.run(page, () => this.prepareFill(args, name, page));
      }
      catch (error) { return {ok:false,content:[{type:'text',text:error instanceof Error ? error.message : String(error)}]}; }
    }
    if (this.fills.pending && !this.isRead(name)) return {ok:false,content:[{type:'text',text:'LAYOUT_FILL_BUSY: wait for the pending page results'}]};
    return this.execute(name,args);
  }
  private editedPageHtml(design: DesignDocument, pageNumber: number, edits: Parameters<typeof editHtmlSource>[1]): string {
    try {
      const page = design.pages[pageNumber - 1];
      if (!Number.isInteger(pageNumber) || !page) throw new Error('Invalid page number');
      const html = editHtmlSource(this.pageHtml(design, page.id), edits);
      if (parseDesignHtml(html, true).body.dataset.pageId !== page.id) throw new Error('HTML_EDIT_PAGE_IDENTITY: a source edit must preserve its page identity');
      return html;
    } catch (error) {
      throw new Error(JSON.stringify({code:'HTML_EDIT_REJECTED',phase:'html_validation',applied:false,page:pageNumber,
        cause:error instanceof Error ? error.message : String(error)}));
    }
  }
  private async prepareFill(args: any, name = 'fill_layout', pageNumber = args?.page): Promise<PreparedFill> {
    if (this.running) throw new Error('Design conversion is already running');
    const before = cloneDesign(await this.current()), generation = this.editGeneration;
    const page = before.pages[pageNumber - 1];
    if (!Number.isInteger(pageNumber) || !page) throw new Error('Invalid page number');
    if (name === 'fill_layout' && page.semantics?.fill !== 'layout') throw new Error(`FILL_LAYOUT: page ${pageNumber} is not marked layout fill`);
    const filled = name === 'fill_layout' ? fillLayout(this.html.get(page.id)!, {texts:args.texts,sets:args.sets})
      : {html:name === 'edit_html' ? this.editedPageHtml(before, pageNumber, args.edits) : args.html,notes:[],copies:[]};
    const result = await this.execute('apply_html', {html:filled.html}, false, true, before, filled.copies);
    if (!result.ok) throw new Error(JSON.stringify({code:'PAGE_PREPARATION_REJECTED',phase:'page_prepare',applied:false,page:pageNumber,
      cause:result.content.filter(p=>p.type==='text').map(p=>(p as {text:string}).text).join('\n')}));
    const next = (result as ToolResult & {prepared:DesignDocument}).prepared;
    return {page:pageNumber,pageId:page.id,generation,next,changed:next.revision!==before.revision,notes:filled.notes,contentComplete:args?.content_complete===true,annotationCleanups:(result as ToolResult & {annotationCleanups?:NewNodeAnnotation[]}).annotationCleanups};
  }
  private async commitFills(values: PreparedFill[]): Promise<ToolResult[]> {
    const generation = this.editGeneration;
    if (this.disposed || this.viewer.hasActiveInteraction?.() || values.some(v=>v.generation!==generation)) throw new Error('EDITOR_CHANGED: read current pages before retrying the affected fills');
    const before = await this.current();
    if (generation !== this.editGeneration) throw new Error('EDITOR_CHANGED: document changed before page merge');
    const merged = cloneDesign(before), ids = new Set(values.map(v=>v.pageId));
    for (const value of values) {
      const at = merged.pages.findIndex(p=>p.id===value.pageId), prepared = value.next.pages.find(p=>p.id===value.pageId);
      if (at < 0 || !prepared || merged.pages[at].part !== prepared.part) throw new Error('EDITOR_CHANGED: page identity changed');
      if (value.changed) merged.pages[at] = cloneDesign(prepared);
    }
    merged.diagnostics = [...merged.diagnostics.filter(d=>!ids.has(d.pageId)), ...values.flatMap(v=>v.next.diagnostics.filter(d=>d.pageId===v.pageId))];
    merged.changes = values.flatMap(v=>(v.next.changes??[]).filter(c=>c.pageId===v.pageId));
    if (values.some(v=>v.changed)) {
      merged.revision = before.revision + 1;
      const next = await this.convert({operation:'materialize',design:merged});
      if (this.disposed || generation !== this.editGeneration) throw new Error('EDITOR_CHANGED: document changed during page materialization');
      await this.install(before,next);
    }
    const revision = await this.options.persist!();
    if (!Number.isInteger(revision) || revision <= 0) throw new Error('Page batch save returned no valid stored revision');
    return values.map(value => this.result({applied:value.changed,content_complete:value.contentComplete,needsSave:false,design_revision:this.design!.revision,
      pages:this.design!.pages.length,pageList:this.design!.pages.map((p,i)=>({page:i+1,id:p.id})),
      diagnostics:this.design!.diagnostics.filter(d=>d.pageId===value.pageId).map(d=>d.message.split(' {')[0]).slice(0,12),
      ...(value.notes.length?{fillNotes:value.notes}:{}),...(value.annotationCleanups?.length?{annotationCleanups:value.annotationCleanups}:{}),saved:true,stored_revision:revision,
      pageConcurrency:{limit:3,peakPreparing:this.fills.peakPreparing,savedPages:values.map(v=>v.page)}}));
  }
  private isRead(name: string): boolean {
    return ["get_design", "get_layout", "get_template", "suggest_annotations"].includes(name);
  }
  private async execute(name: string, args: any, humanForm = false, nested = false, prepareBase?: DesignDocument, layoutCopies?: DesignRequest["layoutCopies"]): Promise<ToolResult> {
    const read = this.isRead(name);
    if (!read && !prepareBase && this.fills.pending && !nested) return {ok:false,content:[{type:'text',text:'LAYOUT_FILL_BUSY: wait for pending page results'}]};
    if (!read && this.running && !nested) return { ok: false, content: [{ type: "text", text: "Design conversion is already running" }] };
    if (!read && !prepareBase) this.running = true;
    try {
      const a = args ?? {};
      if (name === "get_template" || name === "suggest_annotations") {
        const design = await this.current();
        if (a.slide !== undefined && (!Number.isInteger(a.slide) || !design.pages[a.slide - 1])) throw new Error("Invalid page number");
        return this.result({ revision:design.revision, sourceHash:design.source.sha256, canvas:design.canvas,
          ...(name === "suggest_annotations" ? {advisory:"用途为当前规则，非修改授权。根据页面 HTML 和 render_slide 提出具体用途变化，制作人确认后才可 apply_html。"} : {}),
          pages:design.pages.map((page,index)=>({page:index+1,id:page.id,semantics:page.semantics ?? {},semanticsDefined:page.semantics!==undefined,
            objects:page.nodes.map(node=>({id:node.id,shapeId:node.origin?.shapeId ?? node.metadata?.sourceShapeId,name:node.name,kind:node.kind,parentId:node.parentId,purpose:effectivePurpose(page,node),locked:effectiveLock(page,node),note:node.note,rect:node.appearance.rect,text:nodeText(node),binding:node.binding,...(node.appearance.src?{asset:`design-asset:${encodeURIComponent(node.id)}`}:{})}))})).filter(page=>a.slide===undefined||page.page===a.slide),
          diagnostics:design.diagnostics,designGuide:"读取当前 PPT 的 HTML，有效结果直接复用。semantics.fill 为 layout 的页按版式填充：用 get_layout 和 fill_layout 只提交内容；free 或未标记的页根据内容和设计意图自由选择 HTML/CSS 构图、样式和布局；浏览器测量排版结果后写入可编辑 PPT。保留固定品牌素材。溢出和遮挡只作本地提示，不拦截保存或导出；视觉检查仅按用户明确要求执行。参考页可用 duplicateSlide 复制。"});
      }
      if (name === "get_design") {
        const design = await this.current();
        const identity = { revision: design.revision, sourceHash: design.source.sha256, canvas: design.canvas,
          totalPages: design.pages.length, diagnostics: design.diagnostics };
        // A page edit needs its own metadata; repeating all page semantics on every
        // read grows a twenty-page design session quadratically in context size.
        if (a.page === undefined) return this.result({ ...identity,
          pages: design.pages.map((p, i) => {
            const comps = p.nodes
              .filter(n => n.kind === "group" && n.purpose === "component")
              .map((n, idx) => ({
                name: (n.slot && !/^.+#\d+$/.test(n.slot) ? n.slot : n.name.replace(/^new:/, "").trim()) || `卡片组件${idx + 1}`,
                ...(n.note ? { note: n.note } : {}),
              }));
            return {
              page: i + 1,
              id: p.id,
              nodes: p.nodes.length,
              semantics: p.semantics ?? {},
              semanticsDefined: p.semantics !== undefined,
              ...(comps.length ? { components: comps } : {}),
            };
          }) });
        const page = design.pages[a.page - 1];
        if (!Number.isInteger(a.page) || !page) throw new Error("Invalid page number");
        // In generation a layout-fill page is filled from get_layout; its full HTML and node list only cost context.
        // Template authoring edits the page itself and always reads all of it.
        if (page.semantics?.fill === "layout" && a.html !== true && this.options.mode !== "template-authoring") return this.result({ ...identity, page: a.page, pageId: page.id, semantics: page.semantics, semanticsDefined: true,
          layoutFill: "按版式填充页：用 get_layout 读取块与字段，用 fill_layout 提交内容。确需整页 HTML 时传 html: true。" });
        const html = this.pageHtml(design, page.id);
        return this.result({ ...identity, page: a.page, pageId: page.id, semantics: page.semantics ?? {}, semanticsDefined:page.semantics!==undefined, nodes: page.nodes.map(n => ({id:n.id, shapeId:n.origin?.shapeId ?? n.metadata?.sourceShapeId, name:n.name, kind:n.kind, parentId:n.parentId, purpose:effectivePurpose(page,n), note:n.note, slot:n.slot, ...(n.kind === "text" ? {text:nodeText(n)} : {}), locked:effectiveLock(page,n)})), ...(page.semantics?.fill === "layout" ? { layoutIssues: layoutIssues(html) } : {}), assets: page.nodes.filter(n => n.appearance.src).map(n => ({ id: n.id, name: n.name, src: `design-asset:${encodeURIComponent(n.id)}`, locked: effectiveLock(page,n), purpose: effectivePurpose(page,n), note:n.note, ...((n.metadata?.protectedRegions as unknown[] | undefined)?.length ? { protectedRegions: n.metadata!.protectedRegions } : {}) })), html });
      }
      if (name === "get_layout" || name === "fill_layout") {
        const design = await this.current(), page = design.pages[a.page - 1];
        if (!Number.isInteger(a.page) || !page) throw new Error("Invalid page number");
        if (page.semantics?.fill !== "layout") throw new Error(`FILL_LAYOUT: page ${a.page} is not marked layout fill; design it with get_design and apply_html`);
        const html = this.pageHtml(design, page.id);
        if (name === "get_layout") return this.result({ revision: design.revision, page: a.page, pageId: page.id, ...describeLayout(html) });
        const filled = fillLayout(html, { texts: a.texts, sets: a.sets });
        const applied = await this.execute("apply_html", { html: filled.html, content_complete: a.content_complete }, false, true, undefined, filled.copies);
        if (!applied.ok) return applied;
        // Content-only call, content-sized answer: counts and this page's diagnostics, not every changed field.
        const data = JSON.parse((applied.content[0] as { text: string }).text);
        const changes: Array<{ action: string }> = data.changes ?? [];
        const count = (action: string) => changes.filter(c => c.action === action).length;
        return { ...applied, content: [{ type: "text", text: JSON.stringify({ applied: data.applied, content_complete: data.content_complete, needsSave: data.needsSave, design_revision: data.design_revision, pages: data.pages, pageList: data.pageList,
          changed: { updated: count("update"), added: count("add"), removed: count("remove") },
          diagnostics: (data.diagnostics ?? []).filter((d: { pageId?: string }) => d.pageId === page.id).map((d: { message: string }) => d.message.split(" {")[0]).slice(0, 12),
          ...(filled.notes.length ? { fillNotes: filled.notes } : {}) }) }] };
      }
      const before = prepareBase ?? await this.current();
      const request: DesignRequest = name === "apply_html" || name === "validate_html"
        ? { operation: "apply", design: before, expectedRevision: before.revision, html: a.html }
        : { operation: "pages", design: before, expectedRevision: before.revision, commands: a.commands };
      if (request.html?.toLowerCase().includes("<svg")) {
        const html = parseDesignHtml(request.html, true);
        const paint = new Set(["color","stop-color","stop-opacity","fill","stroke","stroke-width","stroke-linecap","stroke-linejoin","opacity","fill-opacity","stroke-opacity","font-family","font-size","font-weight","font-style","text-anchor","text-decoration"]);
        const resolveInlineColor = (el: Element): string | undefined => {
          for (let cur: Element | null = el; cur; cur = cur.parentElement) {
            const c = (cur as HTMLElement).style?.color || cur.getAttribute("color");
            if (c && c.trim() && c.trim().toLowerCase() !== "currentcolor") return c.trim();
          }
          return undefined;
        };
        const stripHarmlessAttrs = (el: Element, isRoot: boolean) => {
          for (const attr of Array.from(el.attributes)) {
            const n = attr.name.toLowerCase();
            if (n.startsWith("aria-") || n.startsWith("data-") || n === "role" || n === "focusable" || n === "tabindex" || n === "xmlns:xlink") {
              el.removeAttribute(attr.name);
            } else if (isRoot && (n === "class" || n === "title")) {
              el.removeAttribute(attr.name);
            }
          }
        };
        const rasterizeSvgToPng = async (svgEl: SVGElement, inheritedColor?: string): Promise<string> => {
          const raster = svgEl.cloneNode(true) as SVGElement;
          if (!raster.getAttribute("xmlns")) raster.setAttribute("xmlns", "http://www.w3.org/2000/svg");
          if (inheritedColor && !raster.hasAttribute("color") && !raster.style.color) raster.setAttribute("color", inheritedColor);
          const vb = (raster.getAttribute("viewBox") ?? "").trim().split(/[\s,]+/).map(Number);
          const vbW = vb.length === 4 && vb[2] > 0 ? vb[2] : 64;
          const vbH = vb.length === 4 && vb[3] > 0 ? vb[3] : 64;
          const numPx = (v: string | null | undefined): number => {
            if (!v || /%/.test(v)) return 0;
            const n = Number.parseFloat(v);
            return Number.isFinite(n) && n > 0 ? n : 0;
          };
          const w = numPx(svgEl.style?.width) || numPx(svgEl.getAttribute("width")) || vbW;
          const h = numPx(svgEl.style?.height) || numPx(svgEl.getAttribute("height")) || vbH;
          if (!raster.hasAttribute("viewBox")) raster.setAttribute("viewBox", `0 0 ${w} ${h}`);
          raster.setAttribute("width", String(w));
          raster.setAttribute("height", String(h));
          // Strip outer box layout CSS so the standalone SVG renders cleanly at (0,0,w,h).
          for (const key of Array.from(raster.style)) {
            if (!paint.has(key)) raster.style.removeProperty(key);
          }
          const xmlSource = new XMLSerializer().serializeToString(raster);
          const svgB64 = btoa(Array.from(new TextEncoder().encode(xmlSource), b => String.fromCharCode(b)).join(""));
          const svgUrl = `data:image/svg+xml;base64,${svgB64}`;
          const imgEl = new Image();
          await new Promise<void>((resolve, reject) => {
            imgEl.onload = () => resolve();
            imgEl.onerror = () => reject(new Error("Failed to rasterize fallback inline SVG"));
            imgEl.src = svgUrl;
          });
          const scale = Math.max(2, Math.min(8, Math.ceil(128 / Math.max(w, h, 1))));
          const canvas = document.createElement("canvas");
          canvas.width = Math.max(1, Math.round(w * scale));
          canvas.height = Math.max(1, Math.round(h * scale));
          const ctx = canvas.getContext("2d");
          if (!ctx) throw new Error("Canvas 2D context unavailable for inline SVG fallback");
          ctx.drawImage(imgEl, 0, 0, canvas.width, canvas.height);
          return canvas.toDataURL("image/png");
        };

        for (const svg of Array.from(html.querySelectorAll("svg"))) {
          const inGenerationContent = !!svg.closest("[data-generation-content]");
          const isFullCanvasComposeSvg =
            inGenerationContent &&
            svg.parentElement?.hasAttribute("data-generation-content") &&
            (svg.getAttribute("viewBox") ?? "").trim() === "0 0 1280 720" &&
            svg.getAttribute("width") === "1280" &&
            svg.getAttribute("height") === "720";
          const inheritedColor = resolveInlineColor(svg);

          const buildReplacementImg = (src: string) => {
            const img = html.createElement("img");
            for (const attr of Array.from(svg.attributes)) {
              if (["class", "style", "width", "height", "id", "title", "role"].includes(attr.name) || attr.name.startsWith("data-") || attr.name.startsWith("aria-")) {
                img.setAttribute(attr.name, attr.value);
              }
            }
            if (img.dataset.kind && img.dataset.kind !== "image" && (!inGenerationContent || isFullCanvasComposeSvg)) {
              throw new Error("Inline SVG must use data-kind=image");
            }
            img.dataset.kind = "image";
            img.src = src;
            return img;
          };

          try {
            if (!this.options.convertInlineSvg) throw new Error("Inline SVG conversion is unavailable");
            const clone = svg.cloneNode(true) as SVGElement;
            if (inheritedColor && !clone.hasAttribute("color") && !clone.style.color) {
              clone.setAttribute("color", inheritedColor);
            }
            if (!clone.hasAttribute("viewBox") && inGenerationContent && !isFullCanvasComposeSvg) {
              const rw = Number.parseFloat(svg.style?.width || svg.getAttribute("width") || "");
              const rh = Number.parseFloat(svg.style?.height || svg.getAttribute("height") || "");
              if (Number.isFinite(rw) && rw > 0 && Number.isFinite(rh) && rh > 0) {
                clone.setAttribute("viewBox", `0 0 ${rw} ${rh}`);
              }
            }
            // CSS layout and design metadata stay on the HTML image wrapper; normalize inline CSS
            // and nested <svg> subtrees so the SVG artwork is a flat, standalone vector document.
            normalizeInlineSvgElement(clone, html, { preserveRootStyle: false, preserveRootClass: false });
            for (const el of [clone, ...Array.from(clone.querySelectorAll<SVGElement>("*"))]) {
              stripHarmlessAttrs(el, el === clone);
            }
            const source = new XMLSerializer().serializeToString(clone);
            const native = await this.options.convertInlineSvg(source);
            const encoded = btoa(Array.from(new TextEncoder().encode(source), b => String.fromCharCode(b)).join(""));
            const preview = `data:image/svg+xml;base64,${encoded}`;
            const img = buildReplacementImg(preview);
            (request.nativeAssets ??= {})[preview] = native;
            svg.replaceWith(img);
          } catch (svgErr) {
            if (!inGenerationContent || isFullCanvasComposeSvg) throw svgErr;
            const pngFallback = await rasterizeSvgToPng(svg, inheritedColor);
            const img = buildReplacementImg(pngFallback);
            svg.replaceWith(img);
          }
        }
        request.html = "<!doctype html>" + html.documentElement.outerHTML;
      }
      let annotationCleanups: NewNodeAnnotation[] = [];
      if (request.html) {
        const pageId = parseDesignHtml(request.html).body.dataset.pageId;
        request.baselineHtml = pageId ? this.html.get(pageId) : undefined;
        if (!request.baselineHtml) throw new Error("Unknown design page");
        if (this.options.mode !== "template-authoring") {
          const normalized = normalizeNewContentAnnotations(request.baselineHtml, request.html);
          request.html = normalized.html; annotationCleanups = normalized.cleaned;
        }
        const proposal = templateSemanticProposal(before, request.baselineHtml, request.html);
        if (proposal.changes.length) {
          if (this.options.mode !== "template-authoring") throw templateSemanticPermissionError(proposal,"generation cannot change template purposes or annotation notes; restore the original values");
          if (name !== "validate_html" && !humanForm && !await this.options.confirmSemanticChanges?.(proposal)) throw new Error("TEMPLATE_CONFIRMATION_REQUIRED: author did not approve these annotation changes");
          if (this.disposed) throw new Error("PAGE_CLOSED: design bridge disposed");
          request.semanticAuthorization = { ...proposal, mode:"template-authoring" };
        }
      }
      if (request.html?.includes("project:")) {
        const html = parseDesignHtml(request.html);
        for (const image of Array.from(html.querySelectorAll("img"))) {
          const src = image.getAttribute("src") ?? "";
          if (!src.startsWith("project:")) continue;
          if (!this.resolveAsset) throw new Error("Project asset resolver is unavailable");
          const path = src.slice("project:".length);
          const preview = await this.resolveAsset(path);
          const native = await this.options.resolveNativeAsset?.(path);
          if (native) (request.nativeAssets ??= {})[preview] = native;
          image.setAttribute("src", preview);
        }
        request.html = "<!doctype html>" + html.documentElement.outerHTML;
      }
      if (layoutCopies?.length) request.layoutCopies = layoutCopies;
      if (prepareBase) request.operation = 'prepare';
      // Validation uses the same conversion and protection checks on an isolated
      // snapshot, but never installs the result into the viewer or marks it dirty.
      if (name === "validate_html") request.design = JSON.parse(JSON.stringify(before));
      const next = await this.convert(request);
      if (this.disposed) throw new Error("PAGE_CLOSED: design bridge disposed");
      if (prepareBase) return {ok:true,content:[],prepared:next,annotationCleanups} as ToolResult & {prepared:DesignDocument;annotationCleanups:NewNodeAnnotation[]};
      if (name === "validate_html") return this.result({ revision: before.revision, validated: true, applied: false, content_complete: false, needsSave: false, changes: next.changes ?? [], diagnostics: next.diagnostics, ...(annotationCleanups.length?{annotationCleanups}:{}) });
      if (next.revision === before.revision && next.source.sha256 === before.source.sha256) return this.result({ revision: next.revision, applied: false, content_complete: a.content_complete === true, needsSave: this.dirty, changes: [] });
      await this.install(before,next);
      this.editGeneration++;
      return this.result({ revision: next.revision, pages: next.pages.length, pageList: next.pages.map((p,i)=>({page:i+1,id:p.id})), applied: true, content_complete: a.content_complete === true, needsSave: true, changes: next.changes ?? [], diagnostics: next.diagnostics, ...(annotationCleanups.length?{annotationCleanups}:{}) });
    } catch (error) {
      return { ok: false, content: [{ type: "text", text: error instanceof Error ? error.message : String(error) }] };
    } finally { if (!read && !prepareBase) this.running = false; if (this.captured !== this.epoch) this.scheduleRefresh(); }
  }
  private async install(before:DesignDocument,next:DesignDocument): Promise<void> {
      const selected = this.viewer.getCurrentSlideIndex();
      this.loading = true;
      try {
        await this.viewer.loadPptx(base64Bytes(next.source.pptxBase64).buffer as ArrayBuffer);
        await this.viewer.selectSlide(Math.min(selected, this.viewer.getSlidesCount() - 1));
      } catch (error) {
        // A parser/render failure must not leave a half-installed deck.
        await this.viewer.loadPptx(base64Bytes(before.source.pptxBase64).buffer as ArrayBuffer);
        await this.viewer.selectSlide(Math.min(selected, this.viewer.getSlidesCount() - 1));
        throw error;
      } finally { this.loading = false; }
      this.epoch++; this.captured = this.epoch; this.design = next; this.dirty = true;
      this.project(next);
  }
  private result(value: any): ToolResult {
    const {revision,...data}=value;
    return {ok:true,content:[{type:"text",text:JSON.stringify({...data,...(revision!==undefined?{design_revision:revision}:{})})}]};
  }
}
