import { parseDesignHtml } from "./html-document";

export interface ComponentSlotInfo {
  key: string;
  nodeId: string;
  shapeId?: string;
  kind: "text" | "icon";
  label: string;
  sample: string;
  fontSize?: number;
  rect: { x: number; y: number; w: number; h: number };
  locked: boolean;
}

export interface ComponentDescriptor {
  id: string;
  shapeId?: string;
  name: string;
  note?: string;
  naturalSize: { w: number; h: number };
  rect: { x: number; y: number; w: number; h: number };
  /** Unlocked slots exposed to AI during generation. */
  slots: ComponentSlotInfo[];
  /** All candidate text/icon items inside the group (including author-locked ones) for the authoring UI. */
  allItems: ComponentSlotInfo[];
}

export interface ComponentPrototype extends ComponentDescriptor {
  prototypeHtml: string;
}

const LEGACY_BLOCK_RE = /^(.+)#(\d+)$/;
const DECORATIVE_GLYPH_RE = /^[•■●▪◆▲►▸»›–—\-|/\\+*·]+$/;

function px(el: HTMLElement, prop: "left" | "top" | "width" | "height"): number {
  return Number.parseFloat(el.style[prop] || "") || 0;
}

function relativeRect(el: HTMLElement, root: HTMLElement): { x: number; y: number; w: number; h: number } {
  let x = px(el, "left");
  let y = px(el, "top");
  for (let p = el.parentElement; p && p !== root; p = p.parentElement) {
    x += px(p as HTMLElement, "left");
    y += px(p as HTMLElement, "top");
  }
  return {
    x: Math.round(x * 10) / 10,
    y: Math.round(y * 10) / 10,
    w: Math.round(px(el, "width") * 10) / 10,
    h: Math.round(px(el, "height") * 10) / 10,
  };
}

function maxFontSize(el: HTMLElement): number {
  const sizes: number[] = [];
  for (const target of [el, ...Array.from(el.querySelectorAll<HTMLElement>("p,span,h1,h2,h3,h4,h5,h6"))]) {
    const val = Number.parseFloat(target.style.fontSize || "");
    if (Number.isFinite(val) && val > 0) sizes.push(val);
  }
  return sizes.length ? Math.round(Math.max(...sizes) * 10) / 10 : 16;
}

function isDashedPlaceholder(el: HTMLElement): boolean {
  const styleText = `${el.style.border} ${el.style.borderStyle} ${el.getAttribute("style") || ""}`;
  return /dashed|dotted/i.test(styleText);
}

function isIconCandidate(el: HTMLElement, groupW: number, groupH: number): boolean {
  const slot = (el.dataset.slot || "").trim().toLowerCase();
  const note = (el.dataset.note || "").trim();
  if (slot.startsWith("icon") || /图标|icon|配图|插图/i.test(note)) return true;
  const kind = el.dataset.kind;
  const w = px(el, "width");
  const h = px(el, "height");
  if (w <= 0 || h <= 0) return false;
  if (kind === "image" || kind === "asset") {
    // Compact icon/illustration inside a card, not a full-card background plate.
    return w <= Math.min(160, groupW * 0.65) && h <= Math.min(160, groupH * 0.65);
  }
  if (kind === "shape" && !el.querySelector("p") && isDashedPlaceholder(el)) {
    return w <= Math.min(160, groupW * 0.65) && h <= Math.min(160, groupH * 0.65);
  }
  return false;
}

export function cleanComponentName(slot?: string, fallbackName?: string, index = 1): string {
  const trimmedSlot = (slot || "").trim();
  if (trimmedSlot && !LEGACY_BLOCK_RE.test(trimmedSlot) && !trimmedSlot.startsWith("sep#")) {
    return trimmedSlot;
  }
  const cleanFallback = (fallbackName || "")
    .replace(/^new:/, "")
    .replace(/^[@＠]/, "")
    .trim();
  if (cleanFallback && !/^(?:group|组合|grpSp)\s*\d*$/i.test(cleanFallback)) {
    return cleanFallback;
  }
  return index === 1 ? "卡片组件" : `卡片组件${index}`;
}

function inferTextLabel(sample: string, fontSize: number, largestFont: number, index: number, total: number): string {
  const clean = sample.trim();
  if (/^(?:0?\d|[1-9]\d|[A-Z]|STEP\s*\d+|PART\s*\d+|[一二三四五六七八九十]+)$/i.test(clean) || (clean.length <= 3 && /\d/.test(clean))) {
    return "序号/标签";
  }
  if (total === 1) return "文本";
  if (fontSize >= largestFont - 0.5 && clean.length <= 28) return "标题";
  if (index === 0 && clean.length <= 20) return "小标题/标签";
  return "正文";
}

export function inspectComponentGroup(
  groupEl: HTMLElement,
  shapeIdByNodeId: Map<string, string> = new Map(),
  explicitLockedNodeIds: Set<string> = new Set(),
  index = 1
): ComponentPrototype {
  const groupW = Math.max(1, Math.round(px(groupEl, "width") * 10) / 10);
  const groupH = Math.max(1, Math.round(px(groupEl, "height") * 10) / 10);
  const groupRect = {
    x: Math.round(px(groupEl, "left") * 10) / 10,
    y: Math.round(px(groupEl, "top") * 10) / 10,
    w: groupW,
    h: groupH,
  };
  const groupId = groupEl.dataset.id || `component-${index}`;
  const name = cleanComponentName(groupEl.dataset.slot, groupEl.dataset.name, index);
  const note = groupEl.dataset.note?.trim() || undefined;

  const clone = groupEl.cloneNode(true) as HTMLElement;
  const setProtoId = (el: HTMLElement) => {
    const id = el.dataset.id;
    const shapeId = id ? shapeIdByNodeId.get(id) : undefined;
    if (shapeId) el.dataset.prototypeShapeId = shapeId;
  };
  setProtoId(clone);
  for (const desc of Array.from(clone.querySelectorAll<HTMLElement>("[data-id]"))) {
    setProtoId(desc);
  }

  const descendants = Array.from(clone.querySelectorAll<HTMLElement>("[data-kind]"));
  const sorted = descendants
    .map(el => ({ el, box: relativeRect(el, clone) }))
    .sort((a, b) => (Math.abs(a.box.y - b.box.y) > 10 ? a.box.y - b.box.y : a.box.x - b.box.x));

  const textEntries: Array<{ el: HTMLElement; box: ReturnType<typeof relativeRect>; sample: string; fontSize: number; locked: boolean }> = [];
  const iconEntries: Array<{ el: HTMLElement; box: ReturnType<typeof relativeRect>; locked: boolean }> = [];

  for (const { el, box } of sorted) {
    const nodeId = el.dataset.id || "";
    const locked = explicitLockedNodeIds.has(nodeId) || el.dataset.purpose === "fixed";
    const hasText = el.dataset.kind === "text" || (el.dataset.kind === "shape" && !!el.querySelector("p"));
    if (hasText) {
      const sample = (el.textContent || "").replace(/\s+/g, " ").trim();
      if (!sample || (sample.length <= 2 && DECORATIVE_GLYPH_RE.test(sample))) continue;
      textEntries.push({ el, box, sample, fontSize: maxFontSize(el), locked });
    } else if (isIconCandidate(el, groupW, groupH)) {
      iconEntries.push({ el, box, locked });
    }
  }

  const largestFont = textEntries.reduce((max, item) => Math.max(max, item.fontSize), 0);
  const usedKeys = new Set<string>();
  const allocKey = (preferred: string | undefined, prefix: string, seq: number): string => {
    const clean = (preferred || "").trim();
    if (clean && !LEGACY_BLOCK_RE.test(clean) && !clean.startsWith("sep#") && /^[a-zA-Z0-9_-]+$/.test(clean) && !usedKeys.has(clean)) {
      usedKeys.add(clean);
      return clean;
    }
    let n = seq;
    while (usedKeys.has(`${prefix}${n}`)) n++;
    const key = `${prefix}${n}`;
    usedKeys.add(key);
    return key;
  };

  const allItems: ComponentSlotInfo[] = [];
  let textSeq = 1;
  textEntries.forEach((entry, idx) => {
    const key = entry.locked ? `locked_${idx + 1}` : allocKey(entry.el.dataset.slot, "s", textSeq++);
    if (!entry.locked) entry.el.dataset.compSlot = key;
    allItems.push({
      key,
      nodeId: entry.el.dataset.id || "",
      shapeId: shapeIdByNodeId.get(entry.el.dataset.id || ""),
      kind: "text",
      label: inferTextLabel(entry.sample, entry.fontSize, largestFont, idx, textEntries.length),
      sample: entry.sample.length > 60 ? `${entry.sample.slice(0, 60)}…` : entry.sample,
      fontSize: entry.fontSize,
      rect: entry.box,
      locked: entry.locked,
    });
  });

  let iconSeq = 1;
  iconEntries.forEach((entry, idx) => {
    const key = entry.locked ? `locked_icon_${idx + 1}` : allocKey(entry.el.dataset.slot, "icon", iconSeq++);
    if (!entry.locked) entry.el.dataset.compSlot = key;
    allItems.push({
      key,
      nodeId: entry.el.dataset.id || "",
      shapeId: shapeIdByNodeId.get(entry.el.dataset.id || ""),
      kind: "icon",
      label: iconEntries.length > 1 ? `图标位 ${idx + 1}` : "图标位",
      sample: `${Math.round(entry.box.w)}×${Math.round(entry.box.h)}px（可选替换 inline SVG，省略则保留原图标）`,
      rect: entry.box,
      locked: entry.locked,
    });
  });

  for (const el of [clone, ...Array.from(clone.querySelectorAll<HTMLElement>("*"))]) {
    for (const attr of ["data-purpose", "data-note", "data-slot", "data-locked", "data-bind", "data-required", "data-role", "data-max-chars"]) {
      el.removeAttribute(attr);
    }
  }
  clone.dataset.compName = name;

  return {
    id: groupId,
    shapeId: shapeIdByNodeId.get(groupId),
    name,
    ...(note ? { note } : {}),
    naturalSize: { w: groupW, h: groupH },
    rect: groupRect,
    slots: allItems.filter(item => !item.locked),
    allItems,
    prototypeHtml: clone.outerHTML,
  };
}

export function extractPageComponents(
  html: string,
  nodes: Array<{ id: string; shapeId?: string; purpose?: string; explicitPurpose?: boolean }> = []
): ComponentPrototype[] {
  const doc = parseDesignHtml(html, true);
  const shapeIdByNodeId = new Map<string, string>();
  const explicitLocked = new Set<string>();
  for (const node of nodes) {
    if (node.shapeId) shapeIdByNodeId.set(node.id, String(node.shapeId));
    if (node.purpose === "fixed" && node.explicitPurpose !== false) explicitLocked.add(node.id);
  }
  const groups = Array.from(doc.body.querySelectorAll<HTMLElement>('[data-kind="group"][data-purpose="component"]'));
  const seenNames = new Map<string, ComponentPrototype>();
  const out: ComponentPrototype[] = [];
  groups.forEach((groupEl, index) => {
    const explicitSlot = (groupEl.dataset.slot || "").trim();
    const proto = inspectComponentGroup(groupEl, shapeIdByNodeId, explicitLocked, index + 1);
    const existing = seenNames.get(proto.name);
    if (existing && explicitSlot && existing.slots.length === proto.slots.length) {
      // Author marked several identical sample cards with the same component name: expose one clean prototype.
      return;
    }
    if (existing) {
      let suffix = 2;
      while (seenNames.has(`${proto.name}${suffix}`)) suffix++;
      proto.name = `${proto.name}${suffix}`;
      const holder = doc.createElement("div");
      holder.innerHTML = proto.prototypeHtml;
      const root = holder.firstElementChild as HTMLElement | null;
      if (root) {
        root.dataset.compName = proto.name;
        proto.prototypeHtml = root.outerHTML;
      }
    }
    seenNames.set(proto.name, proto);
    out.push(proto);
  });
  return out;
}
