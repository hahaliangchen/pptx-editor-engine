import type { DesignDocument } from "./model";

const SVG_NS = "http://www.w3.org/2000/svg";
const SVG_PRESENTATION_CSS = new Set([
  "color",
  "stop-color",
  "stop-opacity",
  "fill",
  "stroke",
  "stroke-width",
  "stroke-dasharray",
  "stroke-linecap",
  "stroke-linejoin",
  "opacity",
  "fill-opacity",
  "stroke-opacity",
  "font-family",
  "font-size",
  "font-weight",
  "font-style",
  "text-anchor",
  "text-decoration",
  "letter-spacing",
  "dominant-baseline",
  "baseline-shift",
  "display",
  "visibility",
]);
const UNSAFE_CSS_RE = /@import|javascript:|expression\s*\(|-moz-binding|behavior\s*:/i;
const LOCAL_URL_RE = /url\(\s*['"]?#[a-zA-Z_][\w:.-]*['"]?\s*\)/gi;

function assertSafeSvgCss(raw: string): void {
  if (UNSAFE_CSS_RE.test(raw)) {
    throw new Error("Inline SVG styles may not contain scripts or dynamic expressions");
  }
  const stripped = raw.replace(LOCAL_URL_RE, "");
  if (/url\s*\(/i.test(stripped)) {
    throw new Error("Inline SVG may not contain external resource references");
  }
}

function parseSvgCssDecls(raw: string): Array<[string, string]> {
  assertSafeSvgCss(raw);
  const out: Array<[string, string]> = [];
  for (const part of raw.split(";")) {
    const colon = part.indexOf(":");
    if (colon <= 0) continue;
    const prop = part.slice(0, colon).trim().toLowerCase();
    const val = part.slice(colon + 1).trim().replace(/\s*!important\s*$/i, "");
    if (!prop || !val) continue;
    if (SVG_PRESENTATION_CSS.has(prop)) {
      out.push([prop, val]);
    }
  }
  return out;
}

function matchSvgSimpleSelector(part: string, el: Element): [number, number, number] | null {
  const m = /^([a-zA-Z_*][\w-]*)?((?:[.#][a-zA-Z_][\w:-]*)*)$/.exec(part.trim());
  if (!m) return null;
  const tag = m[1];
  const qualifiers = m[2] ?? "";
  if (tag && tag !== "*" && el.localName !== tag) return null;
  const elId = el.getAttribute("id") ?? "";
  const classes = new Set((el.getAttribute("class") ?? "").split(/\s+/).filter(Boolean));
  let ids = 0;
  let clsCount = 0;
  const tags = tag && tag !== "*" ? 1 : 0;
  const qRe = /([.#])([a-zA-Z_][\w:-]*)/g;
  let qm: RegExpExecArray | null;
  while ((qm = qRe.exec(qualifiers)) !== null) {
    if (qm[1] === "#") {
      if (elId !== qm[2]) return null;
      ids += 1;
    } else {
      if (!classes.has(qm[2])) return null;
      clsCount += 1;
    }
  }
  return [ids, clsCount, tags];
}

function svgSelectorMatches(selector: string, stack: Element[]): [number, number, number] | null {
  const parts = selector.trim().split(/\s+/).filter(Boolean);
  if (!parts.length) return null;
  const leafSpec = matchSvgSimpleSelector(parts[parts.length - 1], stack[stack.length - 1]);
  if (!leafSpec) return null;
  const total: [number, number, number] = [...leafSpec];
  let ancIdx = stack.length - 2;
  for (let i = parts.length - 2; i >= 0; i--) {
    let matched: [number, number, number] | null = null;
    while (ancIdx >= 0) {
      const spec = matchSvgSimpleSelector(parts[i], stack[ancIdx]);
      ancIdx -= 1;
      if (spec) {
        matched = spec;
        break;
      }
    }
    if (!matched) return null;
    total[0] += matched[0];
    total[1] += matched[1];
    total[2] += matched[2];
  }
  return total;
}

export interface NormalizeSvgOptions {
  preserveRootStyle?: boolean;
  preserveRootClass?: boolean;
  skipNestedSvgFlatten?: boolean;
}

/** Expand static `<style>` / inline `style` rules to presentation attributes. */
export function expandInlineSvgCss(
  svgRoot: Element,
  options: Pick<NormalizeSvgOptions, "preserveRootStyle" | "preserveRootClass"> = {},
): void {
  type Rule = { order: number; selector: string; decls: Array<[string, string]> };
  const expandScope = (scopeRoot: Element, isTopRoot: boolean) => {
    const rules: Rule[] = [];
    const styleEls: Element[] = [];
    const collectStyles = (node: Element) => {
      for (const child of Array.from(node.children)) {
        if (child.localName === "style") {
          const cssText = (child.textContent ?? "").replace(/\/\*[\s\S]*?\*\//g, "");
          assertSafeSvgCss(cssText);
          const blockRe = /([^{}]+)\{([^{}]*)\}/g;
          let bm: RegExpExecArray | null;
          while ((bm = blockRe.exec(cssText)) !== null) {
            const decls = parseSvgCssDecls(bm[2]);
            if (!decls.length) continue;
            for (const sel of bm[1].split(",")) {
              const trimmed = sel.trim();
              if (trimmed) rules.push({ order: rules.length, selector: trimmed, decls });
            }
          }
          styleEls.push(child);
        } else if (child.localName !== "svg") {
          collectStyles(child);
        }
      }
    };
    collectStyles(scopeRoot);
    for (const styleEl of styleEls) styleEl.remove();

    const apply = (el: Element, stack: Element[], atTopRoot: boolean) => {
      if (rules.length) {
        const matched: Array<{ spec: [number, number, number]; order: number; decls: Array<[string, string]> }> = [];
        for (const r of rules) {
          const spec = svgSelectorMatches(r.selector, stack);
          if (spec) matched.push({ spec, order: r.order, decls: r.decls });
        }
        matched.sort(
          (a, b) =>
            a.spec[0] - b.spec[0] ||
            a.spec[1] - b.spec[1] ||
            a.spec[2] - b.spec[2] ||
            a.order - b.order,
        );
        for (const item of matched) {
          for (const [prop, val] of item.decls) {
            if (!el.hasAttribute(prop)) el.setAttribute(prop, val);
          }
        }
      }
      const rawStyle = el.getAttribute("style");
      if (rawStyle !== null) {
        const inlineDecls = parseSvgCssDecls(rawStyle);
        for (const [prop, val] of inlineDecls) {
          el.setAttribute(prop, val);
        }
        if (!(atTopRoot && options.preserveRootStyle)) {
          el.removeAttribute("style");
        }
      }
      if (!(atTopRoot && options.preserveRootClass)) {
        el.removeAttribute("class");
      }
      for (const child of Array.from(el.children)) {
        if (child.localName === "svg") {
          expandScope(child, false);
        } else {
          apply(child, [...stack, child], false);
        }
      }
    };
    apply(scopeRoot, [scopeRoot], isTopRoot);
  };
  expandScope(svgRoot, true);
}

function parseSvgDim(raw: string | null, refBase: number): number | null {
  if (raw === null) return null;
  const s = raw.trim();
  if (!s) return null;
  if (s.endsWith("%")) {
    const n = Number.parseFloat(s.slice(0, -1));
    return Number.isFinite(n) ? (n * refBase) / 100 : null;
  }
  const lower = s.toLowerCase();
  if (lower.endsWith("pt")) {
    const n = Number.parseFloat(s.slice(0, -2));
    return Number.isFinite(n) ? (n * 96) / 72 : null;
  }
  const n = Number.parseFloat(lower.endsWith("px") ? s.slice(0, -2) : s);
  return Number.isFinite(n) ? n : null;
}

function rewriteNestedUrlIds(node: Element, idMap: Map<string, string>): void {
  if (!idMap.size) return;
  for (const attr of Array.from(node.attributes)) {
    if (attr.value.includes("url(#")) {
      const updated = attr.value.replace(
        /url\(#([a-zA-Z_][\w:.-]*)\)/g,
        (m, id) => (idMap.has(id) ? `url(#${idMap.get(id)})` : m),
      );
      if (updated !== attr.value) node.setAttribute(attr.name, updated);
    }
  }
  for (const child of Array.from(node.children)) rewriteNestedUrlIds(child, idMap);
}

let nestedDefSeq = 0;

/** Flatten nested `<svg>` subtrees inside `svgRoot` into `<g transform="...">`. */
export function flattenNestedSvgs(svgRoot: Element, doc: Document): void {
  const rootVb = (svgRoot.getAttribute("viewBox") ?? "").trim().split(/[\s,]+/).map(Number);
  const rootW = rootVb.length === 4 && rootVb[2] > 0 ? rootVb[2] : (parseSvgDim(svgRoot.getAttribute("width"), 1280) ?? 1280);
  const rootH = rootVb.length === 4 && rootVb[3] > 0 ? rootVb[3] : (parseSvgDim(svgRoot.getAttribute("height"), 720) ?? 720);

  const usedIds = new Set<string>();
  for (const el of Array.from(svgRoot.querySelectorAll("defs [id]"))) {
    const id = el.getAttribute("id");
    if (id) usedIds.add(id);
  }

  const walk = (container: Element, refW: number, refH: number) => {
    for (const child of Array.from(container.children)) {
      if (child.localName !== "svg") {
        walk(child, refW, refH);
        continue;
      }
      const idMap = new Map<string, string>();
      for (const sub of Array.from(child.children)) {
        if (sub.localName !== "defs") continue;
        const targetDefs = doc.createElementNS(SVG_NS, "defs");
        for (const item of Array.from(sub.children)) {
          const oldId = item.getAttribute("id");
          if (oldId) {
            if (usedIds.has(oldId)) {
              const newId = `${oldId}_${++nestedDefSeq}`;
              item.setAttribute("id", newId);
              idMap.set(oldId, newId);
              usedIds.add(newId);
            } else {
              usedIds.add(oldId);
            }
          }
          targetDefs.appendChild(item);
        }
        sub.remove();
        if (targetDefs.children.length) svgRoot.insertBefore(targetDefs, svgRoot.firstChild);
      }
      rewriteNestedUrlIds(child, idMap);

      const nx = parseSvgDim(child.getAttribute("x"), refW) ?? 0;
      const ny = parseSvgDim(child.getAttribute("y"), refH) ?? 0;
      const nw = parseSvgDim(child.getAttribute("width"), refW);
      const nh = parseSvgDim(child.getAttribute("height"), refH);
      const vbRaw = (child.getAttribute("viewBox") ?? "").trim();
      const par = (child.getAttribute("preserveAspectRatio") ?? "xMidYMid meet").trim();

      let nextRefW = refW;
      let nextRefH = refH;
      const trParts: string[] = [];
      if (vbRaw) {
        const vb = vbRaw.split(/[\s,]+/).map(Number);
        if (vb.length === 4 && vb.every(Number.isFinite) && vb[2] > 0 && vb[3] > 0) {
          const [vx, vy, vw, vh] = vb;
          const tw = nw ?? vw;
          const th = nh ?? vh;
          nextRefW = vw;
          nextRefH = vh;
          let sx = 1;
          let sy = 1;
          let padX = 0;
          let padY = 0;
          if (par === "none") {
            sx = tw / vw;
            sy = th / vh;
          } else {
            const s = Math.min(tw / vw, th / vh);
            sx = s;
            sy = s;
            const align = par.split(/\s+/)[0] || "xMidYMid";
            padX = align.includes("xMin") ? 0 : align.includes("xMax") ? tw - vw * s : (tw - vw * s) / 2;
            padY = align.includes("YMin") ? 0 : align.includes("YMax") ? th - vh * s : (th - vh * s) / 2;
          }
          const tx = nx + padX - vx * sx;
          const ty = ny + padY - vy * sy;
          if (Math.abs(tx) > 1e-9 || Math.abs(ty) > 1e-9) {
            trParts.push(`translate(${Number(tx.toFixed(4))}, ${Number(ty.toFixed(4))})`);
          }
          if (Math.abs(sx - 1) > 1e-9 || Math.abs(sy - 1) > 1e-9) {
            trParts.push(`scale(${Number(sx.toFixed(6))}, ${Number(sy.toFixed(6))})`);
          }
        }
      } else if (Math.abs(nx) > 1e-9 || Math.abs(ny) > 1e-9) {
        trParts.push(`translate(${Number(nx.toFixed(4))}, ${Number(ny.toFixed(4))})`);
      }

      const g = doc.createElementNS(SVG_NS, "g");
      for (const attr of Array.from(child.attributes)) {
        const n = attr.name.toLowerCase();
        if (["x", "y", "width", "height", "viewbox", "xmlns", "version", "preserveaspectratio"].includes(n)) continue;
        g.setAttribute(attr.name, attr.value);
      }
      const prevTr = (child.getAttribute("transform") ?? "").trim();
      if (trParts.length || prevTr) {
        g.setAttribute("transform", [...trParts, ...(prevTr ? [prevTr] : [])].join(" "));
      }
      while (child.firstChild) g.appendChild(child.firstChild);
      container.replaceChild(g, child);
      walk(g, nextRefW, nextRefH);
    }
  };
  walk(svgRoot, rootW, rootH);
}

export function normalizeInlineSvgElement(
  svgRoot: Element,
  doc: Document,
  options: NormalizeSvgOptions = {},
): void {
  expandInlineSvgCss(svgRoot, options);
  if (!options.skipNestedSvgFlatten) {
    flattenNestedSvgs(svgRoot, doc);
  }
}

/** Inspect in a truly inert template before DOMParser can load an image URL. */
export function parseDesignHtml(source: string, allowInlineSvg = false): Document {
  const template = document.createElement("template");
  template.innerHTML = source;
  const root = template.content;
  if (root.querySelector("script,iframe,object,embed,link,base,meta[http-equiv],math,video,audio,source,track,input,foreignObject,animate,animateMotion,animateTransform,set" + (allowInlineSvg ? "" : ",svg"))) {
    throw new Error("Only static HTML/CSS and embedded image assets are accepted");
  }
  if (allowInlineSvg) for (const svg of Array.from(root.querySelectorAll("svg"))) {
    if (svg.parentElement?.closest("svg")) continue;
    for (const el of [svg, ...Array.from(svg.querySelectorAll("*"))]) {
      if (["image", "use"].includes(el.localName)) throw new Error("Inline SVG must not load or reference other resources");
      if (el.localName === "style") assertSafeSvgCss(el.textContent ?? "");
      for (const a of Array.from(el.attributes)) {
        const urls = a.value.match(/url\s*\([^)]*\)/gi) ?? [];
        if (/^on/i.test(a.name) || /^(?:href|src)$/i.test(a.localName) || urls.some(url => !/^url\(\s*#[a-zA-Z_][\w:.-]*\s*\)$/i.test(url))) throw new Error("Inline SVG may not contain scripts or external resource references");
        if (a.name.toLowerCase() === "style") assertSafeSvgCss(a.value);
      }
    }
  }
  for (const element of Array.from(root.querySelectorAll("*"))) {
    if (Array.from(element.attributes).some(a => /^on/i.test(a.name) || ["srcset", "poster", "background"].includes(a.name.toLowerCase()))) {
      throw new Error("Active HTML attributes are not allowed");
    }
    if (element.hasAttribute("src") && (element.tagName !== "IMG"
      || !/^(data:image\/|design-asset:|project:images\/)/.test(element.getAttribute("src") ?? ""))) {
      throw new Error("Images must use embedded project assets");
    }
  }
  const doc = new DOMParser().parseFromString(source, "text/html");
  if (allowInlineSvg) {
    for (const svg of Array.from(doc.querySelectorAll("svg"))) {
      if (!svg.parentElement?.closest("svg")) {
        flattenNestedSvgs(svg, doc);
      }
    }
  }
  return doc;
}

/** Page identity is structural; revision and source hash are informational only. */
export function assertDesignHtmlIdentity(design: DesignDocument, body: HTMLElement, expectedPageId?: string): void {
  const pageId = body.dataset.pageId;
  if (!pageId || !design.pages.some(page => page.id === pageId) || expectedPageId && pageId !== expectedPageId) {
    throw new Error("Unknown or mismatched design page");
  }
}
