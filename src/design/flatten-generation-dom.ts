/**
 * Two-pass post-layout DOM flattener scoped strictly to `[data-generation-content]`.
 *
 * Pass 1 reads laid-out coordinates (`getBoundingClientRect`), stacking order,
 * computed typography/paint, pseudo-elements, and image/list semantics while
 * the full DOM & CSS cascade are intact.
 *
 * Pass 2 replaces `[data-generation-content]` children with flat `position:absolute`
 * `[data-kind="shape"|"text"|"image"]` siblings with gracefully degraded CSS so
 * `measureDesignDOM` emits clean native PPTX shapes without template interference.
 *
 * Note: Kept self-contained (zero runtime imports) so `measure.ts` can also
 * evaluate it directly inside Playwright via `page.evaluate(flattenGenerationDom)`.
 */
export async function flattenGenerationDom(document: Document = globalThis.document): Promise<void> {
  const protoTemplates = Array.from(document.querySelectorAll<HTMLTemplateElement>("template[data-ppt-prototypes]"));
  const roots = Array.from(document.querySelectorAll<HTMLElement>("[data-generation-content]"));
  if (!roots.length && !protoTemplates.length) return;

  await document.fonts.ready;
  await Promise.all(
    Array.from(document.images).map(async img => {
      if (img.closest("[data-generation-content]") && img.src.startsWith("data:image/")) {
        try {
          await img.decode();
        } catch {
          /* Ignore non-decodable hidden placeholders; Pass 1 skips 0-size images. */
        }
      }
    })
  );

  const view = document.defaultView;
  if (!view) return;
  const computedStyle = view.getComputedStyle.bind(view);

  const px = (v: string | null | undefined): number => Number.parseFloat(v ?? "") || 0;
  const clamp = (n: number, lo: number, hi: number): number => Math.min(hi, Math.max(lo, n));
  const round2 = (n: number): number => Math.round(n * 100) / 100;
  const round3 = (n: number): number => Math.round(n * 1000) / 1000;

  // --- Expand declarative <ppt-component> / [data-component] skeletons into native PPTX groups ---
  if (protoTemplates.length) {
    const protoMap = new Map<string, HTMLElement>();
    let firstProto: HTMLElement | undefined;
    for (const tpl of protoTemplates) {
      for (const grp of Array.from(tpl.content.querySelectorAll<HTMLElement>('[data-kind="group"]'))) {
        const key = (grp.dataset.compName || "").trim().toLowerCase();
        if (key && !protoMap.has(key)) protoMap.set(key, grp);
        firstProto ??= grp;
      }
      tpl.remove();
    }

    const rectOfBox = (el: HTMLElement) => ({
      x: px(el.style.left),
      y: px(el.style.top),
      w: px(el.style.width),
      h: px(el.style.height),
    });
    const placeBox = (el: HTMLElement, r: { x: number; y: number; w: number; h: number }) => {
      el.style.left = `${round2(r.x)}px`;
      el.style.top = `${round2(r.y)}px`;
      el.style.width = `${round2(Math.max(1, r.w))}px`;
      el.style.height = `${round2(Math.max(1, r.h))}px`;
    };
    const paraBlocks = (el: Element): HTMLElement[] =>
      Array.from(el.children).filter(c => c.localName === "p" || /^h[1-6]$/.test(c.localName)) as HTMLElement[];
    const estLineWidth = (text: string, size: number) =>
      Array.from(text).reduce((w, ch) => w + (/[\u2e80-\uffef\u2010-\u2027]/.test(ch) ? size : size * 0.55), 0);
    const estTextHeight = (el: HTMLElement, width: number): number | undefined => {
      const ps = paraBlocks(el);
      if (!ps.length || ps.some(p => p.style.position === "absolute")) return undefined;
      const padH = px(el.style.paddingLeft) + px(el.style.paddingRight);
      const padV = px(el.style.paddingTop) + px(el.style.paddingBottom);
      const room = Math.max(1, width - padH);
      return ps.reduce((h, p) => {
        const size = Math.max(px(p.style.fontSize), ...Array.from(p.querySelectorAll<HTMLElement>("span")).map(s => px(s.style.fontSize))) || 16;
        const line = px(p.style.lineHeight) || size * 1.3;
        return h + Math.max(1, Math.ceil(estLineWidth((p.textContent ?? "").replace(/\u00a0/g, " "), size) / room)) * line;
      }, padV + 4);
    };
    const setCompParagraph = (p: Element, text: string) => {
      const runs = Array.from(p.querySelectorAll("span"));
      if (!runs.length) {
        p.textContent = text;
        return;
      }
      const marker = runs.length > 1 && /^([■●•▪◆»–-]|\d+[.、)])$/.test((runs[0].textContent ?? "").replace(/\u00a0/g, "").trim());
      const target = runs[marker ? 1 : 0];
      const lead = marker && /^\u00a0/.test(target.textContent ?? "") ? "\u00a0" : "";
      target.textContent = lead + (marker ? text.replace(/^\s*([■●•▪◆»–-]|\d+[.、)])[\s\u00a0]*/, "") : text);
      for (const run of runs.slice(marker ? 2 : 1)) run.remove();
      for (const n of Array.from(p.childNodes)) if (n.nodeType === 3) n.remove();
    };
    const fillCompText = (el: HTMLElement, lines: string[]) => {
      const protos = paraBlocks(el);
      if (!protos.length) {
        el.textContent = lines.join("\n");
        return;
      }
      if (protos.some(p => p.style.position === "absolute")) {
        protos.forEach((p, i) => (i < lines.length ? setCompParagraph(p, lines[i]) : p.remove()));
        return;
      }
      const filled = lines.map((line, i) => {
        const p = protos[Math.min(i, protos.length - 1)].cloneNode(true) as Element;
        setCompParagraph(p, line);
        return p;
      });
      protos[0].before(...filled);
      for (const p of protos) p.remove();
    };
    const axisConstraint = (pos: number, size: number, total0: number, total1: number): [number, number] => {
      if (Math.abs(total0 - total1) < 0.05) return [pos, size];
      const end0 = total0 - pos - size;
      if (size >= total0 * 0.4) return [pos, Math.max(1, total1 - pos - end0)];
      if (Math.abs(pos + size / 2 - total0 / 2) <= 3) return [(total1 - size) / 2, size];
      return end0 < pos ? [total1 - end0 - size, size] : [pos, size];
    };
    const iconAnchor = (pos: number, size: number, scaled: number, total0: number, total1: number): number => {
      const end0 = total0 - pos - size;
      if (Math.abs(pos + size / 2 - total0 / 2) <= 3) return (total1 - scaled) / 2;
      return end0 < pos ? total1 - end0 - scaled : pos;
    };
    const resizeCompGroup = (el: HTMLElement, next: { x: number; y: number; w: number; h: number }) => {
      const old = rectOfBox(el);
      placeBox(el, next);
      if (el.dataset.kind !== "group") return;
      for (const rawChild of Array.from(el.children)) {
        const child = rawChild as HTMLElement;
        if (!child.dataset?.kind) continue;
        const r = rectOfBox(child);
        const isIcon = (child.dataset.compSlot || "").startsWith("icon")
          || ((child.dataset.kind === "image" || child.dataset.kind === "asset") && r.w <= old.w * 0.5 && r.h <= old.h * 0.5);
        if (isIcon) {
          const room = (pos: number, size: number, t0: number, t1: number) => {
            const end0 = t0 - pos - size;
            const centred = Math.abs(pos + size / 2 - t0 / 2) <= 3;
            return Math.max(1, centred ? Math.max(t1 - pos - end0, t1 * 0.8) : t1 - (end0 < pos ? end0 : pos)) / Math.max(1, size);
          };
          const factor = Math.min(1, room(r.x, r.w, old.w, next.w), room(r.y, r.h, old.h, next.h));
          const w = r.w * factor;
          const h = r.h * factor;
          placeBox(child, {
            x: iconAnchor(r.x, r.w, w, old.w, next.w),
            y: iconAnchor(r.y, r.h, h, old.h, next.h),
            w,
            h,
          });
          continue;
        }
        const [x, w] = axisConstraint(r.x, r.w, old.w, next.w);
        const isText = child.dataset.kind === "text";
        const neededH = isText ? estTextHeight(child, w) : undefined;
        const h = isText ? Math.min(Math.max(r.h, neededH ?? r.h), Math.max(1, next.h - 4)) : axisConstraint(r.y, r.h, old.h, next.h)[1];
        const textY = () => {
          if (Math.abs(r.y + r.h / 2 - old.h / 2) <= 3) return (next.h - h) / 2;
          // Preserve relative vertical rhythm when card height expands/shrinks significantly.
          if (old.h > 0 && Math.abs(next.h - old.h) > 8 && r.y > 24) {
            return r.y * (next.h / old.h);
          }
          return r.y < old.h * 0.65 ? r.y : next.h - (old.h - r.y - r.h) - h;
        };
        const margin = Math.min(2, Math.max(0, old.h - r.y - r.h));
        const y = isText ? Math.min(Math.max(2, textY()), Math.max(2, next.h - h - margin)) : axisConstraint(r.y, r.h, old.h, next.h)[0];
        resizeCompGroup(child, { x, y, w, h });
      }
    };
    const growCompDown = (el: HTMLElement) => {
      const parent = el.parentElement as HTMLElement | null;
      if (!parent || parent.dataset.kind !== "group") return;
      const r = rectOfBox(el);
      const need = estTextHeight(el, r.w);
      if (need === undefined || need <= r.h + 1) return;
      const below = (Array.from(parent.children) as HTMLElement[])
        .filter(n => n !== el && !!n.dataset.kind)
        .map(rectOfBox)
        .filter(n => n.y >= r.y + r.h - 1 && n.x < r.x + r.w && n.x + n.w > r.x);
      const floor = Math.min(rectOfBox(parent).h - 4, ...below.map(n => n.y - 4));
      if (floor > r.y + r.h) placeBox(el, { ...r, h: Math.min(need, floor - r.y) });
    };

    const bodyRect = document.body.getBoundingClientRect();
    let compSerial = 0;
    for (const root of roots) {
      const instances = Array.from(root.querySelectorAll<HTMLElement>("ppt-component, [data-component]"));
      for (const inst of instances) {
        if (inst.parentElement?.closest("ppt-component, [data-component]")) continue;
        const rawName = (inst.getAttribute("name") || inst.getAttribute("data-component") || "").trim().toLowerCase();
        const proto = (rawName ? protoMap.get(rawName) : undefined) ?? (protoMap.size === 1 ? firstProto : undefined);
        if (!proto) {
          throw new Error(`Unknown template component "${rawName || "(unnamed)"}"; available components: ${Array.from(protoMap.keys()).join(", ") || "none"}`);
        }
        const liveBox = inst.getBoundingClientRect();
        const protoBox = rectOfBox(proto);
        const target = {
          x: round2(liveBox.left - bodyRect.left),
          y: round2(liveBox.top - bodyRect.top),
          w: round2(liveBox.width > 2 ? liveBox.width : protoBox.w),
          h: round2(liveBox.height > 2 ? liveBox.height : protoBox.h),
        };
        const group = proto.cloneNode(true) as HTMLElement;

        // Collect text and icon values from <slot name="..."> / [data-slot] children or element attributes.
        const textValues = new Map<string, string[]>();
        const iconImages = new Map<string, HTMLImageElement>();
        const slotEls = Array.from(inst.children).filter(
          c => c.localName === "slot" || (c as HTMLElement).hasAttribute("data-slot")
        ) as HTMLElement[];
        let positionalSeq = 1;
        for (const slotEl of slotEls) {
          const img = (slotEl.tagName === "IMG" ? slotEl : slotEl.querySelector("img")) as HTMLImageElement | null;
          const explicitKey = (slotEl.getAttribute("name") || slotEl.getAttribute("data-slot") || "").trim();
          if (img && img.getAttribute("src")?.startsWith("data:image/")) {
            const key = explicitKey || "icon1";
            iconImages.set(key, img.cloneNode(true) as HTMLImageElement);
            continue;
          }
          const key = explicitKey || `s${positionalSeq++}`;
          const childParas = Array.from(slotEl.querySelectorAll("p,li"));
          const lines = childParas.length
            ? childParas.map(p => (p.textContent || "").trim()).filter(Boolean)
            : (slotEl.innerHTML || "")
                .replace(/<br\s*\/?>/gi, "\n")
                .replace(/<[^>]+>/g, "")
                .split(/\n+/)
                .map(s => s.trim())
                .filter(Boolean);
          if (lines.length) textValues.set(key, lines);
        }
        for (const attr of Array.from(inst.attributes)) {
          const k = attr.name.toLowerCase();
          if (["name", "style", "class", "id", "data-component", "data-kind"].includes(k) || k.startsWith("aria-")) continue;
          const cleanKey = k.startsWith("data-slot-") ? attr.name.slice(10) : attr.name;
          if (!textValues.has(cleanKey) && attr.value.trim()) {
            textValues.set(cleanKey, attr.value.split(/\n+/).map(s => s.trim()).filter(Boolean));
          }
        }

        // 1. Fill texts before constraint resize so text height estimates reflect actual content.
        for (const [key, lines] of textValues) {
          const targetEl = group.querySelector<HTMLElement>(`[data-comp-slot="${CSS.escape(key)}"]`);
          if (targetEl && (targetEl.dataset.kind === "text" || targetEl.querySelector("p"))) {
            fillCompText(targetEl, lines);
          }
        }

        // 2. Resize group and children using constraint anchors.
        resizeCompGroup(group, target);

        // 3. Allow multi-line text boxes inside the group to grow into open space below them.
        for (const [key] of textValues) {
          const targetEl = group.querySelector<HTMLElement>(`[data-comp-slot="${CSS.escape(key)}"]`);
          if (targetEl && targetEl.dataset.kind === "text") growCompDown(targetEl);
        }

        // 4. Replace supplied icons (or clean unfilled dashed icon placeholder boxes).
        for (const iconTarget of Array.from(group.querySelectorAll<HTMLElement>('[data-comp-slot^="icon"]'))) {
          const slotKey = iconTarget.dataset.compSlot!;
          const replacement = iconImages.get(slotKey) ?? (slotKey === "icon1" ? iconImages.get("icon") : undefined);
          if (replacement) {
            const r = rectOfBox(iconTarget);
            replacement.dataset.kind = "image";
            replacement.removeAttribute("class");
            replacement.setAttribute(
              "style",
              `position:absolute;left:${round2(r.x)}px;top:${round2(r.y)}px;width:${round2(r.w)}px;height:${round2(r.h)}px;object-fit:fill`
            );
            iconTarget.replaceWith(replacement);
          } else if (iconTarget.dataset.kind === "shape" && /dashed|dotted/i.test(`${iconTarget.style.border} ${iconTarget.style.borderStyle}`)) {
            iconTarget.remove();
          }
        }

        // 5. Assign fresh new:comp-* IDs while preserving data-prototype-shape-id for native PPTX cloning.
        let nodeSeq = 0;
        const instanceNo = ++compSerial;
        for (const node of [group, ...Array.from(group.querySelectorAll<HTMLElement>("*"))]) {
          node.removeAttribute("data-comp-slot");
          node.removeAttribute("data-comp-name");
          if (node.dataset.kind) {
            node.dataset.id = `new:comp-${instanceNo}-${nodeSeq++}`;
          } else {
            node.removeAttribute("data-id");
          }
        }
        document.body.appendChild(group);

        // Leave an inert layout spacer in the Grid/Flex tree so sibling items keep their exact coordinates.
        const spacer = document.createElement("div");
        spacer.setAttribute(
          "style",
          `width:${target.w}px;height:${target.h}px;margin:0;padding:0;border:none;background:transparent;flex-shrink:0;pointer-events:none`
        );
        inst.replaceWith(spacer);
      }
    }
  }

  const splitTop = (value: string): string[] => {
    const parts: string[] = [];
    let depth = 0;
    let start = 0;
    for (let i = 0; i < value.length; i++) {
      const ch = value[i];
      if (ch === "(") depth++;
      else if (ch === ")") depth = Math.max(0, depth - 1);
      else if (ch === "," && depth === 0) {
        parts.push(value.slice(start, i).trim());
        start = i + 1;
      }
    }
    const tail = value.slice(start).trim();
    if (tail) parts.push(tail);
    return parts;
  };

  const isTransparent = (value: string | null | undefined): boolean => {
    if (!value) return true;
    const v = value.trim().toLowerCase();
    if (!v || v === "transparent" || v === "none") return true;
    const m = v.match(/^rgba?\(\s*([\d.]+)[, ]+([\d.]+)[, ]+([\d.]+)(?:\s*[,/]\s*([\d.]+))?\s*\)$/);
    if (m && m[4] !== undefined && Number(m[4]) <= 0.001) return true;
    return false;
  };

  const applyAlpha = (value: string, alphaFactor: number): string => {
    if (!value) return "rgba(0, 0, 0, 0)";
    const m = value.trim().match(/^rgba?\(\s*([\d.]+)[, ]+([\d.]+)[, ]+([\d.]+)(?:\s*[,/]\s*([\d.]+))?\s*\)$/i);
    if (!m) return value;
    const r = Math.round(Number(m[1]));
    const g = Math.round(Number(m[2]));
    const b = Math.round(Number(m[3]));
    const baseA = m[4] !== undefined ? Number(m[4]) : 1;
    const a = clamp(Math.round(baseA * alphaFactor * 10000) / 10000, 0, 1);
    if (a <= 0.0001) return "rgba(0, 0, 0, 0)";
    if (a >= 0.9999) return `rgb(${r}, ${g}, ${b})`;
    return `rgba(${r}, ${g}, ${b}, ${a})`;
  };

  const sanitizeGradient = (
    bgImage: string,
    bgColor: string,
    w: number,
    h: number,
    opacity: number
  ): { backgroundImage: string; backgroundColor: string } => {
    const fallbackColor = applyAlpha(bgColor, opacity);
    if (!bgImage || bgImage === "none") {
      return { backgroundImage: "none", backgroundColor: fallbackColor };
    }

    const layers = splitTop(bgImage);
    const linearLayer = layers.find(l => /^linear-gradient\(/i.test(l));

    if (!linearLayer) {
      // Fall back to first stop solid color for radial-gradient / conic-gradient / repeating-linear-gradient.
      for (const layer of layers) {
        if (/^(?:radial|conic|repeating-linear|repeating-radial)-gradient\(/i.test(layer)) {
          const inner = layer.slice(layer.indexOf("(") + 1, layer.lastIndexOf(")"));
          const colorMatch = inner.match(/rgba?\([^)]*\)|#[0-9a-f]{3,8}\b/i);
          if (colorMatch && isTransparent(fallbackColor)) {
            return { backgroundImage: "none", backgroundColor: applyAlpha(colorMatch[0], opacity) };
          }
        }
      }
      return { backgroundImage: "none", backgroundColor: fallbackColor };
    }

    const innerMatch = linearLayer.match(/^linear-gradient\(([\s\S]*)\)$/i);
    if (!innerMatch) return { backgroundImage: "none", backgroundColor: fallbackColor };
    const args = splitTop(innerMatch[1]);
    if (!args.length) return { backgroundImage: "none", backgroundColor: fallbackColor };

    let angle = 180;
    const cornerMap: Record<string, number> = {
      "to top": 0,
      "to top right": 45,
      "to right top": 45,
      "to right": 90,
      "to bottom right": 135,
      "to right bottom": 135,
      "to bottom": 180,
      "to bottom left": 225,
      "to left bottom": 225,
      "to left": 270,
      "to top left": 315,
      "to left top": 315,
    };

    const firstArgClean = args[0]
      .replace(/\s+in\s+(?:srgb|srgb-linear|lab|oklab|xyz|xyz-d50|xyz-d65|hsl|hwb|lch|oklch)(?:\s+(?:shorter|longer|increasing|decreasing)\s+hue)?$/i, "")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();

    const angleMatch = firstArgClean.match(/^(-?[\d.]+)(deg|turn|rad|grad)$/);
    if (angleMatch) {
      const mult: Record<string, number> = { deg: 1, turn: 360, rad: 180 / Math.PI, grad: 0.9 };
      angle = Number(angleMatch[1]) * mult[angleMatch[2]];
      args.shift();
    } else if (firstArgClean.startsWith("to ")) {
      if (cornerMap[firstArgClean] !== undefined) {
        angle = cornerMap[firstArgClean];
      }
      args.shift();
    }
    angle = ((angle % 360) + 360) % 360;

    const rad = (angle * Math.PI) / 180;
    const gradLen = Math.max(1, Math.abs(w * Math.sin(rad)) + Math.abs(h * Math.cos(rad)));
    const stops: Array<{ color: string; position?: number }> = [];

    for (const arg of args) {
      // Skip bare color interpolation hints like "40%"
      if (/^-?[\d.]+(?:%|px)$/i.test(arg.trim())) continue;
      const stopMatch = arg.trim().match(/^(rgba?\([^)]*\)|#[0-9a-f]{3,8}|[a-z]+)\s*(.*)$/i);
      if (!stopMatch) continue;
      const stopColor = applyAlpha(stopMatch[1], opacity);
      const posTokens = stopMatch[2].trim() ? stopMatch[2].trim().split(/\s+/) : [];
      if (!posTokens.length) {
        stops.push({ color: stopColor });
      } else {
        for (const tok of posTokens) {
          if (tok.endsWith("%")) {
            stops.push({ color: stopColor, position: clamp(Number.parseFloat(tok) || 0, 0, 100) });
          } else if (tok.endsWith("px") || tok === "0") {
            const pct = ((Number.parseFloat(tok) || 0) / gradLen) * 100;
            stops.push({ color: stopColor, position: clamp(pct, 0, 100) });
          }
        }
      }
    }

    if (!stops.length) return { backgroundImage: "none", backgroundColor: fallbackColor };
    if (stops.length === 1) {
      return { backgroundImage: "none", backgroundColor: isTransparent(stops[0].color) ? fallbackColor : stops[0].color };
    }

    stops[0].position ??= 0;
    stops[stops.length - 1].position ??= 100;
    for (let i = 1; i < stops.length; i++) {
      if (stops[i].position === undefined) {
        let j = i;
        while (j < stops.length && stops[j].position === undefined) j++;
        const from = stops[i - 1].position!;
        const to = stops[j].position!;
        for (let k = i; k < j; k++) {
          stops[k].position = from + ((to - from) * (k - i + 1)) / (j - i + 1);
        }
      }
      stops[i].position = clamp(Math.max(stops[i].position!, stops[i - 1].position!), 0, 100);
    }

    // If all stops collapsed to transparent, keep fallbackColor
    if (stops.every(s => isTransparent(s.color))) {
      return { backgroundImage: "none", backgroundColor: fallbackColor };
    }

    const formatted = `linear-gradient(${round3(angle)}deg, ${stops
      .map(s => `${s.color} ${round3(s.position!)}%`)
      .join(", ")})`;
    return { backgroundImage: formatted, backgroundColor: "transparent" };
  };

  const sanitizeBoxShadow = (shadow: string, opacity: number): string => {
    if (!shadow || shadow === "none") return "none";
    const layers = splitTop(shadow).filter(l => !/\binset\b/i.test(l));
    if (!layers.length) return "none";
    const first = layers[0];
    const colorMatch = first.match(/rgba?\([^)]*\)/i);
    if (!colorMatch) return "none";
    const tint = applyAlpha(colorMatch[0], opacity);
    if (isTransparent(tint)) return "none";
    const lengths = first
      .replace(colorMatch[0], "")
      .trim()
      .split(/\s+/)
      .filter(Boolean)
      .map(px);
    if (lengths.length < 2) return "none";
    const x = round2(lengths[0]);
    const y = round2(lengths[1]);
    const blur = round2(Math.max(0, lengths[2] ?? 0));
    return `${tint} ${x}px ${y}px ${blur}px`;
  };

  const sanitizeBorderRadius = (style: CSSStyleDeclaration, w: number, h: number): string => {
    const raw = [
      style.borderTopLeftRadius,
      style.borderTopRightRadius,
      style.borderBottomLeftRadius,
      style.borderBottomRightRadius,
    ];
    const maxR = Math.max(0, Math.min(w, h) / 2);
    const parseCorner = (val: string): number => {
      const tok = (val || "0px").trim().split(/\s+/)[0];
      if (!tok) return 0;
      const n = tok.endsWith("%") ? (Math.min(w, h) * (Number.parseFloat(tok) || 0)) / 100 : px(tok);
      return clamp(n, 0, maxR);
    };
    const [tl, tr, bl, br] = raw.map(parseCorner);
    const top = tl === tr ? round2(tl) : round2((tl + tr) / 2);
    const bottom = bl === br ? round2(bl) : round2((bl + br) / 2);
    if (top <= 0 && bottom <= 0) return "0px";
    if (top === bottom) return `${top}px`;
    return `${top}px ${top}px ${bottom}px ${bottom}px`;
  };

  const sanitizeClipPath = (
    value: string,
    w: number,
    h: number
  ): { clipPath: string; stripDecoration: boolean; circleRadius?: string } => {
    if (!value || value === "none") return { clipPath: "none", stripDecoration: false };
    const poly = value.match(/^polygon\((?:(?:nonzero|evenodd)\s*,\s*)?([\s\S]*)\)$/i);
    if (poly) {
      const pts = splitTop(poly[1]).map(p => {
        const [xStr, yStr] = p.trim().split(/\s+/);
        const toPct = (v: string | undefined, size: number): number | null => {
          if (!v) return null;
          if (v.endsWith("%")) return Number.parseFloat(v);
          if (v.endsWith("px") || v === "0") {
            if (size <= 0) return 0;
            return (Number.parseFloat(v) / size) * 100;
          }
          return null;
        };
        const x = toPct(xStr, w);
        const y = toPct(yStr, h);
        return x === null || y === null || !Number.isFinite(x) || !Number.isFinite(y) ? null : [round3(x), round3(y)];
      });
      if (pts.length >= 3 && pts.every(p => p !== null)) {
        const valid = pts as Array<[number, number]>;
        const dedup = valid.slice();
        if (dedup.length === 5 && dedup[0][0] === dedup[4][0] && dedup[0][1] === dedup[4][1]) dedup.pop();
        const isRect =
          dedup.length === 4 &&
          new Set(dedup.map(p => p.join(","))).size === 4 &&
          dedup.every(
            (p, i) =>
              (Math.abs(p[0]) < 0.01 || Math.abs(p[0] - 100) < 0.01) &&
              (Math.abs(p[1]) < 0.01 || Math.abs(p[1] - 100) < 0.01) &&
              (Math.abs(p[0] - dedup[(i + 1) % 4][0]) < 0.01) !== (Math.abs(p[1] - dedup[(i + 1) % 4][1]) < 0.01)
          );
        if (isRect) return { clipPath: "none", stripDecoration: false };
        return { clipPath: value, stripDecoration: true };
      }
      return { clipPath: "none", stripDecoration: false };
    }
    if (/^(?:circle|ellipse)\(/i.test(value)) {
      const r = round2(Math.max(0, Math.min(w, h) / 2));
      return { clipPath: "none", stripDecoration: false, circleRadius: `${r}px` };
    }
    return { clipPath: "none", stripDecoration: false };
  };

  interface BorderSide {
    width: number;
    style: "none" | "solid" | "dashed" | "dotted";
    color: string;
  }

  const normalizeBorders = (style: CSSStyleDeclaration, opacity: number): [BorderSide, BorderSide, BorderSide, BorderSide] => {
    const mapStyle = (s: string): BorderSide["style"] => {
      if (s === "dashed" || s === "dotted" || s === "solid") return s;
      if (["double", "groove", "ridge", "inset", "outset"].includes(s)) return "solid";
      return "none";
    };
    const sides = ["Top", "Right", "Bottom", "Left"] as const;
    return sides.map(side => {
      const w = px((style as unknown as Record<string, string>)[`border${side}Width`]);
      const st = mapStyle((style as unknown as Record<string, string>)[`border${side}Style`]);
      const col = applyAlpha((style as unknown as Record<string, string>)[`border${side}Color`], opacity);
      if (w <= 0 || st === "none" || isTransparent(col)) {
        return { width: 0, style: "none" as const, color: "transparent" };
      }
      return { width: round2(w), style: st, color: col };
    }) as [BorderSide, BorderSide, BorderSide, BorderSide];
  };

  const applyTextTransform = (text: string, transform: string): string => {
    if (transform === "uppercase") return text.toUpperCase();
    if (transform === "lowercase") return text.toLowerCase();
    if (transform === "capitalize") {
      return text.replace(/(^|[\s\u00a0\-_/])(\S)/g, (_, sep, ch) => sep + ch.toUpperCase());
    }
    return text;
  };

  const normalizeAlign = (align: string): "left" | "center" | "right" => {
    if (align === "center" || align === "-webkit-center") return "center";
    if (align === "right" || align === "end" || align === "-webkit-right") return "right";
    return "left";
  };

  const clampRectToCanvas = (rect: { x: number; y: number; w: number; h: number }) => {
    let { x, y, w, h } = rect;
    if (x < 0 && x >= -1.5) {
      w = Math.max(0, w + x);
      x = 0;
    }
    if (y < 0 && y >= -1.5) {
      h = Math.max(0, h + y);
      y = 0;
    }
    if (x >= 0 && x < 1280 && x + w > 1280 && x + w <= 1281.5) {
      w = 1280 - x;
    }
    if (y >= 0 && y < 720 && y + h > 720 && y + h <= 721.5) {
      h = 720 - y;
    }
    return { x: round2(x), y: round2(y), w: round2(w), h: round2(h) };
  };

  const unquoteCssContent = (raw: string): string => {
    if (!raw || raw === "none" || raw === "normal") return "";
    const trimmed = raw.trim();
    if (trimmed === '""' || trimmed === "''") return "";
    const m = trimmed.match(/^(["'])([\s\S]*)\1$/);
    if (!m) return "";
    return m[2].replace(/\\(["'\\])/g, "$1").replace(/\\a\s*/gi, "\n");
  };

  const BLOCK_TAGS = new Set([
    "DIV", "P", "H1", "H2", "H3", "H4", "H5", "H6",
    "UL", "OL", "LI", "TABLE", "THEAD", "TBODY", "TFOOT", "TR", "TD", "TH",
    "BLOCKQUOTE", "PRE", "SECTION", "ARTICLE", "HEADER", "FOOTER", "NAV", "ASIDE", "MAIN",
    "FIGURE", "FIGCAPTION", "HR", "IMG", "SVG", "CANVAS", "DL", "DT", "DD", "ADDRESS", "FORM", "FIELDSET",
  ]);
  const TEXT_BLOCK_TAGS = new Set(["P", "H1", "H2", "H3", "H4", "H5", "H6", "LI"]);
  const SKIP_TAGS = new Set(["STYLE", "META", "TITLE", "LINK", "SCRIPT", "NOSCRIPT", "TEMPLATE"]);

  const isFlexOrGrid = (display: string): boolean =>
    display === "flex" || display === "inline-flex" || display === "grid" || display === "inline-grid";

  const isInlineDisplay = (display: string): boolean =>
    display === "inline" || display === "inline-block";

  const hasSubtreeBlockOrMedia = (el: Element): boolean => {
    for (const child of Array.from(el.children)) {
      const childTag = child.tagName.toUpperCase();
      if (SKIP_TAGS.has(childTag)) continue;
      if (childTag === "IMG" || childTag === "HR" || childTag === "SVG") return true;
      const cs = computedStyle(child);
      if (cs.display === "none") continue;
      if (!isInlineDisplay(cs.display) && childTag !== "BR") return true;
      if (BLOCK_TAGS.has(childTag) && cs.display !== "inline" && cs.display !== "inline-block") return true;
      if (hasSubtreeBlockOrMedia(child)) return true;
    }
    return false;
  };

  const canTreatAsInlineTextOwner = (el: HTMLElement, style: CSSStyleDeclaration): boolean => {
    if (el.tagName === "TABLE" || el.tagName === "TR" || el.tagName === "UL" || el.tagName === "OL") return false;
    if (isFlexOrGrid(style.display)) {
      // Allow flex/grid leaf boxes whose only content is direct text / <br> (e.g. centered badge/KPI box).
      const hasNonBrElement = Array.from(el.children).some(c => !SKIP_TAGS.has(c.tagName.toUpperCase()) && c.tagName.toUpperCase() !== "BR");
      if (hasNonBrElement) return false;
      return Boolean((el.textContent ?? "").trim());
    }
    let hasText = false;
    const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    while (walk.nextNode()) {
      const n = walk.currentNode;
      if (n.nodeType === Node.TEXT_NODE && n.textContent && /\S/.test(n.textContent)) {
        hasText = true;
      } else if (n.nodeType === Node.ELEMENT_NODE && n !== el) {
        const child = n as HTMLElement;
        const childTag = child.tagName.toUpperCase();
        if (SKIP_TAGS.has(childTag)) continue;
        if (childTag === "IMG" || childTag === "HR" || childTag === "SVG") return false;
        const cs = computedStyle(child);
        if (cs.display === "none") continue;
        if (childTag !== "BR" && !isInlineDisplay(cs.display)) return false;
      }
    }
    return hasText && !hasSubtreeBlockOrMedia(el);
  };

  const computeObjectFitBox = (
    boxW: number,
    boxH: number,
    natW: number,
    natH: number,
    objectFit: string,
    objectPosition: string
  ): { dx: number; dy: number; dw: number; dh: number } => {
    if (natW <= 0 || natH <= 0 || boxW <= 0 || boxH <= 0 || objectFit === "fill") {
      return { dx: 0, dy: 0, dw: boxW, dh: boxH };
    }
    let scale = 1;
    if (objectFit === "cover") scale = Math.max(boxW / natW, boxH / natH);
    else if (objectFit === "contain") scale = Math.min(boxW / natW, boxH / natH);
    else if (objectFit === "scale-down") scale = Math.min(1, Math.min(boxW / natW, boxH / natH));
    else if (objectFit === "none") scale = 1;

    const dw = natW * scale;
    const dh = natH * scale;
    const posTokens = (objectPosition || "50% 50%").trim().split(/\s+/);
    const parsePos = (tok: string | undefined, avail: number): number => {
      if (!tok) return avail * 0.5;
      if (tok.endsWith("%")) return avail * ((Number.parseFloat(tok) || 0) / 100);
      if (tok.endsWith("px") || tok === "0") return Number.parseFloat(tok) || 0;
      return avail * 0.5;
    };
    const dx = parsePos(posTokens[0], boxW - dw);
    const dy = parsePos(posTokens[1] ?? posTokens[0], boxH - dh);
    return { dx, dy, dw, dh };
  };

  const isSingleLineRange = (nodes: Node[]): { singleLine: boolean; minLeft: number; maxRight: number } => {
    const rects: DOMRect[] = [];
    let hasHardBreak = false;
    for (const rootNode of nodes) {
      if (rootNode.nodeType === Node.ELEMENT_NODE && (rootNode as Element).tagName === "BR") {
        hasHardBreak = true;
        continue;
      }
      if (rootNode.nodeType === Node.TEXT_NODE) {
        const txt = rootNode.textContent ?? "";
        const parentEl = rootNode.parentElement;
        const ws = parentEl ? computedStyle(parentEl).whiteSpace : "normal";
        if (/\n/.test(txt) && ["pre", "pre-wrap", "pre-line", "break-spaces"].includes(ws)) {
          hasHardBreak = true;
        }
        if (/\S/.test(txt)) {
          let offset = 0;
          for (const ch of txt) {
            const r = document.createRange();
            r.setStart(rootNode, offset);
            offset += ch.length;
            r.setEnd(rootNode, offset);
            if (/\S/.test(ch)) {
              const rect = r.getBoundingClientRect();
              if (rect.width > 0 && rect.height > 0) rects.push(rect);
            }
          }
        }
      } else if (rootNode.nodeType === Node.ELEMENT_NODE) {
        const walk = document.createTreeWalker(rootNode, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
        while (walk.nextNode()) {
          const cur = walk.currentNode;
          if (cur.nodeType === Node.ELEMENT_NODE && (cur as Element).tagName === "BR") {
            hasHardBreak = true;
          } else if (cur.nodeType === Node.TEXT_NODE && cur.textContent && /\S/.test(cur.textContent)) {
            const parentEl = cur.parentElement;
            const ws = parentEl ? computedStyle(parentEl).whiteSpace : "normal";
            if (/\n/.test(cur.textContent) && ["pre", "pre-wrap", "pre-line", "break-spaces"].includes(ws)) {
              hasHardBreak = true;
            }
            let offset = 0;
            for (const ch of cur.textContent) {
              const r = document.createRange();
              r.setStart(cur, offset);
              offset += ch.length;
              r.setEnd(cur, offset);
              if (/\S/.test(ch)) {
                const rect = r.getBoundingClientRect();
                if (rect.width > 0 && rect.height > 0) rects.push(rect);
              }
            }
          }
        }
      }
    }
    if (!rects.length) return { singleLine: false, minLeft: 0, maxRight: 0 };
    const minLeft = Math.min(...rects.map(r => r.left));
    const maxRight = Math.max(...rects.map(r => r.right));
    if (hasHardBreak) return { singleLine: false, minLeft, maxRight };
    const firstTop = rects[0].top;
    const firstBottom = rects[0].bottom;
    const singleLine = rects.every(r => Math.min(r.bottom, firstBottom) - Math.max(r.top, firstTop) > 1);
    return { singleLine, minLeft, maxRight };
  };

  const makeShapeElement = (
    rect: { x: number; y: number; w: number; h: number },
    style: CSSStyleDeclaration,
    opacity: number,
    clipInfo?: { clipPath: string; stripDecoration: boolean; circleRadius?: string },
    extraRadius?: string
  ): HTMLElement => {
    const el = document.createElement("div");
    el.setAttribute("data-kind", "shape");
    const c = clampRectToCanvas(rect);
    const clip = clipInfo ?? sanitizeClipPath(style.clipPath, c.w, c.h);
    const bg = sanitizeGradient(style.backgroundImage, style.backgroundColor, c.w, c.h, opacity);
    const borders = clip.stripDecoration
      ? ([
          { width: 0, style: "none", color: "transparent" },
          { width: 0, style: "none", color: "transparent" },
          { width: 0, style: "none", color: "transparent" },
          { width: 0, style: "none", color: "transparent" },
        ] as [BorderSide, BorderSide, BorderSide, BorderSide])
      : normalizeBorders(style, opacity);
    const radius = clip.stripDecoration
      ? "0px"
      : extraRadius ?? clip.circleRadius ?? sanitizeBorderRadius(style, c.w, c.h);
    const shadow = clip.stripDecoration ? "none" : sanitizeBoxShadow(style.boxShadow, opacity);

    el.style.cssText = [
      "position:absolute",
      "box-sizing:border-box",
      "margin:0",
      "padding:0",
      `left:${c.x}px`,
      `top:${c.y}px`,
      `width:${c.w}px`,
      `height:${c.h}px`,
      `background-color:${bg.backgroundColor}`,
      `background-image:${bg.backgroundImage}`,
      `border-top:${borders[0].width}px ${borders[0].style} ${borders[0].color}`,
      `border-right:${borders[1].width}px ${borders[1].style} ${borders[1].color}`,
      `border-bottom:${borders[2].width}px ${borders[2].style} ${borders[2].color}`,
      `border-left:${borders[3].width}px ${borders[3].style} ${borders[3].color}`,
      `border-radius:${radius}`,
      `box-shadow:${shadow}`,
      `clip-path:${clip.clipPath}`,
      "opacity:1",
      "overflow:visible",
      "transform:none",
      "filter:none",
      "backdrop-filter:none",
      "mix-blend-mode:normal",
      "z-index:auto",
      "text-shadow:none",
      "clip:auto",
      "mask-image:none",
      "contain:none",
      "content-visibility:visible",
    ].join(";");
    return el;
  };

  const hasVisiblePaint = (style: CSSStyleDeclaration, opacity: number, w: number, h: number): boolean => {
    if (!isTransparent(applyAlpha(style.backgroundColor, opacity))) return true;
    const bg = sanitizeGradient(style.backgroundImage, style.backgroundColor, w, h, opacity);
    if (bg.backgroundImage !== "none" || !isTransparent(bg.backgroundColor)) return true;
    const borders = normalizeBorders(style, opacity);
    if (borders.some(b => b.width > 0)) return true;
    if (sanitizeBoxShadow(style.boxShadow, opacity) !== "none") return true;
    return false;
  };

  const applyTypographyToStyle = (target: HTMLElement, cs: CSSStyleDeclaration, opacity: number, forceNoWrap = false): void => {
    target.style.fontFamily = cs.fontFamily;
    target.style.fontSize = cs.fontSize;
    target.style.fontWeight = cs.fontWeight;
    target.style.fontStyle = cs.fontStyle;
    target.style.lineHeight = cs.lineHeight;
    target.style.letterSpacing = cs.letterSpacing;
    target.style.color = applyAlpha(cs.color, opacity);
    target.style.textAlign = normalizeAlign(cs.textAlign);
    target.style.textTransform = "none";
    target.style.whiteSpace = forceNoWrap
      ? "nowrap"
      : ["pre", "pre-wrap", "pre-line", "break-spaces"].includes(cs.whiteSpace)
        ? cs.whiteSpace
        : "normal";
  };

  const getListMarkerPrefix = (li: HTMLElement, style: CSSStyleDeclaration): string => {
    if (style.display !== "list-item" || style.listStyleType === "none") return "";
    const rawText = (li.textContent ?? "").trim();
    if (/^(?:[•●◦▪▸►\-*]|\d+[.)、])\s/.test(rawText)) return "";
    const parent = li.parentElement;
    if (parent?.tagName === "OL" || ["decimal", "decimal-leading-zero", "lower-alpha", "upper-alpha", "lower-roman", "upper-roman"].includes(style.listStyleType)) {
      let idx = Number(parent?.getAttribute("start") ?? 1);
      if (!Number.isFinite(idx)) idx = 1;
      for (const sibling of Array.from(parent?.children ?? [])) {
        if (sibling.tagName !== "LI") continue;
        const sibStyle = computedStyle(sibling);
        if (sibStyle.display === "none") continue;
        if (sibling.hasAttribute("value")) {
          const v = Number(sibling.getAttribute("value"));
          if (Number.isFinite(v)) idx = v;
        }
        if (sibling === li) break;
        idx++;
      }
      return style.listStyleType === "decimal-leading-zero" ? `${String(idx).padStart(2, "0")}. ` : `${idx}. `;
    }
    if (style.listStyleType === "circle") return "◦ ";
    if (style.listStyleType === "square") return "▪ ";
    return "• ";
  };

  for (const root of roots) {
    const rootRect = root.getBoundingClientRect();
    const emitted: HTMLElement[] = [];

    const relRect = (r: DOMRect) => ({
      x: r.left - rootRect.left,
      y: r.top - rootRect.top,
      w: r.width,
      h: r.height,
    });

    const emitPseudo = (
      owner: HTMLElement,
      ownerStyle: CSSStyleDeclaration,
      ownerRect: DOMRect,
      pseudo: "::before" | "::after",
      opacity: number,
      inlineHandled: boolean
    ) => {
      if (inlineHandled) return;
      const ps = computedStyle(owner, pseudo);
      if (ps.display === "none" || ps.visibility !== "visible" || Number(ps.opacity) <= 0) return;
      if (ps.content === "none" || ps.content === "normal") return;
      const text = unquoteCssContent(ps.content);
      const pseudoOpacity = opacity * clamp(Number(ps.opacity ?? 1), 0, 1);

      const ow = ownerRect.width;
      const oh = ownerRect.height;
      const bt = px(ownerStyle.borderTopWidth);
      const br = px(ownerStyle.borderRightWidth);
      const bb = px(ownerStyle.borderBottomWidth);
      const bl = px(ownerStyle.borderLeftWidth);
      const padLeft = ownerRect.left - rootRect.left + bl;
      const padTop = ownerRect.top - rootRect.top + bt;
      const padW = Math.max(0, ow - bl - br);
      const padH = Math.max(0, oh - bt - bb);

      let w = ps.width !== "auto" ? px(ps.width) : 0;
      let h = ps.height !== "auto" ? px(ps.height) : 0;
      let x = padLeft + px(ps.marginLeft);
      let y = padTop + px(ps.marginTop);

      if (ps.position === "absolute" || ps.position === "fixed") {
        if (ps.width === "auto" && ps.left !== "auto" && ps.right !== "auto") {
          w = Math.max(0, padW - px(ps.left) - px(ps.right));
        }
        if (ps.height === "auto" && ps.top !== "auto" && ps.bottom !== "auto") {
          h = Math.max(0, padH - px(ps.top) - px(ps.bottom));
        }
        x =
          ps.left !== "auto"
            ? padLeft + px(ps.left) + px(ps.marginLeft)
            : ps.right !== "auto"
              ? padLeft + padW - px(ps.right) - w - px(ps.marginRight)
              : padLeft + px(ps.marginLeft);
        y =
          ps.top !== "auto"
            ? padTop + px(ps.top) + px(ps.marginTop)
            : ps.bottom !== "auto"
              ? padTop + padH - px(ps.bottom) - h - px(ps.marginBottom)
              : padTop + px(ps.marginTop);
      } else {
        const pt = px(ownerStyle.paddingTop);
        const pb = px(ownerStyle.paddingBottom);
        const pl = px(ownerStyle.paddingLeft);
        const pr = px(ownerStyle.paddingRight);
        if (pseudo === "::before") {
          x = padLeft + pl + px(ps.marginLeft);
          y =
            isFlexOrGrid(ownerStyle.display) && ownerStyle.alignItems === "center"
              ? padTop + pt + Math.max(0, (padH - pt - pb - h) / 2)
              : padTop + pt + px(ps.marginTop);
        } else {
          x = padLeft + padW - pr - w - px(ps.marginRight);
          y =
            isFlexOrGrid(ownerStyle.display) && ownerStyle.alignItems === "center"
              ? padTop + pt + Math.max(0, (padH - pt - pb - h) / 2)
              : padTop + padH - pb - h - px(ps.marginBottom);
        }
      }

      if (w <= 0.1 || h <= 0.1) {
        if (!text.trim()) return;
        w = Math.max(w, px(ps.fontSize) * Math.max(1, text.length * 0.7));
        h = Math.max(h, px(ps.fontSize) * 1.4);
      }

      const painted = hasVisiblePaint(ps, pseudoOpacity, w, h);
      if (painted) {
        emitted.push(makeShapeElement({ x, y, w, h }, ps, pseudoOpacity));
      }
      if (text.trim()) {
        const box = document.createElement("div");
        box.setAttribute("data-kind", "text");
        const c = clampRectToCanvas({ x, y, w: Math.max(w, 4), h: Math.max(h, 4) });
        box.style.cssText = `position:absolute;box-sizing:border-box;margin:0;padding:0;left:${c.x}px;top:${c.y}px;width:${c.w}px;height:${c.h}px;background:transparent;border:none;overflow:visible;opacity:1`;
        const p = document.createElement("p");
        p.style.cssText = "margin:0;padding:0;border:none;background:transparent";
        applyTypographyToStyle(p, ps, pseudoOpacity, !text.includes("\n"));
        p.textContent = applyTextTransform(text, ps.textTransform);
        box.appendChild(p);
        emitted.push(box);
      }
    };

    const emitTextBlock = (
      ownerEl: HTMLElement,
      ownerStyle: CSSStyleDeclaration,
      inlineNodes: Node[],
      boxRect: { x: number; y: number; w: number; h: number },
      opacity: number,
      options?: {
        padding?: [number, number, number, number];
        verticalAlign?: "top" | "middle" | "bottom";
        alignOverride?: "left" | "center" | "right";
        prefixText?: string;
        inlineBefore?: { text: string; style: CSSStyleDeclaration; opacity: number };
        inlineAfter?: { text: string; style: CSSStyleDeclaration; opacity: number };
      }
    ) => {
      // Collect inline painted <span>/<a>/etc. backgrounds before building the text node.
      const pillShapes: HTMLElement[] = [];
      const inlineStyles = new Map<Element, { style: CSSStyleDeclaration; opacity: number }>();

      const captureInlineTree = (node: Node, curOpacity: number) => {
        if (node.nodeType !== Node.ELEMENT_NODE) return;
        const el = node as HTMLElement;
        if (SKIP_TAGS.has(el.tagName)) return;
        const cs = computedStyle(el);
        if (cs.display === "none" || cs.visibility !== "visible") return;
        const elOp = curOpacity * clamp(Number(cs.opacity ?? 1), 0, 1);
        if (elOp <= 0) return;
        inlineStyles.set(el, { style: cs, opacity: elOp });

        if (el !== ownerEl) {
          const elRect = el.getBoundingClientRect();
          if (hasVisiblePaint(cs, elOp, elRect.width, elRect.height)) {
            const clientRects = Array.from(el.getClientRects()).filter(r => r.width > 0.5 && r.height > 0.5);
            const rectsToEmit = clientRects.length ? clientRects : elRect.width > 0.5 && elRect.height > 0.5 ? [elRect] : [];
            for (const cr of rectsToEmit) {
              pillShapes.push(makeShapeElement(relRect(cr), cs, elOp));
            }
          }
        }
        for (const child of Array.from(el.childNodes)) captureInlineTree(child, elOp);
      };

      for (const n of inlineNodes) captureInlineTree(n, opacity);

      const lineInfo = isSingleLineRange(inlineNodes);
      const cloneInline = (node: Node, inheritedStyle: CSSStyleDeclaration, curOpacity: number): Node | null => {
        if (node.nodeType === Node.TEXT_NODE) {
          const text = node.textContent ?? "";
          if (!text) return null;
          return document.createTextNode(applyTextTransform(text, inheritedStyle.textTransform));
        }
        if (node.nodeType !== Node.ELEMENT_NODE) return null;
        const el = node as HTMLElement;
        if (SKIP_TAGS.has(el.tagName)) return null;
        if (el.tagName === "BR") return document.createElement("br");
        const captured = inlineStyles.get(el);
        if (!captured) return null;
        const { style: cs, opacity: elOp } = captured;
        const span = document.createElement("span");
        applyTypographyToStyle(span, cs, elOp, false);
        // Preserve padding + border thickness as padding and margin so inline pill glyph positions match.
        const pt = px(cs.paddingTop) + px(cs.borderTopWidth);
        const pr = px(cs.paddingRight) + px(cs.borderRightWidth);
        const pb = px(cs.paddingBottom) + px(cs.borderBottomWidth);
        const pl = px(cs.paddingLeft) + px(cs.borderLeftWidth);
        if (pt || pr || pb || pl) span.style.padding = `${pt}px ${pr}px ${pb}px ${pl}px`;
        const mt = px(cs.marginTop);
        const mr = px(cs.marginRight);
        const mb = px(cs.marginBottom);
        const ml = px(cs.marginLeft);
        if (mt || mr || mb || ml) span.style.margin = `${mt}px ${mr}px ${mb}px ${ml}px`;
        if (cs.display === "inline-block") span.style.display = "inline-block";
        span.style.background = "transparent";
        span.style.border = "none";
        span.style.boxShadow = "none";
        span.style.opacity = "1";
        for (const child of Array.from(el.childNodes)) {
          const cloned = cloneInline(child, cs, elOp);
          if (cloned) span.appendChild(cloned);
        }
        return span;
      };

      const pad = options?.padding ?? [0, 0, 0, 0];
      const align = options?.alignOverride ?? normalizeAlign(ownerStyle.textAlign);
      let adj = { ...boxRect };

      // Check single-line tightness / subpixel wrap headroom.
      const forceNoWrap = lineInfo.singleLine && !options?.inlineBefore?.text.includes("\n") && !options?.inlineAfter?.text.includes("\n");
      if (forceNoWrap) {
        const contentLeft = adj.x + pad[3];
        const contentRight = adj.x + adj.w - pad[1];
        const relMaxRight = lineInfo.maxRight - rootRect.left;
        const relMinLeft = lineInfo.minLeft - rootRect.left;
        if (relMaxRight > contentRight - 1.5 || relMinLeft < contentLeft + 0.5) {
          if (align === "center") {
            const nextLeft = Math.max(0, adj.x - 1);
            adj.w = Math.min(1280 - nextLeft, adj.w + 2);
            adj.x = nextLeft;
          } else if (align === "right") {
            const nextLeft = Math.max(0, adj.x - 2);
            adj.w = Math.min(1280 - nextLeft, adj.w + 2);
            adj.x = nextLeft;
          } else {
            adj.w = Math.min(1280 - adj.x, adj.w + 2);
          }
        }
      }

      const c = clampRectToCanvas(adj);
      const wrapper = document.createElement("div");
      wrapper.setAttribute("data-kind", "text");
      const vAlignCss =
        options?.verticalAlign === "middle"
          ? "display:flex;flex-direction:column;justify-content:center;"
          : options?.verticalAlign === "bottom"
            ? "display:flex;flex-direction:column;justify-content:flex-end;"
            : "";

      wrapper.style.cssText = [
        "position:absolute",
        "box-sizing:border-box",
        "margin:0",
        `padding:${round2(pad[0])}px ${round2(pad[1])}px ${round2(pad[2])}px ${round2(pad[3])}px`,
        `left:${c.x}px`,
        `top:${c.y}px`,
        `width:${c.w}px`,
        `height:${c.h}px`,
        "background:transparent",
        "border:none",
        "overflow:visible",
        "opacity:1",
        vAlignCss,
      ]
        .filter(Boolean)
        .join(";");

      const p = document.createElement("p");
      p.style.cssText = "margin:0;padding:0;border:none;background:transparent;width:100%";
      applyTypographyToStyle(p, ownerStyle, opacity, forceNoWrap);
      p.style.textAlign = align;

      if (options?.inlineBefore) {
        const s = document.createElement("span");
        applyTypographyToStyle(s, options.inlineBefore.style, options.inlineBefore.opacity, false);
        s.textContent = applyTextTransform(options.inlineBefore.text, options.inlineBefore.style.textTransform);
        p.appendChild(s);
      }
      if (options?.prefixText) {
        p.appendChild(document.createTextNode(options.prefixText));
      }
      for (const n of inlineNodes) {
        const cloned = cloneInline(n, ownerStyle, opacity);
        if (cloned) p.appendChild(cloned);
      }
      if (options?.inlineAfter) {
        const s = document.createElement("span");
        applyTypographyToStyle(s, options.inlineAfter.style, options.inlineAfter.opacity, false);
        s.textContent = applyTextTransform(options.inlineAfter.text, options.inlineAfter.style.textTransform);
        p.appendChild(s);
      }

      if (!p.textContent?.trim() && !p.querySelector("br")) return;
      for (const pill of pillShapes) emitted.push(pill);
      wrapper.appendChild(p);
      emitted.push(wrapper);
    };

    const emitRasterOrSvgImage = async (img: HTMLImageElement, style: CSSStyleDeclaration, opacity: number) => {
      const bounds = img.getBoundingClientRect();
      if (bounds.width <= 0.5 || bounds.height <= 0.5) return;
      const box = relRect(bounds);
      const src = img.getAttribute("src") ?? img.src ?? "";
      if (!src.startsWith("data:image/")) return;

      const borders = normalizeBorders(style, opacity);
      const hasImgBorderOrShadow = borders.some(b => b.width > 0) || sanitizeBoxShadow(style.boxShadow, opacity) !== "none";
      const radiusStr = sanitizeBorderRadius(style, box.w, box.h);
      const hasRadius = radiusStr !== "0px";

      if (hasImgBorderOrShadow) {
        const bgShape = makeShapeElement(box, style, opacity);
        bgShape.style.backgroundColor = "transparent";
        bgShape.style.backgroundImage = "none";
        emitted.push(bgShape);
      }

      const bt = borders[0].width;
      const br = borders[1].width;
      const bb = borders[2].width;
      const bl = borders[3].width;
      const pt = px(style.paddingTop);
      const pr = px(style.paddingRight);
      const pb = px(style.paddingBottom);
      const pl = px(style.paddingLeft);

      const contentBox = {
        x: box.x + bl + pl,
        y: box.y + bt + pt,
        w: Math.max(1, box.w - bl - br - pl - pr),
        h: Math.max(1, box.h - bt - bb - pt - pb),
      };

      const isSvgData = src.startsWith("data:image/svg+xml;base64,");
      const objectFit = style.objectFit || "fill";
      const objectPos = style.objectPosition || "50% 50%";

      if (isSvgData) {
        // NEVER alter `src` on inline SVG images carrying nativeAssets!
        let finalBox = contentBox;
        if (objectFit === "contain" || objectFit === "scale-down") {
          const fitted = computeObjectFitBox(
            contentBox.w,
            contentBox.h,
            img.naturalWidth || contentBox.w,
            img.naturalHeight || contentBox.h,
            objectFit,
            objectPos
          );
          finalBox = {
            x: contentBox.x + fitted.dx,
            y: contentBox.y + fitted.dy,
            w: fitted.dw,
            h: fitted.dh,
          };
        }
        const c = clampRectToCanvas(finalBox);
        const outImg = document.createElement("img");
        outImg.setAttribute("data-kind", "image");
        outImg.src = src;
        outImg.style.cssText = [
          "position:absolute",
          "box-sizing:border-box",
          "margin:0",
          "padding:0",
          `left:${c.x}px`,
          `top:${c.y}px`,
          `width:${c.w}px`,
          `height:${c.h}px`,
          "object-fit:fill",
          "border:none",
          "box-shadow:none",
          "opacity:1",
          "transform:none",
          "filter:none",
          "backdrop-filter:none",
          "mix-blend-mode:normal",
          "z-index:auto",
          "clip-path:none",
          "mask-image:none",
        ].join(";");
        emitted.push(outImg);
        return;
      }

      // Raster image: pre-crop/render onto 2x offscreen <canvas> when object-fit != fill, opacity < 1, rounded, or non-png/jpeg/gif.
      const needsRasterCanvas =
        objectFit !== "fill" ||
        opacity < 0.999 ||
        hasRadius ||
        !/^data:image\/(?:png|jpeg|gif);base64,/i.test(src);

      let outSrc = src;
      if (needsRasterCanvas && img.naturalWidth > 0 && img.naturalHeight > 0) {
        const canvas = document.createElement("canvas");
        const cw = Math.max(1, Math.round(contentBox.w * 2));
        const ch = Math.max(1, Math.round(contentBox.h * 2));
        canvas.width = cw;
        canvas.height = ch;
        const ctx = canvas.getContext("2d");
        if (ctx) {
          ctx.scale(2, 2);
          ctx.globalAlpha = opacity;
          if (hasRadius) {
            const radNums = radiusStr.split(/\s+/).map(px);
            const tl = radNums[0] ?? 0;
            const tr = radNums[1] ?? tl;
            const brR = radNums[2] ?? tl;
            const blR = radNums[3] ?? tr;
            ctx.beginPath();
            ctx.moveTo(tl, 0);
            ctx.lineTo(contentBox.w - tr, 0);
            ctx.quadraticCurveTo(contentBox.w, 0, contentBox.w, tr);
            ctx.lineTo(contentBox.w, contentBox.h - brR);
            ctx.quadraticCurveTo(contentBox.w, contentBox.h, contentBox.w - brR, contentBox.h);
            ctx.lineTo(blR, contentBox.h);
            ctx.quadraticCurveTo(0, contentBox.h, 0, contentBox.h - blR);
            ctx.lineTo(0, tl);
            ctx.quadraticCurveTo(0, 0, tl, 0);
            ctx.closePath();
            ctx.clip();
          }
          const fitted = computeObjectFitBox(
            contentBox.w,
            contentBox.h,
            img.naturalWidth,
            img.naturalHeight,
            objectFit,
            objectPos
          );
          ctx.drawImage(img, fitted.dx, fitted.dy, fitted.dw, fitted.dh);
          outSrc = canvas.toDataURL("image/png");
        }
      }

      const c = clampRectToCanvas(contentBox);
      const outImg = document.createElement("img");
      outImg.setAttribute("data-kind", "image");
      outImg.src = outSrc;
      outImg.style.cssText = [
        "position:absolute",
        "box-sizing:border-box",
        "margin:0",
        "padding:0",
        `left:${c.x}px`,
        `top:${c.y}px`,
        `width:${c.w}px`,
        `height:${c.h}px`,
        "object-fit:fill",
        "border:none",
        "box-shadow:none",
        "opacity:1",
        "transform:none",
        "filter:none",
        "backdrop-filter:none",
        "mix-blend-mode:normal",
        "z-index:auto",
        "clip-path:none",
        "mask-image:none",
      ].join(";");
      emitted.push(outImg);
    };

    const isStackingContext = (el: HTMLElement, style: CSSStyleDeclaration, parentStyle: CSSStyleDeclaration): boolean => {
      if (el === root) return true;
      const positioned = style.position !== "static" || isFlexOrGrid(parentStyle.display);
      if (positioned && style.zIndex !== "auto") return true;
      if (Number(style.opacity ?? 1) < 1) return true;
      if (style.transform !== "none") return true;
      if (style.filter !== "none") return true;
      if (style.backdropFilter && style.backdropFilter !== "none") return true;
      if (style.mixBlendMode !== "normal") return true;
      if (style.clipPath !== "none") return true;
      if (style.maskImage && style.maskImage !== "none") return true;
      if (style.isolation === "isolate") return true;
      return false;
    };

    type PaintTask = {
      zBucket: number;
      zVal: number;
      order: number;
      run: () => Promise<void>;
    };

    let orderSeq = 0;

    const runSortedTasks = async (tasks: PaintTask[]) => {
      tasks.sort((a, b) => a.zBucket - b.zBucket || a.zVal - b.zVal || a.order - b.order);
      for (const t of tasks) await t.run();
    };

    // Synchronous tree collector for a stacking context so z-index sorting sees every descendant!
    const collectSubtreeSync = (
      el: HTMLElement,
      parentStyle: CSSStyleDeclaration,
      inheritedOpacity: number,
      scTasks: PaintTask[],
      inheritedBucket = 0
    ) => {
      if (SKIP_TAGS.has(el.tagName)) return;
      const style = computedStyle(el);
      if (style.display === "none" || style.visibility !== "visible") return;
      const elOpacity = inheritedOpacity * clamp(Number(style.opacity ?? 1), 0, 1);
      if (elOpacity <= 0) return;

      const positioned = style.position !== "static" || isFlexOrGrid(parentStyle.display);
      const zNum = positioned && style.zIndex !== "auto" ? Number(style.zIndex) : null;
      const effectiveBucket = Math.max(inheritedBucket, style.position !== "static" ? 1 : 0);
      const zBucket =
        zNum !== null && Number.isFinite(zNum)
          ? zNum < 0
            ? -1
            : zNum > 0
              ? 2
              : 1
          : effectiveBucket;
      const zVal = zNum !== null && Number.isFinite(zNum) ? zNum : 0;

      if (isStackingContext(el, style, parentStyle)) {
        const order = ++orderSeq;
        scTasks.push({
          zBucket,
          zVal,
          order,
          run: async () => {
            await processNodeAsStackingContext(el, style, elOpacity);
          },
        });
        return;
      }

      // Self paint + leaf text/image OR recurse into children inside same stacking context.
      const order = ++orderSeq;
      const isLeaf = isLeafOrSingleTextNode(el, style);
      if (isLeaf) {
        scTasks.push({
          zBucket: effectiveBucket,
          zVal: 0,
          order,
          run: async () => {
            await processLeafElement(el, style, elOpacity);
          },
        });
        return;
      }

      // Container in same stacking context: own background/border paints before children.
      scTasks.push({
        zBucket: effectiveBucket,
        zVal: 0,
        order,
        run: async () => {
          emitContainerBoxAndBefore(el, style, elOpacity);
        },
      });
      collectMixedChildrenIntoTasks(el, style, elOpacity, scTasks, effectiveBucket);
      const afterOrder = ++orderSeq;
      scTasks.push({
        zBucket: effectiveBucket,
        zVal: 0,
        order: afterOrder,
        run: async () => {
          emitPseudo(el, style, el.getBoundingClientRect(), "::after", elOpacity, false);
        },
      });
    };

    const isLeafOrSingleTextNode = (el: HTMLElement, style: CSSStyleDeclaration): boolean => {
      if (el.tagName === "IMG" || el.tagName === "HR") return true;
      if (TEXT_BLOCK_TAGS.has(el.tagName) && !hasSubtreeBlockOrMedia(el)) return true;
      if (canTreatAsInlineTextOwner(el, style)) return true;
      return false;
    };

    const collectMixedChildrenIntoTasks = (
      container: HTMLElement,
      containerStyle: CSSStyleDeclaration,
      containerOpacity: number,
      scTasks: PaintTask[],
      inheritedBucket = 0
    ) => {
      let inlineBuffer: Node[] = [];
      const flushInlineBuffer = () => {
        while (inlineBuffer.length && inlineBuffer[0].nodeType === Node.TEXT_NODE && !/\S/.test(inlineBuffer[0].textContent ?? "")) {
          inlineBuffer.shift();
        }
        while (
          inlineBuffer.length &&
          inlineBuffer[inlineBuffer.length - 1].nodeType === Node.TEXT_NODE &&
          !/\S/.test(inlineBuffer[inlineBuffer.length - 1].textContent ?? "")
        ) {
          inlineBuffer.pop();
        }
        if (!inlineBuffer.length) return;
        const nodes = inlineBuffer;
        inlineBuffer = [];
        const hasVisibleText = nodes.some(n => (n.textContent ?? "").trim().length > 0);
        if (!hasVisibleText) return;
        const order = ++orderSeq;
        scTasks.push({
          zBucket: inheritedBucket,
          zVal: 0,
          order,
          run: async () => {
            const range = document.createRange();
            range.setStartBefore(nodes[0]);
            range.setEndAfter(nodes[nodes.length - 1]);
            const rect = range.getBoundingClientRect();
            if (rect.width <= 0.1 || rect.height <= 0.1) return;
            emitTextBlock(container, containerStyle, nodes, relRect(rect), containerOpacity);
          },
        });
      };

      for (const child of Array.from(container.childNodes)) {
        if (child.nodeType === Node.TEXT_NODE) {
          if (child.textContent && /\S/.test(child.textContent)) {
            inlineBuffer.push(child);
          } else if (inlineBuffer.length) {
            inlineBuffer.push(child);
          }
          continue;
        }
        if (child.nodeType === Node.ELEMENT_NODE) {
          const el = child as HTMLElement;
          if (SKIP_TAGS.has(el.tagName)) continue;
          const cs = computedStyle(el);
          if (cs.display === "none") continue;
          if (
            !isFlexOrGrid(containerStyle.display) &&
            (el.tagName === "BR" ||
              (isInlineDisplay(cs.display) &&
                el.tagName.toUpperCase() !== "IMG" &&
                el.tagName.toUpperCase() !== "HR" &&
                el.tagName.toUpperCase() !== "SVG" &&
                !hasSubtreeBlockOrMedia(el)))
          ) {
            inlineBuffer.push(el);
            continue;
          }
          flushInlineBuffer();
          collectSubtreeSync(el, containerStyle, containerOpacity, scTasks, inheritedBucket);
        }
      }
      flushInlineBuffer();
    };

    const emitContainerBoxAndBefore = (el: HTMLElement, style: CSSStyleDeclaration, elOpacity: number) => {
      const bounds = el.getBoundingClientRect();
      if (bounds.width > 0.1 && bounds.height > 0.1 && hasVisiblePaint(style, elOpacity, bounds.width, bounds.height)) {
        emitted.push(makeShapeElement(relRect(bounds), style, elOpacity));
      }
      emitPseudo(el, style, bounds, "::before", elOpacity, false);
    };

    const processLeafElement = async (el: HTMLElement, style: CSSStyleDeclaration, elOpacity: number) => {
      if (el.tagName === "IMG") {
        await emitRasterOrSvgImage(el as HTMLImageElement, style, elOpacity);
        return;
      }
      const bounds = el.getBoundingClientRect();
      if (el.tagName === "HR") {
        if (bounds.width <= 0.5) return;
        const borders = normalizeBorders(style, elOpacity);
        const maxB = Math.max(borders[0].width, borders[2].width);
        const h = Math.max(bounds.height, maxB, 1);
        const shape = makeShapeElement({ ...relRect(bounds), h }, style, elOpacity);
        if (!hasVisiblePaint(style, elOpacity, bounds.width, h)) {
          shape.style.backgroundColor = applyAlpha("rgb(203, 213, 225)", elOpacity);
        }
        emitted.push(shape);
        return;
      }

      if (bounds.width <= 0.1 || bounds.height <= 0.1) {
        if (!(el.textContent ?? "").trim()) return;
      }

      // Check inline ::before / ::after text for inline text blocks
      const beforeStyle = computedStyle(el, "::before");
      const beforeText =
        beforeStyle.display !== "none" && beforeStyle.visibility === "visible" && Number(beforeStyle.opacity) > 0
          ? unquoteCssContent(beforeStyle.content)
          : "";
      const beforeInline =
        !!beforeText.trim() &&
        beforeStyle.position !== "absolute" &&
        beforeStyle.position !== "fixed" &&
        isInlineDisplay(beforeStyle.display) &&
        !hasVisiblePaint(beforeStyle, elOpacity * Number(beforeStyle.opacity ?? 1), 10, 10);

      const afterStyle = computedStyle(el, "::after");
      const afterText =
        afterStyle.display !== "none" && afterStyle.visibility === "visible" && Number(afterStyle.opacity) > 0
          ? unquoteCssContent(afterStyle.content)
          : "";
      const afterInline =
        !!afterText.trim() &&
        afterStyle.position !== "absolute" &&
        afterStyle.position !== "fixed" &&
        isInlineDisplay(afterStyle.display) &&
        !hasVisiblePaint(afterStyle, elOpacity * Number(afterStyle.opacity ?? 1), 10, 10);

      if (bounds.width > 0.1 && bounds.height > 0.1 && hasVisiblePaint(style, elOpacity, bounds.width, bounds.height)) {
        emitted.push(makeShapeElement(relRect(bounds), style, elOpacity));
      }
      emitPseudo(el, style, bounds, "::before", elOpacity, beforeInline);

      const borders = normalizeBorders(style, elOpacity);
      const pad: [number, number, number, number] = [
        px(style.paddingTop) + borders[0].width,
        px(style.paddingRight) + borders[1].width,
        px(style.paddingBottom) + borders[2].width,
        px(style.paddingLeft) + borders[3].width,
      ];

      let vAlign: "top" | "middle" | "bottom" = "top";
      let alignOverride: "left" | "center" | "right" | undefined;
      if (el.tagName === "TD" || el.tagName === "TH") {
        if (style.verticalAlign === "middle") vAlign = "middle";
        else if (style.verticalAlign === "bottom") vAlign = "bottom";
      } else if (isFlexOrGrid(style.display)) {
        const isCol = style.flexDirection.startsWith("column");
        const vProp = isCol ? style.justifyContent : style.alignItems;
        const hProp = isCol ? style.alignItems : style.justifyContent;
        if (vProp === "center") vAlign = "middle";
        else if (vProp === "flex-end" || vProp === "end") vAlign = "bottom";
        if (hProp === "center") alignOverride = "center";
        else if (hProp === "flex-end" || hProp === "end") alignOverride = "right";
      }

      const prefix = el.tagName === "LI" ? getListMarkerPrefix(el, style) : "";
      let box = relRect(bounds);
      if (prefix && style.listStylePosition === "outside") {
        const markerShift = Math.min(14, Math.max(0, box.x));
        box = { ...box, x: box.x - markerShift, w: box.w + markerShift };
      }

      emitTextBlock(el, style, Array.from(el.childNodes), box, elOpacity, {
        padding: pad,
        verticalAlign: vAlign,
        alignOverride,
        prefixText: prefix || undefined,
        inlineBefore: beforeInline
          ? { text: beforeText, style: beforeStyle, opacity: elOpacity * clamp(Number(beforeStyle.opacity ?? 1), 0, 1) }
          : undefined,
        inlineAfter: afterInline
          ? { text: afterText, style: afterStyle, opacity: elOpacity * clamp(Number(afterStyle.opacity ?? 1), 0, 1) }
          : undefined,
      });

      emitPseudo(el, style, bounds, "::after", elOpacity, afterInline);
    };

    const processNodeAsStackingContext = async (scRoot: HTMLElement, scStyle: CSSStyleDeclaration, scOpacity: number) => {
      if (scRoot !== root && isLeafOrSingleTextNode(scRoot, scStyle)) {
        await processLeafElement(scRoot, scStyle, scOpacity);
        return;
      }

      const scTasks: PaintTask[] = [];
      if (scRoot !== root) {
        emitContainerBoxAndBefore(scRoot, scStyle, scOpacity);
      }
      collectMixedChildrenIntoTasks(scRoot, scStyle, scOpacity, scTasks);
      await runSortedTasks(scTasks);
      if (scRoot !== root) {
        emitPseudo(scRoot, scStyle, scRoot.getBoundingClientRect(), "::after", scOpacity, false);
      }
    };

    // Pass 1: Walk root as the top-level stacking context
    const rootStyle = computedStyle(root);
    if (rootStyle.display !== "none" && rootStyle.visibility === "visible" && Number(rootStyle.opacity ?? 1) > 0) {
      const rootOpacity = clamp(Number(rootStyle.opacity ?? 1), 0, 1);
      if (hasVisiblePaint(rootStyle, rootOpacity, rootRect.width, rootRect.height)) {
        emitted.push(makeShapeElement(relRect(rootRect), rootStyle, rootOpacity));
      }
      await processNodeAsStackingContext(root, rootStyle, rootOpacity);
    }

    // Pass 2: Replace root children with flat sibling nodes & disable generation-scoped styles
    if (!emitted.length) {
      root.remove();
      continue;
    }
    root.style.cssText =
      `position:absolute;left:${round2(rootRect.left)}px;top:${round2(rootRect.top)}px;` +
      `width:${round2(rootRect.width)}px;height:${round2(rootRect.height)}px;` +
      "margin:0;padding:0;border:none;background:transparent;overflow:visible;visibility:visible;opacity:1;display:block;" +
      "transform:none;filter:none;backdrop-filter:none;mix-blend-mode:normal;z-index:auto;clip-path:none;mask-image:none;";
    root.replaceChildren(...emitted);
  }

  // Disable generation-scoped <style> tags so ancestor/class rules do not re-apply unpredictably.
  for (const styleEl of Array.from(document.querySelectorAll("style"))) {
    if (styleEl.hasAttribute("data-generation-style") || (styleEl.textContent ?? "").includes("[data-generation-content]")) {
      styleEl.remove();
    }
  }

  // Ensure any newly created/updated <img> nodes (including expanded component icons) are decoded before measureDesignDOM proceeds.
  await Promise.all(
    Array.from(document.images).map(async img => {
      if (img.src.startsWith("data:image/")) {
        try {
          await img.decode();
        } catch {
          /* Image bytes already loaded/generated; keep going. */
        }
      }
    })
  );
}
