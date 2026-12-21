// Turns a slide into HTML. The same markup is used for editing, thumbnails, slide shows,
// printing and exports, so every view looks the same.
import {
  PT, isLine, resolveColor, rgba, slideBackground, slideTextColor, tint,
  type ChartEl, type Deco, type El, type Gradient, type ImageEl, type MediaEl, type Para, type Presentation, type Run, type ShapeEl, type Slide,
  type TableEl, type TextBody, type TextEl,
} from "./model";
import { PROMPTS, baseTextStyle, phStyle } from "./layouts";
import { onPhone } from "./ui/dom";
import { outlineOf, shapePath, textArea } from "./shapes";
import { chartSvg } from "./chartsvg";

export type RenderMode = "edit" | "thumb" | "show" | "print";

export interface RenderOpts {
  mode: RenderMode;
  /** Slide number for the footer. */
  number?: number;
  /** Element being edited: rendered by the editor instead. */
  skipId?: string;
}

const NS = "http://www.w3.org/2000/svg";
const BULLETS = ["•", "–", "▪", "»", "•"];
/** Default text box margins (PowerPoint's 0.1" left/right, 0.05" top/bottom). */
export const INSET: [number, number, number, number] = [9.6, 4.8, 9.6, 4.8];

function div(cls: string, style = ""): HTMLDivElement {
  const d = document.createElement("div");
  d.className = cls;
  if (style) d.setAttribute("style", style);
  return d;
}

function cssFont(f: string) {
  return `"${f.replace(/"/g, "")}", "Segoe UI", system-ui, sans-serif`;
}

/** A gradient as a CSS background. */
export function gradCss(g: Gradient, pres: Presentation): string {
  const stops = [...g.stops].sort((a, b) => a.at - b.at).map((s) => `${rgba(resolveColor(s.color, pres.theme), s.alpha)} ${+(s.at * 100).toFixed(2)}%`).join(", ");
  // CSS measures angles from the bottom upwards, PowerPoint from left to right.
  return g.radial ? `radial-gradient(farthest-corner at 50% 50%, ${stops})` : `linear-gradient(${g.angle + 90}deg, ${stops})`;
}

// ---------- slide ----------

export function renderSlide(slide: Slide, pres: Presentation, opts: RenderOpts): HTMLDivElement {
  const bg = slideBackground(slide, pres);
  const root = div("slide", `width:${pres.width}px;height:${pres.height}px;background-color:${bg.color}`);
  root.dataset.slide = slide.id;
  if (bg.image) {
    root.style.backgroundImage = `url("${bg.image}")`;
    root.style.backgroundSize = "cover";
    root.style.backgroundPosition = "center";
  } else if (bg.grad) root.style.backgroundImage = gradCss(bg.grad, pres);
  const title = slide.layout === "title" || slide.layout === "section";
  if (!slide.hideDeco) {
    const decos = title ? pres.theme.deco.title : pres.theme.deco.content;
    if (decos.length) root.append(decoSvg(decos, pres));
  }
  for (const el of slide.els) {
    if (el.id === opts.skipId) {
      root.append(div("el placeholder-gap"));
      continue;
    }
    const node = renderEl(el, slide, pres, opts);
    if (!node) continue;
    if (el.link && opts.mode === "show") {
      node.dataset.link = el.link;
      node.classList.add("has-link");
    }
    root.append(node);
  }
  const f = pres.footer;
  if (f && (!title || f.showOnTitle) && (f.text || f.slideNumber || f.date)) root.append(...footer(slide, pres, opts.number ?? 0));
  return root;
}

function decoSvg(decos: Deco[], pres: Presentation): SVGSVGElement {
  const W = pres.width, H = pres.height;
  const svg = document.createElementNS(NS, "svg");
  svg.setAttribute("class", "deco");
  svg.setAttribute("width", String(W));
  svg.setAttribute("height", String(H));
  svg.setAttribute("viewBox", `0 0 ${W} ${H}`);
  for (const d of decos) {
    const color = rgba(resolveColor(d.color, pres.theme), d.alpha ?? 0);
    const x = d.x * W, y = d.y * H, w = d.w * W, h = d.h * H;
    let node: SVGElement;
    if (d.shape === "line") {
      node = document.createElementNS(NS, "line");
      node.setAttribute("x1", String(x));
      node.setAttribute("y1", String(y));
      node.setAttribute("x2", String(x + w));
      node.setAttribute("y2", String(y + h));
      node.setAttribute("stroke", color);
      node.setAttribute("stroke-width", String((d.width ?? 1) * PT));
    } else {
      node = document.createElementNS(NS, "path");
      node.setAttribute("d", shapePath(d.shape === "rect" ? "rect" : d.shape, w, h));
      node.setAttribute("fill", color);
      node.setAttribute("transform", `translate(${x} ${y})${d.rot ? ` rotate(${d.rot} ${w / 2} ${h / 2})` : ""}`);
    }
    svg.append(node);
  }
  return svg;
}

function footer(slide: Slide, pres: Presentation, number: number): HTMLElement[] {
  const f = pres.footer!;
  const color = slideTextColor(slide, pres, "text");
  const font = cssFont(pres.theme.fonts.body);
  const y = pres.height - 46;
  const style = (x: number, w: number, align: string) => `left:${x}px;top:${y}px;width:${w}px;height:30px;color:${color};font-family:${font};font-size:${12 * PT}px;text-align:${align};opacity:.75`;
  const out: HTMLElement[] = [];
  if (f.date) {
    const d = div("el footer-box", style(pres.width * 0.07, pres.width * 0.2, "left"));
    d.textContent = new Date().toLocaleDateString("en-GB");
    out.push(d);
  }
  if (f.text) {
    const d = div("el footer-box", style(pres.width * 0.3, pres.width * 0.4, "center"));
    d.textContent = f.text;
    out.push(d);
  }
  if (f.slideNumber) {
    const d = div("el footer-box", style(pres.width * 0.73, pres.width * 0.2, "right"));
    d.textContent = String(number);
    out.push(d);
  }
  return out;
}

// ---------- elements ----------

export function elBox(el: El): HTMLDivElement {
  const d = div(`el el-${el.type}`);
  d.dataset.id = el.id;
  const s = d.style;
  s.left = `${el.x}px`;
  s.top = `${el.y}px`;
  s.width = `${Math.max(0, el.w)}px`;
  s.height = `${Math.max(0, el.h)}px`;
  if (el.rot) s.transform = `rotate(${el.rot}deg)`;
  if (el.alpha) s.opacity = String(1 - el.alpha);
  if (el.shadow) s.filter = "drop-shadow(0 3px 5px rgba(0,0,0,.35))";
  return d;
}

export function renderEl(el: El, slide: Slide, pres: Presentation, opts: RenderOpts): HTMLElement | null {
  switch (el.type) {
    case "text": return renderTextEl(el, slide, pres, opts);
    case "shape": return renderShape(el, slide, pres, opts);
    case "image": return renderImage(el, opts);
    case "table": return renderTable(el, slide, pres);
    case "chart": return renderChart(el, slide, pres);
    case "media": return renderMedia(el, opts);
  }
}

function lineCss(line: TextEl["line"], pres: Presentation): string {
  if (!line) return "";
  const style = line.dash === "dot" ? "dotted" : line.dash === "dash" || line.dash === "dashDot" ? "dashed" : "solid";
  return `border:${Math.max(0.5, line.width * PT)}px ${style} ${resolveColor(line.color, pres.theme)};`;
}

function renderTextEl(el: TextEl, slide: Slide, pres: Presentation, opts: RenderOpts): HTMLElement | null {
  const empty = el.text.paras.every((p) => p.runs.every((r) => !r.text));
  if (el.ph && empty && opts.mode !== "edit") return null;
  const box = elBox(el);
  if (el.ph) box.dataset.ph = el.ph;
  const fill = el.fill ? `background:${el.fill.grad ? gradCss(el.fill.grad, pres) : rgba(resolveColor(el.fill.color, pres.theme), el.fill.alpha)};` : "";
  const frame = div("tframe", fill + lineCss(el.line, pres));
  box.append(frame);
  if (el.ph === "pic" && empty) {
    frame.classList.add("ph-pic");
    if (opts.mode === "edit") {
      const p = div("ph-prompt ph-pic-prompt");
      p.append(promptIcon("picture"), document.createTextNode(tapOrClick(PROMPTS.pic)));
      frame.append(p);
    }
    return box;
  }
  if (el.ph && empty) {
    frame.append(textBlock(el, slide, pres, { paras: el.text.paras.map((p) => ({ ...p, runs: [{ text: promptFor(el, slide) }] })), valign: el.text.valign }, true));
    box.classList.add("is-empty-ph");
    if (opts.mode === "edit" && (el.ph === "body" || el.ph === "body2") && (slide.layout === "content" || slide.layout === "two" || slide.layout === "comparison")) {
      const icons = div("ph-insert");
      for (const kind of ["table", "chart", "picture"] as const) {
        const b = document.createElement("button");
        b.className = "ph-insert-btn";
        b.dataset.insert = kind;
        b.title = `Insert ${kind === "picture" ? "a picture" : `a ${kind}`}`;
        b.append(promptIcon(kind));
        icons.append(b);
      }
      frame.append(icons);
    }
    return box;
  }
  frame.append(textBlock(el, slide, pres, el.text, false));
  return box;
}

const tapOrClick = (prompt: string) => (onPhone() ? prompt.replace(/^Click/, "Tap") : prompt);

function promptFor(el: El, slide: Slide): string {
  if (slide.layout === "quote" && el.ph === "body") return tapOrClick("Click to add a quotation");
  if (slide.layout === "quote" && el.ph === "caption") return "— Name";
  if (slide.layout === "bigNumber" && el.ph === "title") return "100%";
  return tapOrClick(PROMPTS[el.ph!]);
}

function promptIcon(kind: "table" | "chart" | "picture"): SVGSVGElement {
  const svg = document.createElementNS(NS, "svg");
  svg.setAttribute("viewBox", "0 0 24 24");
  svg.setAttribute("width", "28");
  svg.setAttribute("height", "28");
  svg.setAttribute("fill", "none");
  svg.setAttribute("stroke", "currentColor");
  svg.setAttribute("stroke-width", "1.6");
  const d = {
    table: "M3 4h18v16H3z M3 9h18 M3 14.5h18 M9 4v16 M15 4v16",
    chart: "M4 20V10 M10 20V4 M16 20v-7 M21 20H3",
    picture: "M3 5h18v14H3z M3 16l5-5 4 4 3-3 6 6 M15.5 9.5a1.5 1.5 0 1 0 0-.01",
  }[kind];
  const p = document.createElementNS(NS, "path");
  p.setAttribute("d", d);
  svg.append(p);
  return svg;
}

/** The text of an element: paragraphs and runs, inside a box that aligns it vertically. */
export function textBlock(el: TextEl | ShapeEl, slide: Slide, pres: Presentation, body: TextBody, prompt: boolean): HTMLDivElement {
  const base = baseTextStyle(el, slide, pres);
  const inset = body.inset ?? INSET;
  const fit = body.fit && body.fit < 1 ? body.fit : 1;
  const st = phStyle(el.ph, slide.layout, pres);
  const v = body.valign ?? base.valign;
  const tb = div("tb", `padding:${inset[1]}px ${inset[2]}px ${inset[3]}px ${inset[0]}px;justify-content:${v === "middle" ? "center" : v === "bottom" ? "flex-end" : "flex-start"}`);
  const inner = div("tb-inner" + (prompt ? " prompt" : ""));
  inner.style.fontFamily = cssFont(base.font);
  inner.style.color = base.color;
  inner.style.setProperty("--fit", String(fit));
  inner.style.fontSize = px(base.size);
  if (base.bold) inner.style.fontWeight = "700";
  if (base.italic) inner.style.fontStyle = "italic";
  if (base.caps) inner.style.textTransform = "uppercase";
  if (body.wrap === false) inner.style.whiteSpace = "pre";
  if (body.columns && body.columns > 1) {
    inner.style.columnCount = String(body.columns);
    inner.style.columnGap = "28px";
  }
  const titleRole = el.ph === "title" || el.ph === "ctrTitle";
  inner.style.lineHeight = titleRole ? "0.95" : "1.16";
  const nums: number[] = [];
  body.paras.forEach((p, i) => {
    inner.append(paraEl(p, el, st.bullets && !!el.ph, st.levelSizes, base.align, pres, i, nums));
  });
  tb.append(inner);
  return tb;
}

export function bulletFor(p: Para, phBullets: boolean): "bullet" | "number" | null {
  const b = p.bullet ?? (phBullets ? "bullet" : "none");
  return b === "none" ? null : b;
}

/** A size in points as CSS that follows the box's shrink-to-fit factor. */
export function px(pt: number): string {
  return `calc(${+(pt * PT).toFixed(3)}px * var(--fit, 1))`;
}

/** Reads a size written by px() (or a plain px size) back as points. */
export function ptFromCss(v: string): number | undefined {
  const m = /(-?[\d.]+)px/.exec(v);
  return m ? Math.round((parseFloat(m[1]) / PT) * 2) / 2 : undefined;
}

export function paraEl(p: Para, el: TextEl | ShapeEl, phBullets: boolean, levelSizes: number[] | undefined, align: string, pres: Presentation, index: number, nums: number[]): HTMLElement {
  const d = document.createElement("div");
  d.className = "para";
  const level = p.level ?? 0;
  d.dataset.level = String(level);
  const bullet = bulletFor(p, phBullets);
  d.style.textAlign = p.align ?? align;
  if (!p.align) d.dataset.align = "default";
  if (p.bullet === "none") d.dataset.nobullet = "1";
  if (levelSizes && el.text?.size === undefined) d.style.fontSize = px(levelSizes[Math.min(level, levelSizes.length - 1)]);
  const indent = level * 36;
  if (bullet) {
    d.dataset.bullet = bullet;
    d.style.paddingLeft = `${indent + 27}px`;
    if (bullet === "number") {
      nums[level] = (nums[level] ?? 0) + 1;
      nums.length = level + 1;
      d.dataset.num = `${nums[level]}.`;
    } else {
      nums.length = level;
      d.dataset.char = BULLETS[level % BULLETS.length];
    }
  } else {
    nums.length = 0;
    if (indent) d.style.paddingLeft = `${indent}px`;
  }
  if (p.lineSpacing && p.lineSpacing !== 1) d.style.lineHeight = String(+(1.16 * p.lineSpacing).toFixed(3));
  const spaceBefore = el.ph && phBullets && index > 0 ? 10 : 0;
  if (spaceBefore) d.style.marginTop = px(spaceBefore);
  if (p.spaceAfter) d.style.marginBottom = px(p.spaceAfter);
  const runs = p.runs.filter((r) => r.text);
  if (!runs.length) d.append(document.createElement("br"));
  for (const r of runs) d.append(runEl(r, pres));
  return d;
}

export function runEl(r: Run, pres: Presentation): HTMLElement {
  const s = document.createElement(r.link ? "a" : "span");
  if (r.link) {
    (s as HTMLAnchorElement).href = r.link;
    s.className = "link";
    s.style.color = pres.theme.colors.link;
  }
  s.textContent = r.text;
  const st = s.style;
  if (r.b) st.fontWeight = "700";
  else if (r.b === false) st.fontWeight = "400";
  if (r.i) st.fontStyle = "italic";
  const deco = [r.u || r.link ? "underline" : "", r.s ? "line-through" : ""].filter(Boolean).join(" ");
  if (deco) st.textDecoration = deco;
  if (r.color) st.color = resolveColor(r.color, pres.theme);
  if (r.size) st.fontSize = px(r.size);
  if (r.font) st.fontFamily = cssFont(r.font);
  if (r.highlight) st.backgroundColor = r.highlight;
  if (r.sup || r.sub) {
    st.verticalAlign = r.sup ? "super" : "sub";
    st.fontSize = st.fontSize ? `calc(${st.fontSize} * .65)` : ".65em";
  }
  return s;
}

function lineMarker(svg: SVGSVGElement, id: string, kind: string, color: string) {
  let defs = svg.querySelector("defs");
  if (!defs) {
    defs = document.createElementNS(NS, "defs");
    svg.prepend(defs);
  }
  const m = document.createElementNS(NS, "marker");
  m.setAttribute("id", id);
  m.setAttribute("viewBox", "0 0 10 10");
  m.setAttribute("refX", kind === "oval" ? "5" : "8");
  m.setAttribute("refY", "5");
  m.setAttribute("markerWidth", "5");
  m.setAttribute("markerHeight", "5");
  m.setAttribute("orient", "auto-start-reverse");
  const p = document.createElementNS(NS, kind === "oval" ? "circle" : "path");
  if (kind === "oval") {
    p.setAttribute("cx", "5");
    p.setAttribute("cy", "5");
    p.setAttribute("r", "4");
  } else p.setAttribute("d", kind === "arrow" ? "M1 1 L9 5 L1 9" : "M0 0 L10 5 L0 10 Z");
  if (kind === "arrow") {
    p.setAttribute("fill", "none");
    p.setAttribute("stroke", color);
    p.setAttribute("stroke-width", "1.6");
  } else p.setAttribute("fill", color);
  m.append(p);
  defs.append(m);
}

let markerSeq = 0;

/** Adds a gradient to a shape's drawing and returns the fill that uses it. */
function gradFill(svg: SVGSVGElement, g: Gradient, w: number, h: number, pres: Presentation): string {
  const id = `gr${++markerSeq}`;
  const def = document.createElementNS(NS, g.radial ? "radialGradient" : "linearGradient");
  def.setAttribute("id", id);
  def.setAttribute("gradientUnits", "userSpaceOnUse");
  if (g.radial) {
    def.setAttribute("cx", String(w / 2));
    def.setAttribute("cy", String(h / 2));
    def.setAttribute("r", String(Math.hypot(w, h) / 2));
  } else {
    // Long enough for the first and last colours to land on the corners, as in CSS.
    const a = (g.angle * Math.PI) / 180;
    const len = (Math.abs(w * Math.cos(a)) + Math.abs(h * Math.sin(a))) / 2;
    def.setAttribute("x1", String(w / 2 - Math.cos(a) * len));
    def.setAttribute("y1", String(h / 2 - Math.sin(a) * len));
    def.setAttribute("x2", String(w / 2 + Math.cos(a) * len));
    def.setAttribute("y2", String(h / 2 + Math.sin(a) * len));
  }
  for (const s of [...g.stops].sort((a, b) => a.at - b.at)) {
    const stop = document.createElementNS(NS, "stop");
    stop.setAttribute("offset", String(s.at));
    stop.setAttribute("stop-color", resolveColor(s.color, pres.theme));
    if (s.alpha) stop.setAttribute("stop-opacity", String(1 - s.alpha));
    def.append(stop);
  }
  const defs = document.createElementNS(NS, "defs");
  defs.append(def);
  svg.prepend(defs);
  return `url(#${id})`;
}

function renderShape(el: ShapeEl, slide: Slide, pres: Presentation, opts: RenderOpts): HTMLElement {
  const box = elBox(el);
  const t = pres.theme;
  const svg = document.createElementNS(NS, "svg");
  svg.setAttribute("class", "shp");
  const w = Math.max(1, el.w), h = Math.max(1, el.h);
  svg.setAttribute("width", String(w));
  svg.setAttribute("height", String(h));
  svg.setAttribute("viewBox", `0 0 ${w} ${h}`);
  if (el.flipH || el.flipV) svg.style.transform = `scale(${el.flipH ? -1 : 1},${el.flipV ? -1 : 1})`;
  const line = el.line === undefined ? null : el.line;
  if (isLine(el)) {
    const color = resolveColor(line?.color ?? "@accent1", t);
    const width = (line?.width ?? 2) * PT;
    const l = document.createElementNS(NS, "line");
    l.setAttribute("x1", "0");
    l.setAttribute("y1", "0");
    l.setAttribute("x2", String(el.w));
    l.setAttribute("y2", String(el.h));
    l.setAttribute("stroke", color);
    l.setAttribute("stroke-width", String(width));
    l.setAttribute("stroke-linecap", "round");
    if (line?.dash && line.dash !== "solid") l.setAttribute("stroke-dasharray", line.dash === "dot" ? `${width} ${width * 2}` : `${width * 4} ${width * 2.5}`);
    const head = line?.head ?? "none";
    const tail = line?.tail ?? (el.shape === "arrow" ? "triangle" : "none");
    if (tail !== "none") {
      const id = `mk${++markerSeq}`;
      lineMarker(svg, id, tail, color);
      l.setAttribute("marker-end", `url(#${id})`);
    }
    if (head !== "none") {
      const id = `mk${++markerSeq}`;
      lineMarker(svg, id, head, color);
      l.setAttribute("marker-start", `url(#${id})`);
    }
    svg.append(l);
    // A wide invisible stroke makes thin lines easy to click.
    const hit = l.cloneNode() as SVGLineElement;
    hit.removeAttribute("marker-end");
    hit.removeAttribute("marker-start");
    hit.removeAttribute("stroke-dasharray");
    hit.setAttribute("stroke", "transparent");
    hit.setAttribute("stroke-width", String(Math.max(12, width + 8)));
    hit.setAttribute("class", "hit");
    svg.append(hit);
    box.classList.add("is-line");
    box.append(svg);
    return box;
  }
  const p = document.createElementNS(NS, "path");
  p.setAttribute("d", outlineOf(el, w, h));
  p.setAttribute("fill-rule", "evenodd");
  const fill = el.fill === undefined ? { color: "@accent1" } : el.fill;
  p.setAttribute("fill", !fill ? "none" : fill.grad ? gradFill(svg, fill.grad, w, h, pres) : rgba(resolveColor(fill.color, t), fill.alpha));
  const stroke = el.line === undefined ? { color: tint(resolveColor("@accent1", t), -0.3), width: 1 } : el.line;
  if (stroke) {
    p.setAttribute("stroke", rgba(resolveColor(stroke.color, t), stroke.alpha));
    p.setAttribute("stroke-width", String(stroke.width * PT));
    if (stroke.dash && stroke.dash !== "solid") p.setAttribute("stroke-dasharray", stroke.dash === "dot" ? "2 4" : "8 5");
  }
  svg.append(p);
  // Drawings and other unfilled freeforms are easier to click with a wider, invisible stroke.
  if (el.geom && !fill) {
    p.setAttribute("stroke-linecap", "round");
    p.setAttribute("stroke-linejoin", "round");
    const hit = p.cloneNode() as SVGPathElement;
    hit.setAttribute("stroke", "transparent");
    hit.setAttribute("stroke-width", String(Math.max(12, (stroke?.width ?? 0) * PT + 8)));
    hit.setAttribute("class", "hit");
    svg.append(hit);
    box.classList.add("is-line");
  }
  // Light and dark faces make the cube and cylinder look 3-D.
  if (el.shape === "cube" || el.shape === "can") svg.style.overflow = "visible";
  box.append(svg);
  if (el.text && !(opts.skipId === el.id)) {
    const [x1, y1, x2, y2] = textArea(el.shape);
    const area = div("shape-text", `left:${x1 * 100}%;top:${y1 * 100}%;width:${(x2 - x1) * 100}%;height:${(y2 - y1) * 100}%`);
    area.append(textBlock(el, slide, pres, el.text, false));
    box.append(area);
  }
  return box;
}

function renderImage(el: ImageEl, opts: RenderOpts): HTMLElement {
  const box = elBox(el);
  const wrap = div("img-wrap");
  if (el.mask === "ellipse") wrap.style.borderRadius = "50%";
  else if (el.mask === "roundRect") wrap.style.borderRadius = `${Math.min(el.w, el.h) * 0.12}px`;
  if (el.line) {
    wrap.style.outline = `${el.line.width * PT}px solid ${el.line.color.startsWith("@") ? "currentColor" : el.line.color}`;
    wrap.style.outlineOffset = `-${el.line.width * PT}px`;
  }
  const img = document.createElement("img");
  img.src = el.src;
  img.alt = el.alt ?? "";
  img.draggable = false;
  const [l, t, r, b] = el.crop ?? [0, 0, 0, 0];
  const iw = el.w / Math.max(0.01, 1 - l - r), ih = el.h / Math.max(0.01, 1 - t - b);
  img.style.width = `${iw}px`;
  img.style.height = `${ih}px`;
  img.style.left = `${-l * iw}px`;
  img.style.top = `${-t * ih}px`;
  if (el.flipH || el.flipV) img.style.transform = `scale(${el.flipH ? -1 : 1},${el.flipV ? -1 : 1})`;
  if (opts.mode === "thumb") img.loading = "lazy";
  wrap.append(img);
  box.append(wrap);
  return box;
}

/** Video and sound play only in slide shows and web pages; everywhere else they are a still picture. */
function renderMedia(el: MediaEl, opts: RenderOpts): HTMLElement {
  const box = elBox(el);
  const live = opts.mode === "show";
  if (el.media === "audio") {
    const badge = div("media-badge audio");
    badge.append(mediaIcon("audio"));
    box.append(badge);
  } else if (!live) {
    const wrap = div("img-wrap media-still");
    if (el.poster) {
      const img = document.createElement("img");
      img.src = el.poster;
      img.alt = el.alt ?? "";
      img.draggable = false;
      img.style.cssText = "width:100%;height:100%;object-fit:contain";
      wrap.append(img);
    }
    const badge = div("media-badge");
    badge.append(mediaIcon("video"));
    box.append(wrap, badge);
  }
  if (live) {
    const m = document.createElement(el.media);
    // iPhone .mov files usually hold the same video as .mp4, but only play under that name.
    m.src = el.src.replace(/^data:video\/quicktime/, "data:video/mp4");
    m.preload = "auto";
    m.className = "media-live";
    // Attributes rather than properties, so they survive in exported pages.
    if (el.loop) m.setAttribute("loop", "");
    if (el.muted) m.setAttribute("muted", "");
    m.muted = !!el.muted;
    if (m instanceof HTMLVideoElement) {
      if (el.poster) m.poster = el.poster;
      m.setAttribute("playsinline", "");
    }
    if (el.alt) m.setAttribute("aria-label", el.alt);
    if (el.autoplay) m.dataset.autoplay = "1";
    box.append(m);
  }
  return box;
}

function mediaIcon(kind: "video" | "audio"): SVGSVGElement {
  const svg = document.createElementNS(NS, "svg");
  svg.setAttribute("viewBox", "0 0 24 24");
  const p = document.createElementNS(NS, "path");
  p.setAttribute("d", kind === "video" ? "M8 5v14l11-7z" : "M4 9v6h4l5 4V5L8 9z M15.5 8.5a5 5 0 0 1 0 7 M18 6a8.5 8.5 0 0 1 0 12");
  p.setAttribute("fill", kind === "video" ? "currentColor" : "none");
  if (kind === "audio") {
    p.setAttribute("stroke", "currentColor");
    p.setAttribute("stroke-width", "1.8");
    p.setAttribute("stroke-linejoin", "round");
    p.setAttribute("stroke-linecap", "round");
  }
  svg.append(p);
  return svg;
}

export function tableColors(el: TableEl, pres: Presentation) {
  const main = resolveColor(el.color, pres.theme);
  return { head: main, headText: "#ffffff", band1: tint(main, 0.82), band2: tint(main, 0.92), text: "#1f1f1f", border: "#ffffff" };
}

function renderTable(el: TableEl, slide: Slide, pres: Presentation): HTMLElement {
  const box = elBox(el);
  const c = tableColors(el, pres);
  const table = document.createElement("table");
  table.className = "tbl";
  table.style.fontFamily = cssFont(el.font ?? pres.theme.fonts.body);
  table.style.fontSize = `${el.size * PT}px`;
  const total = el.colW.reduce((a, b) => a + b, 0) || 1;
  const cg = document.createElement("colgroup");
  for (const w of el.colW) {
    const col = document.createElement("col");
    col.style.width = `${(w / total) * 100}%`;
    cg.append(col);
  }
  table.append(cg);
  el.rows.forEach((row, ri) => {
    const tr = document.createElement("tr");
    row.forEach((cell, ci) => {
      const td = document.createElement("td");
      td.dataset.r = String(ri);
      td.dataset.c = String(ci);
      const head = el.header && ri === 0;
      const bandIndex = el.header ? ri - 1 : ri;
      const bg = cell.fill === null ? "transparent" : cell.fill ? resolveColor(cell.fill, pres.theme) : head ? c.head : el.banded ? (bandIndex % 2 === 0 ? c.band1 : c.band2) : c.band2;
      td.style.background = bg;
      td.style.color = cell.color ? resolveColor(cell.color, pres.theme) : head ? c.headText : c.text;
      td.style.borderColor = c.border;
      if (head || cell.b) td.style.fontWeight = "700";
      if (cell.i) td.style.fontStyle = "italic";
      td.style.textAlign = cell.align ?? "left";
      td.textContent = cell.text;
      tr.append(td);
    });
    table.append(tr);
  });
  box.append(table);
  void slide;
  return box;
}

function renderChart(el: ChartEl, slide: Slide, pres: Presentation): HTMLElement {
  const box = elBox(el);
  const color = slideTextColor(slide, pres, "text");
  const svg = chartSvg(el, pres.theme, color, pres.theme.fonts.body);
  svg.style.setProperty("--chart-hole", slideBackground(slide, pres).color);
  box.append(svg);
  return box;
}

/** A slide scaled to fit a given width, for thumbnails and previews. */
export function scaledSlide(slide: Slide, pres: Presentation, width: number, opts: RenderOpts): HTMLDivElement {
  const s = renderSlide(slide, pres, opts);
  const scale = width / pres.width;
  s.style.transform = `scale(${scale})`;
  s.style.transformOrigin = "0 0";
  const holder = div("slide-holder", `width:${width}px;height:${pres.height * scale}px`);
  holder.append(s);
  return holder;
}
