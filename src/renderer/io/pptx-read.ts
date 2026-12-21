// Opens PowerPoint files. Files saved by this app carry a copy of the model and come back exactly;
// slides from PowerPoint and other programs are read from their XML: placeholders, text, shapes,
// pictures, tables, charts, groups, notes, transitions and entrance animations.
import JSZip from "jszip";
import {
  EMU_PER_PX, hexToRgb, newId, rgbToHex,
  type Anim, type AnimEffect, type ChartEl, type ChartKind, type El, type HAlign, type ImageEl, type LayoutId, type Line,
  type Para, type PlaceholderRole, type Presentation, type Run, type ShapeEl, type ShapeKind, type Slide, type TableEl,
  type TextBody, type TextEl, type Theme, type Transition, type TransitionType, type VAlign,
} from "../model";
import { THEMES } from "../themes";
import { META_PATH, fingerprint } from "./pptx-write";

type X = Element;

// ---------- XML helpers (namespace prefixes vary between programs, so match local names) ----------

function kids(n: X | null | undefined, name?: string): X[] {
  const out: X[] = [];
  if (!n) return out;
  for (let c = n.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && (!name || (c as X).localName === name)) out.push(c as X);
  return out;
}
function kid(n: X | null | undefined, ...path: string[]): X | null {
  let cur: X | null | undefined = n;
  for (const p of path) {
    cur = kids(cur, p)[0];
    if (!cur) return null;
  }
  return cur ?? null;
}
function desc(n: X | null | undefined, name: string): X[] {
  const out: X[] = [];
  const walk = (e: X) => {
    for (let c = e.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      if ((c as X).localName === name) out.push(c as X);
      walk(c as X);
    }
  };
  if (n) walk(n);
  return out;
}
function attr(n: X | null | undefined, name: string): string | null {
  if (!n) return null;
  if (n.hasAttribute(name)) return n.getAttribute(name);
  // Attributes such as r:embed or r:id.
  for (let i = 0; i < n.attributes.length; i++) {
    const a = n.attributes[i];
    if (a.localName === name || a.name.endsWith(":" + name)) return a.value;
  }
  return null;
}
/** The r:id of an element that also has a plain id attribute. */
function relId(n: X): string {
  for (let i = 0; i < n.attributes.length; i++) if (n.attributes[i].name.endsWith(":id")) return n.attributes[i].value;
  return "";
}
function num(n: X | null | undefined, name: string, def = 0): number {
  const v = attr(n, name);
  return v === null || v === "" || isNaN(+v) ? def : +v;
}
function parse(xml: string): Document {
  return new DOMParser().parseFromString(xml, "application/xml");
}
/** Unwraps mc:AlternateContent, preferring the fallback that older readers understand. */
function unwrapAlt(n: X): X[] {
  if (n.localName !== "AlternateContent") return [n];
  const fb = kid(n, "Fallback") ?? kid(n, "Choice");
  return fb ? kids(fb).flatMap(unwrapAlt) : [];
}

const px = (emu: number) => Math.round((emu / EMU_PER_PX) * 100) / 100;

// ---------- package ----------

interface Rel { type: string; target: string; external: boolean }

class Pkg {
  constructor(public zip: JSZip) {}
  private cache = new Map<string, Document | null>();
  async text(path: string): Promise<string | null> {
    const f = this.zip.file(path);
    return f ? f.async("string") : null;
  }
  async xml(path: string): Promise<Document | null> {
    if (!this.cache.has(path)) {
      const t = await this.text(path);
      this.cache.set(path, t ? parse(t) : null);
    }
    return this.cache.get(path)!;
  }
  async rels(part: string): Promise<Map<string, Rel>> {
    const dir = part.slice(0, part.lastIndexOf("/"));
    const name = part.slice(part.lastIndexOf("/") + 1);
    const doc = await this.xml(`${dir}/_rels/${name}.rels`);
    const map = new Map<string, Rel>();
    if (!doc) return map;
    for (const r of kids(doc.documentElement, "Relationship")) {
      const external = r.getAttribute("TargetMode") === "External";
      const target = r.getAttribute("Target") ?? "";
      map.set(r.getAttribute("Id") ?? "", { type: (r.getAttribute("Type") ?? "").split("/").pop()!, target: external ? target : resolvePath(dir, target), external });
    }
    return map;
  }
  async dataUrl(path: string): Promise<string | null> {
    const f = this.zip.file(path);
    if (!f) return null;
    const ext = path.split(".").pop()!.toLowerCase();
    const mime = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp" }[ext];
    if (!mime) return null;
    return `data:${mime};base64,${await f.async("base64")}`;
  }
}

function resolvePath(dir: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = dir.split("/").filter(Boolean);
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop();
    else if (seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}

// ---------- colours ----------

interface ColorCtx { scheme: Record<string, string>; ph?: string }

function hsl(hex: string): [number, number, number] {
  const [r, g, b] = hexToRgb(hex).map((v) => v / 255);
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}
function fromHsl(h: number, s: number, l: number): string {
  if (s === 0) return rgbToHex(l * 255, l * 255, l * 255);
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = (t: number) => {
    t = (t + 1) % 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return rgbToHex(f(h + 1 / 3) * 255, f(h) * 255, f(h - 1 / 3) * 255);
}

/** Reads a colour element (a:srgbClr, a:schemeClr, ...) with its tints and shades. Returns hex and alpha. */
function colorOf(c: X | null, ctx: ColorCtx): { hex: string; alpha: number } | null {
  if (!c) return null;
  let hex: string | null = null;
  switch (c.localName) {
    case "srgbClr": hex = "#" + (attr(c, "val") ?? "000000"); break;
    case "sysClr": hex = "#" + (attr(c, "lastClr") ?? (attr(c, "val") === "window" ? "FFFFFF" : "000000")); break;
    case "prstClr": hex = { black: "#000000", white: "#ffffff", red: "#ff0000", green: "#00ff00", blue: "#0000ff", yellow: "#ffff00", gray: "#808080" }[attr(c, "val") ?? ""] ?? "#000000"; break;
    case "schemeClr": {
      const v = attr(c, "val") ?? "";
      if (v === "phClr") hex = ctx.ph ?? ctx.scheme.accent1;
      else hex = ctx.scheme[{ bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2" }[v] ?? v] ?? null;
      break;
    }
    case "scrgbClr": hex = rgbToHex(num(c, "r") / 100000 * 255, num(c, "g") / 100000 * 255, num(c, "b") / 100000 * 255); break;
  }
  if (!hex) return null;
  let alpha = 0;
  let [h, s, l] = hsl(hex);
  let changed = false;
  for (const m of kids(c)) {
    const v = num(m, "val") / 100000;
    switch (m.localName) {
      case "lumMod": l *= v; changed = true; break;
      case "lumOff": l += v; changed = true; break;
      case "tint": l = l + (1 - l) * (1 - v); changed = true; break;
      case "shade": l *= v; changed = true; break;
      case "satMod": s *= v; changed = true; break;
      case "alpha": alpha = 1 - v; break;
    }
  }
  if (changed) hex = fromHsl(h, Math.max(0, Math.min(1, s)), Math.max(0, Math.min(1, l)));
  return { hex: hex.toLowerCase(), alpha: +alpha.toFixed(3) };
}

const COLOR_TAGS = new Set(["srgbClr", "schemeClr", "sysClr", "prstClr", "scrgbClr"]);
function colorIn(n: X | null, ctx: ColorCtx) {
  return colorOf(kids(n).find((k) => COLOR_TAGS.has(k.localName)) ?? null, ctx);
}

/** A fill from spPr-like properties: undefined = not stated, null = no fill. */
function fillOf(pr: X | null, ctx: ColorCtx): { hex: string; alpha: number } | null | undefined {
  if (!pr) return undefined;
  if (kid(pr, "noFill")) return null;
  const solid = kid(pr, "solidFill");
  if (solid) return colorIn(solid, ctx);
  const grad = kid(pr, "gradFill");
  if (grad) return colorIn(kid(grad, "gsLst", "gs"), ctx);
  if (kid(pr, "pattFill")) return colorIn(kid(pr, "pattFill", "fgClr"), ctx);
  return undefined;
}

// ---------- theme ----------

interface Ctx {
  pkg: Pkg;
  scheme: Record<string, string>;
  theme: Theme;
  width: number;
  height: number;
}

async function readTheme(pkg: Pkg, path: string | null): Promise<{ theme: Theme; scheme: Record<string, string> }> {
  const base = THEMES[0];
  const scheme: Record<string, string> = { dk1: "#000000", lt1: "#ffffff", dk2: "#44546a", lt2: "#e7e6e6", accent1: "#4472c4", accent2: "#ed7d31", accent3: "#a5a5a5", accent4: "#ffc000", accent5: "#5b9bd5", accent6: "#70ad47", hlink: "#0563c1", folHlink: "#954f72" };
  const doc = path ? await pkg.xml(path) : null;
  let heading = base.fonts.heading, body = base.fonts.body, name = "Imported";
  if (doc) {
    const root = doc.documentElement;
    name = attr(root, "name") || name;
    const cs = desc(root, "clrScheme")[0];
    for (const c of kids(cs)) {
      const v = colorIn(c, { scheme });
      if (v) scheme[c.localName] = v.hex;
    }
    const fs = desc(root, "fontScheme")[0];
    heading = attr(kid(fs, "majorFont", "latin"), "typeface") || heading;
    body = attr(kid(fs, "minorFont", "latin"), "typeface") || body;
  }
  const theme: Theme = {
    id: "imported",
    name,
    fonts: { heading, body },
    colors: {
      bg: scheme.lt1, bg2: scheme.lt1, text: scheme.dk1, title: scheme.dk1, onAccent: scheme.lt1, link: scheme.hlink,
      accents: [scheme.accent1, scheme.accent2, scheme.accent3, scheme.accent4, scheme.accent5, scheme.accent6],
    },
    deco: { title: [], content: [] },
  };
  return { theme, scheme };
}

// ---------- text styles through placeholders, layouts and masters ----------

interface Level {
  size?: number;
  color?: string;
  font?: string;
  b?: boolean;
  i?: boolean;
  align?: HAlign;
  bullet?: "bullet" | "number" | "none";
  lineSpacing?: number;
  spaceAfter?: number;
}

interface Source {
  /** a:lstStyle, p:titleStyle or similar, holding lvl1pPr..lvl9pPr. */
  lists: X[];
  bodyPr: X[];
  /** Colour of p:style fontRef. */
  fontRefColor?: string;
}

function levelFrom(lists: X[], level: number, ctx: ColorCtx, theme: Theme): Level {
  const out: Level = {};
  for (const list of lists) {
    const p = kid(list, `lvl${level + 1}pPr`);
    if (!p) continue;
    readPPr(p, out, ctx, theme, true);
    const d = kid(p, "defRPr");
    if (d) readRPr(d, out, ctx, theme, true);
  }
  return out;
}

const ALIGN: Record<string, HAlign> = { l: "left", ctr: "center", r: "right", just: "justify", dist: "justify" };

function readPPr(p: X, out: Level, _ctx: ColorCtx, _theme: Theme, onlyMissing: boolean) {
  const set = <K extends keyof Level>(k: K, v: Level[K] | undefined) => {
    if (v === undefined) return;
    if (onlyMissing && out[k] !== undefined) return;
    out[k] = v;
  };
  const a = attr(p, "algn");
  if (a) set("align", ALIGN[a]);
  if (kid(p, "buNone")) set("bullet", "none");
  else if (kid(p, "buAutoNum")) set("bullet", "number");
  else if (kid(p, "buChar") || kid(p, "buBlip")) set("bullet", "bullet");
  const ls = kid(p, "lnSpc", "spcPct");
  if (ls) set("lineSpacing", +(num(ls, "val") / 100000).toFixed(2));
  const sa = kid(p, "spcAft", "spcPts");
  if (sa) set("spaceAfter", num(sa, "val") / 100);
}

function fontName(f: string | null, theme: Theme): string | undefined {
  if (!f) return undefined;
  if (f.startsWith("+mj")) return theme.fonts.heading;
  if (f.startsWith("+mn")) return theme.fonts.body;
  return f;
}

function readRPr(r: X, out: Level, ctx: ColorCtx, theme: Theme, onlyMissing: boolean) {
  const set = <K extends keyof Level>(k: K, v: Level[K] | undefined) => {
    if (v === undefined || (onlyMissing && out[k] !== undefined)) return;
    out[k] = v;
  };
  if (attr(r, "sz")) set("size", num(r, "sz") / 100);
  if (attr(r, "b") !== null) set("b", attr(r, "b") === "1" || attr(r, "b") === "true");
  if (attr(r, "i") !== null) set("i", attr(r, "i") === "1" || attr(r, "i") === "true");
  const fill = fillOf(r, ctx);
  if (fill) set("color", fill.hex);
  set("font", fontName(attr(kid(r, "latin"), "typeface"), theme));
}

// ---------- slides ----------

const PRST: Record<string, ShapeKind> = {
  rect: "rect", roundRect: "roundRect", ellipse: "ellipse", triangle: "triangle", rtTriangle: "rtTriangle", diamond: "diamond",
  pentagon: "pentagon", hexagon: "hexagon", octagon: "octagon", parallelogram: "parallelogram", trapezoid: "trapezoid",
  star4: "star4", star5: "star5", star6: "star6", rightArrow: "rightArrow", leftArrow: "leftArrow", upArrow: "upArrow",
  downArrow: "downArrow", leftRightArrow: "leftRightArrow", chevron: "chevron", homePlate: "homePlate", heart: "heart",
  cloud: "cloud", wedgeRectCallout: "wedgeRectCallout", wedgeRoundRectCallout: "wedgeRectCallout", wedgeEllipseCallout: "wedgeEllipseCallout",
  plus: "plus", mathPlus: "plus", donut: "donut", lightningBolt: "lightningBolt", moon: "moon", snip1Rect: "snip1Rect",
  round2SameRect: "round2SameRect", flowChartDecision: "flowChartDecision", flowChartProcess: "rect", flowChartAlternateProcess: "roundRect",
  flowChartTerminator: "roundRect", can: "can", cube: "cube", frame: "frame", flowChartConnector: "ellipse", octagon2: "octagon",
  line: "line", straightConnector1: "line", bentConnector2: "line", bentConnector3: "line", curvedConnector3: "line",
};

const LAYOUT_TYPES: Record<string, LayoutId> = {
  title: "title", obj: "content", tx: "content", secHead: "section", twoObj: "two", twoTxTwoObj: "comparison", titleOnly: "titleOnly",
  blank: "blank", objTx: "caption", picTx: "caption", vertTx: "content", cust: "content",
};

interface PhInfo { type: string; idx: string }

function phOf(sp: X): PhInfo | null {
  const ph = desc(kid(sp, "nvSpPr") ?? kid(sp, "nvPicPr") ?? kid(sp, "nvGraphicFramePr"), "ph")[0];
  if (!ph) return null;
  return { type: attr(ph, "type") ?? "body", idx: attr(ph, "idx") ?? "" };
}

interface LayerShape { sp: X; ph: PhInfo }

/** Placeholders of a layout or master, to look up positions and text styles. */
function layerPhs(doc: Document | null): LayerShape[] {
  if (!doc) return [];
  return desc(doc.documentElement, "sp").map((sp) => ({ sp, ph: phOf(sp)! })).filter((x) => x.ph);
}

function matchPh(list: LayerShape[], ph: PhInfo): X | null {
  const norm = (t: string) => (t === "ctrTitle" ? "title" : t === "subTitle" ? "body" : t === "obj" ? "body" : t);
  if (ph.idx) {
    const byIdx = list.find((x) => x.ph.idx === ph.idx && (norm(x.ph.type) === norm(ph.type) || ph.type === "body" || ph.type === "obj"));
    if (byIdx) return byIdx.sp;
  }
  return list.find((x) => x.ph.type === ph.type)?.sp ?? list.find((x) => norm(x.ph.type) === norm(ph.type))?.sp ?? null;
}

interface Layers {
  layout: LayerShape[];
  master: LayerShape[];
  masterStyles: { title: X | null; body: X | null; other: X | null };
  layoutType: LayoutId;
  layoutDoc: Document | null;
  masterDoc: Document | null;
  layoutPath: string | null;
  masterPath: string | null;
}

interface Xf { x: number; y: number; w: number; h: number; rot: number; flipH: boolean; flipV: boolean }

function xfrmOf(x: X | null): Xf | null {
  if (!x) return null;
  const off = kid(x, "off"), ext = kid(x, "ext");
  if (!off || !ext) return null;
  return { x: px(num(off, "x")), y: px(num(off, "y")), w: px(num(ext, "cx")), h: px(num(ext, "cy")), rot: num(x, "rot") / 60000, flipH: attr(x, "flipH") === "1", flipV: attr(x, "flipV") === "1" };
}

/** Maps a child of a group into slide coordinates. */
type Map2 = (f: Xf) => Xf;
const IDENT: Map2 = (f) => f;

function lineOf(ln: X | null, ctx: ColorCtx): Line | null | undefined {
  if (!ln) return undefined;
  if (kid(ln, "noFill")) return null;
  const color = colorIn(kid(ln, "solidFill"), ctx) ?? colorIn(kid(ln, "gradFill", "gsLst", "gs"), ctx);
  if (!color && !attr(ln, "w")) return undefined;
  const dash = attr(kid(ln, "prstDash"), "val") ?? "solid";
  const end = (t: X | null) => {
    const v = attr(t, "type");
    return !v || v === "none" ? "none" : v === "oval" || v === "diamond" ? "oval" : v === "arrow" ? "arrow" : "triangle";
  };
  return {
    color: color?.hex ?? "#000000",
    width: +(num(ln, "w", 9525) / 12700).toFixed(2),
    dash: dash === "solid" ? "solid" : dash.includes("Dot") && dash.includes("Dash") ? "dashDot" : dash.toLowerCase().includes("dot") ? "dot" : "dash",
    head: end(kid(ln, "headEnd")) as Line["head"],
    tail: end(kid(ln, "tailEnd")) as Line["tail"],
  };
}

function styleRef(sp: X, name: string, ctx: ColorCtx): string | undefined {
  const ref = kid(sp, "style", name);
  if (!ref) return undefined;
  if (name !== "fontRef" && num(ref, "idx") === 0) return undefined;
  return colorIn(ref, ctx)?.hex;
}

class SlideReader {
  els: El[] = [];
  spids = new Map<string, string>();
  bodyCount = 0;
  constructor(public c: Ctx, public layers: Layers, public rels: Map<string, Rel>, public part: string) {}

  get ctx(): ColorCtx { return { scheme: this.c.scheme }; }

  async tree(spTree: X | null, map: Map2 = IDENT, fromLayer = false) {
    for (const raw of kids(spTree)) {
      for (const n of unwrapAlt(raw)) {
        switch (n.localName) {
          case "sp": await this.shape(n, map, fromLayer); break;
          case "cxnSp": await this.shape(n, map, fromLayer); break;
          case "pic": await this.pic(n, map); break;
          case "graphicFrame": await this.frame(n, map); break;
          case "grpSp": await this.group(n, map, fromLayer); break;
        }
      }
    }
  }

  async group(g: X, map: Map2, fromLayer: boolean) {
    const x = kid(g, "grpSpPr", "xfrm");
    const f = xfrmOf(x);
    const chOff = kid(x, "chOff"), chExt = kid(x, "chExt");
    if (!f || !chOff || !chExt) return this.tree(g, map, fromLayer);
    const cx = px(num(chOff, "x")), cy = px(num(chOff, "y"));
    const sx = f.w / Math.max(0.01, px(num(chExt, "cx"))), sy = f.h / Math.max(0.01, px(num(chExt, "cy")));
    const inner: Map2 = (c) => map({ ...c, x: f.x + (c.x - cx) * sx, y: f.y + (c.y - cy) * sy, w: c.w * sx, h: c.h * sy, rot: c.rot + f.rot });
    await this.tree(g, inner, fromLayer);
  }

  private base(n: X, f: Xf, nv: X | null): Omit<El, "type"> & { id: string } {
    const cNvPr = kid(nv, "cNvPr");
    const id = newId();
    const spid = attr(cNvPr, "id");
    if (spid) this.spids.set(spid, id);
    const b: Omit<El, "type"> & { id: string } = { id, x: Math.round(f.x * 100) / 100, y: Math.round(f.y * 100) / 100, w: Math.round(f.w * 100) / 100, h: Math.round(f.h * 100) / 100 };
    if (f.rot) b.rot = Math.round(f.rot * 100) / 100;
    if (f.flipH) b.flipH = true;
    if (f.flipV) b.flipV = true;
    const name = attr(cNvPr, "name");
    if (name && !name.startsWith("asd:")) b.name = name;
    const descr = attr(cNvPr, "descr");
    if (descr) b.alt = descr;
    const link = kid(cNvPr, "hlinkClick");
    const rid = attr(link, "id");
    if (rid && this.rels.get(rid)?.external) b.link = this.rels.get(rid)!.target;
    void n;
    return b;
  }

  private layerXfrm(ph: PhInfo | null): Xf | null {
    if (!ph) return null;
    for (const list of [this.layers.layout, this.layers.master]) {
      const sp = matchPh(list, ph);
      const f = xfrmOf(kid(sp, "spPr", "xfrm"));
      if (f) return f;
    }
    return null;
  }

  private source(sp: X, ph: PhInfo | null): Source {
    const lists: X[] = [];
    const bodyPr: X[] = [];
    const add = (s: X | null) => {
      if (!s) return;
      const l = kid(s, "txBody", "lstStyle");
      if (l) lists.push(l);
      const b = kid(s, "txBody", "bodyPr");
      if (b) bodyPr.push(b);
    };
    add(sp);
    if (ph) {
      add(matchPh(this.layers.layout, ph));
      add(matchPh(this.layers.master, ph));
      const st = this.layers.masterStyles;
      const s = ph.type === "title" || ph.type === "ctrTitle" ? st.title : ph.type === "dt" || ph.type === "ftr" || ph.type === "sldNum" ? st.other : st.body;
      if (s) lists.push(s);
    } else if (this.layers.masterStyles.other) lists.push(this.layers.masterStyles.other);
    return { lists, bodyPr, fontRefColor: styleRef(sp, "fontRef", this.ctx) };
  }

  private textBody(txBody: X, src: Source): TextBody {
    const t = this.c.theme;
    const paras: Para[] = [];
    let anyText = false;
    for (const p of kids(txBody, "p")) {
      const pPr = kid(p, "pPr");
      const level = Math.min(4, num(pPr, "lvl"));
      const lv: Level = {};
      if (pPr) readPPr(pPr, lv, this.ctx, t, false);
      const inherited = levelFrom(src.lists, level, this.ctx, t);
      for (const k of Object.keys(inherited) as (keyof Level)[]) if (lv[k] === undefined) (lv as Record<string, unknown>)[k] = inherited[k];
      const para: Para = { runs: [] };
      if (level) para.level = level;
      if (lv.align) para.align = lv.align;
      para.bullet = lv.bullet ?? "none";
      if (lv.lineSpacing && lv.lineSpacing !== 1) para.lineSpacing = lv.lineSpacing;
      if (lv.spaceAfter) para.spaceAfter = lv.spaceAfter;
      const newPara = () => {
        paras.push(para);
        const copy: Para = { ...para, runs: [] };
        return copy;
      };
      let cur = para;
      for (const r of kids(p)) {
        if (r.localName === "br") {
          paras.push(cur);
          cur = { ...cur, runs: [] };
          continue;
        }
        if (r.localName !== "r" && r.localName !== "fld") continue;
        const text = kid(r, "t")?.textContent ?? "";
        if (!text) continue;
        anyText = true;
        const st: Level = {};
        const rPr = kid(r, "rPr");
        if (rPr) readRPr(rPr, st, this.ctx, t, false);
        const run: Run = { text };
        const size = st.size ?? lv.size;
        if (size) run.size = size;
        const color = st.color ?? lv.color ?? src.fontRefColor;
        if (color) run.color = color;
        const font = st.font ?? lv.font;
        if (font) run.font = font;
        if (st.b ?? lv.b) run.b = true;
        if (st.i ?? lv.i) run.i = true;
        const u = attr(rPr, "u");
        if (u && u !== "none") run.u = true;
        const strike = attr(rPr, "strike");
        if (strike && strike !== "noStrike") run.s = true;
        const base = num(rPr, "baseline");
        if (base > 0) run.sup = true;
        else if (base < 0) run.sub = true;
        const hl = colorIn(kid(rPr, "highlight"), this.ctx);
        if (hl) run.highlight = hl.hex;
        const rid = attr(kid(rPr, "hlinkClick"), "id");
        if (rid && this.rels.get(rid)?.external) run.link = this.rels.get(rid)!.target;
        cur.runs.push(run);
      }
      if (cur === para) paras.push(para);
      else paras.push(cur);
      void newPara;
    }
    if (!paras.length) paras.push({ runs: [] });
    const body: TextBody = { paras };
    // Body properties: stated on the shape, else inherited.
    const bp = (name: string) => src.bodyPr.map((b) => attr(b, name)).find((v) => v !== null) ?? null;
    const anchor = bp("anchor");
    body.valign = (anchor === "ctr" ? "middle" : anchor === "b" ? "bottom" : "top") as VAlign;
    const ins = ["lIns", "tIns", "rIns", "bIns"].map((k, i) => {
      const v = bp(k);
      return v === null ? [9.6, 4.8, 9.6, 4.8][i] : px(+v);
    }) as [number, number, number, number];
    if (ins.some((v, i) => Math.abs(v - [9.6, 4.8, 9.6, 4.8][i]) > 0.1)) body.inset = ins;
    if (bp("wrap") === "none") body.wrap = false;
    const cols = +(bp("numCol") ?? 1);
    if (cols > 1) body.columns = cols;
    const own = src.bodyPr[0];
    const norm = kid(own, "normAutofit");
    if (norm && attr(norm, "fontScale")) body.fit = +(num(norm, "fontScale") / 100000).toFixed(3);
    if (kid(own, "noAutofit")) body.noAutofit = true;
    // Sizes come from the file already scaled by the shrink factor.
    if (body.fit && body.fit < 1) for (const p of paras) for (const r of p.runs) if (r.size) r.size = Math.round(r.size * body.fit * 2) / 2;
    if (body.fit) delete body.fit;
    void anyText;
    return body;
  }

  async shape(sp: X, map: Map2, fromLayer: boolean) {
    const ph = phOf(sp);
    if (ph && (ph.type === "dt" || ph.type === "ftr" || ph.type === "sldNum")) return;
    if (fromLayer && ph) return;
    const spPr = kid(sp, "spPr");
    let f = xfrmOf(kid(spPr, "xfrm")) ?? this.layerXfrm(ph);
    if (!f) return;
    f = map(f);
    const nv = kid(sp, "nvSpPr") ?? kid(sp, "nvCxnSpPr");
    const b = this.base(sp, f, nv);
    const prst = attr(kid(spPr, "prstGeom"), "prst") ?? (kid(spPr, "custGeom") ? "rect" : sp.localName === "cxnSp" ? "line" : "rect");
    const kind = PRST[prst] ?? "rect";
    const fillRaw = fillOf(spPr, this.ctx);
    const fill = fillRaw === undefined ? (styleRef(sp, "fillRef", this.ctx) ? { hex: styleRef(sp, "fillRef", this.ctx)!, alpha: 0 } : undefined) : fillRaw;
    let line = lineOf(kid(spPr, "ln"), this.ctx);
    if (line === undefined && styleRef(sp, "lnRef", this.ctx)) line = { color: styleRef(sp, "lnRef", this.ctx)!, width: 0.75 };
    const txBody = kid(sp, "txBody");
    const src = this.source(sp, ph);
    const hasText = txBody && desc(txBody, "t").some((t) => t.textContent);

    if (kind === "line") {
      const el: ShapeEl = { ...b, type: "shape", shape: "line", line: line ?? { color: "#000000", width: 0.75 } };
      if (el.line && el.line.tail && el.line.tail !== "none" && (!el.line.head || el.line.head === "none")) el.shape = "arrow";
      this.els.push(el);
      return;
    }
    const isTextBox = attr(kid(nv, "cNvSpPr"), "txBox") === "1";
    const plain = ph || isTextBox || (!fill && !line && kind === "rect");
    if (plain) {
      if (!ph && !hasText) return;
      if (ph?.type === "pic" && !hasText) return;
      const el: TextEl = { ...b, type: "text", text: txBody ? this.textBody(txBody, src) : { paras: [{ runs: [] }] } };
      if (ph) {
        const role = this.role(ph);
        if (role) el.ph = role;
        // Inherited bullets for empty placeholders: let the app's own style decide.
        if (!hasText) el.text = { ...el.text, paras: [{ runs: [] }] };
      }
      if (fill) el.fill = { color: fill.hex, alpha: fill.alpha || undefined };
      if (line) el.line = line;
      if (kind !== "rect" && (fill || line)) {
        const shape: ShapeEl = { ...b, type: "shape", shape: kind, fill: el.fill ?? null, line: el.line ?? null, text: el.text };
        this.els.push(shape);
        return;
      }
      this.els.push(el);
      return;
    }
    const el: ShapeEl = { ...b, type: "shape", shape: kind, fill: fill ? { color: fill.hex, alpha: fill.alpha || undefined } : null, line: line ?? null };
    if (hasText && txBody) el.text = this.textBody(txBody, src);
    this.els.push(el);
  }

  role(ph: PhInfo): PlaceholderRole | undefined {
    switch (ph.type) {
      case "title": return "title";
      case "ctrTitle": return "ctrTitle";
      case "subTitle": return "subTitle";
      case "pic": return "pic";
      case "body": case "obj": case "tbl": case "chart": case "media": case "clipArt": case "dgm":
        this.bodyCount++;
        if (this.layers.layoutType === "comparison") return (["head1", "body", "head2", "body2"] as PlaceholderRole[])[this.bodyCount - 1] ?? undefined;
        if (this.layers.layoutType === "caption") return this.bodyCount === 1 ? "body" : "caption";
        return this.bodyCount === 1 ? "body" : this.bodyCount === 2 ? "body2" : undefined;
    }
    return undefined;
  }

  async pic(p: X, map: Map2) {
    const ph = phOf(p);
    const spPr = kid(p, "spPr");
    let f = xfrmOf(kid(spPr, "xfrm")) ?? this.layerXfrm(ph);
    if (!f) return;
    f = map(f);
    const blip = kid(p, "blipFill", "blip");
    const rid = attr(blip, "embed");
    const rel = rid ? this.rels.get(rid) : undefined;
    // Prefer an SVG version where there is one.
    const svgRid = attr(desc(blip, "svgBlip")[0], "embed");
    const svgRel = svgRid ? this.rels.get(svgRid) : undefined;
    const src = (svgRel && (await this.c.pkg.dataUrl(svgRel.target))) || (rel && !rel.external ? await this.c.pkg.dataUrl(rel.target) : null);
    if (!src) return;
    const b = this.base(p, f, kid(p, "nvPicPr"));
    const el: ImageEl = { ...b, type: "image", src };
    const sr = kid(p, "blipFill", "srcRect");
    if (sr) {
      const crop = ["l", "t", "r", "b"].map((k) => num(sr, k) / 100000) as [number, number, number, number];
      if (crop.some((v) => v)) el.crop = crop;
    }
    const prst = attr(kid(spPr, "prstGeom"), "prst");
    if (prst === "ellipse") el.mask = "ellipse";
    else if (prst === "roundRect") el.mask = "roundRect";
    const amt = kid(blip, "alphaModFix");
    if (amt) el.alpha = +(1 - num(amt, "amt", 100000) / 100000).toFixed(2);
    const line = lineOf(kid(spPr, "ln"), this.ctx);
    if (line) el.line = line;
    this.els.push(el);
  }

  async frame(g: X, map: Map2) {
    const ph = phOf(g);
    let f = xfrmOf(kid(g, "xfrm")) ?? this.layerXfrm(ph);
    if (!f) return;
    f = map(f);
    const data = kid(g, "graphic", "graphicData");
    const tbl = kid(data, "tbl");
    if (tbl) return this.table(g, tbl, f);
    const chart = kid(data, "chart");
    if (chart) {
      const rel = this.rels.get(attr(chart, "id") ?? "");
      if (rel) await this.chart(g, rel.target, f);
    }
  }

  table(g: X, tbl: X, f: Xf) {
    const b = this.base(g, f, kid(g, "nvGraphicFramePr"));
    const pr = kid(tbl, "tblPr");
    const colW = kids(kid(tbl, "tblGrid"), "gridCol").map((c) => px(num(c, "w")));
    let size = 0;
    const rows = kids(tbl, "tr").map((tr) =>
      kids(tr, "tc").map((tc) => {
        const text = kids(kid(tc, "txBody"), "p").map((p) => desc(p, "t").map((t) => t.textContent).join("")).join("\n");
        const rPr = desc(tc, "rPr")[0];
        if (!size && attr(rPr, "sz")) size = num(rPr, "sz") / 100;
        const cell: TableEl["rows"][number][number] = { text };
        if (attr(rPr, "b") === "1") cell.b = true;
        if (attr(rPr, "i") === "1") cell.i = true;
        const algn = attr(desc(tc, "pPr")[0], "algn");
        if (algn && ALIGN[algn] && ALIGN[algn] !== "left") cell.align = ALIGN[algn];
        const fill = fillOf(kid(tc, "tcPr"), this.ctx);
        if (fill) cell.fill = fill.hex;
        else if (fill === null) cell.fill = null;
        const color = rPr ? fillOf(rPr, this.ctx) : undefined;
        if (color) cell.color = color.hex;
        return cell;
      }),
    );
    const el: TableEl = {
      ...b, type: "table", rows, colW: colW.length ? colW : rows[0]?.map(() => f.w / (rows[0].length || 1)) ?? [],
      header: attr(pr, "firstRow") === "1", banded: attr(pr, "bandRow") === "1", color: "@accent1", size: size || 18,
    };
    this.els.push(el);
  }

  async chart(g: X, path: string, f: Xf) {
    const doc = await this.c.pkg.xml(path);
    if (!doc) return;
    const root = doc.documentElement;
    const plot = desc(root, "plotArea")[0];
    const types: [string, ChartKind][] = [["barChart", "column"], ["bar3DChart", "column"], ["lineChart", "line"], ["line3DChart", "line"], ["areaChart", "area"], ["pieChart", "pie"], ["pie3DChart", "pie"], ["doughnutChart", "doughnut"]];
    let node: X | null = null, kind: ChartKind = "column";
    for (const [tag, k] of types) {
      node = kid(plot, tag);
      if (node) {
        kind = k;
        break;
      }
    }
    if (!node) return;
    if (kind === "column" && attr(kid(node, "barDir"), "val") === "bar") kind = "bar";
    const strs = (n: X | null) => {
      const pts = desc(n, "pt");
      const out: string[] = [];
      for (const p of pts) out[num(p, "idx")] = kid(p, "v")?.textContent ?? "";
      return out;
    };
    const series = kids(node, "ser").map((s, i) => ({
      name: strs(kid(s, "tx"))[0] ?? kid(s, "tx", "v")?.textContent ?? `Series ${i + 1}`,
      values: strs(kid(s, "val")).map((v) => +v || 0),
      cats: strs(kid(s, "cat")),
      color: colorIn(kid(s, "spPr", "solidFill"), this.ctx)?.hex,
    }));
    const categories = series[0]?.cats.length ? series[0].cats : (series[0]?.values.map((_, i) => String(i + 1)) ?? []);
    const title = desc(kid(root, "chart", "title") ?? null, "t").map((t) => t.textContent).join("") || undefined;
    const b = this.base(g, f, kid(g, "nvGraphicFramePr"));
    const grouping = attr(kid(node, "grouping"), "val");
    const el: ChartEl = {
      ...b, type: "chart", chart: kind, title, categories,
      series: series.map((s) => ({ name: s.name, values: categories.map((_, i) => s.values[i] ?? 0), ...(s.color && kind !== "pie" && kind !== "doughnut" ? { color: s.color } : {}) })),
      legend: !!kid(root, "chart", "legend"),
      labels: attr(desc(node, "showVal")[0], "val") === "1",
    };
    if (grouping === "stacked" || grouping === "percentStacked") el.stacked = true;
    this.els.push(el);
  }
}

// ---------- backgrounds, transitions, animations ----------

async function backgroundOf(docs: { doc: Document | null; path: string | null }[], c: Ctx): Promise<{ color?: string; image?: string } | null> {
  for (const { doc, path } of docs) {
    if (!doc || !path) continue;
    const bg = desc(doc.documentElement, "bg")[0];
    if (!bg) continue;
    const pr = kid(bg, "bgPr");
    if (pr) {
      const blip = kid(pr, "blipFill", "blip");
      if (blip) {
        const rels = await c.pkg.rels(path);
        const rel = rels.get(attr(blip, "embed") ?? "");
        const img = rel ? await c.pkg.dataUrl(rel.target) : null;
        if (img) return { image: img };
      }
      const fill = fillOf(pr, { scheme: c.scheme });
      if (fill) return { color: fill.hex };
    }
    const ref = kid(bg, "bgRef");
    if (ref) {
      const col = colorIn(ref, { scheme: c.scheme });
      if (col) return { color: col.hex };
    }
  }
  return null;
}

const TRANS: Record<string, TransitionType> = {
  fade: "fade", push: "push", wipe: "wipe", cover: "cover", pull: "uncover", split: "split", zoom: "zoom", reveal: "reveal",
  flip: "flip", morph: "morph", dissolve: "fade", cut: "fade", randomBar: "wipe", blinds: "wipe", strips: "wipe", circle: "zoom",
  diamond: "zoom", plus: "zoom", wheel: "fade", wedge: "fade", newsflash: "zoom", checker: "fade", comb: "wipe", random: "fade",
  conveyor: "push", pan: "push", ferris: "push", gallery: "push", vortex: "zoom", ripple: "zoom", shred: "fade", flash: "fade",
  glitter: "fade", honeycomb: "fade", doors: "split", window: "split", prism: "flip", switch: "flip", flythrough: "zoom", warp: "zoom",
};

function transitionOf(slideDoc: Document): Transition | undefined {
  const root = slideDoc.documentElement;
  let tr: X | null = null;
  for (const n of kids(root)) {
    if (n.localName === "transition") tr = n;
    else if (n.localName === "AlternateContent") {
      const choice = kid(n, "Choice");
      const fb = kid(n, "Fallback");
      tr = kid(choice, "transition") ?? kid(fb, "transition") ?? tr;
    }
  }
  if (!tr) return undefined;
  const child = kids(tr)[0];
  const type = child ? TRANS[child.localName] ?? "fade" : "none";
  const durAttr = attr(tr, "dur");
  const spd = attr(tr, "spd");
  const dur = durAttr ? +durAttr : spd === "fast" ? 500 : spd === "slow" ? 1000 : 750;
  const t: Transition = { type, dur };
  const dir = attr(child, "dir");
  // PowerPoint names where the slide comes from; the app names where it moves.
  const moves: Record<string, Transition["dir"]> = { l: "right", r: "left", u: "down", d: "up" };
  if (dir && moves[dir]) t.dir = moves[dir];
  const adv = attr(tr, "advTm");
  if (adv) t.advanceAfter = +adv / 1000;
  if (type === "none" && !t.advanceAfter) return undefined;
  return t;
}

const PRESET: Record<string, AnimEffect> = { "1": "appear", "10": "fade", "53": "zoom", "22": "wipe", "42": "float", "16": "split", "47": "float", "21": "wipe", "23": "zoom", "31": "zoom" };

function animationsOf(slideDoc: Document, spids: Map<string, string>, els: El[]) {
  const timing = kid(slideDoc.documentElement, "timing");
  if (!timing) return;
  let order = 0;
  const pars = desc(timing, "cTn").filter((c) => attr(c, "presetClass") === "entr");
  for (const c of pars) {
    const spid = attr(desc(c, "spTgt")[0], "spid");
    const id = spid ? spids.get(spid) : undefined;
    const el = id ? els.find((e) => e.id === id) : undefined;
    if (!el || el.anim) continue;
    const preset = attr(c, "presetID") ?? "10";
    let effect: AnimEffect = PRESET[preset] ?? "fade";
    if (preset === "2") effect = ({ "1": "fly-top", "2": "fly-right", "8": "fly-left" } as Record<string, AnimEffect>)[attr(c, "presetSubtype") ?? "4"] ?? "fly-bottom";
    const node = attr(c, "nodeType");
    const durs = desc(c, "cTn").map((x) => num(x, "dur")).filter((d) => d > 1);
    const anim: Anim = {
      effect,
      trigger: node === "withEffect" ? "with" : node === "afterEffect" ? "after" : "click",
      dur: durs[0] ?? 500,
      delay: num(kid(c, "stCondLst", "cond"), "delay"),
      order: order++,
    };
    el.anim = anim;
  }
}

// ---------- notes ----------

async function notesOf(pkg: Pkg, rels: Map<string, Rel>): Promise<string> {
  const rel = [...rels.values()].find((r) => r.type === "notesSlide");
  if (!rel) return "";
  const doc = await pkg.xml(rel.target);
  if (!doc) return "";
  for (const sp of desc(doc.documentElement, "sp")) {
    const ph = phOf(sp);
    if (ph?.type !== "body") continue;
    return kids(kid(sp, "txBody"), "p").map((p) => desc(p, "t").map((t) => t.textContent).join("")).join("\n").trim();
  }
  return "";
}

// ---------- the app's own copy ----------

interface Meta { hashes: string[]; pres: Presentation }

async function readMeta(pkg: Pkg): Promise<Meta | null> {
  const text = await pkg.text(META_PATH);
  if (!text) return null;
  try {
    const doc = parse(text);
    const meta = JSON.parse(doc.documentElement.textContent ?? "");
    if (!meta?.pres?.slides) return null;
    return meta as Meta;
  } catch {
    return null;
  }
}

/** Puts pictures back into a slide from the app's own copy: they are kept once, in the slide's media. */
async function restorePictures(slide: Slide, doc: Document, rels: Map<string, Rel>, pkg: Pkg) {
  const names = new Map<string, X>();
  for (const pic of desc(doc.documentElement, "pic")) {
    const name = attr(desc(pic, "cNvPr")[0], "name");
    if (name?.startsWith("asd:")) names.set(name.slice(4), pic);
  }
  for (const el of slide.els) {
    if (el.type !== "image" || !el.src.startsWith("pptx:")) continue;
    const pic = names.get(el.id);
    const rel = rels.get(attr(kid(pic, "blipFill", "blip"), "embed") ?? "");
    el.src = (rel && (await pkg.dataUrl(rel.target))) ?? "";
  }
  slide.els = slide.els.filter((e) => e.type !== "image" || e.src);
  if (slide.bg?.image?.startsWith("pptx:")) {
    const blip = desc(kid(doc.documentElement, "cSld", "bg"), "blip")[0];
    const rel = rels.get(attr(blip, "embed") ?? "");
    const img = rel ? await pkg.dataUrl(rel.target) : null;
    if (img) slide.bg.image = img;
    else delete slide.bg.image;
  }
}

// ---------- entry point ----------

export interface ReadResult {
  pres: Presentation;
  /** Slides that had to be read from PowerPoint XML (0 for files saved by this app and not changed since). */
  imported: number;
}

export async function readPptx(data: Uint8Array | ArrayBuffer): Promise<ReadResult> {
  const zip = await JSZip.loadAsync(data);
  const pkg = new Pkg(zip);
  const presPath = "ppt/presentation.xml";
  const presDoc = await pkg.xml(presPath);
  if (!presDoc) throw new Error("This file isn't a PowerPoint presentation.");
  const presRels = await pkg.rels(presPath);
  const sz = desc(presDoc.documentElement, "sldSz")[0];
  const width = sz ? px(num(sz, "cx", 12192000)) : 1280;
  const height = sz ? px(num(sz, "cy", 6858000)) : 720;
  const slidePaths = kids(kid(presDoc.documentElement, "sldIdLst"), "sldId")
    .map((s) => presRels.get(relId(s))?.target)
    .filter((p): p is string => !!p);

  const meta = await readMeta(pkg);
  const byHash = new Map<string, Slide>();
  if (meta) meta.hashes.forEach((h, i) => meta.pres.slides[i] && byHash.set(h, meta.pres.slides[i]));

  // The theme: from the app's copy, or from the first master's theme part.
  const masterRel = [...presRels.values()].find((r) => r.type === "slideMaster");
  const masterRels = masterRel ? await pkg.rels(masterRel.target) : new Map<string, Rel>();
  const themePath = [...masterRels.values()].find((r) => r.type === "theme")?.target ?? [...presRels.values()].find((r) => r.type === "theme")?.target ?? null;
  const read = await readTheme(pkg, themePath);
  const theme = meta?.pres.theme ?? read.theme;
  const c: Ctx = { pkg, scheme: read.scheme, theme, width, height };

  const slides: Slide[] = [];
  let imported = 0;
  for (const path of slidePaths) {
    const text = await pkg.text(path);
    if (!text) continue;
    const doc = parse(text);
    const rels = await pkg.rels(path);
    const own = byHash.get(fingerprint(text));
    if (own) {
      const slide = JSON.parse(JSON.stringify(own)) as Slide;
      await restorePictures(slide, doc, rels, pkg);
      slides.push(slide);
      continue;
    }
    imported++;
    slides.push(await readSlide(c, doc, path, rels));
  }
  if (!slides.length) throw new Error("This presentation has no slides.");

  const core = await pkg.xml("docProps/core.xml");
  const pres: Presentation = meta && imported === 0
    ? { ...meta.pres, slides }
    : {
        ...(meta?.pres ?? {}),
        width: meta?.pres.width ?? width,
        height: meta?.pres.height ?? height,
        theme,
        slides,
        title: desc(core?.documentElement, "title")[0]?.textContent || meta?.pres.title || undefined,
        author: desc(core?.documentElement, "creator")[0]?.textContent || meta?.pres.author || undefined,
      };
  return { pres, imported };
}

async function readSlide(c: Ctx, doc: Document, path: string, rels: Map<string, Rel>): Promise<Slide> {
  const layoutPath = [...rels.values()].find((r) => r.type === "slideLayout")?.target ?? null;
  const layoutDoc = layoutPath ? await c.pkg.xml(layoutPath) : null;
  const layoutRels = layoutPath ? await c.pkg.rels(layoutPath) : new Map<string, Rel>();
  const masterPath = [...layoutRels.values()].find((r) => r.type === "slideMaster")?.target ?? null;
  const masterDoc = masterPath ? await c.pkg.xml(masterPath) : null;
  const tx = kid(masterDoc?.documentElement, "txStyles");
  const layers: Layers = {
    layout: layerPhs(layoutDoc),
    master: layerPhs(masterDoc),
    masterStyles: { title: kid(tx, "titleStyle"), body: kid(tx, "bodyStyle"), other: kid(tx, "otherStyle") },
    layoutType: LAYOUT_TYPES[attr(layoutDoc?.documentElement, "type") ?? "obj"] ?? "content",
    layoutDoc, masterDoc, layoutPath, masterPath,
  };
  const root = doc.documentElement;
  const slide: Slide = { id: newId("s"), layout: layers.layoutType, els: [], notes: "" };

  // Pictures and shapes from the master and layout (logos, bands) go at the back of the slide.
  const showMaster = attr(root, "showMasterSp") !== "0";
  const showLayoutMaster = attr(layoutDoc?.documentElement, "showMasterSp") !== "0";
  const back: El[] = [];
  if (showMaster) {
    if (masterDoc && masterPath && showLayoutMaster) {
      const r = new SlideReader(c, layers, await c.pkg.rels(masterPath), masterPath);
      await r.tree(kid(masterDoc.documentElement, "cSld", "spTree"), IDENT, true);
      back.push(...r.els);
    }
    if (layoutDoc && layoutPath) {
      const r = new SlideReader(c, layers, layoutRels, layoutPath);
      await r.tree(kid(layoutDoc.documentElement, "cSld", "spTree"), IDENT, true);
      back.push(...r.els);
    }
  }
  const reader = new SlideReader(c, layers, rels, path);
  await reader.tree(kid(root, "cSld", "spTree"));
  slide.els = [...back, ...reader.els];
  if (back.length) slide.hideDeco = true;

  const bg = await backgroundOf([{ doc, path }, { doc: layoutDoc, path: layoutPath }, { doc: masterDoc, path: masterPath }], c);
  if (bg && (bg.image || (bg.color && bg.color !== c.theme.colors.bg))) slide.bg = bg;
  if (attr(root, "show") === "0") slide.hidden = true;
  const t = transitionOf(doc);
  if (t) slide.transition = t;
  animationsOf(doc, reader.spids, reader.els);
  slide.notes = await notesOf(c.pkg, rels);
  return slide;
}
