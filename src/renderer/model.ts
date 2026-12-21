// The presentation model: slides made of positioned elements, a theme and slide size.
// Positions are in CSS pixels at 96 dpi (a 16:9 slide is 1280 × 720), font sizes in points.

export type HAlign = "left" | "center" | "right" | "justify";
export type VAlign = "top" | "middle" | "bottom";

/** A colour: "#rrggbb" or a theme colour such as "@accent1", "@text", "@title", "@bg". */
export type Color = string;

export interface Run {
  text: string;
  b?: boolean;
  i?: boolean;
  u?: boolean;
  s?: boolean;
  color?: Color;
  /** Points. */
  size?: number;
  font?: string;
  highlight?: string;
  link?: string;
  sup?: boolean;
  sub?: boolean;
}

export interface Para {
  runs: Run[];
  align?: HAlign;
  bullet?: "bullet" | "number" | "none";
  /** Indent level 0–4. */
  level?: number;
  /** Line spacing as a multiple of single spacing. */
  lineSpacing?: number;
  /** Space after in points. */
  spaceAfter?: number;
}

export interface TextBody {
  paras: Para[];
  valign?: VAlign;
  /** Base text style for the whole box (runs override it). */
  size?: number;
  color?: Color;
  font?: string;
  b?: boolean;
  /** Shrink factor PowerPoint-style "shrink text on overflow" (1 = full size). */
  fit?: number;
  /** Turns automatic fitting off: placeholders don't shrink their text, text boxes don't resize to it. */
  noAutofit?: boolean;
  /** Text box margins in pixels [left, top, right, bottom]. */
  inset?: [number, number, number, number];
  /** Wrap text in the box (default true). */
  wrap?: boolean;
  /** Columns of text. */
  columns?: number;
}

export interface Fill {
  color: Color;
  /** 0 = opaque, 1 = clear. */
  alpha?: number;
}

export interface Line {
  color: Color;
  /** Points. */
  width: number;
  dash?: "solid" | "dash" | "dot" | "dashDot";
  head?: "none" | "arrow" | "triangle" | "oval";
  tail?: "none" | "arrow" | "triangle" | "oval";
}

export type AnimEffect = "appear" | "fade" | "fly-bottom" | "fly-left" | "fly-right" | "fly-top" | "zoom" | "wipe" | "float" | "split";

export interface Anim {
  effect: AnimEffect;
  /** Start on click, with the previous animation, or after it. */
  trigger: "click" | "with" | "after";
  /** Milliseconds. */
  dur: number;
  delay: number;
  /** Position in the slide's animation order. */
  order: number;
  /** Bring text in one paragraph at a time. */
  byPara?: boolean;
}

export type TransitionType = "none" | "fade" | "push" | "wipe" | "cover" | "uncover" | "split" | "zoom" | "reveal" | "flip" | "morph";

export interface Transition {
  type: TransitionType;
  /** Milliseconds. */
  dur: number;
  /** Direction for push, wipe, cover and uncover. */
  dir?: "left" | "right" | "up" | "down";
  /** Move on automatically after this many seconds. */
  advanceAfter?: number;
}

export type ShapeKind =
  | "rect" | "roundRect" | "ellipse" | "triangle" | "rtTriangle" | "diamond" | "pentagon" | "hexagon" | "octagon"
  | "parallelogram" | "trapezoid" | "star4" | "star5" | "star6" | "rightArrow" | "leftArrow" | "upArrow" | "downArrow"
  | "leftRightArrow" | "chevron" | "homePlate" | "heart" | "cloud" | "wedgeRectCallout" | "wedgeEllipseCallout" | "plus"
  | "donut" | "lightningBolt" | "moon" | "snip1Rect" | "round2SameRect" | "flowChartDecision" | "can" | "cube" | "frame"
  | "line" | "arrow";

/** A placeholder's role, from the slide layout. */
export type PlaceholderRole = "title" | "ctrTitle" | "subTitle" | "body" | "body2" | "head1" | "head2" | "caption" | "pic";

interface Base {
  id: string;
  x: number;
  y: number;
  w: number;
  h: number;
  /** Degrees clockwise. */
  rot?: number;
  flipH?: boolean;
  flipV?: boolean;
  name?: string;
  /** Placeholder role (text that follows the layout and shows a prompt when empty). */
  ph?: PlaceholderRole;
  anim?: Anim;
  link?: string;
  alt?: string;
  /** Shadow under the element. */
  shadow?: boolean;
  /** 0 = opaque, 1 = clear (pictures). */
  alpha?: number;
}

export interface TextEl extends Base {
  type: "text";
  text: TextBody;
  fill?: Fill | null;
  line?: Line | null;
}

export interface ShapeEl extends Base {
  type: "shape";
  shape: ShapeKind;
  fill?: Fill | null;
  line?: Line | null;
  text?: TextBody;
}

export interface ImageEl extends Base {
  type: "image";
  /** data: URL. */
  src: string;
  /** Cropping as fractions of the picture [left, top, right, bottom]. */
  crop?: [number, number, number, number];
  line?: Line | null;
  /** Rounded or circular picture shape. */
  mask?: "rect" | "roundRect" | "ellipse";
}

export interface TableCell {
  text: string;
  b?: boolean;
  i?: boolean;
  align?: HAlign;
  fill?: Color | null;
  color?: Color;
}

export interface TableEl extends Base {
  type: "table";
  rows: TableCell[][];
  colW: number[];
  /** Header row style. */
  header: boolean;
  banded: boolean;
  /** Theme or hex colour for the style. */
  color: Color;
  /** Points. */
  size: number;
  font?: string;
}

export type ChartKind = "column" | "bar" | "line" | "area" | "pie" | "doughnut";

export interface ChartSeries {
  name: string;
  values: number[];
  color?: Color;
}

export interface ChartEl extends Base {
  type: "chart";
  chart: ChartKind;
  title?: string;
  categories: string[];
  series: ChartSeries[];
  legend: boolean;
  labels: boolean;
  stacked?: boolean;
}

export type El = TextEl | ShapeEl | ImageEl | TableEl | ChartEl;

export interface Background {
  color?: Color;
  /** data: URL of a picture that fills the slide. */
  image?: string;
}

export type LayoutId = "title" | "content" | "section" | "two" | "comparison" | "titleOnly" | "blank" | "caption" | "quote" | "bigNumber";

export interface Slide {
  id: string;
  layout: LayoutId;
  els: El[];
  bg?: Background;
  notes: string;
  hidden?: boolean;
  transition?: Transition;
  /** Hide the theme's decorative shapes on this slide. */
  hideDeco?: boolean;
}

export interface ThemeColors {
  bg: string;
  /** Second background colour for title and section slides. */
  bg2: string;
  text: string;
  title: string;
  /** Text on accent-coloured shapes. */
  onAccent: string;
  accents: [string, string, string, string, string, string];
  link: string;
}

/** A decorative shape drawn by the theme behind the slide's content. Coordinates are fractions of the slide. */
export interface Deco {
  shape: "rect" | "ellipse" | "line" | "roundRect" | "triangle" | "rtTriangle";
  x: number;
  y: number;
  w: number;
  h: number;
  color: Color;
  alpha?: number;
  rot?: number;
  flipH?: boolean;
  /** For lines, in points. */
  width?: number;
}

export interface Theme {
  id: string;
  name: string;
  fonts: { heading: string; body: string };
  colors: ThemeColors;
  /** Decorations for title/section slides and for the rest. */
  deco: { title: Deco[]; content: Deco[] };
  /** Title slides and section headers use bg2 when true. */
  darkTitle?: boolean;
  /** Title text in capitals. */
  caps?: boolean;
  /** Title alignment for content slides. */
  titleAlign?: HAlign;
}

export interface Presentation {
  /** Slide size in pixels. */
  width: number;
  height: number;
  theme: Theme;
  slides: Slide[];
  title?: string;
  author?: string;
  /** Footer shown on slides. */
  footer?: { text: string; slideNumber: boolean; date: boolean; showOnTitle: boolean };
  /** Slide show settings. */
  show?: { loop: boolean; useTimings: boolean };
}

export const SIZE_16_9 = { width: 1280, height: 720 };
export const SIZE_4_3 = { width: 960, height: 720 };
export const PX_PER_IN = 96;
/** Points to CSS pixels. */
export const PT = 96 / 72;
export const EMU_PER_PX = 9525;

let idCounter = 0;
export function newId(prefix = "e"): string {
  idCounter++;
  return `${prefix}${Date.now().toString(36)}${idCounter.toString(36)}${Math.floor(Math.random() * 1296).toString(36)}`;
}

/** Deep copy that shares strings (so picture data isn't duplicated in memory). */
export function clone<T>(v: T): T {
  if (Array.isArray(v)) return v.map(clone) as unknown as T;
  if (v && typeof v === "object") {
    const out: Record<string, unknown> = {};
    for (const [k, x] of Object.entries(v as Record<string, unknown>)) if (x !== undefined) out[k] = clone(x);
    return out as T;
  }
  return v;
}

// ---------- text helpers ----------

export function textOf(body: TextBody | undefined): string {
  if (!body) return "";
  return body.paras.map((p) => p.runs.map((r) => r.text).join("")).join("\n");
}

export function isEmptyText(body: TextBody | undefined): boolean {
  return !body || body.paras.every((p) => p.runs.every((r) => !r.text));
}

export function plainBody(text: string, base: Partial<TextBody> = {}, para: Partial<Para> = {}): TextBody {
  return { ...base, paras: text.split("\n").map((t) => ({ ...para, runs: t ? [{ text: t }] : [] })) };
}

/** A body of bullet points: lines starting with tabs or spaces are indented. */
export function bulletBody(lines: string[], base: Partial<TextBody> = {}): TextBody {
  return {
    ...base,
    paras: lines.map((l) => {
      const m = /^(\s*)(.*)$/.exec(l)!;
      const level = Math.min(4, (m[1].replace(/ {2}/g, "\t").match(/\t/g) ?? []).length);
      return { runs: m[2] ? [{ text: m[2] }] : [], bullet: "bullet" as const, level };
    }),
  };
}

/** Merges neighbouring runs that look the same. */
export function normaliseRuns(runs: Run[]): Run[] {
  const out: Run[] = [];
  for (const r of runs) {
    if (!r.text) continue;
    const prev = out[out.length - 1];
    if (prev && sameStyle(prev, r)) prev.text += r.text;
    else out.push({ ...r });
  }
  return out;
}

const STYLE_KEYS: (keyof Run)[] = ["b", "i", "u", "s", "color", "size", "font", "highlight", "link", "sup", "sub"];
export function sameStyle(a: Run, b: Run): boolean {
  return STYLE_KEYS.every((k) => (a[k] ?? undefined) === (b[k] ?? undefined));
}

// ---------- colours ----------

export function resolveColor(c: Color | undefined | null, theme: Theme, fallback = "#000000"): string {
  if (!c) return fallback;
  if (c[0] !== "@") return c;
  const t = theme.colors;
  switch (c) {
    case "@bg": return t.bg;
    case "@bg2": return t.bg2;
    case "@text": return t.text;
    case "@title": return t.title;
    case "@onAccent": return t.onAccent;
    case "@link": return t.link;
  }
  const m = /^@accent([1-6])$/.exec(c);
  if (m) return t.accents[+m[1] - 1];
  return fallback;
}

export function hexToRgb(hex: string): [number, number, number] {
  const h = hex.replace("#", "");
  const full = h.length === 3 ? h.split("").map((x) => x + x).join("") : h.padEnd(6, "0");
  return [parseInt(full.slice(0, 2), 16) || 0, parseInt(full.slice(2, 4), 16) || 0, parseInt(full.slice(4, 6), 16) || 0];
}

export function rgbToHex(r: number, g: number, b: number): string {
  return "#" + [r, g, b].map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, "0")).join("");
}

export function luminance(hex: string): number {
  const [r, g, b] = hexToRgb(hex).map((v) => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** Mixes a colour towards white (amount > 0) or black (amount < 0). */
export function tint(hex: string, amount: number): string {
  const [r, g, b] = hexToRgb(hex);
  const t = amount > 0 ? 255 : 0;
  const a = Math.abs(amount);
  return rgbToHex(r + (t - r) * a, g + (t - g) * a, b + (t - b) * a);
}

export function rgba(hex: string, alpha = 0): string {
  if (!alpha) return hex;
  const [r, g, b] = hexToRgb(hex);
  return `rgba(${r},${g},${b},${+(1 - alpha).toFixed(3)})`;
}

/** Black or white, whichever reads better on the colour. */
export function contrastText(hex: string): string {
  return luminance(hex) > 0.45 ? "#1f1f1f" : "#ffffff";
}

// ---------- slides ----------

/** Whether the slide uses the theme's "title" look (title slides and section headers). */
export function isTitleLike(slide: Slide): boolean {
  return slide.layout === "title" || slide.layout === "section";
}

export function slideBackground(slide: Slide, pres: Presentation): { color: string; image?: string } {
  if (slide.bg?.image) return { color: resolveColor(slide.bg.color ?? "@bg", pres.theme), image: slide.bg.image };
  if (slide.bg?.color) return { color: resolveColor(slide.bg.color, pres.theme) };
  const t = pres.theme;
  return { color: t.darkTitle && isTitleLike(slide) ? t.colors.bg2 : t.colors.bg };
}

/** Text colour that reads on the slide's background. */
export function slideTextColor(slide: Slide, pres: Presentation, role: "title" | "text"): string {
  const t = pres.theme;
  const bg = slideBackground(slide, pres).color;
  const wanted = role === "title" ? t.colors.title : t.colors.text;
  // Title slides on the dark second background, or custom backgrounds, need readable text.
  if (Math.abs(luminance(bg) - luminance(wanted)) < 0.25) return contrastText(bg);
  return wanted;
}

export function findEl(pres: Presentation, id: string): { slide: Slide; el: El; index: number } | null {
  for (const slide of pres.slides) {
    const index = slide.els.findIndex((e) => e.id === id);
    if (index >= 0) return { slide, el: slide.els[index], index };
  }
  return null;
}

export function hasText(el: El): el is TextEl | ShapeEl {
  return el.type === "text" || (el.type === "shape" && el.shape !== "line" && el.shape !== "arrow");
}

export function isLine(el: El): boolean {
  return el.type === "shape" && (el.shape === "line" || el.shape === "arrow");
}

/** Animated elements of a slide in play order. */
export function animatedEls(slide: Slide): El[] {
  return slide.els.filter((e) => e.anim).sort((a, b) => a.anim!.order - b.anim!.order);
}

/**
 * A slide's animations grouped into steps: step 0 plays when the slide appears (animations set to
 * "with previous" or "after previous" before the first click), then one step per click.
 */
export function animSteps(slide: Slide): El[][] {
  const steps: El[][] = [[]];
  for (const e of animatedEls(slide)) {
    if (e.anim!.trigger === "click") steps.push([e]);
    else steps[steps.length - 1].push(e);
  }
  return steps;
}

/** Number of clicks a slide's animations need. */
export function clickSteps(slide: Slide): number {
  return animSteps(slide).length - 1;
}
