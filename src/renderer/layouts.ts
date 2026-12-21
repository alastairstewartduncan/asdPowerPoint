// Slide layouts: where the title and content placeholders go, and how their text looks.
import {
  newId, resolveColor, slideTextColor, type El, type HAlign, type LayoutId, type PlaceholderRole, type Presentation,
  type Slide, type TextBody, type TextEl, type VAlign,
} from "./model";

interface PhDef {
  role: PlaceholderRole;
  /** Fractions of the slide. */
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface LayoutDef {
  id: LayoutId;
  name: string;
  ph: PhDef[];
}

export const LAYOUTS: LayoutDef[] = [
  { id: "title", name: "Title Slide", ph: [
    { role: "ctrTitle", x: 0.1, y: 0.2, w: 0.8, h: 0.34 },
    { role: "subTitle", x: 0.15, y: 0.57, w: 0.7, h: 0.2 },
  ] },
  { id: "content", name: "Title and Content", ph: [
    { role: "title", x: 0.07, y: 0.05, w: 0.86, h: 0.15 },
    { role: "body", x: 0.07, y: 0.25, w: 0.86, h: 0.65 },
  ] },
  { id: "section", name: "Section Header", ph: [
    { role: "title", x: 0.07, y: 0.24, w: 0.86, h: 0.34 },
    { role: "body", x: 0.07, y: 0.6, w: 0.86, h: 0.16 },
  ] },
  { id: "two", name: "Two Content", ph: [
    { role: "title", x: 0.07, y: 0.05, w: 0.86, h: 0.15 },
    { role: "body", x: 0.07, y: 0.25, w: 0.42, h: 0.65 },
    { role: "body2", x: 0.51, y: 0.25, w: 0.42, h: 0.65 },
  ] },
  { id: "comparison", name: "Comparison", ph: [
    { role: "title", x: 0.07, y: 0.05, w: 0.86, h: 0.15 },
    { role: "head1", x: 0.07, y: 0.23, w: 0.42, h: 0.1 },
    { role: "body", x: 0.07, y: 0.34, w: 0.42, h: 0.56 },
    { role: "head2", x: 0.51, y: 0.23, w: 0.42, h: 0.1 },
    { role: "body2", x: 0.51, y: 0.34, w: 0.42, h: 0.56 },
  ] },
  { id: "titleOnly", name: "Title Only", ph: [
    { role: "title", x: 0.07, y: 0.05, w: 0.86, h: 0.15 },
  ] },
  { id: "blank", name: "Blank", ph: [] },
  { id: "caption", name: "Picture with Caption", ph: [
    { role: "title", x: 0.07, y: 0.1, w: 0.33, h: 0.22 },
    { role: "pic", x: 0.44, y: 0.1, w: 0.49, h: 0.8 },
    { role: "caption", x: 0.07, y: 0.35, w: 0.33, h: 0.55 },
  ] },
  { id: "quote", name: "Quote", ph: [
    { role: "body", x: 0.12, y: 0.18, w: 0.76, h: 0.46 },
    { role: "caption", x: 0.12, y: 0.67, w: 0.76, h: 0.12 },
  ] },
  { id: "bigNumber", name: "Big Number", ph: [
    { role: "title", x: 0.07, y: 0.12, w: 0.86, h: 0.46 },
    { role: "body", x: 0.1, y: 0.6, w: 0.8, h: 0.22 },
  ] },
];

export function layoutById(id: LayoutId): LayoutDef {
  return LAYOUTS.find((l) => l.id === id) ?? LAYOUTS[1];
}

export const PROMPTS: Record<PlaceholderRole, string> = {
  ctrTitle: "Click to add title",
  title: "Click to add title",
  subTitle: "Click to add subtitle",
  body: "Click to add text",
  body2: "Click to add text",
  head1: "Click to add text",
  head2: "Click to add text",
  caption: "Click to add text",
  pic: "Click the icon to add a picture",
};

export interface PhStyle {
  size: number;
  font: "heading" | "body";
  color: "title" | "text" | "accent";
  bold: boolean;
  italic: boolean;
  align: HAlign;
  valign: VAlign;
  bullets: boolean;
  /** Smaller sizes for each indent level. */
  levelSizes?: number[];
}

const BODY_LEVELS = [24, 20, 18, 16, 16];

/** How a placeholder's text looks when nothing overrides it. */
export function phStyle(role: PlaceholderRole | undefined, layout: LayoutId, pres: Presentation): PhStyle {
  const t = pres.theme;
  const titleAlign = t.titleAlign ?? "left";
  switch (role) {
    case "ctrTitle":
      return { size: 54, font: "heading", color: "title", bold: false, italic: false, align: "center", valign: "bottom", bullets: false };
    case "subTitle":
      return { size: 24, font: "body", color: "text", bold: false, italic: false, align: "center", valign: "top", bullets: false };
    case "title":
      if (layout === "section") return { size: 48, font: "heading", color: "title", bold: false, italic: false, align: "left", valign: "bottom", bullets: false };
      if (layout === "caption") return { size: 30, font: "heading", color: "title", bold: false, italic: false, align: "left", valign: "bottom", bullets: false };
      if (layout === "bigNumber") return { size: 120, font: "heading", color: "accent", bold: true, italic: false, align: "center", valign: "bottom", bullets: false };
      return { size: 40, font: "heading", color: "title", bold: false, italic: false, align: titleAlign, valign: "middle", bullets: false };
    case "body":
    case "body2":
      if (layout === "section") return { size: 22, font: "body", color: "text", bold: false, italic: false, align: "left", valign: "top", bullets: false };
      if (layout === "quote") return { size: 36, font: "heading", color: "title", bold: false, italic: true, align: "center", valign: "middle", bullets: false };
      if (layout === "bigNumber") return { size: 26, font: "body", color: "text", bold: false, italic: false, align: "center", valign: "top", bullets: false };
      return { size: 24, font: "body", color: "text", bold: false, italic: false, align: "left", valign: "top", bullets: true, levelSizes: BODY_LEVELS };
    case "head1":
    case "head2":
      return { size: 24, font: "body", color: "title", bold: true, italic: false, align: "left", valign: "bottom", bullets: false };
    case "caption":
      if (layout === "quote") return { size: 20, font: "body", color: "text", bold: false, italic: false, align: "right", valign: "top", bullets: false };
      return { size: 16, font: "body", color: "text", bold: false, italic: false, align: "left", valign: "top", bullets: false };
    default:
      return { size: 18, font: "body", color: "text", bold: false, italic: false, align: "left", valign: "top", bullets: false };
  }
}

/** The colour, font and size a text element starts from. */
export function baseTextStyle(el: El, slide: Slide, pres: Presentation, level = 0) {
  const st = phStyle(el.ph, slide.layout, pres);
  const t = pres.theme;
  const body: TextBody | undefined = el.type === "text" || el.type === "shape" ? (el as TextEl).text : undefined;
  let color: string;
  if (el.type === "shape" && !el.ph) color = resolveColor("@onAccent", t);
  else if (st.color === "accent") color = t.colors.accents[0];
  else color = slideTextColor(slide, pres, st.color === "title" ? "title" : "text");
  const size = st.levelSizes ? st.levelSizes[Math.min(level, st.levelSizes.length - 1)] : st.size;
  return {
    color: body?.color ? resolveColor(body.color, t) : color,
    font: body?.font ?? (st.font === "heading" ? t.fonts.heading : t.fonts.body),
    size: body?.size ?? (el.ph ? size : el.type === "shape" ? 18 : 18),
    bold: body?.b ?? st.bold,
    italic: st.italic,
    align: st.align,
    valign: body?.valign ?? (el.type === "shape" && !el.ph ? "middle" : st.valign),
    bullets: st.bullets,
    caps: !!t.caps && (el.ph === "title" || el.ph === "ctrTitle"),
  };
}

/** Creates the empty placeholders of a layout. */
export function placeholdersFor(layout: LayoutId, pres: Presentation): TextEl[] {
  return layoutById(layout).ph.map((p) => ({
    id: newId(),
    type: "text" as const,
    ph: p.role,
    x: Math.round(p.x * pres.width),
    y: Math.round(p.y * pres.height),
    w: Math.round(p.w * pres.width),
    h: Math.round(p.h * pres.height),
    text: { paras: [{ runs: [] }] },
  }));
}

export function newSlide(layout: LayoutId, pres: Presentation): Slide {
  return { id: newId("s"), layout, els: placeholdersFor(layout, pres), notes: "" };
}

/** Moves a slide to another layout, keeping its content in the matching placeholders. */
export function applyLayout(slide: Slide, layout: LayoutId, pres: Presentation) {
  const fresh = placeholdersFor(layout, pres);
  const old = slide.els.filter((e) => e.ph);
  const others = slide.els.filter((e) => !e.ph);
  const used = new Set<El>();
  const match = (role: PlaceholderRole): El | undefined => {
    const same = (r: PlaceholderRole) => old.find((o) => !used.has(o) && o.ph === r);
    const alt: Record<string, PlaceholderRole[]> = {
      title: ["ctrTitle"], ctrTitle: ["title"], subTitle: ["body", "caption"], body: ["subTitle", "body2", "caption"],
      body2: ["body"], caption: ["body", "subTitle"], head1: [], head2: [], pic: [],
    };
    return same(role) ?? alt[role]?.map(same).find(Boolean);
  };
  const els: El[] = [];
  for (const f of fresh) {
    const o = match(f.ph!);
    if (o) {
      used.add(o);
      els.push({ ...o, ph: f.ph, x: f.x, y: f.y, w: f.w, h: f.h } as El);
    } else els.push(f);
  }
  // Content from placeholders the new layout doesn't have stays on the slide as ordinary boxes.
  for (const o of old) {
    if (used.has(o)) continue;
    if (o.type === "text" && o.text.paras.every((p) => p.runs.every((r) => !r.text))) continue;
    const { ph: _ph, ...rest } = o;
    els.push(rest as El);
  }
  slide.layout = layout;
  slide.els = [...els, ...others];
}

/** The placeholder box a layout gives a role, for resetting an element's position. */
export function layoutBox(layout: LayoutId, role: PlaceholderRole, pres: Presentation) {
  const p = layoutById(layout).ph.find((x) => x.role === role);
  if (!p) return null;
  return { x: Math.round(p.x * pres.width), y: Math.round(p.y * pres.height), w: Math.round(p.w * pres.width), h: Math.round(p.h * pres.height) };
}
