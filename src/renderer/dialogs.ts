// Dialogs and drop-down menus: layouts, themes, backgrounds, fills and outlines, find & replace,
// header & footer, animation pane, statistics, options, about and more.
import { PROVIDERS, providerById, type ModelInfo } from "../shared/providers";
import {
  hasText, isLine, paraGroups, resolveColor, slideAnims, textOf, tint, type AnimEffect, type AnimSlot, type EmphasisEffect, type Fill, type Gradient, type ChartKind, type Color, type El, type LayoutId, type Line,
  type Run, type Slide, type TextEl, type Theme, type TransitionType,
} from "./model";
import { THEMES, VARIANTS } from "./themes";
import { LAYOUTS } from "./layouts";
import { S, curSlide } from "./state";
import * as ops from "./ops";
import * as text from "./editor/text";
import { h, icon, onPhone, openDialog, popupMenu, toast, alertBox } from "./ui/dom";
import { colorMenu } from "./ui/colors";
import { gradCss, scaledSlide } from "./render";
import { newSlide } from "./layouts";
import { updateProviderBadge } from "./panels/ai";
import logoLockup from "./assets/logo-lockup.png";

const closePopups = () => document.querySelectorAll(".popup").forEach((p) => p.remove());
const field = (label: string, control: HTMLElement) => h("label", { class: "field" }, h("span", {}, label), control);

// ---------- layouts and themes ----------

/** A small preview of a layout drawn with the current theme. */
function layoutThumb(id: LayoutId, width = 120): HTMLElement {
  const s: Slide = newSlide(id, S.pres);
  return scaledSlide(s, S.pres, width, { mode: "edit" });
}

export function layoutMenu(anchor: HTMLElement | undefined, onPick: (l: LayoutId) => void) {
  const grid = h("div", { class: "layout-grid" }, ...LAYOUTS.map((l) =>
    h("button", { class: "layout-card" + (curSlide()?.layout === l.id ? " active" : ""), title: l.name, onclick: () => { closePopups(); onPick(l.id); } },
      layoutThumb(l.id), h("span", {}, l.name))));
  popupMenu(anchor ?? document.querySelector<HTMLElement>(".ribbon")!, [h("div", { class: "popup-title" }, S.pres.theme.name), grid], { className: "layout-popup" });
}

export function themePreview(t: Theme, width = 150): HTMLElement {
  const pres = { ...S.pres, theme: t };
  const s = newSlide("title", pres);
  (s.els[0] as TextEl).text = { paras: [{ runs: [{ text: "Aa" }] }] };
  (s.els[1] as TextEl).text = { paras: [{ runs: [{ text: t.name }] }] };
  return scaledSlide(s, pres, width, { mode: "thumb" });
}

export function themeMenu(anchor?: HTMLElement) {
  const grid = h("div", { class: "theme-gallery" }, ...THEMES.map((t) =>
    h("button", { class: "theme-card" + (S.pres.theme.id === t.id ? " active" : ""), title: t.name, onclick: () => { closePopups(); ops.setTheme(t); } }, themePreview(t, 140), h("span", {}, t.name))));
  popupMenu(anchor ?? document.querySelector<HTMLElement>(".ribbon")!, [grid], { className: "theme-popup" });
}

export function variantMenu(anchor?: HTMLElement) {
  popupMenu(anchor!, VARIANTS.map((v) => h("button", { class: "popup-item", onclick: () => {
    closePopups();
    ops.setTheme({ ...S.pres.theme, colors: { ...S.pres.theme.colors, accents: v.accents } });
  } }, h("span", { class: "variant-strip" }, ...v.accents.map((c) => h("span", { style: `background:${c}` }))), h("span", { class: "popup-label" }, v.name))));
}

const FONT_PAIRS: [string, string][] = [
  ["Aptos Display", "Aptos"], ["Segoe UI Semibold", "Segoe UI"], ["Segoe UI Light", "Segoe UI"], ["Georgia", "Georgia"], ["Georgia", "Segoe UI"],
  ["Palatino Linotype", "Segoe UI"], ["Century Gothic", "Century Gothic"], ["Trebuchet MS", "Trebuchet MS"], ["Arial Black", "Arial"],
  ["Calibri Light", "Calibri"], ["Cambria", "Calibri"], ["Bahnschrift", "Segoe UI"], ["Franklin Gothic Medium", "Franklin Gothic Book"], ["Garamond", "Garamond"],
];

export function themeFontsMenu(anchor?: HTMLElement) {
  popupMenu(anchor!, FONT_PAIRS.map(([hd, body]) => h("button", { class: "popup-item font-pair" + (S.pres.theme.fonts.heading === hd && S.pres.theme.fonts.body === body ? " checked" : ""), onclick: () => {
    closePopups();
    ops.setTheme({ ...S.pres.theme, fonts: { heading: hd, body } });
  } }, h("span", { class: "fp-aa", style: `font-family:"${hd}"` }, "Aa"), h("span", { class: "popup-label" }, h("div", { style: `font-family:"${hd}";font-size:14px` }, hd), h("div", { class: "muted", style: `font-family:"${body}"` }, body)))), { className: "tall" });
}

export function slideSizeMenu(anchor?: HTMLElement) {
  const ratio = S.pres.width / S.pres.height > 1.5 ? "16:9" : "4:3";
  popupMenu(anchor!, [
    { label: "Widescreen (16:9)", icon: "RectangleHorizontal", checked: ratio === "16:9", run: () => ops.setSlideSize("16:9") },
    { label: "Standard (4:3)", icon: "Square", checked: ratio === "4:3", run: async () => {
      const d = openDialog("Change slide size", h("p", {}, "You are scaling to a narrower slide size. Do you want to make your content as big as possible, or scale it down so it all fits on the new slide?"), [
        { label: "Cancel", value: "cancel" }, { label: "Ensure fit", value: "fit" }, { label: "Maximise", value: "scale", primary: true }], { width: 440 });
      const v = await d.result;
      if (v === "fit" || v === "scale") ops.setSlideSize("4:3", v);
    } },
  ]);
}

// ---------- background ----------

export function showBackground() {
  const slide = curSlide();
  let bg = { ...(slide.bg ?? {}) };
  const preview = h("div", { class: "bg-preview" });
  const renderPreview = () => {
    preview.innerHTML = "";
    preview.append(scaledSlide({ ...slide, bg }, S.pres, 300, { mode: "thumb" }));
  };
  const colorBtn: HTMLButtonElement = h("button", { class: "btn", onclick: () => colorMenu(colorBtn, (c) => { bg = { ...bg, color: c ?? undefined, grad: undefined }; renderPreview(); }, [{ label: "Theme background", icon: "RotateCcw", value: null }]) }, icon("PaintBucket", 15), " Colour…");
  const gradBtn = h("button", { class: "btn", onclick: async () => {
    const g = await gradientDialog(bg.grad);
    if (g) { bg = { color: g.stops[0].color, grad: g }; renderPreview(); }
  } }, icon("Blend", 15), " Gradient…");
  const pic = h("button", { class: "btn", onclick: async () => {
    const f = await window.api.pickImage();
    if (f) { bg = { ...bg, image: f.dataUrl }; renderPreview(); }
  } }, icon("Image", 15), " Picture…");
  const noPic = h("button", { class: "btn", onclick: () => { delete bg.image; renderPreview(); } }, icon("ImageOff", 15), " Remove picture");
  const hide = h("input", { type: "checkbox", checked: !!slide.hideDeco }) as HTMLInputElement;
  renderPreview();
  const d = openDialog("Format Background", [
    preview,
    h("div", { class: "row gap wrap" }, colorBtn, gradBtn, pic, noPic),
    h("label", { class: "check" }, hide, " Hide background graphics"),
  ], [
    { label: "Reset", value: "reset" }, { label: "Apply to all", value: "all" }, { label: "Cancel", value: "cancel" }, { label: "Apply", value: "ok", primary: true },
  ], { width: 460 });
  d.result.then((v) => {
    if (v === "reset") return ops.setBackground(undefined);
    if (v !== "ok" && v !== "all") return;
    if (!bg.grad) delete bg.grad;
    const clean = bg.color || bg.image ? bg : undefined;
    ops.setBackground(clean, v === "all");
    if (!!slide.hideDeco !== hide.checked) ops.tx("Background Graphics", () => { curSlide().hideDeco = hide.checked || undefined; }, { structure: true });
  });
}

// ---------- fills, outlines and styles ----------

export function fillMenu(anchor?: HTMLElement) {
  colorMenu(anchor!, (c) => ops.update("Shape Fill", (e) => {
    if (e.type === "shape" || e.type === "text") e.fill = c ? { color: c } : null;
  }), [
    { label: "No fill", icon: "Ban", value: null },
    { label: "Gradient…", icon: "Blend", run: async () => {
      const cur = ops.selEls().map((e) => (e as { fill?: Fill | null }).fill?.grad).find(Boolean);
      const g = await gradientDialog(cur);
      if (g) ops.update("Gradient Fill", (e) => { if ((e.type === "shape" && !isLine(e)) || e.type === "text") e.fill = { color: g.stops[0].color, grad: structuredClone(g) }; });
    } },
  ]);
}

const DIRECTIONS: { label: string; angle: number; radial?: boolean }[] = [
  { label: "Top to bottom", angle: 90 }, { label: "Left to right", angle: 0 }, { label: "Diagonal down", angle: 45 }, { label: "Diagonal up", angle: 315 },
  { label: "Bottom to top", angle: 270 }, { label: "Right to left", angle: 180 }, { label: "From the centre", angle: 0, radial: true },
];

/** Chooses a gradient: a ready-made one in the theme's colours, or any two colours and a direction. */
async function gradientDialog(cur?: Gradient): Promise<Gradient | null> {
  const t = S.pres.theme;
  let g: Gradient = structuredClone(cur) ?? { angle: 90, stops: [{ at: 0, color: "@accent1" }, { at: 1, color: tint(resolveColor("@accent1", t), -0.45) }] };
  const preview = h("div", { class: "grad-preview" });
  const first = h("input", { type: "color", "aria-label": "First colour" }) as HTMLInputElement;
  const last = h("input", { type: "color", "aria-label": "Last colour" }) as HTMLInputElement;
  const dir = h("select", { class: "input" }, ...DIRECTIONS.map((d, i) => h("option", { value: String(i) }, d.label))) as HTMLSelectElement;
  const show = () => {
    preview.style.background = gradCss(g, S.pres);
    first.value = resolveColor(g.stops[0].color, t);
    last.value = resolveColor(g.stops[g.stops.length - 1].color, t);
    const i = DIRECTIONS.findIndex((d) => !!d.radial === !!g.radial && (g.radial || d.angle === ((g.angle % 360) + 360) % 360));
    dir.value = i < 0 ? "" : String(i);
  };
  const recolor = () => {
    g = { ...g, stops: [{ ...g.stops[0], at: 0, color: first.value }, { ...g.stops[g.stops.length - 1], at: 1, color: last.value }] };
    show();
  };
  first.addEventListener("input", recolor);
  last.addEventListener("input", recolor);
  dir.addEventListener("change", () => {
    const d = DIRECTIONS[+dir.value];
    g = { stops: g.stops, angle: d.angle, ...(d.radial ? { radial: true } : {}) };
    show();
  });
  const accents = [1, 2, 3, 4, 5, 6].map((i) => `@accent${i}` as Color);
  const presets: Gradient["stops"][] = [
    ...accents.map((c) => [{ at: 0, color: tint(resolveColor(c, t), 0.55) }, { at: 1, color: c }]),
    ...accents.map((c) => [{ at: 0, color: c }, { at: 1, color: tint(resolveColor(c, t), -0.45) }]),
    ...accents.map((c, i) => [{ at: 0, color: c }, { at: 1, color: accents[(i + 1) % 6] }]),
  ];
  const grid = h("div", { class: "grad-grid" }, ...presets.map((stops, i) => h("button", { class: "grad-swatch", title: `Gradient ${i + 1}`, "aria-label": `Gradient ${i + 1}`, style: `background:${gradCss({ stops, angle: 45 }, S.pres)}`, onclick: () => { g = { ...g, stops: structuredClone(stops) }; show(); } })));
  show();
  const d = openDialog("Gradient", [preview, grid, h("div", { class: "row gap wrap" }, field("From", first), field("To", last), field("Direction", dir))],
    [{ label: "Cancel", value: "cancel" }, { label: "Apply", value: "ok", primary: true }], { width: 420 });
  return (await d.result) === "ok" ? g : null;
}

const WEIGHTS = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];

export function outlineMenu(anchor?: HTMLElement) {
  const setLine = (fn: (l: Line) => Line | null) => ops.update("Shape Outline", (e) => {
    if (e.type === "chart" || e.type === "table" || e.type === "media") return;
    const cur: Line = (e as { line?: Line | null }).line ?? { color: isLine(e) ? "@accent1" : "@text", width: isLine(e) ? 2 : 1 };
    (e as { line?: Line | null }).line = fn(cur);
  });
  const anchorEl = anchor!;
  popupMenu(anchorEl, [
    { label: "Colour…", icon: "Palette", run: () => colorMenu(anchorEl, (c) => setLine((l) => (c ? { ...l, color: c } : null)), [{ label: "No outline", icon: "Ban", value: null }]) },
    { label: "No outline", icon: "Ban", run: () => setLine(() => null) },
    "sep",
    h("div", { class: "popup-title" }, "Weight"),
    ...WEIGHTS.map((w) => ({ label: `${w} pt`, run: () => setLine((l) => ({ ...l, width: w })) })),
    "sep",
    h("div", { class: "popup-title" }, "Dashes"),
    ...(["solid", "dash", "dot", "dashDot"] as const).map((d) => ({ label: { solid: "Solid", dash: "Dash", dot: "Dotted", dashDot: "Dash dot" }[d], run: () => setLine((l) => ({ ...l, dash: d })) })),
    "sep",
    h("div", { class: "popup-title" }, "Arrows (lines)"),
    { label: "No arrows", run: () => setLine((l) => ({ ...l, head: "none", tail: "none" })) },
    { label: "Arrow at end", run: () => setLine((l) => ({ ...l, head: "none", tail: "triangle" })) },
    { label: "Arrow at start", run: () => setLine((l) => ({ ...l, head: "triangle", tail: "none" })) },
    { label: "Arrows at both ends", run: () => setLine((l) => ({ ...l, head: "triangle", tail: "triangle" })) },
    { label: "Open arrow at end", run: () => setLine((l) => ({ ...l, head: "none", tail: "arrow" })) },
    { label: "Dot at both ends", run: () => setLine((l) => ({ ...l, head: "oval", tail: "oval" })) },
  ], { className: "tall" });
}

/** Ready-made looks: filled with each accent, outlined, or subtle. */
export function shapeStylesMenu(anchor?: HTMLElement) {
  const t = S.pres.theme;
  const styles: { fill: El extends never ? never : { color: Color; alpha?: number } | null; line: Line | null; text?: Color; label: string }[] = [];
  for (let i = 1; i <= 6; i++) styles.push({ fill: { color: `@accent${i}` }, line: null, text: "@onAccent", label: `Accent ${i}, filled` });
  for (let i = 1; i <= 6; i++) styles.push({ fill: { color: `@accent${i}`, alpha: 0.8 }, line: { color: `@accent${i}`, width: 1 }, text: "@text", label: `Accent ${i}, light` });
  for (let i = 1; i <= 6; i++) styles.push({ fill: null, line: { color: `@accent${i}`, width: 2.25 }, text: `@accent${i}`, label: `Accent ${i}, outline` });
  const grid = h("div", { class: "style-grid" }, ...styles.map((st) => {
    const bg = st.fill ? (st.fill.alpha ? `color-mix(in srgb, ${resolveColor(st.fill.color, t)} 20%, white)` : resolveColor(st.fill.color, t)) : "transparent";
    return h("button", {
      class: "style-swatch", title: st.label,
      style: `background:${bg};border:${st.line ? `${Math.min(3, st.line.width)}px solid ${resolveColor(st.line.color, t)}` : "1px solid transparent"};color:${resolveColor(st.text ?? "@onAccent", t)}`,
      onclick: () => {
        closePopups();
        ops.update("Shape Style", (e) => {
          if (e.type !== "shape" && e.type !== "text") return;
          e.fill = st.fill ? { color: st.fill.color, alpha: st.fill.alpha ? 0.8 : undefined } : null;
          if (st.fill?.alpha) e.fill = { color: lightOf(st.fill.color) };
          e.line = st.line;
          const body = e.text ?? (e.type === "shape" ? (e.text = { paras: [{ runs: [] }] }) : undefined);
          if (body) {
            body.color = st.text;
            body.paras.forEach((p) => p.runs.forEach((r) => delete r.color));
          }
        });
      },
    }, "Abc");
  }));
  popupMenu(anchor!, [grid], { className: "wide" });
}

function lightOf(c: Color): string {
  const hex = resolveColor(c, S.pres.theme);
  const n = parseInt(hex.slice(1), 16);
  const mix = (v: number) => Math.round(v + (255 - v) * 0.8);
  return "#" + [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((v) => mix(v).toString(16).padStart(2, "0")).join("");
}

export function pictureShapeMenu(anchor?: HTMLElement) {
  popupMenu(anchor!, ([["rect", "Rectangle", "Square"], ["roundRect", "Rounded rectangle", "SquareRoundCorner"], ["ellipse", "Circle / oval", "Circle"]] as const).map(([m, label, ico]) => ({
    label, icon: ico, run: () => ops.update("Picture Shape", (e) => { if (e.type === "image") e.mask = m === "rect" ? undefined : m; }),
  })));
}

export function transparencyMenu(anchor?: HTMLElement) {
  popupMenu(anchor!, [0, 0.15, 0.3, 0.5, 0.65, 0.8].map((a) => ({
    label: `${Math.round(a * 100)}% transparent`, checked: (ops.selEls()[0]?.alpha ?? 0) === a,
    run: () => ops.update("Transparency", (e) => (e.alpha = a || undefined)),
  })));
}

export function tableColorMenu(anchor?: HTMLElement) {
  colorMenu(anchor!, (c) => c && ops.update("Table Colour", (e) => { if (e.type === "table") e.color = c; }));
}

export function chartTypeMenu(anchor?: HTMLElement) {
  const types: [ChartKind, string, string][] = [["column", "Column", "ChartColumn"], ["bar", "Bar", "ChartBar"], ["line", "Line", "ChartLine"], ["area", "Area", "ChartArea"], ["pie", "Pie", "ChartPie"], ["doughnut", "Doughnut", "Donut"]];
  popupMenu(anchor!, types.map(([k, label, ico]) => ({ label, icon: ico, run: () => ops.update("Chart Type", (e) => { if (e.type === "chart") e.chart = k; }) })));
}

export function lineSpacingMenu(anchor?: HTMLElement) {
  popupMenu(anchor!, [1, 1.15, 1.5, 2, 2.5, 3].map((v) => ({ label: String(v), run: () => ops.applyPara("Line Spacing", { lineSpacing: v === 1 ? undefined : v }) })));
}

export function columnsMenu(anchor?: HTMLElement) {
  popupMenu(anchor!, [1, 2, 3].map((n) => ({
    label: n === 1 ? "One column" : `${n} columns`, icon: n === 1 ? "Square" : "Columns2",
    run: () => ops.update("Columns", (e) => { const b = (e as TextEl).text; if (b) b.columns = n > 1 ? n : undefined; }),
  })));
}

export function toggleAutofit() {
  ops.update("AutoFit", (e) => {
    if (e.type !== "text") return;
    e.text.noAutofit = !e.text.noAutofit || undefined;
    if (e.text.noAutofit) e.text.fit = undefined;
  });
  ops.refit();
}

export function changeCase(kind: "upper" | "lower" | "sentence" | "title") {
  const f = (s: string, i: number) => {
    switch (kind) {
      case "upper": return s.toUpperCase();
      case "lower": return s.toLowerCase();
      case "title": return s.toLowerCase().replace(/(^|\s)(\p{L})/gu, (_m, a, b) => a + b.toUpperCase());
      case "sentence": return i === 0 ? s.charAt(0).toUpperCase() + s.slice(1).toLowerCase() : s.toLowerCase();
    }
  };
  if (S.editing) text.commitEdit();
  ops.update("Change Case", (e) => {
    const body = (e as TextEl).text;
    if (!body) return;
    for (const p of body.paras) p.runs.forEach((r, i) => (r.text = f(r.text, i)));
  });
}

// ---------- links, alt text, size ----------

export async function editLink() {
  const el = ops.selEls()[0];
  if (!el) return toast("Select some text or an object first.");
  const url = h("input", { class: "input", value: el.link ?? "", placeholder: "https://… or mailto:…" }) as HTMLInputElement;
  const slides = h("select", { class: "input" }, h("option", { value: "" }, "(a web address)"), ...S.pres.slides.map((s, i) => h("option", { value: `#slide=${i + 1}` }, `Slide ${i + 1}: ${slideTitle(s) || "(no title)"}`))) as HTMLSelectElement;
  if (el.link?.startsWith("#slide=")) slides.value = el.link;
  const d = openDialog("Insert Link", [
    field("Address", url),
    field("Or a place in this presentation", slides),
    h("p", { class: "muted small" }, "In a slide show, clicking the object opens the link. While editing text, select words first to link just those words."),
  ], [{ label: "Remove link", value: "remove" }, { label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 460 });
  const v = await d.result;
  const target = slides.value || url.value.trim();
  if (v === "remove") ops.update("Remove Link", (e) => delete e.link);
  else if (v === "ok" && target) {
    const href = /^(https?:|mailto:|#slide=)/i.test(target) ? target : `https://${target}`;
    if (S.editing && !getSelection()?.isCollapsed) {
      document.execCommand("createLink", false, href);
      return;
    }
    ops.update("Link", (e) => (e.link = href));
  }
}

export function slideTitle(s: Slide): string {
  const t = s.els.find((e) => e.ph === "title" || e.ph === "ctrTitle") as TextEl | undefined;
  return t ? textOf(t.text).replace(/\n/g, " ").trim() : "";
}

export async function editAltText() {
  const el = ops.selEls()[0];
  if (!el) return;
  const t = h("textarea", { class: "ai-input", rows: 4, placeholder: "Describe the picture or object for people who use a screen reader." }) as HTMLTextAreaElement;
  t.value = el.alt ?? "";
  const d = openDialog("Alt Text", [t], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 420 });
  if ((await d.result) === "ok") ops.update("Alt Text", (e) => (e.alt = t.value.trim() || undefined));
}

const CM = 96 / 2.54;
export async function showSizePosition() {
  const el = ops.selEls()[0];
  if (!el) return;
  const num = (v: number) => h("input", { class: "input", type: "number", step: "0.01", value: (v / CM).toFixed(2) }) as HTMLInputElement;
  const w = num(el.w), hh = num(el.h), x = num(el.x), y = num(el.y);
  const rot = h("input", { class: "input", type: "number", step: "1", value: String(el.rot ?? 0) }) as HTMLInputElement;
  const lock = h("input", { type: "checkbox", checked: el.type === "image" }) as HTMLInputElement;
  const ratio = el.w / Math.max(1, el.h);
  w.addEventListener("input", () => { if (lock.checked) hh.value = (+w.value / ratio).toFixed(2); });
  hh.addEventListener("input", () => { if (lock.checked) w.value = (+hh.value * ratio).toFixed(2); });
  const d = openDialog("Size and Position", [
    h("div", { class: "grid2" }, field("Width (cm)", w), field("Height (cm)", hh)),
    h("label", { class: "check" }, lock, " Lock aspect ratio"),
    h("div", { class: "grid2" }, field("From left (cm)", x), field("From top (cm)", y)),
    field("Rotation (degrees)", rot),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 380 });
  if ((await d.result) !== "ok") return;
  ops.update("Size and Position", (e) => {
    e.w = Math.max(2, Math.round(+w.value * CM));
    e.h = Math.max(isLine(e) ? 0 : 2, Math.round(+hh.value * CM));
    e.x = Math.round(+x.value * CM);
    e.y = Math.round(+y.value * CM);
    e.rot = ((+rot.value % 360) + 360) % 360 || undefined;
  }, [el]);
  ops.refit();
}

export async function showCrop() {
  const el = ops.selEls().find((e) => e.type === "image");
  if (!el || el.type !== "image") return;
  const c = el.crop ?? [0, 0, 0, 0];
  const inputs = c.map((v) => h("input", { class: "input", type: "number", min: "0", max: "90", step: "1", value: String(Math.round(v * 100)) }) as HTMLInputElement);
  const d = openDialog("Crop Picture", [
    h("p", { class: "muted small" }, "How much to trim from each side, as a percentage of the picture."),
    h("div", { class: "grid2" }, field("Left %", inputs[0]), field("Right %", inputs[2])),
    h("div", { class: "grid2" }, field("Top %", inputs[1]), field("Bottom %", inputs[3])),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 360 });
  if ((await d.result) !== "ok") return;
  const next = inputs.map((i) => Math.max(0, Math.min(0.9, (+i.value || 0) / 100))) as [number, number, number, number];
  ops.update("Crop", (e) => {
    if (e.type !== "image") return;
    // Keep the picture's scale: the box shrinks by what is trimmed.
    const [l, t, r, b] = e.crop ?? [0, 0, 0, 0];
    const fullW = e.w / Math.max(0.01, 1 - l - r), fullH = e.h / Math.max(0.01, 1 - t - b);
    e.x += Math.round((next[0] - l) * fullW);
    e.y += Math.round((next[1] - t) * fullH);
    e.w = Math.max(8, Math.round(fullW * (1 - next[0] - next[2])));
    e.h = Math.max(8, Math.round(fullH * (1 - next[1] - next[3])));
    e.crop = next.some((v) => v) ? next : undefined;
  }, [el]);
}

// ---------- header & footer, properties ----------

export async function showHeaderFooter() {
  const f = S.pres.footer ?? { text: "", slideNumber: false, date: false, showOnTitle: false };
  const date = h("input", { type: "checkbox", checked: f.date }) as HTMLInputElement;
  const num = h("input", { type: "checkbox", checked: f.slideNumber }) as HTMLInputElement;
  const hasText = h("input", { type: "checkbox", checked: !!f.text }) as HTMLInputElement;
  const txt = h("input", { class: "input", value: f.text, placeholder: "Footer text" }) as HTMLInputElement;
  const title = h("input", { type: "checkbox", checked: !f.showOnTitle }) as HTMLInputElement;
  const d = openDialog("Header & Footer", [
    h("label", { class: "check" }, date, " Date"),
    h("label", { class: "check" }, num, " Slide number"),
    h("label", { class: "check" }, hasText, " Footer"), txt,
    h("label", { class: "check" }, title, " Don't show on title slides"),
  ], [{ label: "Cancel", value: "cancel" }, { label: "Apply to All", value: "ok", primary: true }], { width: 400 });
  if ((await d.result) !== "ok") return;
  ops.tx("Header & Footer", () => {
    S.pres.footer = { text: hasText.checked ? txt.value : "", slideNumber: num.checked, date: date.checked, showOnTitle: !title.checked };
  }, { structure: true });
}

export async function showProperties() {
  const title = h("input", { class: "input", value: S.pres.title ?? "" }) as HTMLInputElement;
  const author = h("input", { class: "input", value: S.pres.author ?? S.settings.authorName }) as HTMLInputElement;
  const d = openDialog("Properties", [field("Title", title), field("Author", author)], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 400 });
  if ((await d.result) !== "ok") return;
  ops.tx("Properties", () => {
    S.pres.title = title.value.trim() || undefined;
    S.pres.author = author.value.trim() || undefined;
  });
}

// ---------- find & replace ----------

let findState = { find: "", replace: "", matchCase: false, whole: false };

export function showFindReplace(replace: boolean) {
  if (S.editing) {
    const sel = getSelection()?.toString();
    if (sel && sel.length < 60) findState.find = sel;
    text.commitEdit();
  }
  const find = h("input", { class: "input", value: findState.find, placeholder: "Find what" }) as HTMLInputElement;
  const rep = h("input", { class: "input", value: findState.replace, placeholder: "Replace with" }) as HTMLInputElement;
  const mc = h("input", { type: "checkbox", checked: findState.matchCase }) as HTMLInputElement;
  const whole = h("input", { type: "checkbox", checked: findState.whole }) as HTMLInputElement;
  const status = h("div", { class: "muted small" });
  const results = h("div", { class: "find-results" });
  const save = () => (findState = { find: find.value, replace: rep.value, matchCase: mc.checked, whole: whole.checked });
  const pattern = () => {
    const esc = findState.find.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return new RegExp(findState.whole ? `\\b${esc}\\b` : esc, findState.matchCase ? "g" : "gi");
  };
  /** Every place the text appears: slide index, element and where. */
  const search = () => {
    save();
    const out: { slide: number; el: El; where: string; text: string }[] = [];
    if (!findState.find) return out;
    const re = pattern();
    S.pres.slides.forEach((s, si) => {
      for (const e of s.els) {
        const t = e.type === "table" ? e.rows.map((r) => r.map((c) => c.text).join("\t")).join("\n") : hasText(e) ? textOf((e as TextEl).text) : "";
        re.lastIndex = 0;
        if (t && re.test(t)) out.push({ slide: si, el: e, where: e.type === "table" ? "Table" : e.ph ? "Placeholder" : "Text", text: t });
      }
      re.lastIndex = 0;
      if (s.notes && re.test(s.notes)) out.push({ slide: si, el: null as unknown as El, where: "Notes", text: s.notes });
    });
    return out;
  };
  const list = () => {
    const found = search();
    results.innerHTML = "";
    status.textContent = findState.find ? `${found.length} match${found.length === 1 ? "" : "es"}` : "";
    for (const f of found.slice(0, 200)) {
      results.append(h("button", { class: "find-row", onclick: () => {
        ops.goToSlide(f.slide);
        if (f.el) ops.select([f.el.id]);
      } }, h("span", {}, `Slide ${f.slide + 1}`), h("span", { class: "muted" }, f.where), h("span", { class: "find-val" }, f.text.replace(/\s+/g, " ").slice(0, 80))));
    }
  };
  const replaceAll = () => {
    save();
    if (!findState.find) return;
    const re = pattern();
    let n = 0;
    ops.tx("Replace All", () => {
      for (const s of S.pres.slides) {
        for (const e of s.els) {
          if (e.type === "table") {
            for (const row of e.rows) for (const c of row) c.text = c.text.replace(re, () => (n++, findState.replace));
          } else if (hasText(e) && (e as TextEl).text) {
            for (const p of (e as TextEl).text.paras) for (const r of p.runs) r.text = r.text.replace(re, () => (n++, findState.replace));
          }
        }
        if (s.notes) s.notes = s.notes.replace(re, () => (n++, findState.replace));
      }
    }, { structure: true });
    ops.refit(true);
    toast(n ? `Made ${n} replacement${n === 1 ? "" : "s"}.` : "Nothing to replace.");
    list();
  };
  find.addEventListener("input", list);
  mc.addEventListener("change", list);
  whole.addEventListener("change", list);
  const repRow = field("Replace with", rep);
  if (!replace) repRow.style.display = "none";
  const d = openDialog(replace ? "Replace" : "Find", [
    field("Find what", find), repRow,
    h("div", { class: "row gap" }, h("label", { class: "check" }, mc, " Match case"), h("label", { class: "check" }, whole, " Whole words only")),
    status, results,
  ], [], { width: 520 });
  d.el.querySelector(".dlg-body")!.append(h("div", { class: "row gap", style: "justify-content:flex-end" },
    replace ? h("button", { class: "btn", onclick: replaceAll }, "Replace All") : h("button", { class: "btn", onclick: () => { repRow.style.display = ""; } }, "Replace…"),
    h("button", { class: "btn primary", onclick: list }, "Find All"),
    h("button", { class: "btn", onclick: () => d.close() }, "Close")));
  if (findState.find) list();
}

// ---------- selection & animation panes ----------

function elLabel(e: El): string {
  if (e.name) return e.name;
  const t = e.type === "text" || e.type === "shape" ? textOf((e as TextEl).text).split("\n")[0].trim() : "";
  const kind = e.ph ? ({ title: "Title", ctrTitle: "Title", subTitle: "Subtitle", body: "Content", body2: "Content", head1: "Heading", head2: "Heading", caption: "Caption", pic: "Picture placeholder" } as const)[e.ph]
    : e.type === "text" ? "Text box" : e.type === "shape" ? (isLine(e) ? "Line" : e.geom ? "Freeform" : "Shape") : e.type === "image" ? "Picture" : e.type === "table" ? "Table" : e.type === "media" ? (e.media === "video" ? "Video" : "Sound") : "Chart";
  return t ? `${kind}: ${t.slice(0, 40)}` : kind;
}

export function showSelectionPane() {
  const list = h("div", { class: "sel-list" });
  const render = () => {
    list.innerHTML = "";
    const els = [...curSlide().els].reverse();
    if (!els.length) list.append(h("p", { class: "muted" }, "This slide is empty."));
    for (const e of els) {
      list.append(h("div", { class: "sel-row" + (S.sel.includes(e.id) ? " active" : ""), style: e.group ? `padding-left:${e.group.length * 16}px` : "" },
        h("button", { class: "sel-name", title: e.group ? "In a group" : "", onclick: () => { ops.select([e.id]); render(); } }, elLabel(e)),
        h("button", { class: "icon-btn", title: "Bring forward", onclick: () => { ops.select([e.id]); ops.order("forward"); render(); } }, icon("ChevronUp", 14)),
        h("button", { class: "icon-btn", title: "Send backward", onclick: () => { ops.select([e.id]); ops.order("backward"); render(); } }, icon("ChevronDown", 14)),
        h("button", { class: "icon-btn", title: "Rename", onclick: async () => {
          const name = await import("./ui/dom").then((m) => m.prompt("Rename", "Name", e.name ?? elLabel(e)));
          if (name !== null) ops.update("Rename", (x) => (x.name = name.trim() || undefined), [e]);
          render();
        } }, icon("Pencil", 14))));
    }
  };
  render();
  openDialog("Selection Pane", [h("p", { class: "muted small" }, "Objects on this slide, top to bottom."), list], undefined, { width: 420 });
}

export const ANIMATIONS: { id: AnimEffect; label: string; icon: string }[] = [
  { id: "appear", label: "Appear", icon: "Eye" },
  { id: "fade", label: "Fade", icon: "Sun" },
  { id: "fly-bottom", label: "Fly in", icon: "ArrowUpFromLine" },
  { id: "fly-left", label: "Fly from left", icon: "ArrowRightFromLine" },
  { id: "fly-right", label: "Fly from right", icon: "ArrowLeftFromLine" },
  { id: "fly-top", label: "Fly from top", icon: "ArrowDownFromLine" },
  { id: "float", label: "Float in", icon: "MoveUp" },
  { id: "zoom", label: "Zoom", icon: "ZoomIn" },
  { id: "wipe", label: "Wipe", icon: "PanelRightClose" },
  { id: "split", label: "Split", icon: "SeparatorVertical" },
];

export const EMPHASIS: { id: EmphasisEffect; label: string; icon: string }[] = [
  { id: "pulse", label: "Pulse", icon: "Activity" },
  { id: "grow", label: "Grow", icon: "Maximize2" },
  { id: "spin", label: "Spin", icon: "RotateCw" },
  { id: "teeter", label: "Teeter", icon: "Vibrate" },
];

export const EXITS: { id: AnimEffect; label: string; icon: string }[] = ANIMATIONS.map((a) => ({
  ...a,
  label: { appear: "Disappear", fade: "Fade out", "fly-bottom": "Fly out", "fly-left": "Fly out left", "fly-right": "Fly out right", "fly-top": "Fly out top", float: "Float out", zoom: "Zoom out", wipe: "Wipe out", split: "Split out" }[a.id],
}));

const EFFECTS: Record<AnimSlot, { id: string; label: string; icon: string }[]> = { anim: ANIMATIONS, emph: EMPHASIS, exit: EXITS };

/** The emphasis or exit effects for the selected objects. */
export function effectMenu(slot: "emph" | "exit", anchor?: HTMLElement) {
  const cur = ops.selEls()[0]?.[slot]?.effect;
  popupMenu(anchor!, [
    ...EFFECTS[slot].map((x) => ({ label: x.label, icon: x.icon, checked: x.id === cur, run: () => {
      ops.setAnimation(x.id, slot);
      import("./features/show").then((m) => m.previewAnimations());
    } })),
    ...(cur ? ["sep" as const, { label: "Remove", icon: "Ban", run: () => ops.update("Remove Animation", (e) => delete e[slot]) }] : []),
  ]);
}

/** Whether text comes in all together or a paragraph at a time. */
export function effectOptionsMenu(anchor?: HTMLElement) {
  const els = ops.selEls().filter((e) => e.anim && paraGroups(e).length > 1);
  if (!els.length) return toast("Give some text with more than one paragraph an entrance animation first.");
  const cur = els[0].anim!.byPara;
  const set = (byPara: boolean | "click" | undefined) => ops.updateAnim("Effect Options", els, "anim", { byPara });
  popupMenu(anchor!, [
    { label: "All together", icon: "Square", checked: !cur, run: () => set(undefined) },
    { label: "A paragraph on each click", icon: "MousePointerClick", checked: cur === "click", run: () => set("click") },
    { label: "Paragraphs one after another", icon: "ListVideo", checked: cur === true, run: () => set(true) },
  ]);
}

export function showAnimationPane() {
  const list = h("div", { class: "sel-list" });
  const render = () => {
    list.innerHTML = "";
    const anims = slideAnims(curSlide());
    if (!anims.length) list.append(h("p", { class: "muted" }, "Nothing on this slide is animated. Select an object and choose an effect on the Animations tab."));
    let click = 0;
    anims.forEach(({ el: e, slot, a }, i) => {
      if (a.trigger === "click") click++;
      const num = a.trigger === "click" ? String(click) : i === 0 ? "0" : "";
      // Paragraphs that each wait for a click use up numbers of their own.
      if (slot === "anim" && a.byPara === "click") click += Math.max(0, paraGroups(e).length - 1);
      const pick = () => {
        ops.select([e.id]);
        S.animSlot = slot;
      };
      const trig = h("select", { class: "input small-sel" },
        h("option", { value: "click", selected: a.trigger === "click" }, "On click"),
        h("option", { value: "with", selected: a.trigger === "with" }, "With previous"),
        h("option", { value: "after", selected: a.trigger === "after" }, "After previous")) as HTMLSelectElement;
      trig.addEventListener("change", () => { ops.updateAnim("Animation", [e], slot, { trigger: trig.value as "click" }); render(); });
      const active = S.sel.includes(e.id) && ops.activeSlot(e) === slot;
      list.append(h("div", { class: `sel-row fx-${slot}${active ? " active" : ""}` },
        h("span", { class: "anim-num" }, num),
        h("button", { class: "sel-name", onclick: () => { pick(); render(); } }, `${EFFECTS[slot].find((x) => x.id === a.effect)?.label ?? a.effect}: ${elLabel(e)}`),
        trig,
        h("button", { class: "icon-btn", title: "Earlier", onclick: () => { pick(); ops.reorderAnimation(-1); render(); } }, icon("ChevronUp", 14)),
        h("button", { class: "icon-btn", title: "Later", onclick: () => { pick(); ops.reorderAnimation(1); render(); } }, icon("ChevronDown", 14)),
        h("button", { class: "icon-btn", title: "Remove", onclick: () => { ops.update("Remove Animation", (x) => delete x[slot], [e]); render(); } }, icon("X", 14))));
    });
  };
  render();
  openDialog("Animation Pane", [list, h("div", { class: "row gap" },
    h("button", { class: "btn", onclick: () => import("./features/show").then((m) => m.previewAnimations()) }, icon("Play", 14), " Play"))], undefined, { width: 560 });
}

export const TRANSITIONS: { id: TransitionType; label: string; icon: string }[] = [
  { id: "none", label: "None", icon: "Ban" },
  { id: "fade", label: "Fade", icon: "Sun" },
  { id: "push", label: "Push", icon: "ArrowLeftToLine" },
  { id: "wipe", label: "Wipe", icon: "PanelLeftClose" },
  { id: "cover", label: "Cover", icon: "PanelLeft" },
  { id: "uncover", label: "Uncover", icon: "PanelRight" },
  { id: "split", label: "Split", icon: "SeparatorVertical" },
  { id: "reveal", label: "Reveal", icon: "Eye" },
  { id: "zoom", label: "Zoom", icon: "ZoomIn" },
  { id: "flip", label: "Flip", icon: "FlipHorizontal2" },
  { id: "morph", label: "Morph", icon: "Shuffle" },
];

export function transitionOptionsMenu(anchor?: HTMLElement) {
  const t = curSlide().transition;
  if (!t || t.type === "none") return toast("Choose a transition first.");
  popupMenu(anchor!, (["left", "right", "up", "down"] as const).map((d) => ({
    label: { left: "From right", right: "From left", up: "From bottom", down: "From top" }[d], checked: (t.dir ?? "left") === d,
    run: () => ops.setTransition({ ...t, dir: d }),
  })));
}

// ---------- statistics, accessibility ----------

export function showStatistics() {
  const slides = S.pres.slides;
  let words = 0, pics = 0, charts = 0, tables = 0, shapes = 0, media = 0;
  const anims = slides.reduce((n, s) => n + slideAnims(s).length, 0);
  for (const s of slides) {
    for (const e of s.els) {
      if (hasText(e)) words += (textOf((e as TextEl).text).match(/\S+/g) ?? []).length;
      if (e.type === "image") pics++;
      if (e.type === "chart") charts++;
      if (e.type === "table") tables++;
      if (e.type === "shape") shapes++;
      if (e.type === "media") media++;
    }
  }
  const notesWords = slides.reduce((n, s) => n + (s.notes.match(/\S+/g) ?? []).length, 0);
  const rows: [string, string | number][] = [
    ["Slides", slides.length], ["Hidden slides", slides.filter((s) => s.hidden).length], ["Words on slides", words], ["Words in notes", notesWords],
    ["Pictures", pics], ["Charts", charts], ["Tables", tables], ["Shapes", shapes], ["Videos and sounds", media], ["Animations", anims],
    ["Speaking time (notes at 130 words a minute)", `${Math.max(1, Math.round(notesWords / 130))} min`],
  ];
  openDialog("Presentation Statistics", h("table", { class: "stats" }, ...rows.map(([k, v]) => h("tr", {}, h("td", {}, k), h("td", { class: "num-cell" }, String(v))))), undefined, { width: 420 });
}

export function checkAccessibility() {
  const issues: { slide: number; el?: El; text: string }[] = [];
  S.pres.slides.forEach((s, i) => {
    const title = s.els.find((e) => e.ph === "title" || e.ph === "ctrTitle") as TextEl | undefined;
    if (!title || !textOf(title.text).trim()) issues.push({ slide: i, text: "Slide has no title (screen readers use titles to move around)." });
    for (const e of s.els) {
      if ((e.type === "image" || e.type === "chart") && !e.alt) issues.push({ slide: i, el: e, text: `${e.type === "image" ? "Picture" : "Chart"} has no alt text.` });
      if (hasText(e)) {
        const body = (e as TextEl).text;
        const small = body?.paras.some((p) => p.runs.some((r) => r.text.trim() && (r.size ?? body.size ?? 18) < 12));
        if (small) issues.push({ slide: i, el: e, text: "Text smaller than 12 pt can be hard to read." });
      }
    }
  });
  const list = h("div", { class: "grammar-list" });
  if (!issues.length) list.append(h("p", {}, "No accessibility issues found."));
  for (const it of issues) list.append(h("button", { class: "find-row", style: "grid-template-columns: 70px 1fr", onclick: () => { ops.goToSlide(it.slide); if (it.el) ops.select([it.el.id]); if (it.el && !it.el.alt && (it.el.type === "image" || it.el.type === "chart")) editAltText(); } },
    h("span", {}, `Slide ${it.slide + 1}`), h("span", {}, it.text)));
  openDialog("Accessibility Checker", list, undefined, { width: 520 });
}

// ---------- about & shortcuts ----------

export function showAbout() {
  openDialog("About", [
    h("img", { class: "about-logo", src: logoLockup, alt: "A.S.D PowerPoint" }),
    h("p", { class: "muted", style: "text-align:center" }, `Version ${__APP_VERSION__}  ·  `,
      h("a", { href: "#", onclick: (e: Event) => { e.preventDefault(); import("./features/updates").then((m) => m.checkForUpdatesNow()); } }, "Check for updates")),
    h("p", {}, "A presentation app for Windows and Android that opens and saves PowerPoint (.pptx) files, with themes, layouts, pictures, video, shapes, tables, charts, transitions, animations, slide shows with presenter view, PDF export, printing and an AI assistant."),
    h("p", { class: "muted small" }, `Copyright © 2026 Alastair Duncan. Built with ${onPhone() ? "Capacitor" : "Electron"} and PptxGenJS. PowerPoint is a trademark of Microsoft; this app is not affiliated with Microsoft.`),
  ], undefined, { width: 460 });
}

export function showShortcuts() {
  const rows: [string, string][] = [
    ["Ctrl+N / Ctrl+O / Ctrl+S", "New / Open / Save"], ["F12", "Save As"], ["Ctrl+P", "Print"],
    ["Ctrl+M", "New slide"], ["Ctrl+D", "Duplicate the selection (or slide)"], ["Page Up / Page Down", "Previous / next slide"],
    ["F5 / Shift+F5", "Slide show from the start / this slide"], ["Alt+F5", "Presenter view"],
    ["Enter or F2", "Edit the selected text box"], ["Esc", "Stop editing / clear selection"], ["Tab / Shift+Tab", "Next / previous object (or list level while typing)"],
    ["Arrow keys", "Nudge (Ctrl for small steps)"], ["Shift+drag", "Keep proportions / move straight"], ["Ctrl+drag", "Copy while moving"], ["Alt+drag", "Move without snapping"],
    ["Ctrl+C / X / V", "Copy / Cut / Paste"], ["Ctrl+Shift+V", "Paste as plain text"], ["Ctrl+Z / Ctrl+Y", "Undo / Redo"], ["Delete", "Delete"],
    ["Ctrl+B / I / U", "Bold / Italic / Underline"], ["Ctrl+] / Ctrl+[", "Bigger / smaller text"], ["Ctrl+L / E / R / J", "Align left / centre / right / justify"],
    ["Alt+Shift+→ / ←", "Increase / decrease list level"], ["Ctrl+G / Ctrl+Shift+G", "Group / Ungroup"], ["Ctrl+K", "Link"], ["Ctrl+Shift+] / [", "Bring to front / send to back"],
    ["Ctrl+F / Ctrl+H", "Find / Replace"], ["Ctrl+Shift+A", "AI Assistant"], ["Ctrl+Shift+P", "Command palette"], ["Ctrl+Wheel", "Zoom"],
    ["In a slide show", "→ / Space / click: next · ← : back · number+Enter: go to slide · B / W: black or white screen · L: laser pointer · Ctrl+P: pen · Ctrl+I: highlighter · Ctrl+E: eraser · E: rub everything out · Z: zoom in · Esc: end"],
  ];
  openDialog("Keyboard Shortcuts", h("table", { class: "stats" }, ...rows.map(([k, v]) => h("tr", {}, h("td", {}, h("kbd", {}, k)), h("td", {}, v)))), undefined, { width: 600 });
}

void alertBox;
void ({} as Run);
// ---------- Options ----------

export async function showOptions(section: "general" | "ai" = "general") {
  const s = S.settings;
  const author = h("input", { class: "input", value: s.authorName, placeholder: "Saved as the presentation's author" }) as HTMLInputElement;
  const autosave = h("input", { type: "checkbox", checked: s.autosave }) as HTMLInputElement;
  const dark = h("input", { type: "checkbox", checked: s.darkMode }) as HTMLInputElement;
  const spell = h("input", { type: "checkbox", checked: s.spellcheck }) as HTMLInputElement;
  const presenter = h("input", { type: "checkbox", checked: s.presenterView }) as HTMLInputElement;
  const theme = h("select", { class: "input" }, ...THEMES.map((t) => h("option", { value: t.id, selected: t.id === s.defaultTheme }, t.name))) as HTMLSelectElement;
  const size = h("select", { class: "input" }, h("option", { value: "16:9", selected: s.defaultSize === "16:9" }, "Widescreen (16:9)"), h("option", { value: "4:3", selected: s.defaultSize === "4:3" }, "Standard (4:3)")) as HTMLSelectElement;

  const aiUi = aiSettingsSection();
  const general = h("div", { class: "opt-section" },
    h("div", { class: "pane-sub" }, "General"),
    field("Your name", author),
    h("div", { class: "grid2" }, field("Theme for new presentations", theme), field("Slide size", size)),
    h("label", { class: "check" }, autosave, " AutoSave every 30 seconds (presentations already saved as .pptx)"),
    h("label", { class: "check" }, spell, " Check spelling as you type (UK English)"),
    h("label", { class: "check" }, presenter, " Use presenter view in slide shows (shows notes, the next slide and a timer)"),
    h("label", { class: "check" }, dark, " Dark mode"));

  const d = openDialog("Options", section === "ai" ? [aiUi.el, general] : [general, aiUi.el], [{ label: "Cancel", value: "cancel" }, { label: "Save", value: "ok", primary: true }], { width: 560 });
  if ((await d.result) !== "ok") return;
  await aiUi.save();
  S.settings = await window.api.setSettings({
    authorName: author.value.trim(),
    autosave: autosave.checked,
    darkMode: dark.checked,
    spellcheck: spell.checked,
    presenterView: presenter.checked,
    defaultTheme: theme.value,
    defaultSize: size.value as "16:9",
  });
  updateProviderBadge();
  S.refresh();
  toast("Options saved");
}

function aiSettingsSection(): { el: HTMLElement; save: () => Promise<void> } {
  const s = S.settings.ai;
  const models: Record<string, string> = { ...s.models };
  const urls: Record<string, string> = { ...s.urls };
  const pendingKeys: Record<string, string | null> = {};
  const loaded: Record<string, ModelInfo[]> = {};
  let freeOnly = s.freeOnly;
  let current = providerById(s.provider).id;

  const opt = (p: (typeof PROVIDERS)[number]) => h("option", { value: p.id, selected: p.id === current }, p.label + (s.keys[p.id] ? "  ✓" : ""));
  const provider = h("select", { class: "input" },
    h("optgroup", { label: "Free options" }, ...PROVIDERS.filter((p) => p.free).map(opt)),
    h("optgroup", { label: "Paid" }, ...PROVIDERS.filter((p) => !p.free).map(opt))) as HTMLSelectElement;
  const box = h("div", { class: "ai-prov-box" });

  const saveKeyNow = async (id: string) => {
    if (id in pendingKeys) {
      S.settings = await window.api.setApiKey(id, pendingKeys[id]);
      delete pendingKeys[id];
    }
  };
  const cleanErr = (err: unknown) => (err instanceof Error ? err.message : String(err)).replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, "");

  const render = () => {
    const p = providerById(current);
    box.innerHTML = "";
    const hasKey = S.settings.ai.keys[p.id];
    box.append(h("p", { class: "muted small ai-cost" }, p.free ? h("span", { class: "badge-free" }, "FREE") : null, " ", p.cost));
    if (p.editableUrl) {
      const url = h("input", { class: "input", value: urls[p.id] ?? p.baseUrl, placeholder: "https://…/v1" }) as HTMLInputElement;
      url.addEventListener("input", () => (urls[p.id] = url.value.trim()));
      box.append(field("Address", url));
    }
    if (p.needsKey || p.id === "custom") {
      const key = h("input", { class: "input", type: "password", autocomplete: "off", placeholder: hasKey ? "•••••••• saved (type to replace)" : p.keyPlaceholder ?? "API key" }) as HTMLInputElement;
      key.addEventListener("input", () => (pendingKeys[p.id] = key.value.trim() || null));
      const remove = h("button", { class: "btn", onclick: async () => { pendingKeys[p.id] = null; await saveKeyNow(p.id); toast("Key removed"); render(); } }, "Remove");
      box.append(h("label", { class: "field" }, h("span", {}, "API key"), h("div", { class: "row gap" }, key, hasKey ? remove : null)));
      if (p.keyUrl) box.append(h("p", { class: "muted small" }, h("a", { href: "#", onclick: (e: Event) => { e.preventDefault(); window.api.openExternal(p.keyUrl!); } }, `Get a ${p.free ? "free " : ""}key ↗`), ` Keys are stored encrypted on this ${onPhone() ? "device" : "PC"} and only sent to that service.`));
    }
    const list = loaded[p.id] ?? p.suggested;
    const sel = h("select", { class: "input" }) as HTMLSelectElement;
    const fillSelect = () => {
      sel.innerHTML = "";
      const shown = freeOnly && p.id === "openrouter" ? list.filter((m) => m.free) : list;
      if (!shown.length) sel.append(h("option", { value: "" }, p.id === "ollama" ? "(no models downloaded yet)" : "(press Load models)"));
      for (const m of shown) sel.append(h("option", { value: m.id, selected: m.id === models[p.id] }, (m.free && p.id === "openrouter" ? "🆓 " : "") + (m.label && m.label !== m.id ? `${m.label}  ·  ${m.id}` : m.id)));
      if (models[p.id] && !shown.some((m) => m.id === models[p.id])) sel.prepend(h("option", { value: models[p.id], selected: true }, models[p.id]));
    };
    fillSelect();
    const custom = h("input", { class: "input", placeholder: "Or type any model name", value: "" }) as HTMLInputElement;
    sel.addEventListener("change", () => { models[p.id] = sel.value; custom.value = ""; });
    custom.addEventListener("input", () => { models[p.id] = custom.value.trim() || sel.value; });
    const status = h("span", { class: "muted small" });
    const load = h("button", { class: "btn", onclick: async () => {
      status.textContent = "Loading…";
      try {
        await saveKeyNow(p.id);
        loaded[p.id] = await window.api.listModels(p.id, { url: urls[p.id], freeOnly });
        status.textContent = `${loaded[p.id].length} models`;
        render();
      } catch (err) {
        status.textContent = "";
        alertBox("Couldn't load models", cleanErr(err));
      }
    } }, icon("RefreshCw", 14), " Load models");
    box.append(field("Model", sel), h("div", { class: "row gap", style: "margin:-4px 0 8px" }, custom, load), status);
    if (p.id === "openrouter") {
      const fo = h("input", { type: "checkbox", checked: freeOnly }) as HTMLInputElement;
      fo.addEventListener("change", () => { freeOnly = fo.checked; fillSelect(); });
      box.append(h("label", { class: "check" }, fo, " Free models only"));
    }
    if (p.id === "ollama") {
      const dl = h("select", { class: "input" }, ...p.suggested.map((m) => h("option", { value: m.id }, m.label ?? m.id))) as HTMLSelectElement;
      const bar = h("div", { class: "dl-bar" }, h("span"));
      const dlStatus = h("div", { class: "muted small" });
      const go = h("button", { class: "btn", onclick: async () => {
        const model = dl.value;
        go.setAttribute("disabled", "");
        bar.classList.add("on");
        const off = window.api.onOllamaPull((pr) => {
          if (pr.model !== model) return;
          dlStatus.textContent = pr.progress != null && pr.progress < 1 ? `${pr.status} ${Math.round(pr.progress * 100)}%` : pr.status;
          (bar.firstElementChild as HTMLElement).style.width = `${Math.round((pr.progress ?? 0) * 100)}%`;
        });
        try {
          await window.api.pullOllamaModel(model, urls.ollama);
          models.ollama = model;
          toast(`${model} is ready to use`);
          loaded.ollama = await window.api.listModels("ollama", { url: urls.ollama });
          render();
        } catch (err) {
          dlStatus.textContent = "";
          alertBox("Download failed", cleanErr(err));
        } finally {
          off();
          go.removeAttribute("disabled");
        }
      } }, icon("Download", 14), " Download");
      box.append(h("div", { class: "pane-sub", style: "margin-top:12px" }, "Download a free model"), h("div", { class: "row gap" }, dl, go), bar, dlStatus);
    }
    if (p.note) box.append(h("p", { class: "muted small" }, p.note));
  };
  provider.addEventListener("change", () => { current = provider.value; render(); });
  render();

  const el = h("div", { class: "opt-section" }, h("div", { class: "pane-sub" }, "AI Assistant"), field("Provider", provider), box);
  const save = async () => {
    for (const id of Object.keys(pendingKeys)) {
      try {
        await saveKeyNow(id);
      } catch (err) {
        alertBox("Couldn't save the key", cleanErr(err));
      }
    }
    S.settings = await window.api.setSettings({ ai: { provider: current, models, urls, freeOnly } });
  };
  return { el, save };
}

