// Every change to the presentation goes through here, so it can be undone.
import {
  clone, hasText, isLine, newId, normaliseRuns, plainBody,
  type ChartEl, type ChartKind, type El, type HAlign, type ImageEl, type LayoutId, type Para, type Presentation,
  type Run, type ShapeEl, type ShapeKind, type Slide, type TableEl, type TextBody, type TextEl, type Theme, type Transition,
} from "./model";
import { applyLayout, layoutBox, newSlide, phStyle } from "./layouts";
import { S, curSlide } from "./state";
import { toast } from "./ui/dom";
import * as text from "./editor/text";

// ---------- history ----------

interface Snap {
  label: string;
  pres: Presentation;
  cur: number;
  sel: string[];
}

const undoStack: Snap[] = [];
const redoStack: Snap[] = [];
const LIMIT = 100;
let inTx = 0;
/** Changes to the pane of slides, theme or size: every thumbnail is redrawn. */
export let structureVersion = 0;

function snap(label: string): Snap {
  return { label, pres: clone(S.pres), cur: S.cur, sel: [...S.sel] };
}

export const hooks = {
  /** Called after every change. */
  changed: () => {},
};

/** Runs a change as one undoable step. */
export function tx<T>(label: string, fn: () => T, opts: { structure?: boolean } = {}): T {
  if (S.editing && !inTx && label !== "Typing") text.commitEdit();
  if (inTx) return fn();
  const before = snap(label);
  inTx++;
  let out: T;
  try {
    out = fn();
  } finally {
    inTx--;
  }
  undoStack.push(before);
  if (undoStack.length > LIMIT) undoStack.shift();
  redoStack.length = 0;
  if (opts.structure) structureVersion++;
  S.cur = Math.max(0, Math.min(S.cur, S.pres.slides.length - 1));
  hooks.changed();
  S.refresh();
  return out;
}

export function canUndo() {
  return undoStack.length > 0;
}
export function canRedo() {
  return redoStack.length > 0;
}
export function undoLabel() {
  return undoStack[undoStack.length - 1]?.label;
}

function restore(s: Snap) {
  S.pres = s.pres;
  S.cur = Math.min(s.cur, S.pres.slides.length - 1);
  S.sel = s.sel.filter((id) => curSlide()?.els.some((e) => e.id === id));
  S.slideSel = [S.cur];
  structureVersion++;
  hooks.changed();
  S.refresh();
}

export function undo() {
  if (S.editing) {
    // Inside a text box, undo the typing first.
    if (document.queryCommandEnabled?.("undo") && text.hasTypedChanges()) {
      document.execCommand("undo");
      return;
    }
    text.commitEdit();
  }
  const s = undoStack.pop();
  if (!s) return;
  redoStack.push(snap(s.label));
  restore(s);
}

export function redo() {
  if (S.editing) text.commitEdit();
  const s = redoStack.pop();
  if (!s) return;
  undoStack.push(snap(s.label));
  restore(s);
}

export function clearHistory() {
  undoStack.length = 0;
  redoStack.length = 0;
  structureVersion++;
}

// ---------- selection ----------

export function selEls(): El[] {
  const slide = curSlide();
  if (!slide) return [];
  return S.sel.map((id) => slide.els.find((e) => e.id === id)).filter(Boolean) as El[];
}

export function select(ids: string[]) {
  if (S.editing) text.commitEdit();
  S.sel = ids;
  S.refresh();
}

export function goToSlide(i: number, opts: { keepSel?: boolean } = {}) {
  if (S.editing) text.commitEdit();
  if (!S.pres.slides.length) return;
  S.cur = Math.max(0, Math.min(S.pres.slides.length - 1, i));
  if (!opts.keepSel) S.slideSel = [S.cur];
  S.sel = [];
  S.refresh();
}

// ---------- slides ----------

export function addSlide(layout?: LayoutId, at = S.cur + 1) {
  const prev = curSlide();
  const lay = layout ?? (prev ? (prev.layout === "title" ? "content" : prev.layout === "blank" ? "blank" : prev.layout) : "title");
  tx("New Slide", () => {
    const s = newSlide(lay, S.pres);
    if (prev?.transition) s.transition = { ...prev.transition };
    S.pres.slides.splice(at, 0, s);
    S.cur = at;
    S.slideSel = [at];
    S.sel = [];
  }, { structure: true });
}

function targetSlides(): number[] {
  const set = [...new Set(S.slideSel.length ? S.slideSel : [S.cur])].filter((i) => i < S.pres.slides.length);
  return set.sort((a, b) => a - b);
}

export function duplicateSlides() {
  const idx = targetSlides();
  tx("Duplicate Slide", () => {
    const copies = idx.map((i) => {
      const c = clone(S.pres.slides[i]);
      c.id = newId("s");
      c.els.forEach((e) => (e.id = newId()));
      return c;
    });
    const at = idx[idx.length - 1] + 1;
    S.pres.slides.splice(at, 0, ...copies);
    S.cur = at;
    S.slideSel = copies.map((_, i) => at + i);
    S.sel = [];
  }, { structure: true });
}

export function deleteSlides() {
  const idx = targetSlides();
  if (S.pres.slides.length - idx.length < 1) {
    // Keep at least one slide: clear it instead.
    tx("Delete Slide", () => {
      S.pres.slides = [newSlide("blank", S.pres)];
      S.cur = 0;
      S.slideSel = [0];
      S.sel = [];
    }, { structure: true });
    return;
  }
  tx("Delete Slide", () => {
    for (const i of [...idx].reverse()) S.pres.slides.splice(i, 1);
    S.cur = Math.min(idx[0], S.pres.slides.length - 1);
    S.slideSel = [S.cur];
    S.sel = [];
  }, { structure: true });
}

/** Moves the selected slides so they start at position `to` (in the list before the move). */
export function moveSlides(to: number) {
  const idx = targetSlides();
  tx("Move Slide", () => {
    const moving = idx.map((i) => S.pres.slides[i]);
    const before = idx.filter((i) => i < to).length;
    for (const i of [...idx].reverse()) S.pres.slides.splice(i, 1);
    const at = Math.max(0, Math.min(S.pres.slides.length, to - before));
    S.pres.slides.splice(at, 0, ...moving);
    S.slideSel = moving.map((_, i) => at + i);
    S.cur = at;
  }, { structure: true });
}

export function moveSlideBy(dir: -1 | 1) {
  const idx = targetSlides();
  if (dir < 0 && idx[0] === 0) return;
  if (dir > 0 && idx[idx.length - 1] >= S.pres.slides.length - 1) return;
  moveSlides(dir < 0 ? idx[0] - 1 : idx[idx.length - 1] + 2);
}

export function toggleHidden() {
  const idx = targetSlides();
  const hide = !S.pres.slides[idx[0]].hidden;
  tx(hide ? "Hide Slide" : "Show Slide", () => idx.forEach((i) => (S.pres.slides[i].hidden = hide || undefined)), { structure: true });
}

export function setLayout(layout: LayoutId) {
  const idx = targetSlides();
  tx("Layout", () => idx.forEach((i) => applyLayout(S.pres.slides[i], layout, S.pres)), { structure: true });
  refit();
}

/** Puts placeholders back where the layout says. */
export function resetSlide() {
  const idx = targetSlides();
  tx("Reset Slide", () => idx.forEach((i) => {
    const s = S.pres.slides[i];
    for (const e of s.els) {
      if (!e.ph) continue;
      const b = layoutBox(s.layout, e.ph, S.pres);
      if (b) Object.assign(e, b, { rot: undefined });
    }
  }), { structure: true });
  refit();
}

export function setTransition(t: Transition | undefined, all = false) {
  tx("Transition", () => {
    const list = all ? S.pres.slides : targetSlides().map((i) => S.pres.slides[i]);
    for (const s of list) s.transition = t ? { ...t } : undefined;
  }, { structure: true });
}

export function setBackground(bg: Slide["bg"], all = false) {
  tx("Format Background", () => {
    const list = all ? S.pres.slides : targetSlides().map((i) => S.pres.slides[i]);
    for (const s of list) s.bg = bg ? { ...bg } : undefined;
  }, { structure: true });
}

export function setTheme(theme: Theme) {
  tx("Theme", () => {
    S.pres.theme = clone(theme);
  }, { structure: true });
  refit(true);
}

export function setSlideSize(ratio: "16:9" | "4:3", mode: "scale" | "fit" = "scale") {
  const W = ratio === "16:9" ? 1280 : 960, H = 720;
  if (S.pres.width === W && S.pres.height === H) return;
  const sx = W / S.pres.width;
  tx("Slide Size", () => {
    for (const s of S.pres.slides) {
      for (const e of s.els) {
        if (mode === "scale" || sx > 1) {
          e.x = Math.round(e.x * sx);
          e.w = Math.round(e.w * sx);
        } else {
          // Ensure fit: shrink everything evenly and centre it vertically.
          e.x = Math.round(e.x * sx);
          e.w = Math.round(e.w * sx);
          e.y = Math.round(H / 2 + (e.y - H / 2) * sx);
          e.h = Math.round(e.h * sx);
        }
      }
    }
    S.pres.width = W;
    S.pres.height = H;
  }, { structure: true });
  refit(true);
}

// ---------- elements ----------

export function addEls(els: El[], select = true) {
  tx("Insert", () => {
    curSlide().els.push(...els);
    if (select) S.sel = els.map((e) => e.id);
  });
}

/** Changes the selected elements (or the given ones). */
export function update(label: string, fn: (el: El) => void, els = selEls()) {
  if (!els.length) return;
  const ids = new Set(els.map((e) => e.id));
  tx(label, () => {
    for (const e of curSlide().els) if (ids.has(e.id)) fn(e);
  });
}

export function deleteSelected() {
  if (!S.sel.length) return;
  const ids = new Set(S.sel);
  tx("Delete", () => {
    const slide = curSlide();
    // An emptied placeholder comes back as a prompt (like PowerPoint) when its text is deleted;
    // deleting the placeholder itself removes it.
    slide.els = slide.els.filter((e) => !ids.has(e.id));
    S.sel = [];
  });
}

function offsetCopy(e: El, d: number): El {
  const c = clone(e);
  c.id = newId();
  c.x += d;
  c.y += d;
  if (c.anim) c.anim = { ...c.anim, order: nextAnimOrder() };
  return c;
}

export function duplicateSelected() {
  const els = selEls();
  if (!els.length) return;
  tx("Duplicate", () => {
    const copies = els.map((e) => {
      const c = offsetCopy(e, 20);
      delete c.ph;
      return c;
    });
    curSlide().els.push(...copies);
    S.sel = copies.map((c) => c.id);
  });
}

export function nudge(dx: number, dy: number) {
  update("Move", (e) => {
    e.x += dx;
    e.y += dy;
  });
}

export function selectAll() {
  if (S.editing) return;
  S.sel = curSlide().els.map((e) => e.id);
  S.refresh();
}

export function order(where: "front" | "back" | "forward" | "backward") {
  const ids = new Set(S.sel);
  if (!ids.size) return;
  tx("Arrange", () => {
    const els = curSlide().els;
    if (where === "front") curSlide().els = [...els.filter((e) => !ids.has(e.id)), ...els.filter((e) => ids.has(e.id))];
    else if (where === "back") curSlide().els = [...els.filter((e) => ids.has(e.id)), ...els.filter((e) => !ids.has(e.id))];
    else if (where === "forward") {
      for (let i = els.length - 2; i >= 0; i--) if (ids.has(els[i].id) && !ids.has(els[i + 1].id)) [els[i], els[i + 1]] = [els[i + 1], els[i]];
    } else {
      for (let i = 1; i < els.length; i++) if (ids.has(els[i].id) && !ids.has(els[i - 1].id)) [els[i], els[i - 1]] = [els[i - 1], els[i]];
    }
  });
}

/** Aligns to the slide for one element, or to each other for several. */
export function align(how: "left" | "center" | "right" | "top" | "middle" | "bottom") {
  const els = selEls();
  if (!els.length) return;
  const single = els.length === 1;
  const box = single ? { x1: 0, y1: 0, x2: S.pres.width, y2: S.pres.height } : bounds(els);
  update("Align", (e) => {
    switch (how) {
      case "left": e.x = box.x1; break;
      case "center": e.x = Math.round((box.x1 + box.x2) / 2 - e.w / 2); break;
      case "right": e.x = box.x2 - e.w; break;
      case "top": e.y = box.y1; break;
      case "middle": e.y = Math.round((box.y1 + box.y2) / 2 - e.h / 2); break;
      case "bottom": e.y = box.y2 - e.h; break;
    }
  }, els);
}

export function distribute(axis: "h" | "v") {
  const els = selEls();
  if (els.length < 3) return toast("Select three or more objects to distribute.");
  const sorted = [...els].sort((a, b) => (axis === "h" ? a.x - b.x : a.y - b.y));
  const first = sorted[0], last = sorted[sorted.length - 1];
  const span = axis === "h" ? last.x + last.w - first.x : last.y + last.h - first.y;
  const used = sorted.reduce((n, e) => n + (axis === "h" ? e.w : e.h), 0);
  const gap = (span - used) / (sorted.length - 1);
  const pos = new Map<string, number>();
  let p = axis === "h" ? first.x : first.y;
  for (const e of sorted) {
    pos.set(e.id, Math.round(p));
    p += (axis === "h" ? e.w : e.h) + gap;
  }
  update("Distribute", (e) => {
    if (axis === "h") e.x = pos.get(e.id)!;
    else e.y = pos.get(e.id)!;
  }, els);
}

export function bounds(els: El[]) {
  return {
    x1: Math.min(...els.map((e) => e.x)),
    y1: Math.min(...els.map((e) => e.y)),
    x2: Math.max(...els.map((e) => e.x + e.w)),
    y2: Math.max(...els.map((e) => e.y + e.h)),
  };
}

export function rotateBy(deg: number) {
  update("Rotate", (e) => {
    e.rot = ((((e.rot ?? 0) + deg) % 360) + 360) % 360 || undefined;
  });
}

export function flip(axis: "h" | "v") {
  update("Flip", (e) => {
    if (axis === "h") e.flipH = !e.flipH || undefined;
    else e.flipV = !e.flipV || undefined;
  });
}

// ---------- creating elements ----------

export function makeTextBox(x: number, y: number, w = 400, h = 46, str = ""): TextEl {
  return { id: newId(), type: "text", x, y, w, h, text: plainBody(str) };
}

export function makeShape(shape: ShapeKind, x: number, y: number, w: number, h: number): ShapeEl {
  const el: ShapeEl = { id: newId(), type: "shape", shape, x, y, w, h };
  if (shape === "line" || shape === "arrow") el.line = { color: "@accent1", width: 2, tail: shape === "arrow" ? "triangle" : undefined };
  return el;
}

export function makeTable(rows: number, cols: number, box?: { x: number; y: number; w: number }): TableEl {
  const W = box?.w ?? Math.min(S.pres.width * 0.8, cols * 220);
  return {
    id: newId(), type: "table",
    x: box?.x ?? Math.round((S.pres.width - W) / 2), y: box?.y ?? Math.round(S.pres.height * 0.28),
    w: Math.round(W), h: rows * 40,
    rows: Array.from({ length: rows }, () => Array.from({ length: cols }, () => ({ text: "" }))),
    colW: Array.from({ length: cols }, () => Math.round(W / cols)),
    header: true, banded: true, color: "@accent1", size: 16,
  };
}

export function makeChart(kind: ChartKind, box?: { x: number; y: number; w: number; h: number }): ChartEl {
  const W = box?.w ?? 760, H = box?.h ?? 430;
  const pie = kind === "pie" || kind === "doughnut";
  return {
    id: newId(), type: "chart", chart: kind,
    x: box?.x ?? Math.round((S.pres.width - W) / 2), y: box?.y ?? Math.round((S.pres.height - H) / 2 + 40), w: W, h: H,
    title: pie ? "Sales by region" : "Sales",
    categories: pie ? ["North", "South", "East", "West"] : ["Q1", "Q2", "Q3", "Q4"],
    series: pie ? [{ name: "Sales", values: [38, 24, 21, 17] }] : [
      { name: "2025", values: [4.3, 2.5, 3.5, 4.5] },
      { name: "2026", values: [2.4, 4.4, 1.8, 2.8] },
    ],
    legend: true, labels: pie,
  };
}

export function makeImage(src: string, natW: number, natH: number, box?: { x: number; y: number; w: number; h: number }): ImageEl {
  let w = natW, h = natH;
  if (box) {
    // Fill the placeholder box, cropping the picture to fit.
    const r = Math.max(box.w / w, box.h / h);
    const iw = w * r, ih = h * r;
    const cx = (iw - box.w) / 2 / iw, cy = (ih - box.h) / 2 / ih;
    return { id: newId(), type: "image", src, x: box.x, y: box.y, w: box.w, h: box.h, crop: [cx, cy, cx, cy] };
  }
  const max = { w: S.pres.width * 0.7, h: S.pres.height * 0.7 };
  const r = Math.min(1, max.w / w, max.h / h);
  w = Math.round(w * r);
  h = Math.round(h * r);
  return { id: newId(), type: "image", src, x: Math.round((S.pres.width - w) / 2), y: Math.round((S.pres.height - h) / 2), w, h };
}

/** Puts a new element into the selected empty placeholder, or the first empty content placeholder. */
export function placeholderTarget(): El | null {
  const slide = curSlide();
  const sel = selEls();
  const empty = (e: El) => e.type === "text" && !!e.ph && e.text.paras.every((p) => p.runs.every((r) => !r.text));
  const cand = sel.find((e) => empty(e) && e.ph !== "title" && e.ph !== "ctrTitle")
    ?? slide.els.find((e) => empty(e) && (e.ph === "pic"))
    ?? slide.els.find((e) => empty(e) && (e.ph === "body" || e.ph === "body2") && slide.layout !== "section" && slide.layout !== "quote" && slide.layout !== "bigNumber");
  return cand ?? null;
}

/** Inserts an element, replacing an empty placeholder when there is one to fill. */
export function insertEl(el: El, target: El | null = null) {
  tx("Insert", () => {
    const slide = curSlide();
    if (target) {
      const i = slide.els.findIndex((e) => e.id === target.id);
      if (i >= 0) {
        slide.els.splice(i, 1, el);
        S.sel = [el.id];
        return;
      }
    }
    slide.els.push(el);
    S.sel = [el.id];
  });
}

// ---------- animations ----------

export function nextAnimOrder(): number {
  const all = curSlide()?.els.filter((e) => e.anim).map((e) => e.anim!.order) ?? [];
  return all.length ? Math.max(...all) + 1 : 1;
}

export function setAnimation(effect: string | null) {
  const els = selEls();
  if (!els.length) return toast("Select an object to animate.");
  update("Animation", (e) => {
    if (!effect) delete e.anim;
    else e.anim = e.anim ? { ...e.anim, effect: effect as never } : { effect: effect as never, trigger: "click", dur: 500, delay: 0, order: nextAnimOrder() };
  }, els);
}

export function reorderAnimation(dir: -1 | 1) {
  const el = selEls()[0];
  if (!el?.anim) return;
  const list = curSlide().els.filter((e) => e.anim).sort((a, b) => a.anim!.order - b.anim!.order);
  const i = list.findIndex((e) => e.id === el.id);
  const j = i + dir;
  if (j < 0 || j >= list.length) return;
  tx("Reorder Animation", () => {
    const a = curSlide().els.find((e) => e.id === list[i].id)!;
    const b = curSlide().els.find((e) => e.id === list[j].id)!;
    [a.anim!.order, b.anim!.order] = [b.anim!.order, a.anim!.order];
  });
}

// ---------- text formatting outside of editing ----------

/** All the text runs of the selected elements (or table cells don't count). */
function textBodies(els = selEls()): TextBody[] {
  const out: TextBody[] = [];
  for (const e of els) {
    if (e.type === "text") out.push(e.text);
    else if (e.type === "shape" && hasText(e)) {
      if (!e.text) e.text = { paras: [{ runs: [] }] };
      out.push(e.text);
    }
  }
  return out;
}

export function runStyleOf(el: El | undefined): Partial<Run> & { align?: HAlign; bullet?: Para["bullet"]; level?: number } {
  if (!el) return {};
  if (el.type === "table") return { size: el.size, font: el.font, b: el.rows[0]?.[0]?.b };
  if (!hasText(el)) return {};
  const body = (el as TextEl).text;
  const p = body?.paras[0];
  const r = p?.runs.find((x) => x.text) ?? p?.runs[0];
  const st = phStyle(el.ph, curSlide().layout, S.pres);
  const anyText = body?.paras.some((x) => x.runs.some((y) => y.text));
  const all = (k: keyof Run) => !!anyText && body!.paras.every((x) => x.runs.every((y) => !y.text || !!y[k] || (k === "b" && body!.b)));
  return {
    b: all("b") || (!anyText && !!body?.b), i: all("i"), u: all("u"), s: all("s"),
    size: r?.size ?? body?.size, font: r?.font ?? body?.font, color: r?.color ?? body?.color,
    align: p?.align ?? (el.ph ? st.align : el.type === "shape" ? "center" : "left"),
    bullet: p?.bullet ?? (el.ph && st.bullets ? "bullet" : "none"),
    level: p?.level ?? 0,
  };
}

/** Applies run formatting to every run of the selected text (and as the default for new text). */
export function applyRun(label: string, patch: Partial<Run> | ((r: Run) => Partial<Run>)) {
  if (S.editing) return text.applyRunInEdit(patch);
  const els = selEls();
  if (els.some((e) => e.type === "table") && typeof patch !== "function") {
    update(label, (e) => {
      if (e.type !== "table") return;
      if (patch.size) e.size = patch.size;
      if (patch.font) e.font = patch.font;
      if (patch.b !== undefined) e.rows.forEach((row) => row.forEach((c) => (c.b = patch.b || undefined)));
      if (patch.i !== undefined) e.rows.forEach((row) => row.forEach((c) => (c.i = patch.i || undefined)));
      if (patch.color) e.rows.forEach((row, ri) => row.forEach((c) => { if (!(e.header && ri === 0)) c.color = patch.color; }));
    }, els.filter((e) => e.type === "table"));
  }
  const ids = new Set(els.filter(hasText).map((e) => e.id));
  if (!ids.size) return;
  tx(label, () => {
    for (const body of textBodies(curSlide().els.filter((e) => ids.has(e.id)))) {
      const p = typeof patch === "function" ? patch({ ...(body.paras[0]?.runs[0] ?? { text: "" }), b: body.b }) : patch;
      for (const para of body.paras) for (const r of para.runs) Object.assign(r, p);
      // New text typed into the box picks up the formatting too.
      if ("size" in p) body.size = p.size;
      if ("font" in p) body.font = p.font;
      if ("color" in p) body.color = p.color;
      if ("b" in p) body.b = p.b || undefined;
      for (const para of body.paras) para.runs = normaliseRuns(para.runs.map((r) => cleanRun(r)));
      if ("size" in p) body.fit = undefined;
    }
  });
  refit();
}

function cleanRun(r: Run): Run {
  const out = { ...r };
  for (const k of Object.keys(out) as (keyof Run)[]) if (out[k] === undefined || out[k] === false) delete out[k];
  if (!out.text) out.text = "";
  return out;
}

export function applyPara(label: string, patch: Partial<Para> | ((p: Para) => Partial<Para>)) {
  if (S.editing) return text.applyParaInEdit(patch);
  const ids = new Set(selEls().filter(hasText).map((e) => e.id));
  if (!ids.size) return;
  tx(label, () => {
    for (const body of textBodies(curSlide().els.filter((e) => ids.has(e.id)))) {
      for (const para of body.paras) Object.assign(para, typeof patch === "function" ? patch(para) : patch);
    }
  });
  refit();
}

export function setVAlign(v: TextBody["valign"]) {
  const ids = new Set(selEls().filter(hasText).map((e) => e.id));
  if (!ids.size) return;
  tx("Align Text", () => {
    for (const body of textBodies(curSlide().els.filter((e) => ids.has(e.id)))) body.valign = v;
  });
}

// ---------- shrink text on overflow ----------

/** Measures text: how far a placeholder must shrink, and how tall a text box needs to be. */
let fitHook: (el: El, slide: Slide) => { fit?: number; h?: number } = () => ({});
export function setFitHook(fn: typeof fitHook) {
  fitHook = fn;
}

/**
 * Shrinks overflowing placeholder text and sizes text boxes to their text (all slides when `all`).
 * Not an undo step of its own: it follows from the change that caused it.
 */
export function refit(all = false) {
  const slides = all ? S.pres.slides : [curSlide()].filter(Boolean);
  let changed = false;
  for (const s of slides) {
    for (const e of s.els) {
      if (e.type !== "text") continue;
      // Placeholders shrink their text; text boxes grow or shrink to fit it. Either can be turned off.
      if (e.text.noAutofit) continue;
      const m = fitHook(e, s);
      if (e.ph) {
        if (m.fit !== undefined && m.fit !== (e.text.fit ?? 1)) {
          e.text.fit = m.fit >= 1 ? undefined : m.fit;
          changed = true;
        }
      } else if (m.h !== undefined && Math.abs(m.h - e.h) > 1 && e.text.wrap !== false) {
        e.h = m.h;
        changed = true;
      }
    }
  }
  if (changed) {
    structureVersion++;
    S.refresh();
  }
}

// ---------- misc ----------

export function isLineEl(e: El) {
  return isLine(e);
}

export function setNotes(textValue: string) {
  const slide = curSlide();
  if (!slide || slide.notes === textValue) return;
  tx("Notes", () => (slide.notes = textValue));
}
