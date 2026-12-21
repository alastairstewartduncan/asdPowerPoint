// The slide being edited: selection, moving, resizing, rotating, drawing new shapes and smart guides.
import { clone, freshIds, hasText, isLine, outerGroup, stackUnits, withGroups, type El, type Slide, type TableEl } from "../model";
import { S, curSlide } from "../state";
import { renderEl, renderSlide } from "../render";
import * as ops from "../ops";
import * as text from "./text";
import { h, onPhone } from "../ui/dom";

let scroller: HTMLElement;
let stage: HTMLElement;
let frame: HTMLElement;
let slideEl: HTMLElement | null = null;
let layer: HTMLElement;
/** Grey space around the slide; a phone has none to spare at the sides. */
const margins = () => (onPhone() ? { x: 10, y: 30 } : { x: 36, y: 36 });

export const canvasHooks = {
  contextMenu: (_e: MouseEvent, _el: El | null) => {},
  insertInPlaceholder: (_kind: "table" | "chart" | "picture", _ph: El) => {},
  editChart: (_el: El) => {},
  /** Text was typed with an element selected. */
  afterInsert: () => {},
};

export function canvasScroller() {
  return scroller;
}

export function createCanvas(host: HTMLElement) {
  layer = h("div", { class: "sel-layer" });
  frame = h("div", { class: "slide-frame" }, layer);
  stage = h("div", { class: "canvas-stage" }, frame);
  scroller = h("div", { class: "canvas-scroll", tabindex: "0", "aria-label": "Slide" }, stage);
  host.append(scroller);
  frame.addEventListener("pointerdown", onPointerDown);
  frame.addEventListener("dblclick", onDblClick);
  frame.addEventListener("contextmenu", onContextMenu);
  initTouch();
  scroller.addEventListener("pointerdown", (e) => {
    if (e.pointerType === "touch") {
      if (!frame.contains(e.target as Node)) startPan(e);
      return;
    }
    // Clicking the grey area around the slide clears the selection.
    if (e.target === scroller || e.target === stage) {
      if (S.editing) text.commitEdit();
      S.sel = [];
      S.refresh();
      scroller.focus({ preventScroll: true });
    }
  });
  scroller.addEventListener("wheel", (e) => {
    if (!e.ctrlKey) return;
    e.preventDefault();
    const z = S.zoomNow * (e.deltaY < 0 ? 1.1 : 1 / 1.1);
    S.zoom = Math.max(0.1, Math.min(4, z));
    S.refresh();
  }, { passive: false });
  new ResizeObserver(() => S.refresh()).observe(scroller);
  text.textHooks.findBox = (id) => slideEl?.querySelector<HTMLElement>(`.el[data-id="${id}"]`) ?? null;
  text.textHooks.layout = () => drawSelection();
  ops.setFitHook(measure);
}

export function focusCanvas() {
  if (!S.editing) scroller?.focus({ preventScroll: true });
}

function fitZoom(): number {
  const m = margins();
  const w = scroller.clientWidth - m.x * 2, hgt = scroller.clientHeight - m.y * 2;
  if (w <= 0 || hgt <= 0) return 0.5;
  return Math.max(0.05, Math.min(w / S.pres.width, hgt / S.pres.height));
}

function sizeStage(z: number) {
  S.zoomNow = z;
  const m = margins();
  const fw = Math.round(S.pres.width * z), fh = Math.round(S.pres.height * z);
  frame.style.width = `${fw}px`;
  frame.style.height = `${fh}px`;
  stage.style.width = `${Math.max(fw + m.x * 2, scroller.clientWidth)}px`;
  stage.style.height = `${Math.max(fh + m.y * 2, scroller.clientHeight)}px`;
}

/** Redraws the slide (unless text is being edited) and the selection. */
export function renderCanvas() {
  if (!scroller) return;
  const slide = curSlide();
  const z = S.zoom ?? fitZoom();
  sizeStage(z);
  frame.classList.toggle("inserting", !!S.insert);
  frame.classList.toggle("show-grid", S.showGrid);
  if (!slide) return;
  if (!S.editing || !slideEl || slideEl.dataset.slide !== slide.id) {
    if (S.editing) text.commitEdit();
    const fresh = renderSlide(slide, S.pres, { mode: "edit", number: S.cur + 1 });
    fresh.style.transform = `scale(${z})`;
    fresh.style.transformOrigin = "0 0";
    if (slideEl) slideEl.replaceWith(fresh);
    else frame.prepend(fresh);
    slideEl = fresh;
  } else {
    slideEl.style.transform = `scale(${z})`;
  }
  drawSelection();
}

// ---------- coordinates ----------

function toSlide(e: { clientX: number; clientY: number }) {
  const r = frame.getBoundingClientRect();
  return { x: (e.clientX - r.left) / S.zoomNow, y: (e.clientY - r.top) / S.zoomNow };
}

function elById(id: string): El | undefined {
  return curSlide()?.els.find((e) => e.id === id);
}

function domOf(id: string): HTMLElement | null {
  return slideEl?.querySelector<HTMLElement>(`.el[data-id="${id}"]`) ?? null;
}

function lineEnds(el: El) {
  const p1 = { x: el.flipH ? el.x + el.w : el.x, y: el.flipV ? el.y + el.h : el.y };
  const p2 = { x: el.flipH ? el.x : el.x + el.w, y: el.flipV ? el.y : el.y + el.h };
  if (el.rot) {
    const c = { x: el.x + el.w / 2, y: el.y + el.h / 2 };
    return [rotatePt(p1, c, el.rot), rotatePt(p2, c, el.rot)];
  }
  return [p1, p2];
}

function rotatePt(p: { x: number; y: number }, c: { x: number; y: number }, deg: number) {
  const a = (deg * Math.PI) / 180;
  const dx = p.x - c.x, dy = p.y - c.y;
  return { x: c.x + dx * Math.cos(a) - dy * Math.sin(a), y: c.y + dx * Math.sin(a) + dy * Math.cos(a) };
}

// ---------- selection drawing ----------

const HANDLES = ["nw", "n", "ne", "e", "se", "s", "sw", "w"] as const;
type Handle = (typeof HANDLES)[number];
const HANDLE_DIR: Record<Handle, [number, number]> = { nw: [-1, -1], n: [0, -1], ne: [1, -1], e: [1, 0], se: [1, 1], s: [0, 1], sw: [-1, 1], w: [-1, 0] };

/** What a click on an object selects: its whole group, or just that object when already working inside the group. */
function pick(id: string): string[] {
  const slide = curSlide();
  const whole = withGroups(slide, [id]);
  const inside = whole.length > 1 && S.sel.length > 0 && S.sel.length < whole.length && S.sel.every((x) => whole.includes(x));
  return inside ? [id] : whole;
}

/** The one group that is selected as a whole, if that's what the selection is. */
function selectedGroup(): string | undefined {
  if (S.sel.length < 2) return undefined;
  const g = outerGroup(elById(S.sel[0])!);
  return g && curSlide().els.every((e) => (outerGroup(e) === g) === S.sel.includes(e.id)) ? g : undefined;
}

export function drawSelection(override?: Map<string, El>) {
  if (!layer) return;
  layer.innerHTML = "";
  const z = S.zoomNow;
  const els = S.sel.map((id) => override?.get(id) ?? elById(id)).filter(Boolean) as El[];
  const grouped = els.length > 1 && !!selectedGroup();
  for (const el of grouped ? [] : els) {
    if (isLine(el)) {
      const [p1, p2] = lineEnds(el);
      const len = Math.hypot(p2.x - p1.x, p2.y - p1.y) * z;
      const ang = Math.atan2(p2.y - p1.y, p2.x - p1.x);
      layer.append(h("div", { class: "sel-line", style: `left:${p1.x * z}px;top:${p1.y * z}px;width:${len}px;transform:rotate(${ang}rad)` }));
      if (els.length === 1) {
        layer.append(h("div", { class: "handle end", "data-end": "1", style: `left:${p1.x * z}px;top:${p1.y * z}px` }));
        layer.append(h("div", { class: "handle end", "data-end": "2", style: `left:${p2.x * z}px;top:${p2.y * z}px` }));
      }
      continue;
    }
    const box = h("div", {
      class: `sel-box${S.editing === el.id ? " editing" : ""}${el.ph ? " is-ph" : ""}${el.w * z < 90 ? " narrow" : ""}${el.h * z < 90 ? " short" : ""}`,
      style: `left:${el.x * z}px;top:${el.y * z}px;width:${el.w * z}px;height:${el.h * z}px;${el.rot ? `transform:rotate(${el.rot}deg)` : ""}`,
    });
    if (els.length === 1) {
      for (const hd of HANDLES) box.append(h("div", { class: `handle h-${hd}`, "data-handle": hd }));
      box.append(h("div", { class: "rot-stem" }), h("div", { class: "handle rot", "data-handle": "rot", title: "Rotate" }));
    }
    layer.append(box);
  }
  // Several objects (or a group) get one frame to resize and turn them together.
  if (els.length > 1 && !(drag?.kind === "rotate" && drag.moved)) {
    const b = ops.bounds(els);
    const w = (b.x2 - b.x1) * z, hgt = (b.y2 - b.y1) * z;
    const box = h("div", { class: `sel-box multi${w < 90 ? " narrow" : ""}${hgt < 90 ? " short" : ""}`, style: `left:${b.x1 * z}px;top:${b.y1 * z}px;width:${w}px;height:${hgt}px` });
    for (const hd of HANDLES) box.append(h("div", { class: `handle h-${hd}`, "data-handle": hd }));
    box.append(h("div", { class: "rot-stem" }), h("div", { class: "handle rot", "data-handle": "rot", title: "Rotate" }));
    layer.append(box);
  }
  // Show a dashed outline around empty placeholders and text boxes so they can be found.
  if (!override && slideEl) {
    slideEl.querySelectorAll(".el.hover-outline").forEach((n) => n.classList.remove("hover-outline"));
  }
}

function showGuides(xs: number[], ys: number[]) {
  layer.querySelectorAll(".guide").forEach((g) => g.remove());
  const z = S.zoomNow;
  for (const x of xs) layer.append(h("div", { class: "guide v", style: `left:${x * z}px` }));
  for (const y of ys) layer.append(h("div", { class: "guide h", style: `top:${y * z}px` }));
}

// ---------- pointer interaction ----------

interface Drag {
  kind: "move" | "resize" | "rotate" | "end" | "marquee" | "draw" | "pan";
  start: { x: number; y: number };
  moved: boolean;
  orig: Map<string, El>;
  handle?: Handle;
  end?: 1 | 2;
  wasSelected?: boolean;
  /** Clicked in a group that was already selected: a click without a drag picks out the object. */
  inGroup?: boolean;
  clickTarget?: string;
  client?: { x: number; y: number };
  copy?: boolean;
  marquee?: HTMLElement;
  cell?: HTMLElement | null;
  scroll?: { left: number; top: number };
}

let drag: Drag | null = null;

function snapshotSel(): Map<string, El> {
  const m = new Map<string, El>();
  for (const id of S.sel) {
    const e = elById(id);
    if (e) m.set(id, { ...e });
  }
  return m;
}

function onPointerDown(e: PointerEvent) {
  if (e.button !== 0) return;
  const t = e.target as HTMLElement;
  // Clicks inside the text being edited place the caret.
  if (S.editing && t.closest('[contenteditable="true"]')) return;
  if (!S.insert && t.closest(".ph-insert-btn")) {
    e.preventDefault();
    const id = t.closest<HTMLElement>(".el")?.dataset.id;
    const ph = id ? elById(id) : undefined;
    if (ph) canvasHooks.insertInPlaceholder(t.closest<HTMLElement>(".ph-insert-btn")!.dataset.insert as "table", ph);
    return;
  }
  const p = toSlide(e);
  scroller.focus({ preventScroll: true });
  if (S.insert) {
    e.preventDefault();
    if (S.editing) text.commitEdit();
    drag = { kind: "draw", start: p, moved: false, orig: new Map() };
    frame.setPointerCapture(e.pointerId);
    return;
  }
  const handle = t.closest<HTMLElement>(".handle");
  if (handle) {
    e.preventDefault();
    e.stopPropagation();
    if (S.editing) text.commitEdit();
    drag = {
      kind: handle.dataset.handle === "rot" ? "rotate" : handle.dataset.end ? "end" : "resize",
      handle: handle.dataset.handle as Handle,
      end: handle.dataset.end ? (+handle.dataset.end as 1 | 2) : undefined,
      start: p, moved: false, orig: snapshotSel(),
    };
    frame.setPointerCapture(e.pointerId);
    return;
  }
  const elNode = t.closest<HTMLElement>(".slide .el[data-id]");
  const id = elNode?.dataset.id;
  // A finger moves only what's already selected. Anywhere else it scrolls, or taps to select.
  if (e.pointerType === "touch" && !(id && S.sel.includes(id))) return startPan(e, id);
  if (S.editing && S.editing !== id) text.commitEdit();
  if (id) {
    e.preventDefault();
    const wasSelected = S.sel.includes(id);
    const inGroup = wasSelected && !!selectedGroup();
    if (e.shiftKey || e.ctrlKey) {
      const ids = withGroups(curSlide(), [id]);
      if (wasSelected && (e.shiftKey || !e.ctrlKey)) S.sel = S.sel.filter((x) => !ids.includes(x));
      else if (!wasSelected) S.sel = [...new Set([...S.sel, ...ids])];
    } else if (!wasSelected) S.sel = pick(id);
    S.refresh();
    drag = { kind: "move", start: p, moved: false, orig: snapshotSel(), wasSelected: wasSelected && S.sel.length === 1, inGroup, clickTarget: id, client: { x: e.clientX, y: e.clientY }, cell: t.closest("td") };
    frame.setPointerCapture(e.pointerId);
    return;
  }
  // Empty part of the slide: start a selection rectangle.
  e.preventDefault();
  if (!e.shiftKey && !e.ctrlKey) S.sel = [];
  S.refresh();
  drag = { kind: "marquee", start: p, moved: false, orig: new Map() };
  frame.setPointerCapture(e.pointerId);
}

frameListeners();
function frameListeners() {
  document.addEventListener("pointermove", (e) => {
    if (!drag) return;
    const p = toSlide(e);
    if (!drag.moved && Math.hypot(p.x - drag.start.x, p.y - drag.start.y) * S.zoomNow < (e.pointerType === "touch" ? 8 : 3)) return;
    drag.moved = true;
    switch (drag.kind) {
      case "move": return doMove(p, e);
      case "resize": return doResize(p, e);
      case "rotate": return doRotate(p, e);
      case "end": return doEnd(p, e);
      case "marquee": return doMarquee(p);
      case "draw": return doDraw(p, e);
      case "pan": return doPan(e);
    }
  });
  document.addEventListener("pointerup", (e) => {
    if (!drag) return;
    const d = drag;
    drag = null;
    layer.querySelectorAll(".guide, .marquee, .draw-ghost").forEach((g) => g.remove());
    const p = toSlide(e);
    if (d.kind === "draw") return finishDraw(d, p, e);
    if (d.kind === "pan") return finishPan(d, e);
    if (!d.moved) {
      if (d.inGroup && !e.shiftKey && !e.ctrlKey) {
        S.sel = [d.clickTarget!];
        S.refresh();
        return;
      }
      if (d.kind === "move" && d.wasSelected && d.clickTarget && !e.shiftKey && !e.ctrlKey) {
        const el = elById(d.clickTarget);
        if (el && hasText(el)) text.startEdit(el.id, { x: e.clientX, y: e.clientY });
        else if (el?.type === "table" && d.cell) editCell(el, d.cell);
      }
      return;
    }
    if (d.kind === "marquee") return;
    commitDrag(d, p, e);
  });
  document.addEventListener("pointercancel", cancelDrag);
}

/** Drops whatever is being dragged and puts it back where it was. */
function cancelDrag() {
  if (!drag) return;
  drag = null;
  pending = new Map();
  layer.querySelectorAll(".guide, .marquee, .draw-ghost").forEach((g) => g.remove());
  S.refresh();
}

// ---------- touch: pan, swipe between slides, pinch to zoom ----------

function startPan(e: PointerEvent, id?: string) {
  e.preventDefault();
  drag = { kind: "pan", start: toSlide(e), moved: false, orig: new Map(), clickTarget: id, client: { x: e.clientX, y: e.clientY }, scroll: { left: scroller.scrollLeft, top: scroller.scrollTop } };
  frame.setPointerCapture(e.pointerId);
}

function doPan(e: PointerEvent) {
  const d = drag!;
  scroller.scrollLeft = d.scroll!.left - (e.clientX - d.client!.x);
  scroller.scrollTop = d.scroll!.top - (e.clientY - d.client!.y);
}

function finishPan(d: Drag, e: PointerEvent) {
  if (d.moved) {
    // With the whole slide in view there's nothing to scroll, so a sideways swipe changes slide.
    const dx = e.clientX - d.client!.x, dy = e.clientY - d.client!.y;
    if (S.zoom === null && !S.editing && Math.abs(dx) > 50 && Math.abs(dx) > 2 * Math.abs(dy)) ops.goToSlide(Math.max(0, Math.min(S.pres.slides.length - 1, S.cur + (dx < 0 ? 1 : -1))));
    return;
  }
  if (S.editing) text.commitEdit();
  scroller.focus({ preventScroll: true });
  const el = d.clickTarget ? elById(d.clickTarget) : undefined;
  S.sel = el ? pick(el.id) : [];
  S.refresh();
  // An empty "Tap to add title" box is there to be typed in.
  if (el?.ph && el.type === "text" && !el.text.paras.some((p) => p.runs.some((r) => r.text))) text.startEdit(el.id);
}

function initTouch() {
  const down = new Map<number, { x: number; y: number }>();
  let pinch: { dist: number; zoom: number; at: { x: number; y: number } } | null = null;
  const middle = () => {
    const [a, b] = [...down.values()];
    return { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2, dist: Math.hypot(a.x - b.x, a.y - b.y) };
  };
  scroller.addEventListener("pointerdown", (e) => {
    if (e.pointerType !== "touch") return;
    if (e.isPrimary) down.clear();
    down.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (down.size < 2) return;
    // A second finger turns whatever the first one started into a pinch.
    e.preventDefault();
    e.stopPropagation();
    cancelDrag();
    if (down.size === 2) {
      const m = middle();
      pinch = { dist: Math.max(1, m.dist), zoom: S.zoomNow, at: toSlide({ clientX: m.x, clientY: m.y }) };
    }
  }, true);
  document.addEventListener("pointermove", (e) => {
    if (!down.has(e.pointerId)) return;
    down.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (!pinch || down.size !== 2) return;
    const m = middle();
    const z = Math.max(fitZoom() * 0.8, Math.min(4, pinch.zoom * (m.dist / pinch.dist)));
    S.zoom = z;
    sizeStage(z);
    if (slideEl) slideEl.style.transform = `scale(${z})`;
    drawSelection();
    // Keep the same part of the slide between the fingers.
    const r = frame.getBoundingClientRect();
    scroller.scrollLeft += r.left + pinch.at.x * z - m.x;
    scroller.scrollTop += r.top + pinch.at.y * z - m.y;
  });
  const up = (e: PointerEvent) => {
    if (!down.delete(e.pointerId) || !pinch || down.size > 1) return;
    pinch = null;
    if (S.zoom !== null && S.zoom <= fitZoom() * 1.05) S.zoom = null;
    S.refresh();
  };
  document.addEventListener("pointerup", up);
  document.addEventListener("pointercancel", up);
}

let pending = new Map<string, El>();

function applyLive(m: Map<string, El>) {
  pending = m;
  const z = S.zoomNow;
  for (const [id, el] of m) {
    const n = domOf(id);
    if (!n) continue;
    n.style.left = `${el.x}px`;
    n.style.top = `${el.y}px`;
    n.style.width = `${Math.max(0, el.w)}px`;
    n.style.height = `${Math.max(0, el.h)}px`;
    n.style.transform = el.rot ? `rotate(${el.rot}deg)` : "";
    if (isLine(el) || el.type === "shape" || el.type === "chart") {
      // Shapes and charts redraw at the new size.
      const fresh = renderEl(el, curSlide(), S.pres, { mode: "edit" });
      if (fresh) {
        fresh.classList.add(...[...n.classList].filter((c) => c === "editing"));
        n.replaceWith(fresh);
      }
    } else if (el.type === "image") {
      const fresh = renderEl(el, curSlide(), S.pres, { mode: "edit" });
      if (fresh) n.replaceWith(fresh);
    }
  }
  drawSelection(m);
  void z;
}

function snapCandidates(exclude: Set<string>) {
  const xs = [0, S.pres.width / 2, S.pres.width];
  const ys = [0, S.pres.height / 2, S.pres.height];
  for (const e of curSlide().els) {
    if (exclude.has(e.id) || e.rot) continue;
    xs.push(e.x, e.x + e.w / 2, e.x + e.w);
    ys.push(e.y, e.y + e.h / 2, e.y + e.h);
  }
  return { xs, ys };
}

function snapValue(values: number[], cands: number[]): { delta: number; at: number | null } {
  const tol = 6 / S.zoomNow;
  let best: { delta: number; at: number | null } = { delta: 0, at: null };
  let bestDist = tol + 1;
  for (const v of values) for (const c of cands) {
    const d = c - v;
    if (Math.abs(d) <= tol && Math.abs(d) < bestDist) {
      bestDist = Math.abs(d);
      best = { delta: d, at: c };
    }
  }
  return best;
}

function doMove(p: { x: number; y: number }, e: PointerEvent) {
  const d = drag!;
  let dx = p.x - d.start.x, dy = p.y - d.start.y;
  if (e.shiftKey) {
    // Shift keeps the move horizontal or vertical.
    if (Math.abs(dx) > Math.abs(dy)) dy = 0;
    else dx = 0;
  }
  const els = [...d.orig.values()];
  const guidesX: number[] = [], guidesY: number[] = [];
  if (!e.altKey) {
    const b = ops.bounds(els);
    const c = snapCandidates(new Set(d.orig.keys()));
    const sx = snapValue([b.x1 + dx, (b.x1 + b.x2) / 2 + dx, b.x2 + dx], c.xs);
    const sy = snapValue([b.y1 + dy, (b.y1 + b.y2) / 2 + dy, b.y2 + dy], c.ys);
    dx += sx.delta;
    dy += sy.delta;
    if (sx.at !== null) guidesX.push(sx.at);
    if (sy.at !== null) guidesY.push(sy.at);
  }
  const m = new Map<string, El>();
  for (const [id, o] of d.orig) m.set(id, { ...o, x: Math.round(o.x + dx), y: Math.round(o.y + dy) });
  d.copy = e.ctrlKey;
  applyLive(m);
  showGuides(guidesX, guidesY);
}

function doResize(p: { x: number; y: number }, e: PointerEvent) {
  const d = drag!;
  if (d.orig.size > 1) return resizeMany(p, e);
  const [id, o] = [...d.orig.entries()][0];
  const [sx, sy] = HANDLE_DIR[d.handle!];
  const rot = ((o.rot ?? 0) * Math.PI) / 180;
  const cos = Math.cos(rot), sin = Math.sin(rot);
  const c = { x: o.x + o.w / 2, y: o.y + o.h / 2 };
  const fromCentre = e.ctrlKey;
  // The pointer in the shape's own (unrotated) frame, relative to its centre.
  const vx = p.x - c.x, vy = p.y - c.y;
  const lx = vx * cos + vy * sin, ly = -vx * sin + vy * cos;
  let w = sx ? Math.max(4, fromCentre ? 2 * sx * lx : sx * lx + o.w / 2) : o.w;
  let hh = sy ? Math.max(4, fromCentre ? 2 * sy * ly : sy * ly + o.h / 2) : o.h;
  const keepRatio = (e.shiftKey || (o.type === "image" && !!sx && !!sy)) && o.w > 0 && o.h > 0 && !!sx && !!sy;
  if (keepRatio) {
    const s = Math.max(w / o.w, hh / o.h);
    w = o.w * s;
    hh = o.h * s;
  }
  // Snap the dragged edges of unrotated shapes to the slide and other shapes.
  const guidesX: number[] = [], guidesY: number[] = [];
  if (!o.rot && !e.altKey && !keepRatio && !fromCentre) {
    const cands = snapCandidates(new Set([id]));
    if (sx) {
      const edge = sx > 0 ? o.x + w : o.x + o.w - w;
      const s = snapValue([edge], cands.xs);
      if (s.at !== null) { w += sx * s.delta; guidesX.push(s.at); }
    }
    if (sy) {
      const edge = sy > 0 ? o.y + hh : o.y + o.h - hh;
      const s = snapValue([edge], cands.ys);
      if (s.at !== null) { hh += sy * s.delta; guidesY.push(s.at); }
    }
  }
  const clx = fromCentre ? 0 : (sx * (w - o.w)) / 2;
  const cly = fromCentre ? 0 : (sy * (hh - o.h)) / 2;
  const cx = c.x + clx * cos - cly * sin, cy = c.y + clx * sin + cly * cos;
  const n: El = { ...o, w: Math.round(w), h: Math.round(hh), x: Math.round(cx - w / 2), y: Math.round(cy - hh / 2) };
  if (n.type === "table") scaleTable(n as TableEl, o as TableEl);
  applyLive(new Map([[id, n]]));
  showGuides(guidesX, guidesY);
}

/** Resizes everything selected as if it were one object. */
function resizeMany(p: { x: number; y: number }, e: PointerEvent) {
  const d = drag!;
  const [sx, sy] = HANDLE_DIR[d.handle!];
  const b = ops.bounds([...d.orig.values()]);
  const w = Math.max(1, b.x2 - b.x1), hh = Math.max(1, b.y2 - b.y1);
  let kx = sx ? Math.max(4, w + sx * (p.x - d.start.x)) / w : 1;
  let ky = sy ? Math.max(4, hh + sy * (p.y - d.start.y)) / hh : 1;
  // Corners keep the proportions, so pictures and text boxes don't get stretched. Shift frees them.
  if (sx && sy && !e.shiftKey) kx = ky = Math.max(kx, ky);
  const ax = sx < 0 ? b.x2 : b.x1, ay = sy < 0 ? b.y2 : b.y1;
  const m = new Map<string, El>();
  for (const [id, o] of d.orig) {
    const n: El = { ...o, x: Math.round(ax + (o.x - ax) * kx), y: Math.round(ay + (o.y - ay) * ky), w: Math.round(o.w * kx), h: Math.round(o.h * ky) };
    if (n.type === "table") scaleTable(n, o as TableEl);
    m.set(id, n);
  }
  applyLive(m);
}

function scaleTable(n: TableEl, o: TableEl) {
  const total = o.colW.reduce((a, b) => a + b, 0) || 1;
  n.colW = o.colW.map((c) => (c / total) * n.w);
}

function doRotate(p: { x: number; y: number }, e: PointerEvent) {
  const d = drag!;
  const [id, o] = [...d.orig.entries()][0];
  const many = d.orig.size > 1;
  const b = ops.bounds([...d.orig.values()]);
  const c = { x: (b.x1 + b.x2) / 2, y: (b.y1 + b.y2) / 2 };
  let deg = (Math.atan2(p.y - c.y, p.x - c.x) * 180) / Math.PI + 90;
  deg = ((deg % 360) + 360) % 360;
  if (e.shiftKey) deg = Math.round(deg / 15) * 15;
  else for (const s of [0, 90, 180, 270, 360]) if (Math.abs(deg - s) < 3) deg = s % 360;
  if (many) applyLive(new Map([...d.orig].map(([k, v]) => [k, { ...v, ...ops.turned(v, c, Math.round(deg)) }])));
  else applyLive(new Map([[id, { ...o, rot: Math.round(deg) % 360 || undefined }]]));
}

function doEnd(p: { x: number; y: number }, e: PointerEvent) {
  const d = drag!;
  const [id, o] = [...d.orig.entries()][0];
  let [p1, p2] = lineEnds(o);
  const fixed = d.end === 1 ? p2 : p1;
  let q = { ...p };
  if (e.shiftKey) {
    const ang = Math.atan2(q.y - fixed.y, q.x - fixed.x);
    const snapA = Math.round(ang / (Math.PI / 4)) * (Math.PI / 4);
    const len = Math.hypot(q.x - fixed.x, q.y - fixed.y);
    q = { x: fixed.x + Math.cos(snapA) * len, y: fixed.y + Math.sin(snapA) * len };
  } else if (!e.altKey) {
    const c = snapCandidates(new Set([id]));
    q.x += snapValue([q.x], c.xs).delta;
    q.y += snapValue([q.y], c.ys).delta;
  }
  if (d.end === 1) p1 = q;
  else p2 = q;
  applyLive(new Map([[id, lineFromPoints(o, p1, p2)]]));
}

function lineFromPoints(o: El, p1: { x: number; y: number }, p2: { x: number; y: number }): El {
  return {
    ...o, rot: undefined,
    x: Math.round(Math.min(p1.x, p2.x)), y: Math.round(Math.min(p1.y, p2.y)),
    w: Math.round(Math.abs(p2.x - p1.x)), h: Math.round(Math.abs(p2.y - p1.y)),
    flipH: p1.x > p2.x || undefined, flipV: p1.y > p2.y || undefined,
  };
}

function doMarquee(p: { x: number; y: number }) {
  const d = drag!;
  const z = S.zoomNow;
  const x1 = Math.min(d.start.x, p.x), y1 = Math.min(d.start.y, p.y), x2 = Math.max(d.start.x, p.x), y2 = Math.max(d.start.y, p.y);
  let m = layer.querySelector<HTMLElement>(".marquee");
  if (!m) {
    m = h("div", { class: "marquee" });
    layer.append(m);
  }
  Object.assign(m.style, { left: `${x1 * z}px`, top: `${y1 * z}px`, width: `${(x2 - x1) * z}px`, height: `${(y2 - y1) * z}px` });
  const inside = (e: El) => e.x >= x1 && e.y >= y1 && e.x + e.w <= x2 && e.y + e.h <= y2;
  S.sel = stackUnits(curSlide().els).filter((u) => u.every(inside)).flat().map((e) => e.id);
  drawSelection();
  layer.append(m);
}

function doDraw(p: { x: number; y: number }, e: PointerEvent) {
  const d = drag!;
  const z = S.zoomNow;
  let g = layer.querySelector<HTMLElement>(".draw-ghost");
  if (!g) {
    g = h("div", { class: "draw-ghost" });
    layer.append(g);
  }
  const line = S.insert?.kind === "shape" && (S.insert.shape === "line" || S.insert.shape === "arrow");
  if (line) {
    const len = Math.hypot(p.x - d.start.x, p.y - d.start.y) * z;
    const ang = Math.atan2(p.y - d.start.y, p.x - d.start.x);
    Object.assign(g.style, { left: `${d.start.x * z}px`, top: `${d.start.y * z}px`, width: `${len}px`, height: "0px", transform: `rotate(${ang}rad)`, transformOrigin: "0 0" });
    return;
  }
  let w = p.x - d.start.x, hh = p.y - d.start.y;
  if (e.shiftKey) {
    const m = Math.max(Math.abs(w), Math.abs(hh));
    w = Math.sign(w || 1) * m;
    hh = Math.sign(hh || 1) * m;
  }
  Object.assign(g.style, { left: `${Math.min(d.start.x, d.start.x + w) * z}px`, top: `${Math.min(d.start.y, d.start.y + hh) * z}px`, width: `${Math.abs(w) * z}px`, height: `${Math.abs(hh) * z}px` });
}

function finishDraw(d: Drag, p: { x: number; y: number }, e: PointerEvent) {
  const ins = S.insert;
  S.insert = null;
  if (!ins) return;
  let el: El;
  if (ins.kind === "text") {
    const w = d.moved ? Math.max(40, Math.abs(p.x - d.start.x)) : 360;
    el = ops.makeTextBox(Math.round(Math.min(d.start.x, p.x)), Math.round(Math.min(d.start.y, p.y)), Math.round(w), 46);
  } else if (ins.shape === "line" || ins.shape === "arrow") {
    let q = d.moved ? p : { x: d.start.x + 200, y: d.start.y };
    if (e.shiftKey && d.moved) {
      const ang = Math.round(Math.atan2(q.y - d.start.y, q.x - d.start.x) / (Math.PI / 4)) * (Math.PI / 4);
      const len = Math.hypot(q.x - d.start.x, q.y - d.start.y);
      q = { x: d.start.x + Math.cos(ang) * len, y: d.start.y + Math.sin(ang) * len };
    }
    el = lineFromPoints(ops.makeShape(ins.shape, 0, 0, 0, 0), d.start, q);
  } else {
    let w = p.x - d.start.x, hh = p.y - d.start.y;
    if (!d.moved) { w = 160; hh = 160; }
    if (e.shiftKey) {
      const m = Math.max(Math.abs(w), Math.abs(hh));
      w = Math.sign(w || 1) * m;
      hh = Math.sign(hh || 1) * m;
    }
    el = ops.makeShape(ins.shape, Math.round(Math.min(d.start.x, d.start.x + w)), Math.round(Math.min(d.start.y, d.start.y + hh)), Math.max(8, Math.round(Math.abs(w))), Math.max(8, Math.round(Math.abs(hh))));
  }
  ops.addEls([el]);
  if (ins.kind === "text") setTimeout(() => text.startEdit(el.id), 0);
  canvasHooks.afterInsert();
}

function commitDrag(d: Drag, _p: { x: number; y: number }, _e: PointerEvent) {
  const m = pending;
  pending = new Map();
  if (!m.size) return;
  const label = d.kind === "move" ? (d.copy ? "Duplicate" : "Move") : d.kind === "rotate" ? "Rotate" : "Resize";
  if (d.kind === "move" && d.copy) {
    // Ctrl+drag leaves the originals and drops copies.
    const copies = freshIds([...m.values()].map((el) => {
      const c = clone(el);
      delete c.ph;
      return c;
    }));
    ops.renumberAnims(copies);
    ops.addEls(copies);
    return;
  }
  ops.tx(label, () => {
    const slide = curSlide();
    // Only the geometry changes; text edited meanwhile is kept.
    for (const e of slide.els) {
      const n = m.get(e.id);
      if (!n) continue;
      e.x = n.x; e.y = n.y; e.w = n.w; e.h = n.h;
      e.rot = n.rot;
      e.flipH = n.flipH;
      e.flipV = n.flipV;
      if (e.type === "table") e.colW = (n as TableEl).colW;
      for (const k of ["rot", "flipH", "flipV"] as const) if (e[k] === undefined) delete e[k];
    }
  });
  if (d.kind === "resize") ops.refit();
}

// ---------- double-click, tables and menus ----------

function onDblClick(e: MouseEvent) {
  const t = e.target as HTMLElement;
  if (S.editing && t.closest('[contenteditable="true"]')) return;
  const id = t.closest<HTMLElement>(".slide .el[data-id]")?.dataset.id;
  if (!id) return;
  const el = elById(id);
  if (!el) return;
  if (hasText(el)) text.startEdit(id, { x: e.clientX, y: e.clientY, word: true });
  else if (el.type === "chart") canvasHooks.editChart(el);
  else if (el.type === "table") {
    const td = t.closest("td");
    if (td) editCell(el, td);
  }
}

function onContextMenu(e: MouseEvent) {
  const t = e.target as HTMLElement;
  if (S.editing && t.closest('[contenteditable="true"]')) return;
  e.preventDefault();
  // Press and hold: the finger is still down, and lifting it shouldn't count as a tap.
  if (drag?.moved) return;
  drag = null;
  const id = t.closest<HTMLElement>(".slide .el[data-id]")?.dataset.id;
  if (id && !S.sel.includes(id)) {
    S.sel = pick(id);
    S.refresh();
  }
  canvasHooks.contextMenu(e, id ? elById(id) ?? null : null);
}

let cellEdit: { el: TableEl; r: number; c: number; td: HTMLElement } | null = null;

export function editCell(el: TableEl, td: HTMLElement, selectAll = false) {
  if (cellEdit) commitCell();
  const r = +(td.dataset.r ?? 0), c = +(td.dataset.c ?? 0);
  cellEdit = { el, r, c, td };
  S.editing = el.id;
  S.sel = [el.id];
  td.contentEditable = "plaintext-only";
  td.spellcheck = S.settings.spellcheck;
  td.classList.add("cell-editing");
  td.focus();
  const range = document.createRange();
  range.selectNodeContents(td);
  if (!selectAll) range.collapse(false);
  getSelection()?.removeAllRanges();
  getSelection()?.addRange(range);
  td.addEventListener("keydown", cellKey);
  td.addEventListener("blur", onCellBlur);
  drawSelection();
}

function onCellBlur() {
  setTimeout(() => {
    if (cellEdit && document.activeElement !== cellEdit.td) commitCell();
  }, 0);
}

function cellKey(e: KeyboardEvent) {
  if (!cellEdit) return;
  e.stopPropagation();
  if (e.key === "Escape") {
    e.preventDefault();
    commitCell();
    return;
  }
  if (e.key === "Tab") {
    e.preventDefault();
    const { el, r, c } = cellEdit;
    const cols = el.rows[0].length;
    let nr = r, nc = c + (e.shiftKey ? -1 : 1);
    if (nc >= cols) { nc = 0; nr++; }
    if (nc < 0) { nc = cols - 1; nr--; }
    const id = el.id;
    if (nr >= el.rows.length) {
      commitCell();
      ops.tx("Insert Row", () => {
        const t = curSlide().els.find((x) => x.id === id) as TableEl;
        t.rows.push(t.rows[0].map(() => ({ text: "" })));
        t.h += 40;
      });
    } else commitCell();
    if (nr < 0) return;
    setTimeout(() => {
      const t = curSlide().els.find((x) => x.id === id) as TableEl | undefined;
      const td = domOf(id)?.querySelector<HTMLElement>(`td[data-r="${nr}"][data-c="${nc}"]`);
      if (t && td) editCell(t, td, true);
    }, 0);
  }
}

export function commitCell() {
  if (!cellEdit) return;
  const { el, r, c, td } = cellEdit;
  cellEdit = null;
  td.removeEventListener("keydown", cellKey);
  td.removeEventListener("blur", onCellBlur);
  td.contentEditable = "false";
  td.classList.remove("cell-editing");
  S.editing = null;
  const value = td.innerText.replace(/\n$/, "");
  const cur = el.rows[r]?.[c];
  if (cur && cur.text !== value) {
    ops.tx("Edit Table", () => {
      const t = curSlide().els.find((x) => x.id === el.id) as TableEl | undefined;
      if (t?.rows[r]?.[c]) t.rows[r][c].text = value;
    });
    // The table grows with its text.
    const rendered = domOf(el.id)?.querySelector("table");
    if (rendered) {
      const hNeed = Math.round(rendered.getBoundingClientRect().height / S.zoomNow);
      if (Math.abs(hNeed - el.h) > 2) ops.tx("Edit Table", () => {
        const t = curSlide().els.find((x) => x.id === el.id);
        if (t) t.h = hNeed;
      });
    }
  } else S.refresh();
}

export function isCellEditing() {
  return !!cellEdit;
}

text.setOtherCommit(() => commitCell());

// ---------- measuring text for autofit ----------

let measureHost: HTMLElement | null = null;

function measure(el: El, slide: Slide): { fit?: number; h?: number } {
  if (el.type !== "text") return {};
  if (!measureHost) {
    measureHost = h("div", { class: "measure-host", "aria-hidden": "true" });
    document.body.append(measureHost);
  }
  const holder = renderSlide({ ...slide, els: [] }, S.pres, { mode: "print" });
  const probe = el.ph ? { ...el, text: { ...el.text, fit: undefined } } : { ...el, h: 10 };
  const node = renderEl(probe as El, slide, S.pres, { mode: "show" });
  if (!node) return {};
  holder.append(node);
  measureHost.innerHTML = "";
  measureHost.append(holder);
  const inner = node.querySelector<HTMLElement>(".tb-inner");
  if (!inner) return {};
  if (el.ph) return { fit: text.measureFit(inner, node) };
  const tb = inner.parentElement as HTMLElement;
  const need = Math.ceil(inner.scrollHeight + parseFloat(tb.style.paddingTop || "0") + parseFloat(tb.style.paddingBottom || "0"));
  return { h: Math.max(20, need) };
}
