// The slides pane (thumbnails down the left), the slide sorter, the outline view and the notes pane.
import { isAnimated, textOf, type Para, type Slide, type TextEl } from "../model";
import { scaledSlide } from "../render";
import { S } from "../state";
import * as ops from "../ops";
import * as clip from "../clipboard";
import { run } from "../commands";
import { h, icon, onPhone, popupMenu } from "./dom";
import { layoutMenu } from "../dialogs";

// ---------- thumbnails ----------

const cache = new Map<string, { sig: string; node: HTMLElement }>();

function signature(s: Slide, n: number, width: number): string {
  // Pictures are megabytes of text, so a sample of each stands in for the whole.
  const body = JSON.stringify(s, (_k, v) => (typeof v === "string" && v.length > 4000 ? `${v.length}:${v.slice(v.length >> 1, (v.length >> 1) + 60)}${v.slice(-60)}` : v));
  return `${width}|${n}|${ops.structureVersion}|${body}`;
}

/** A thumbnail, reused while the slide hasn't changed. */
function thumb(s: Slide, i: number, width: number): HTMLElement {
  const key = `${s.id}@${width}`;
  const sig = signature(s, i + 1, width);
  const hit = cache.get(key);
  if (hit && hit.sig === sig) return hit.node;
  const node = scaledSlide(s, S.pres, width, { mode: "thumb", number: i + 1 });
  cache.set(key, { sig, node });
  return node;
}

function tidyCache() {
  const ids = new Set(S.pres.slides.map((s) => s.id));
  for (const k of cache.keys()) if (!ids.has(k.split("@")[0])) cache.delete(k);
}

// ---------- selection shared by the pane and the sorter ----------

function clickSlide(i: number, ev: MouseEvent) {
  if (ev.shiftKey) {
    const a = Math.min(S.cur, i), b = Math.max(S.cur, i);
    S.slideSel = Array.from({ length: b - a + 1 }, (_, k) => a + k);
    ops.goToSlide(i, { keepSel: true });
  } else if (ev.ctrlKey || ev.metaKey) {
    const set = new Set(S.slideSel.length ? S.slideSel : [S.cur]);
    if (set.has(i) && set.size > 1) set.delete(i);
    else set.add(i);
    S.slideSel = [...set].sort((a, b) => a - b);
    ops.goToSlide(set.has(i) ? i : S.slideSel[0], { keepSel: true });
  } else if (!S.slideSel.includes(i) || ev.button === 0) {
    ops.goToSlide(i);
  }
}

function slideMenu(anchor: HTMLElement | MouseEvent, i: number | null) {
  const target = anchor instanceof MouseEvent ? pointAnchor(anchor) : anchor;
  if (i !== null && !S.slideSel.includes(i)) ops.goToSlide(i);
  const hidden = i !== null && S.pres.slides[i]?.hidden;
  popupMenu(target, [
    { label: "Cut", icon: "Scissors", hint: "Ctrl+X", run: () => { clip.setArea("slides"); clip.cut(); } },
    { label: "Copy", icon: "Copy", hint: "Ctrl+C", run: () => { clip.setArea("slides"); clip.copy(); } },
    { label: "Paste", icon: "ClipboardPaste", hint: "Ctrl+V", run: () => { clip.setArea("slides"); clip.pasteFromButton(); } },
    "sep",
    { label: "New Slide", icon: "SquarePlus", hint: "Ctrl+M", run: () => run("slide.new") },
    { label: "Duplicate Slide", icon: "Copy", run: () => run("slide.duplicate") },
    { label: "Delete Slide", icon: "Trash2", run: () => run("slide.delete") },
    "sep",
    { label: "Layout", icon: "LayoutTemplate", run: () => layoutMenu(target, (l) => ops.setLayout(l)) },
    { label: "Reset Slide", icon: "RotateCcw", run: () => run("slide.reset") },
    { label: "Format Background…", icon: "PaintBucket", run: () => run("slide.background") },
    { label: hidden ? "Show Slide" : "Hide Slide", icon: hidden ? "Eye" : "EyeOff", run: () => run("slide.hide") },
    "sep",
    { label: "Move Up", icon: "ArrowUp", run: () => run("slide.up") },
    { label: "Move Down", icon: "ArrowDown", run: () => run("slide.down") },
  ]);
}

/** A zero-size element at the mouse, for menus opened with a right click. */
function pointAnchor(ev: MouseEvent): HTMLElement {
  document.querySelectorAll(".menu-anchor").forEach((a) => a.remove());
  const a = h("div", { class: "menu-anchor", style: `position:fixed;left:${ev.clientX}px;top:${ev.clientY}px;width:1px;height:1px` });
  document.body.append(a);
  setTimeout(() => a.remove(), 30000);
  return a;
}

/** Drag-and-drop reordering for a list of slide tiles. */
function makeDraggable(tile: HTMLElement, i: number, list: HTMLElement, vertical: boolean) {
  // Dragging needs a mouse; on a phone, press and hold a slide for Move Up and Move Down.
  if (onPhone()) return;
  tile.draggable = true;
  tile.addEventListener("dragstart", (e) => {
    if (!S.slideSel.includes(i)) ops.goToSlide(i);
    e.dataTransfer!.effectAllowed = "move";
    e.dataTransfer!.setData("text/x-asd-slide", String(i));
    list.classList.add("dragging");
  });
  tile.addEventListener("dragend", () => {
    list.classList.remove("dragging");
    list.querySelectorAll(".drop-before, .drop-after").forEach((x) => x.classList.remove("drop-before", "drop-after"));
  });
  tile.addEventListener("dragover", (e) => {
    if (!e.dataTransfer?.types.includes("text/x-asd-slide")) return;
    e.preventDefault();
    const r = tile.getBoundingClientRect();
    const after = vertical ? e.clientY > r.top + r.height / 2 : e.clientX > r.left + r.width / 2;
    list.querySelectorAll(".drop-before, .drop-after").forEach((x) => x.classList.remove("drop-before", "drop-after"));
    tile.classList.add(after ? "drop-after" : "drop-before");
  });
  tile.addEventListener("drop", (e) => {
    if (!e.dataTransfer?.types.includes("text/x-asd-slide")) return;
    e.preventDefault();
    const after = tile.classList.contains("drop-after");
    tile.classList.remove("drop-before", "drop-after");
    ops.moveSlides(after ? i + 1 : i);
  });
}

function badges(s: Slide): HTMLElement {
  const b = h("div", { class: "thumb-badges" });
  if (s.transition && s.transition.type !== "none") b.append(h("span", { title: "Has a transition" }, icon("Sparkle", 11)));
  if (s.els.some(isAnimated)) b.append(h("span", { title: "Has animations" }, icon("Star", 11)));
  if (s.notes) b.append(h("span", { title: "Has speaker notes" }, icon("StickyNote", 11)));
  return b;
}

// ---------- slides pane ----------

let pane: HTMLElement;
let list: HTMLElement;

export function buildSlidesPane(): HTMLElement {
  list = h("div", { class: "thumb-list", role: "listbox", "aria-label": "Slides", tabindex: "0" });
  pane = h("aside", { class: "slides-pane" }, list);
  list.addEventListener("focus", () => clip.setArea("slides"));
  list.addEventListener("blur", () => clip.setArea("canvas"));
  list.addEventListener("keydown", (e) => {
    const n = S.pres.slides.length;
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.key === "ArrowDown" || e.key === "ArrowRight") ops.goToSlide(Math.min(n - 1, S.cur + 1));
    else if (e.key === "ArrowUp" || e.key === "ArrowLeft") ops.goToSlide(Math.max(0, S.cur - 1));
    else if (e.key === "Home") ops.goToSlide(0);
    else if (e.key === "End") ops.goToSlide(n - 1);
    else if (e.key === "Delete" || e.key === "Backspace") run("slide.delete");
    else if (e.key === "Enter") run("slide.new");
    else return;
    e.preventDefault();
    e.stopPropagation();
  });
  list.addEventListener("contextmenu", (e) => {
    if ((e.target as HTMLElement).closest(".thumb")) return;
    e.preventDefault();
    slideMenu(e, null);
  });
  list.addEventListener("dblclick", (e) => {
    if (!(e.target as HTMLElement).closest(".thumb")) run("slide.new");
  });
  return pane;
}

function tileFor(s: Slide, i: number, width: number, vertical: boolean, container: HTMLElement, cls: string): HTMLElement {
  const selected = S.slideSel.includes(i) || i === S.cur;
  const tile = h("div", { class: `${cls}${i === S.cur ? " current" : ""}${selected ? " selected" : ""}${s.hidden ? " hidden-slide" : ""}`, role: "option", "aria-selected": String(selected), "data-index": String(i) },
    h("div", { class: "thumb-num" }, String(i + 1), badges(s)),
    h("div", { class: "thumb-box" }, thumb(s, i, width)));
  tile.addEventListener("mousedown", (e) => {
    if (e.button === 2 && S.slideSel.includes(i)) return;
    clickSlide(i, e);
    (container.closest("[tabindex]") as HTMLElement | null)?.focus({ preventScroll: true });
  });
  tile.addEventListener("contextmenu", (e) => {
    e.preventDefault();
    slideMenu(e, i);
  });
  makeDraggable(tile, i, container, vertical);
  return tile;
}

export function updateSlidesPane() {
  if (!list) return;
  tidyCache();
  // On a phone held upright the slides are a strip along the bottom.
  const strip = getComputedStyle(list).display === "flex";
  const width = strip ? 104 : Math.max(76, Math.min(260, (pane.clientWidth || 200) - 44));
  const tiles = S.pres.slides.map((s, i) => tileFor(s, i, width, true, list, "thumb"));
  list.replaceChildren(...tiles);
  tiles[S.cur]?.scrollIntoView({ block: "nearest" });
}

// ---------- slide sorter ----------

let sorter: HTMLElement;

export function buildSorter(): HTMLElement {
  sorter = h("div", { class: "sorter", tabindex: "0", "aria-label": "Slide sorter" });
  sorter.addEventListener("focus", () => clip.setArea("slides"));
  sorter.addEventListener("blur", () => clip.setArea("canvas"));
  sorter.addEventListener("keydown", (e) => {
    const n = S.pres.slides.length;
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    const perRow = Math.max(1, Math.floor(sorter.clientWidth / 284));
    if (e.key === "ArrowRight") ops.goToSlide(Math.min(n - 1, S.cur + 1));
    else if (e.key === "ArrowLeft") ops.goToSlide(Math.max(0, S.cur - 1));
    else if (e.key === "ArrowDown") ops.goToSlide(Math.min(n - 1, S.cur + perRow));
    else if (e.key === "ArrowUp") ops.goToSlide(Math.max(0, S.cur - perRow));
    else if (e.key === "Delete" || e.key === "Backspace") run("slide.delete");
    else if (e.key === "Enter") return run("view.normal");
    else return;
    e.preventDefault();
    e.stopPropagation();
  });
  sorter.addEventListener("dblclick", (e) => {
    if ((e.target as HTMLElement).closest(".sorter-tile")) run("view.normal");
  });
  return sorter;
}

export function updateSorter() {
  if (!sorter || S.view !== "sorter") return;
  tidyCache();
  const tiles = S.pres.slides.map((s, i) => {
    const t = tileFor(s, i, 240, false, sorter, "sorter-tile");
    const tr = s.transition?.advanceAfter;
    if (tr) t.append(h("div", { class: "sorter-time muted small" }, `${tr}s`));
    return t;
  });
  sorter.replaceChildren(...tiles);
  tiles[S.cur]?.scrollIntoView({ block: "nearest" });
}

// ---------- outline view ----------

let outline: HTMLElement;
let outlineBusy = false;

function titleEl(s: Slide): TextEl | undefined {
  return s.els.find((e) => e.ph === "title" || e.ph === "ctrTitle") as TextEl | undefined;
}

function bodyEl(s: Slide): TextEl | undefined {
  return s.els.find((e) => e.ph === "body" || e.ph === "subTitle") as TextEl | undefined;
}

function bodyLines(el: TextEl | undefined): string {
  if (!el) return "";
  return el.text.paras.map((p) => "\t".repeat(p.level ?? 0) + p.runs.map((r) => r.text).join("")).join("\n");
}

export function buildOutline(): HTMLElement {
  outline = h("div", { class: "outline", "aria-label": "Outline" });
  return outline;
}

export function updateOutline() {
  if (!outline || S.view !== "outline" || outlineBusy) return;
  if (outline.contains(document.activeElement)) return;
  const rows = S.pres.slides.map((s, i) => {
    const t = titleEl(s), b = bodyEl(s);
    const title = h("input", { class: "outline-title", value: t ? textOf(t.text).replace(/\n/g, " ") : "", placeholder: t ? "Title" : "(no title on this layout)", disabled: !t }) as HTMLInputElement;
    const body = h("textarea", { class: "outline-body", rows: Math.max(1, bodyLines(b).split("\n").length), placeholder: b ? "Text (Tab to indent)" : "", disabled: !b }) as HTMLTextAreaElement;
    body.value = bodyLines(b);
    const commit = () => {
      outlineBusy = true;
      ops.tx("Outline", () => {
        const slide = S.pres.slides[i];
        const te = titleEl(slide), be = bodyEl(slide);
        if (te && textOf(te.text) !== title.value) te.text = { ...te.text, paras: [{ ...(te.text.paras[0] ?? {}), runs: title.value ? [{ ...(te.text.paras[0]?.runs[0] ?? {}), text: title.value }] : [] }] };
        if (be && bodyLines(be) !== body.value) {
          const old = be.text.paras;
          be.text = { ...be.text, paras: body.value.split("\n").map((line, k): Para => {
            const m = /^(\t*)(.*)$/.exec(line)!;
            const prev = old[k];
            return { ...(prev ?? {}), level: m[1].length || undefined, runs: m[2] ? [{ ...(prev?.runs[0] ?? {}), text: m[2] }] : [] };
          }) };
        }
      }, { structure: true });
      ops.refit();
      outlineBusy = false;
    };
    title.addEventListener("change", commit);
    title.addEventListener("focus", () => ops.goToSlide(i));
    title.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Enter") body.focus();
    });
    body.addEventListener("focus", () => ops.goToSlide(i));
    body.addEventListener("change", commit);
    body.addEventListener("input", () => (body.rows = Math.max(1, body.value.split("\n").length)));
    body.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Tab") {
        e.preventDefault();
        const start = body.value.lastIndexOf("\n", body.selectionStart - 1) + 1;
        const pos = body.selectionStart;
        if (e.shiftKey) {
          if (body.value[start] === "\t") {
            body.value = body.value.slice(0, start) + body.value.slice(start + 1);
            body.selectionStart = body.selectionEnd = Math.max(start, pos - 1);
          }
        } else {
          body.value = body.value.slice(0, start) + "\t" + body.value.slice(start);
          body.selectionStart = body.selectionEnd = pos + 1;
        }
      }
    });
    return h("div", { class: `outline-slide${i === S.cur ? " current" : ""}${s.hidden ? " hidden-slide" : ""}` },
      h("div", { class: "outline-num" }, String(i + 1), icon("RectangleHorizontal", 14)),
      h("div", { class: "outline-text" }, title, body));
  });
  outline.replaceChildren(...rows, h("button", { class: "btn outline-add", onclick: () => run("slide.new") }, icon("Plus", 14), " New slide"));
}

// ---------- notes ----------

let notes: HTMLTextAreaElement;
let notesTimer: number | undefined;
let notesFor = "";

export function buildNotesPane(): HTMLElement {
  notes = h("textarea", { class: "notes-input", placeholder: `${onPhone() ? "Tap" : "Click"} to add notes`, "aria-label": "Speaker notes", spellcheck: true }) as HTMLTextAreaElement;
  const save = () => {
    clearTimeout(notesTimer);
    const i = S.pres.slides.findIndex((s) => s.id === notesFor);
    if (i < 0) return;
    if (S.pres.slides[i].notes !== notes.value) {
      const cur = S.cur;
      S.cur = i;
      ops.setNotes(notes.value);
      S.cur = cur;
    }
  };
  notes.addEventListener("input", () => {
    clearTimeout(notesTimer);
    notesTimer = window.setTimeout(save, 600);
  });
  notes.addEventListener("blur", save);
  notes.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Escape") notes.blur();
  });
  const grip = h("div", { class: "notes-grip", title: "Drag to resize the notes" });
  const wrap = h("div", { class: "notes-pane" }, grip, notes);
  grip.addEventListener("pointerdown", (e) => {
    const startY = e.clientY, startH = wrap.offsetHeight;
    grip.setPointerCapture(e.pointerId);
    const move = (ev: PointerEvent) => (wrap.style.height = `${Math.max(48, Math.min(window.innerHeight * 0.6, startH - (ev.clientY - startY)))}px`);
    const up = () => {
      grip.removeEventListener("pointermove", move);
      grip.removeEventListener("pointerup", up);
    };
    grip.addEventListener("pointermove", move);
    grip.addEventListener("pointerup", up);
  });
  return wrap;
}

export function updateNotes() {
  if (!notes) return;
  const s = S.pres.slides[S.cur];
  if (!s) return;
  if (document.activeElement === notes && notesFor === s.id) return;
  notesFor = s.id;
  if (notes.value !== s.notes) notes.value = s.notes;
}
