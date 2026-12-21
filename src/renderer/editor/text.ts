// Editing text in place: the box becomes editable, and its HTML is read back into
// paragraphs and runs when editing ends.
import { PT, hasText, normaliseRuns, rgbToHex, type El, type HAlign, type Para, type Run, type ShapeEl, type TextBody, type TextEl } from "../model";
import { S, curSlide } from "../state";
import { bulletFor, paraEl, ptFromCss, px, textBlock } from "../render";
import { phStyle } from "../layouts";
import * as ops from "../ops";

let editing: { el: TextEl | ShapeEl; inner: HTMLElement; box: HTMLElement; original: string; autoGrow: boolean } | null = null;

export const textHooks = {
  /** Where the editor's live box for an element is. */
  findBox: (_id: string): HTMLElement | null => null,
  /** The canvas redraws the selection outline. */
  layout: () => {},
};

export function isEditing() {
  return !!editing;
}

export function editingInner(): HTMLElement | null {
  return editing?.inner ?? null;
}

export function hasTypedChanges() {
  return !!editing && editing.inner.innerHTML !== editing.original;
}

/** Starts editing the text of an element. */
export function startEdit(id: string, opts: { x?: number; y?: number; selectAll?: boolean; type?: string; word?: boolean } = {}) {
  if (editing) commitEdit();
  const slide = curSlide();
  const el = slide.els.find((e) => e.id === id);
  if (!el || !hasText(el)) return false;
  const box = textHooks.findBox(id);
  if (!box) return false;
  const body: TextBody = (el as TextEl).text ?? { paras: [{ runs: [] }] };
  if (el.type === "shape" && !el.text) el.text = body;
  // Rebuild the box's text without the prompt and make it editable.
  const holder = box.querySelector(".shape-text") ?? box.querySelector(".tframe") ?? box;
  holder.querySelectorAll(".tb, .ph-insert, .ph-prompt").forEach((n) => n.remove());
  box.classList.remove("is-empty-ph");
  holder.classList.remove("ph-pic");
  const content: TextBody = body.paras.length ? body : { ...body, paras: [{ runs: [] }] };
  const tb = textBlock(el, slide, S.pres, content, false);
  holder.append(tb);
  const inner = tb.querySelector(".tb-inner") as HTMLElement;
  inner.contentEditable = "true";
  inner.spellcheck = S.settings.spellcheck;
  inner.lang = "en-GB";
  box.classList.add("editing");
  editing = { el: el as TextEl, inner, box, original: inner.innerHTML, autoGrow: el.type === "text" && !el.ph };
  S.editing = id;
  S.sel = [id];
  inner.addEventListener("input", onInput);
  inner.addEventListener("keydown", onKey);
  inner.addEventListener("paste", onPaste);
  document.execCommand("styleWithCSS", false, "true");
  inner.focus({ preventScroll: true });
  const sel = getSelection()!;
  if (opts.selectAll) {
    const r = document.createRange();
    r.selectNodeContents(inner);
    sel.removeAllRanges();
    sel.addRange(r);
  } else if (opts.x !== undefined && opts.y !== undefined) {
    const pos = document.caretPositionFromPoint?.(opts.x, opts.y);
    const r = document.createRange();
    if (pos && inner.contains(pos.offsetNode)) {
      r.setStart(pos.offsetNode, pos.offset);
      r.collapse(true);
    } else {
      r.selectNodeContents(inner);
      r.collapse(false);
    }
    sel.removeAllRanges();
    sel.addRange(r);
    if (opts.word) (sel as Selection & { modify?: (a: string, d: string, g: string) => void }).modify?.("move", "backward", "word"), (sel as Selection & { modify?: (a: string, d: string, g: string) => void }).modify?.("extend", "forward", "word");
  } else {
    const r = document.createRange();
    r.selectNodeContents(inner);
    r.collapse(false);
    sel.removeAllRanges();
    sel.addRange(r);
  }
  if (opts.type) {
    if (!opts.selectAll) {
      const r = document.createRange();
      r.selectNodeContents(inner);
      sel.removeAllRanges();
      sel.addRange(r);
    }
    document.execCommand("insertText", false, opts.type);
  }
  S.refresh();
  return true;
}

function onInput() {
  if (!editing) return;
  renumber(editing.inner);
  // Chrome sometimes leaves a bare text node or <br> directly in the box; wrap it in a paragraph.
  for (const n of [...editing.inner.childNodes]) {
    if (n.nodeType === 3 || (n.nodeType === 1 && !(n as HTMLElement).classList.contains("para") && (n as HTMLElement).tagName !== "DIV")) {
      const p = document.createElement("div");
      p.className = "para";
      n.replaceWith(p);
      p.append(n);
      const r = document.createRange();
      r.selectNodeContents(p);
      r.collapse(false);
      getSelection()?.removeAllRanges();
      getSelection()?.addRange(r);
    }
  }
  if (editing.autoGrow) grow();
  else liveFit();
  textHooks.layout();
}

/** Text boxes grow taller as you type, like PowerPoint's "resize shape to fit text". */
function grow() {
  if (!editing) return;
  const tb = editing.inner.parentElement as HTMLElement;
  const need = Math.ceil(editing.inner.scrollHeight + parseFloat(tb.style.paddingTop || "0") + parseFloat(tb.style.paddingBottom || "0"));
  if (need > 0) editing.box.style.height = `${need}px`;
}

/** Placeholders shrink their text when it overflows. */
function liveFit() {
  if (!editing || !editing.el.ph || editing.el.text?.noAutofit) return;
  const f = measureFit(editing.inner, editing.box);
  editing.inner.style.setProperty("--fit", String(f));
}

/** The largest text scale (down to 40%) at which the text fits its box. */
export function measureFit(inner: HTMLElement, box: HTMLElement): number {
  const tb = inner.parentElement as HTMLElement;
  const avail = box.clientHeight - parseFloat(tb.style.paddingTop || "0") - parseFloat(tb.style.paddingBottom || "0");
  if (avail <= 0) return 1;
  let f = 1;
  inner.style.setProperty("--fit", "1");
  while (f > 0.4 && inner.scrollHeight > avail + 1) {
    f = Math.round((f - 0.05) * 100) / 100;
    inner.style.setProperty("--fit", String(f));
  }
  return f;
}

function onKey(e: KeyboardEvent) {
  if (!editing) return;
  if (e.key === "Escape") {
    e.preventDefault();
    e.stopPropagation();
    const id = editing.el.id;
    commitEdit();
    S.sel = [id];
    S.refresh();
    return;
  }
  if (e.key === "Tab" && !e.ctrlKey) {
    // Tab and Shift+Tab change the indent level of list paragraphs.
    e.preventDefault();
    e.stopPropagation();
    applyParaInEdit((p) => ({ level: Math.max(0, Math.min(4, (p.level ?? 0) + (e.shiftKey ? -1 : 1))) }));
    return;
  }
  if (e.key === "Enter" && e.shiftKey) {
    // Soft line break becomes a new paragraph without a bullet change.
    e.preventDefault();
    document.execCommand("insertParagraph");
    onInput();
  }
}

function onPaste(e: ClipboardEvent) {
  // Paste as plain text so pasted web pages don't bring their styling.
  const t = e.clipboardData?.getData("text/plain");
  if (t !== undefined && !e.clipboardData?.types.includes("Files")) {
    e.preventDefault();
    const lines = t.replace(/\r\n?/g, "\n").split("\n");
    lines.forEach((l, i) => {
      if (i) document.execCommand("insertParagraph");
      if (l) document.execCommand("insertText", false, l);
    });
  }
}

/** Updates numbering and bullet characters after edits. */
export function renumber(inner: HTMLElement) {
  const nums: number[] = [];
  const chars = ["•", "–", "▪", "»", "•"];
  for (const p of inner.querySelectorAll<HTMLElement>(":scope > .para, :scope > div")) {
    const level = +(p.dataset.level ?? 0);
    const b = p.dataset.bullet;
    if (b === "number") {
      nums[level] = (nums[level] ?? 0) + 1;
      nums.length = level + 1;
      p.dataset.num = `${nums[level]}.`;
    } else if (b === "bullet") {
      nums.length = level;
      p.dataset.char = chars[level % chars.length];
    } else nums.length = 0;
  }
}

let otherCommit: () => void = () => {};
/** Lets the table editor end its cell editing when something else starts. */
export function setOtherCommit(fn: () => void) {
  otherCommit = fn;
}

/** Ends editing and stores the text. */
export function commitEdit() {
  if (!editing) return otherCommit();
  const ed = editing;
  editing = null;
  S.editing = null;
  ed.inner.removeEventListener("input", onInput);
  ed.inner.removeEventListener("keydown", onKey);
  ed.inner.removeEventListener("paste", onPaste);
  ed.inner.contentEditable = "false";
  ed.box.classList.remove("editing");
  getSelection()?.removeAllRanges();
  const changed = ed.inner.innerHTML !== ed.original;
  if (!changed) {
    S.refresh();
    return;
  }
  const paras = domToParas(ed.inner);
  const fit = ed.el.ph && !ed.el.text?.noAutofit ? measureFit(ed.inner, ed.box) : undefined;
  const newH = ed.autoGrow ? Math.max(ed.el.h, Math.round(ed.box.getBoundingClientRect().height / Math.max(0.01, S.zoomNow))) : ed.el.h;
  const id = ed.el.id;
  ops.tx("Typing", () => {
    const el = curSlide().els.find((e) => e.id === id) as TextEl | ShapeEl | undefined;
    if (!el) return;
    const body = el.text ?? { paras: [] };
    body.paras = paras;
    if (fit !== undefined) body.fit = fit >= 1 ? undefined : fit;
    el.text = body;
    if (ed.autoGrow) el.h = newH;
  });
}

// ---------- reading the edited HTML back ----------

function cssColor(v: string): string | undefined {
  if (!v) return undefined;
  if (v.startsWith("#")) return v.toLowerCase();
  const m = /rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/.exec(v);
  if (!m) return undefined;
  if (m[4] !== undefined && +m[4] === 0) return undefined;
  return rgbToHex(+m[1], +m[2], +m[3]);
}

function firstFamily(v: string): string | undefined {
  const f = v.split(",")[0]?.trim().replace(/^["']|["']$/g, "");
  return f || undefined;
}

/** Formatting of a text node from the inline styles and tags between it and its paragraph. */
function runStyle(node: Node, para: HTMLElement): Omit<Run, "text"> {
  const r: Omit<Run, "text"> = {};
  const chain: HTMLElement[] = [];
  for (let n = node.parentElement; n && n !== para && !n.classList.contains("tb-inner"); n = n.parentElement) chain.push(n);
  // Inner elements win, so apply from the outside in.
  for (const e of chain.reverse()) {
    const tag = e.tagName;
    const st = e.style;
    if (tag === "B" || tag === "STRONG") r.b = true;
    if (tag === "I" || tag === "EM") r.i = true;
    if (tag === "U") r.u = true;
    if (tag === "S" || tag === "STRIKE" || tag === "DEL") r.s = true;
    if (tag === "SUP") r.sup = true;
    if (tag === "SUB") r.sub = true;
    if (tag === "A" && (e as HTMLAnchorElement).getAttribute("href")) r.link = (e as HTMLAnchorElement).getAttribute("href")!;
    if (tag === "FONT") {
      const c = e.getAttribute("color");
      if (c) r.color = cssColor(c);
      const f = e.getAttribute("face");
      if (f) r.font = firstFamily(f);
    }
    if (st.fontWeight) r.b = st.fontWeight === "bold" || st.fontWeight === "bolder" || +st.fontWeight >= 600;
    if (st.fontStyle) r.i = st.fontStyle === "italic" || st.fontStyle === "oblique";
    const deco = `${st.textDecoration} ${st.textDecorationLine}`;
    if (/underline/.test(deco)) r.u = true;
    if (/line-through/.test(deco)) r.s = true;
    if (/\bnone\b/.test(st.textDecorationLine)) { r.u = false; r.s = false; }
    if (st.color && !e.classList.contains("link")) r.color = cssColor(st.color);
    if (st.fontSize) {
      const pt = ptFromCss(st.fontSize);
      if (pt && !/\.65/.test(st.fontSize)) r.size = pt;
    }
    if (st.fontFamily) r.font = firstFamily(st.fontFamily);
    if (st.backgroundColor) r.highlight = cssColor(st.backgroundColor);
    if (st.verticalAlign === "super") r.sup = true;
    if (st.verticalAlign === "sub") r.sub = true;
  }
  for (const k of Object.keys(r) as (keyof typeof r)[]) if (r[k] === undefined || r[k] === false) delete r[k];
  return r;
}

function paraProps(p: HTMLElement): Omit<Para, "runs"> {
  const out: Omit<Para, "runs"> = {};
  const level = +(p.dataset.level ?? 0);
  if (level) out.level = level;
  const b = p.dataset.bullet;
  if (b === "bullet" || b === "number") out.bullet = b;
  else if (p.dataset.nobullet) out.bullet = "none";
  const a = p.style.textAlign as HAlign;
  if (a && p.dataset.align !== "default") out.align = a;
  if (p.style.lineHeight) {
    const v = parseFloat(p.style.lineHeight);
    if (v) out.lineSpacing = Math.round((v / 1.16) * 100) / 100;
  }
  return out;
}

/** Converts the editable HTML into paragraphs. */
export function domToParas(inner: HTMLElement): Para[] {
  const paras: Para[] = [];
  const blocks = [...inner.childNodes];
  let loose: Node[] = [];
  const flushLoose = () => {
    if (!loose.length) return;
    const wrap = document.createElement("div");
    loose.forEach((n) => wrap.append(n.cloneNode(true)));
    paras.push(...readBlock(wrap, {}));
    loose = [];
  };
  for (const n of blocks) {
    if (n.nodeType === 1 && ((n as HTMLElement).tagName === "DIV" || (n as HTMLElement).tagName === "P")) {
      flushLoose();
      paras.push(...readBlock(n as HTMLElement, paraProps(n as HTMLElement)));
    } else loose.push(n);
  }
  flushLoose();
  return paras.length ? paras : [{ runs: [] }];
}

function readBlock(block: HTMLElement, props: Omit<Para, "runs">): Para[] {
  const out: Para[] = [];
  let cur: Para = { ...props, runs: [] };
  const walk = (n: Node) => {
    if (n.nodeType === 3) {
      const t = (n.textContent ?? "").replace(/\u200b/g, "");
      if (t) cur.runs.push({ text: t, ...runStyle(n, block) });
      return;
    }
    if (n.nodeType !== 1) return;
    const e = n as HTMLElement;
    if (e.tagName === "BR") {
      // A <br> at the end of a paragraph is just Chrome keeping it open.
      if (e.nextSibling || e.parentElement !== block) {
        out.push(cur);
        cur = { ...props, runs: [] };
      }
      return;
    }
    if (e.tagName === "DIV" || e.tagName === "P") {
      if (cur.runs.length) out.push(cur);
      out.push(...readBlock(e, { ...props, ...paraProps(e) }));
      cur = { ...props, runs: [] };
      return;
    }
    e.childNodes.forEach(walk);
  };
  block.childNodes.forEach(walk);
  out.push(cur);
  for (const p of out) p.runs = normaliseRuns(p.runs);
  return out;
}

// ---------- formatting while editing ----------

function selectedParas(): HTMLElement[] {
  if (!editing) return [];
  const sel = getSelection();
  const all = [...editing.inner.querySelectorAll<HTMLElement>(":scope > div")];
  if (!sel || !sel.rangeCount) return all;
  const r = sel.getRangeAt(0);
  const hit = all.filter((p) => r.intersectsNode(p));
  return hit.length ? hit : all;
}

/** Selects all the text when nothing is selected, so formatting applies to the word or box. */
function ensureRange(): Range | null {
  const sel = getSelection();
  if (!editing || !sel || !sel.rangeCount) return null;
  return sel.getRangeAt(0);
}

export function applyRunInEdit(patch: Partial<Run> | ((r: Run) => Partial<Run>)) {
  if (!editing) return;
  const r = ensureRange();
  if (!r) return;
  editing.inner.focus({ preventScroll: true });
  const cur = currentRunStyle();
  const p = typeof patch === "function" ? patch({ text: "", ...cur }) : patch;
  const cmd = (name: string, value?: string) => document.execCommand(name, false, value);
  document.execCommand("styleWithCSS", false, "true");
  if ("b" in p && !!p.b !== !!cur.b) cmd("bold");
  if ("i" in p && !!p.i !== !!cur.i) cmd("italic");
  if ("u" in p && !!p.u !== !!cur.u) cmd("underline");
  if ("s" in p && !!p.s !== !!cur.s) cmd("strikeThrough");
  if ("sup" in p) cmd("superscript");
  if ("sub" in p) cmd("subscript");
  if (p.color) cmd("foreColor", p.color.startsWith("@") ? themeHex(p.color) : p.color);
  if ("highlight" in p) cmd("hiliteColor", p.highlight ?? "transparent");
  if (p.font) cmd("fontName", p.font);
  if (p.size) setSizeInEdit(p.size);
  onInput();
}

function themeHex(c: string): string {
  const el = document.createElement("span");
  void el;
  const t = S.pres.theme.colors;
  const m = /^@accent([1-6])$/.exec(c);
  if (m) return t.accents[+m[1] - 1];
  return ({ "@text": t.text, "@title": t.title, "@bg": t.bg, "@bg2": t.bg2, "@onAccent": t.onAccent, "@link": t.link } as Record<string, string>)[c] ?? "#000000";
}

function setSizeInEdit(pt: number) {
  if (!editing) return;
  const sel = getSelection()!;
  if (sel.isCollapsed) {
    // No selection: change the whole paragraph's text.
    const paras = selectedParas();
    const r = document.createRange();
    r.setStartBefore(paras[0]);
    r.setEndAfter(paras[paras.length - 1]);
    sel.removeAllRanges();
    sel.addRange(r);
  }
  document.execCommand("fontSize", false, "7");
  for (const n of editing.inner.querySelectorAll<HTMLElement>('font[size="7"], span[style*="xxx-large"]')) {
    const span = document.createElement("span");
    span.style.cssText = n.tagName === "SPAN" ? n.style.cssText : "";
    span.style.fontSize = px(pt);
    while (n.firstChild) span.append(n.firstChild);
    n.replaceWith(span);
    // Inner spans with their own size would override the new one.
    span.querySelectorAll<HTMLElement>("span").forEach((c) => c.style.removeProperty("font-size"));
  }
  // Paragraph-level sizes (bullet levels) would override too.
  for (const p of selectedParas()) p.style.removeProperty("font-size");
}

export function applyParaInEdit(patch: Partial<Para> | ((p: Para) => Partial<Para>)) {
  if (!editing) return;
  const el = editing.el;
  const st = phStyle(el.ph, curSlide().layout, S.pres);
  for (const p of selectedParas()) {
    const props = paraProps(p);
    const cur: Para = { runs: [], ...props, align: props.align ?? (st.align as HAlign) };
    const next = typeof patch === "function" ? patch(cur) : patch;
    if ("align" in next) {
      p.style.textAlign = next.align ?? "";
      delete p.dataset.align;
    }
    if ("level" in next || "bullet" in next) {
      const merged: Para = { ...cur, ...next };
      const fresh = paraEl(merged, el, st.bullets && !!el.ph, st.levelSizes, (next.align ?? cur.align ?? "left") as string, S.pres, 1, []);
      p.dataset.level = fresh.dataset.level ?? "0";
      if (fresh.dataset.bullet) p.dataset.bullet = fresh.dataset.bullet;
      else delete p.dataset.bullet;
      if (merged.bullet === "none") p.dataset.nobullet = "1";
      else delete p.dataset.nobullet;
      p.style.paddingLeft = fresh.style.paddingLeft;
      if (fresh.style.fontSize) p.style.fontSize = fresh.style.fontSize;
    }
    if ("lineSpacing" in next) p.style.lineHeight = next.lineSpacing && next.lineSpacing !== 1 ? String(1.16 * next.lineSpacing) : "";
  }
  onInput();
}

/** Formatting where the caret is, for the ribbon. */
export function currentRunStyle(): Partial<Run> & { align?: HAlign; bullet?: Para["bullet"]; level?: number } {
  if (!editing) return {};
  const sel = getSelection();
  let node: Node | null = sel?.anchorNode ?? null;
  if (!node || !editing.inner.contains(node)) node = editing.inner.querySelector(".para") ?? editing.inner;
  const elNode = (node.nodeType === 3 ? node.parentElement : node) as HTMLElement;
  const cs = getComputedStyle(elNode);
  const para = elNode.closest<HTMLElement>(".tb-inner > div") ?? elNode;
  const fit = parseFloat(getComputedStyle(editing.inner).getPropertyValue("--fit")) || 1;
  const props = para instanceof HTMLElement ? paraProps(para) : {};
  const st = phStyle(editing.el.ph, curSlide().layout, S.pres);
  return {
    b: +cs.fontWeight >= 600,
    i: cs.fontStyle === "italic",
    u: document.queryCommandState("underline"),
    s: document.queryCommandState("strikeThrough"),
    size: Math.round((parseFloat(cs.fontSize) / PT / fit) * 2) / 2,
    font: firstFamily(cs.fontFamily),
    color: cssColor(cs.color),
    align: (props.align ?? st.align) as HAlign,
    bullet: props.bullet ?? (bulletFor({ runs: [], ...props }, st.bullets && !!editing.el.ph) ?? "none"),
    level: props.level ?? 0,
  };
}

/** The element being edited. */
export function editingEl(): El | null {
  return editing?.el ?? null;
}
