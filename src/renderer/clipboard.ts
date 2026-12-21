// Copy, cut and paste of objects and slides, and pasting pictures and text from other apps.
import { clone, hasText, newId, textOf, type El, type Slide, type TextEl } from "./model";
import { S, curSlide } from "./state";
import * as ops from "./ops";
import * as text from "./editor/text";
import { insertPictureData } from "./insert";
import { onPhone, toast } from "./ui/dom";

const MIME = "application/x-asd-powerpoint";

interface Clip {
  kind: "els" | "slides";
  els?: El[];
  slides?: Slide[];
  /** The plain text put on the system clipboard alongside, to recognise our own copy. */
  plain: string;
  pastes: number;
}

let clip: Clip | null = null;
/** Where the keyboard focus is: the slides pane copies slides, the canvas copies objects. */
export let area: "canvas" | "slides" = "canvas";
export function setArea(a: typeof area) {
  area = a;
}

function plainOf(c: Omit<Clip, "plain" | "pastes">): string {
  if (c.kind === "slides") return c.slides!.map((s) => s.els.filter(hasText).map((e) => textOf((e as TextEl).text)).join("\n")).join("\n\n") || "[slides]";
  return c.els!.map((e) => (hasText(e) ? textOf((e as TextEl).text) : e.type === "table" ? e.rows.map((r) => r.map((x) => x.text).join("\t")).join("\n") : "")).filter(Boolean).join("\n") || "[objects]";
}

function capture(): Omit<Clip, "plain" | "pastes"> | null {
  if (area === "slides" || (!S.sel.length && S.view !== "normal")) {
    const idx = [...new Set(S.slideSel.length ? S.slideSel : [S.cur])].sort((a, b) => a - b);
    return { kind: "slides", slides: idx.map((i) => clone(S.pres.slides[i])) };
  }
  const els = ops.selEls();
  if (!els.length) return null;
  return { kind: "els", els: els.map(clone) };
}

/** Fills a copy event (Ctrl+C or the ribbon). */
function onCopy(e: ClipboardEvent, cut: boolean) {
  if (S.editing || isTyping()) return;
  const c = capture();
  if (!c) return;
  e.preventDefault();
  const plain = plainOf(c);
  clip = { ...c, plain, pastes: 0 };
  e.clipboardData?.setData("text/plain", plain);
  e.clipboardData?.setData(MIME, JSON.stringify({ kind: c.kind }));
  if (cut) {
    if (c.kind === "slides") ops.deleteSlides();
    else ops.deleteSelected();
  }
}

function isTyping() {
  const a = document.activeElement as HTMLElement | null;
  return !!a && (a.matches("input, textarea, select") || a.isContentEditable);
}

export function copy() {
  if (S.editing || isTyping()) return document.execCommand("copy");
  document.execCommand("copy");
}

export function cut() {
  if (S.editing || isTyping()) return document.execCommand("cut");
  document.execCommand("cut");
}

function pasteClip(c: Clip) {
  c.pastes++;
  if (c.kind === "slides") {
    const copies = c.slides!.map((s) => {
      const x = clone(s);
      x.id = newId("s");
      x.els.forEach((e) => (e.id = newId()));
      return x;
    });
    ops.tx("Paste Slides", () => {
      const at = S.cur + 1;
      S.pres.slides.splice(at, 0, ...copies);
      S.cur = at;
      S.slideSel = copies.map((_, i) => at + i);
      S.sel = [];
    }, { structure: true });
    return;
  }
  // Pasting on the same slide offsets the copy so it doesn't hide the original.
  const sameSlide = c.els!.some((e) => curSlide().els.some((x) => x.id === e.id));
  const off = sameSlide ? 20 * c.pastes : 0;
  const els = c.els!.map((e) => {
    const x = clone(e);
    x.id = newId();
    x.x += off;
    x.y += off;
    if (sameSlide) delete x.ph;
    // A placeholder pasted onto a slide that already has one of its kind becomes a plain box.
    if (x.ph && curSlide().els.some((y) => y.ph === x.ph)) delete x.ph;
    if (x.anim) x.anim = { ...x.anim, order: ops.nextAnimOrder() };
    return x;
  });
  ops.addEls(els);
}

function pasteText(t: string) {
  const lines = t.replace(/\r\n?/g, "\n").replace(/\n+$/, "");
  if (!lines) return;
  const el = ops.makeTextBox(Math.round(S.pres.width * 0.1), Math.round(S.pres.height * 0.3), Math.round(S.pres.width * 0.8), 46, lines);
  ops.addEls([el]);
  ops.refit();
}

function onPaste(e: ClipboardEvent) {
  if (S.editing || isTyping()) return;
  const dt = e.clipboardData;
  if (!dt) return;
  e.preventDefault();
  const plain = dt.getData("text/plain");
  if (clip && (dt.types.includes(MIME) || (plain && plain === clip.plain))) return pasteClip(clip);
  const file = [...dt.files].find((f) => f.type.startsWith("image/"));
  if (file) {
    const r = new FileReader();
    r.onload = () => insertPictureData(String(r.result), null);
    r.readAsDataURL(file);
    return;
  }
  const html = dt.getData("text/html");
  const img = html && /<img[^>]+src="(data:image\/[^"]+)"/i.exec(html);
  if (img) return void insertPictureData(img[1], null);
  if (plain) pasteText(plain);
}

/** The ribbon's Paste button (no paste event, so read the clipboard directly). */
export async function pasteFromButton(plainOnly = false) {
  if (S.editing && text.isEditing()) {
    text.editingInner()?.focus();
    try {
      const t = await navigator.clipboard.readText();
      document.execCommand("insertText", false, t);
    } catch {
      toast(onPhone() ? "There's nothing to paste." : "Press Ctrl+V to paste.");
    }
    return;
  }
  try {
    const items = await navigator.clipboard.read();
    let plain = "";
    for (const it of items) {
      if (it.types.includes("text/plain")) plain = await (await it.getType("text/plain")).text();
    }
    if (!plainOnly && clip && plain === clip.plain) return pasteClip(clip);
    if (!plainOnly) {
      for (const it of items) {
        const type = it.types.find((t) => t.startsWith("image/"));
        if (type) {
          const blob = await it.getType(type);
          const r = new FileReader();
          r.onload = () => insertPictureData(String(r.result), null);
          r.readAsDataURL(blob);
          return;
        }
      }
    }
    if (plain) pasteText(plain);
  } catch {
    toast(onPhone() ? "There's nothing to paste." : "Press Ctrl+V to paste.");
  }
}

export function initClipboard() {
  document.addEventListener("copy", (e) => onCopy(e, false));
  document.addEventListener("cut", (e) => onCopy(e, true));
  document.addEventListener("paste", onPaste);
}
