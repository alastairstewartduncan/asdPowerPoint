// Opening, saving, exporting, printing, autosave, recovery and version history.
import type { PageSpec, PdfRequest, SaveFormat } from "../shared/types";
import { SIZE_16_9, SIZE_4_3, type Presentation } from "./model";
import { newSlide } from "./layouts";
import { themeById } from "./themes";
import { readPptx } from "./io/pptx-read";
import { writePptx } from "./io/pptx-write";
import { presentationHtml, slidePage } from "./io/html";
import { renderSlide } from "./render";
import { S, docKey } from "./state";
import * as ops from "./ops";
import { alertBox, h, onPhone, openDialog, toast } from "./ui/dom";
import * as text from "./editor/text";

// ---------- dirty state ----------

export function markDirty(dirty = true) {
  S.dirty = dirty;
  window.api.setDirty(dirty, S.file.name);
  S.refresh();
}

/** Returns false if the user cancelled. */
export async function confirmLoseChanges(): Promise<boolean> {
  if (S.editing) text.commitEdit();
  if (!S.dirty) return true;
  const choice = await window.api.confirmDiscard();
  if (choice === "cancel") return false;
  if (choice === "save") return savePresentation();
  return true;
}

export function blankPresentation(themeId = S.settings?.defaultTheme, size = S.settings?.defaultSize ?? "16:9"): Presentation {
  const pres: Presentation = { ...(size === "4:3" ? SIZE_4_3 : SIZE_16_9), theme: themeById(themeId), slides: [], author: S.settings?.authorName || undefined };
  pres.slides.push(newSlide("title", pres));
  return pres;
}

/** Makes a presentation the current one. */
export function loadPresentation(pres: Presentation, file: typeof S.file) {
  if (S.editing) text.commitEdit();
  S.pres = pres;
  S.file = file;
  S.cur = 0;
  S.slideSel = [0];
  S.sel = [];
  S.view = "normal";
  ops.clearHistory();
  ops.refit(true);
  markDirty(false);
  S.refresh();
}

export async function newPresentation(opts: { pres?: Presentation; name?: string } = {}) {
  if (!(await confirmLoseChanges())) return;
  const pres = opts.pres ?? blankPresentation();
  loadPresentation(pres, { path: null, name: opts.name ?? `Presentation${++S.untitledCounter}`, format: "pptx" });
}

export function b64ToBytes(b64: string): Uint8Array {
  return Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
}

export function bytesToB64(bytes: Uint8Array): string {
  let s = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) s += String.fromCharCode(...bytes.subarray(i, i + chunk));
  return btoa(s);
}

export async function openPresentation(path?: string) {
  if (!(await confirmLoseChanges())) return;
  try {
    const f = await window.api.openFile(path);
    if (!f) return;
    const { pres, imported, lost } = await readPptx(b64ToBytes(f.data));
    // Templates and shows open as new presentations so the original isn't overwritten by accident,
    // and so do files with macros, which can't be saved from here.
    const asCopy = /\.(potx|ppsx|pptm)$/i.test(f.name);
    loadPresentation(pres, asCopy ? { path: null, name: f.name.replace(/\.[^.]+$/, ""), format: "pptx" }
      : { path: f.path, name: f.name, format: "pptx", ...(imported ? { foreign: true } : {}), ...(lost.length ? { losing: lost } : {}) });
    window.api.addRecent(f.path);
    if (lost.length) {
      alertBox("Some things in this file can't be kept", h("div", {},
        h("p", {}, "You can work on the presentation, but these would change or go if you saved it here:"),
        lostList(lost),
        h("p", {}, asCopy ? "It has been opened as a new presentation, so the original stays as it is." : "The original file won't be touched unless you choose to replace it.")));
    }
  } catch (err) {
    alertBox("Couldn't open the file", cleanError(err));
  }
}

function lostList(lost: string[]) {
  return h("ul", { class: "lost-list" }, ...lost.map((x) => h("li", {}, x)));
}

export function cleanError(err: unknown) {
  return (err instanceof Error ? err.message : String(err)).replace(/^Error invoking remote method '[^']+': (\w*Error: )?/, "");
}

// ---------- save / export ----------

export async function serialise(format: SaveFormat, pres: Presentation = S.pres): Promise<{ data: string; encoding: "base64" | "utf8" }> {
  if (format === "html") return { data: presentationHtml(pres, S.file.name.replace(/\.[^.]+$/, "")), encoding: "utf8" };
  return { data: bytesToB64(await writePptx(pres)), encoding: "base64" };
}

export async function savePresentation(saveAs = false, format?: SaveFormat): Promise<boolean> {
  if (S.editing) text.commitEdit();
  const target = format ?? "pptx";
  let askPath = saveAs || !S.file.path || target !== S.file.format;
  let suggestedName = S.file.name;
  if (!askPath && S.file.losing?.length) {
    const d = openDialog("Keep the original file?", [
      h("p", {}, `${S.file.name} has things that this app can't save:`), lostList(S.file.losing),
      h("p", {}, "Save a copy to keep the original as it is."),
    ], [{ label: "Cancel", value: "cancel" }, { label: "Replace the original", value: "replace" }, { label: "Save a copy", value: "copy", primary: true }], { width: 480 });
    const v = await d.result;
    if (v !== "copy" && v !== "replace") return false;
    if (v === "copy") {
      askPath = true;
      suggestedName = S.file.name.replace(/(\.[^.]+)?$/, " (copy)$1");
    }
  }
  try {
    const { data, encoding } = await serialise(target);
    const res = await window.api.saveFile({ path: askPath ? null : S.file.path, suggestedName, format: target, data, encoding });
    if (!res) return false;
    S.file = { path: res.path, name: res.name, format: res.format };
    markDirty(false);
    window.api.addRecent(res.path);
    window.api.addVersion(docKey(), snapshot());
    window.api.writeRecovery(null);
    toast(`Saved ${res.name}`);
    return true;
  } catch (err) {
    alertBox("Couldn't save", cleanError(err));
    return false;
  }
}

export async function exportAs(format: SaveFormat) {
  try {
    if (S.editing) text.commitEdit();
    const { data, encoding } = await serialise(format);
    const res = await window.api.saveFile({ path: null, suggestedName: S.file.name.replace(/\.[^.]+$/, ""), format, data, encoding });
    if (res) toast(`Exported ${res.name}`);
  } catch (err) {
    alertBox("Couldn't export", cleanError(err));
  }
}

export async function exportImages(format: "png" | "jpeg", which: "all" | "current") {
  if (S.editing) text.commitEdit();
  const pres = S.pres;
  const width = pres.width >= pres.height ? 1920 : 1440;
  const height = Math.round((width / pres.width) * pres.height);
  const list = which === "current" ? [S.cur] : pres.slides.map((_, i) => i).filter((i) => !pres.slides[i].hidden);
  const pages = list.map((i) => slidePage(pres.slides[i], pres, i + 1, width));
  const base = S.file.name.replace(/\.[^.]+$/, "");
  try {
    const res = await window.api.exportImages({ suggestedName: which === "current" ? `${base} - Slide ${S.cur + 1}` : base, width, height, pages, format });
    if (res) toast(list.length > 1 ? `Saved ${list.length} pictures` : "Picture saved");
  } catch (err) {
    alertBox("Couldn't save the pictures", cleanError(err));
  }
}

// ---------- printing & PDF ----------

export type PrintLayout = "slides" | "notes" | "handout3" | "handout6";

export interface PrintSettings {
  layout: PrintLayout;
  hidden: boolean;
  /** Frame slides with a thin border. */
  frame: boolean;
}

export const printSettings: PrintSettings = { layout: "slides", hidden: false, frame: false };

function pageFor(layout: PrintLayout): PageSpec {
  if (layout === "slides") return { size: { width: S.pres.width / 96, height: S.pres.height / 96 }, orientation: S.pres.width >= S.pres.height ? "landscape" : "portrait" };
  return { size: "A4", orientation: "portrait" };
}

/** Lays the slides out for printing in #print-root. */
export function buildPrintLayout(settings: PrintSettings = printSettings): HTMLElement {
  let root = document.getElementById("print-root");
  if (!root) {
    root = h("div", { id: "print-root" });
    document.body.append(root);
  }
  root.innerHTML = "";
  const pres = S.pres;
  const slides = pres.slides.map((s, i) => ({ s, n: i + 1 })).filter((x) => settings.hidden || !x.s.hidden);
  const scaled = (i: number, width: number) => {
    const { s, n } = slides[i];
    const node = renderSlide(s, pres, { mode: "print", number: n });
    const k = width / pres.width;
    node.style.transform = `scale(${k})`;
    node.style.transformOrigin = "0 0";
    const holder = h("div", { class: "print-slide" + (settings.frame ? " framed" : "") });
    holder.style.width = `${width}px`;
    holder.style.height = `${pres.height * k}px`;
    holder.append(node);
    return holder;
  };
  // A4 at 96 dpi with 12 mm margins.
  const A4W = 793.7, A4H = 1122.5, M = 45;
  const style = document.getElementById("page-css") as HTMLStyleElement | null ?? document.head.appendChild(Object.assign(document.createElement("style"), { id: "page-css" }));
  if (settings.layout === "slides") {
    style.textContent = `@page { size: ${pres.width / 96}in ${pres.height / 96}in; margin: 0; }`;
    slides.forEach((_, i) => {
      const page = h("div", { class: "print-page slides" });
      page.style.width = `${pres.width}px`;
      page.style.height = `${pres.height}px`;
      page.append(scaled(i, pres.width));
      root!.append(page);
    });
  } else if (settings.layout === "notes") {
    style.textContent = "@page { size: A4 portrait; margin: 0; }";
    slides.forEach(({ s, n }, i) => {
      const page = h("div", { class: "print-page notes" });
      page.style.width = `${A4W}px`;
      page.style.height = `${A4H}px`;
      page.style.padding = `${M}px`;
      page.append(scaled(i, A4W - 2 * M), h("div", { class: "print-notes" }, s.notes || ""), h("div", { class: "print-num" }, String(n)));
      root!.append(page);
    });
  } else {
    const per = settings.layout === "handout3" ? 3 : 6;
    style.textContent = "@page { size: A4 portrait; margin: 0; }";
    for (let start = 0; start < slides.length; start += per) {
      const page = h("div", { class: `print-page handout h${per}` });
      page.style.width = `${A4W}px`;
      page.style.height = `${A4H}px`;
      page.style.padding = `${M}px`;
      const header = h("div", { class: "print-head" }, h("span", {}, S.file.name.replace(/\.[^.]+$/, "")), h("span", {}, new Date().toLocaleDateString("en-GB")));
      page.append(header);
      const grid = h("div", { class: "print-grid" });
      for (let i = start; i < Math.min(slides.length, start + per); i++) {
        const cell = h("div", { class: "print-cell" });
        const w = per === 3 ? (A4W - 2 * M) * 0.48 : (A4W - 2 * M - 30) / 2;
        cell.append(scaled(i, w));
        if (per === 3) cell.append(h("div", { class: "print-lines" }, ...Array.from({ length: 7 }, () => h("div", { class: "line" }))));
        grid.append(cell);
      }
      page.append(grid, h("div", { class: "print-num" }, String(start / per + 1)));
      root!.append(page);
    }
  }
  return root;
}

function pdfRequest(settings: PrintSettings = printSettings): PdfRequest {
  return { suggestedName: S.file.name, page: pageFor(settings.layout) };
}

async function withPrintLayout<T>(fn: () => Promise<T>, settings: PrintSettings = printSettings): Promise<T> {
  if (S.editing) text.commitEdit();
  buildPrintLayout(settings);
  await new Promise((r) => setTimeout(r, 80));
  await document.fonts?.ready;
  document.body.classList.add("printing");
  try {
    return await fn();
  } finally {
    document.body.classList.remove("printing");
  }
}

export async function exportPdf(settings: PrintSettings = printSettings) {
  try {
    const path = await withPrintLayout(() => window.api.exportPdf(pdfRequest(settings)), settings);
    if (path) toast("PDF exported");
  } catch (err) {
    alertBox("Couldn't export the PDF", cleanError(err));
  }
}

export async function printPreviewUrl(settings: PrintSettings = printSettings): Promise<string> {
  const b64 = await withPrintLayout(() => window.api.printPreview(pdfRequest(settings)), settings);
  return URL.createObjectURL(new Blob([b64ToBytes(b64) as BlobPart], { type: "application/pdf" }));
}

export interface PrintOptions {
  deviceName?: string;
  copies?: number;
  showDialog?: boolean;
  pages?: string;
}

export function parsePageRanges(textValue: string | undefined): { from: number; to: number }[] | null {
  if (!textValue || !textValue.trim()) return [];
  const out: { from: number; to: number }[] = [];
  for (const part of textValue.split(",")) {
    const m = part.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/);
    if (!m) return null;
    const a = +m[1], b = m[2] ? +m[2] : a;
    if (a < 1 || b < a) return null;
    out.push({ from: a - 1, to: b - 1 });
  }
  return out;
}

export async function printPresentation(opts: PrintOptions = {}, settings: PrintSettings = printSettings) {
  const ranges = parsePageRanges(opts.pages);
  if (ranges === null) {
    alertBox("Print", "Type pages like 1-3, 5 or leave the box empty to print every page.");
    return false;
  }
  const res = await withPrintLayout(() => window.api.print({ page: pageFor(settings.layout), deviceName: opts.deviceName, copies: opts.copies, showDialog: opts.showDialog, pageRanges: ranges }), settings);
  if (res.ok) {
    toast(opts.deviceName && !opts.showDialog ? `Sent to ${opts.deviceName}` : "Sent to printer");
    return true;
  }
  if (/cancel/i.test(res.reason)) return false;
  if (onPhone()) {
    alertBox("Printing didn't work", res.reason);
    return false;
  }
  const d = openDialog("Printing didn't work", h("p", {}, `Windows reported: ${res.reason}. You can open the slides as a PDF instead and print them from there.`),
    [{ label: "Close", value: "close" }, { label: "Open as PDF to print", value: "pdf", primary: true }], { width: 460 });
  if ((await d.result) === "pdf") await printViaPdf(settings);
  return false;
}

export async function printViaPdf(settings: PrintSettings = printSettings) {
  try {
    await withPrintLayout(() => window.api.printViaPdf(pdfRequest(settings)), settings);
    toast("Opened in your PDF viewer. Press Ctrl+P there to print.", 4000);
  } catch (err) {
    alertBox("Couldn't open the PDF", cleanError(err));
  }
}

// ---------- autosave, recovery, versions ----------

export function snapshot() {
  return JSON.stringify({ v: 1, pres: S.pres, file: S.file, savedAt: new Date().toISOString() });
}

export function restoreSnapshot(json: string, asCopy = false) {
  const snap = JSON.parse(json);
  const file = asCopy ? { path: null, name: `${(snap.file?.name ?? "Recovered").replace(/\.[^.]+$/, "")} (recovered)`, format: "pptx" as SaveFormat } : snap.file;
  loadPresentation(snap.pres, file);
  markDirty(true);
}

/** How much of the presentation is video and sound. */
function mediaSize(): number {
  return S.pres.slides.reduce((n, s) => n + s.els.reduce((m, e) => m + (e.type === "media" ? e.src.length : 0), 0), 0);
}

let recoveryTimer: number | undefined;
let autosaveTimer: number | undefined;

/** Files from other programs are left alone until the user saves them. */
export function canAutosave() {
  return S.settings.autosave && !!S.file.path && S.file.format === "pptx" && !S.file.foreign && !S.file.losing;
}

export function scheduleBackgroundSaves() {
  clearTimeout(recoveryTimer);
  recoveryTimer = window.setTimeout(() => {
    if (S.dirty) window.api.writeRecovery(snapshot());
  }, mediaSize() > 20e6 ? 20000 : 3000); // writing long videos out after every change would be slow
  clearTimeout(autosaveTimer);
  if (canAutosave()) {
    autosaveTimer = window.setTimeout(async () => {
      if (!S.dirty || !canAutosave() || S.editing) return;
      const el = document.getElementById("autosave-state");
      try {
        const { data, encoding } = await serialise("pptx");
        await window.api.saveFile({ path: S.file.path, format: "pptx", data, encoding });
      } catch {
        // For example a read-only file. The changes stay unsaved, and Save says what's wrong.
        if (el) el.textContent = "AutoSave couldn't save";
        return;
      }
      markDirty(false);
      window.api.writeRecovery(null);
      if (el) el.textContent = "Saved";
    }, 30000);
  }
}

export async function checkRecovery() {
  const json = await window.api.readRecovery();
  if (!json) return;
  let snap: { file?: { name?: string }; savedAt?: string };
  try {
    snap = JSON.parse(json);
  } catch {
    window.api.writeRecovery(null);
    return;
  }
  const d = openDialog("Document Recovery", [
    h("p", {}, "A.S.D PowerPoint closed before your work was saved. A recovered copy is available:"),
    h("p", {}, h("strong", {}, snap.file?.name ?? "Presentation"), ` — ${snap.savedAt ? new Date(snap.savedAt).toLocaleString("en-GB") : ""}`),
  ], [{ label: "Discard", value: "discard" }, { label: "Restore", value: "restore", primary: true }], { width: 440 });
  const v = await d.result;
  if (v === "restore") restoreSnapshot(json, true);
  if (v === "discard") window.api.writeRecovery(null);
}

export async function showVersionHistory() {
  const versions = await window.api.listVersions(docKey());
  const list = h("div", { class: "version-list" });
  if (!versions.length) list.append(h("p", { class: "muted" }, "No saved versions yet. A version is kept each time you save (up to 50)."));
  let d: ReturnType<typeof openDialog> | null = null;
  for (const v of versions) {
    list.append(h("div", { class: "version-row" },
      h("span", {}, new Date(v.date).toLocaleString("en-GB", { dateStyle: "medium", timeStyle: "short" })),
      h("span", { class: "muted" }, `${Math.max(1, Math.round(v.size / 1024))} KB`),
      h("button", { class: "btn", onclick: async () => {
        const json = await window.api.getVersion(docKey(), v.id);
        if (!json) return;
        d?.close();
        if (!(await confirmLoseChanges())) return;
        const snap = JSON.parse(json);
        loadPresentation(snap.pres, S.file);
        markDirty(true);
        toast("Version restored. Save to keep it.");
      } }, "Restore")));
  }
  d = openDialog(`Version History — ${S.file.name}`, list, undefined, { width: 480 });
}

