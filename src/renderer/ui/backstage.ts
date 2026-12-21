// The File tab ("backstage") view: Home/New, Open, Info, Save, Export, Print, History, Options.
import { S } from "../state";
import { h, icon, onPhone } from "./dom";
import { run } from "../commands";
import * as files from "../fileops";
import { BLANKS, TEMPLATES, buildFromTemplate } from "../features/templates";
import { scaledSlide } from "../render";
import { SIZE_16_9, SIZE_4_3 } from "../model";
import { focusCanvas } from "../editor/canvas";
import logoMark from "../assets/logo-mark.png";

let root: HTMLElement;
let content: HTMLElement;

export function buildBackstage(): HTMLElement {
  content = h("div", { class: "bs-content" });
  const nav = h("nav", { class: "bs-nav" },
    h("button", { class: "bs-back", title: "Back to presentation", onclick: () => closeBackstage() }, icon("ArrowLeft", 20)),
    h("div", { class: "bs-brand" }, h("img", { src: logoMark, alt: "" }), h("div", {}, h("div", { class: "bs-brand-1" }, "A.S.D"), h("div", { class: "bs-brand-2" }, "PowerPoint"))),
    ...([["home", "Home", "House"], ["new", "New", "FilePlus"], ["open", "Open", "FolderOpen"], ["info", "Info", "Info"]] as const).map(([id, label, ico]) => navBtn(id, label, ico)),
    h("div", { class: "bs-sep" }),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.save"); } }, icon("Save", 18), "Save"),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.saveAs"); } }, icon("Save", 18), "Save As"),
    navBtn("export", "Export", "FileOutput"),
    navBtn("print", "Print", "Printer"),
    navBtn("history", "Version History", "History"),
    h("span", { class: "flex" }),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("file.options"); } }, icon("Settings", 18), "Options"),
    h("button", { class: "bs-item", onclick: () => { closeBackstage(); run("help.about"); } }, icon("CircleHelp", 18), "About"));
  root = h("div", { class: "backstage", id: "backstage" }, nav, content);
  root.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeBackstage();
  });
  return root;
}

function navBtn(id: string, label: string, ico: string) {
  return h("button", { class: "bs-item", "data-bs": id, onclick: () => show(id) }, icon(ico, 18), label);
}

export function openBackstage(section = "home") {
  document.body.classList.add("show-backstage");
  show(section);
  setTimeout(() => (root.querySelector(".bs-back") as HTMLElement)?.focus(), 0);
}

export function closeBackstage() {
  document.body.classList.remove("show-backstage");
  focusCanvas();
}

/** File ▸ New: blank decks in each theme and starter decks. */
export function templateGallery(onPick: (pres: ReturnType<typeof buildFromTemplate>, name?: string) => void, limit?: number): HTMLElement {
  const size = S.settings?.defaultSize === "4:3" ? SIZE_4_3 : SIZE_16_9;
  const grid = h("div", { class: "tpl-grid" });
  const tile = (name: string, desc: string, make: () => ReturnType<typeof buildFromTemplate>, docName?: string) => {
    const pres = make();
    grid.append(h("button", { class: "tpl-tile", title: desc, onclick: () => onPick(make(), docName) },
      h("div", { class: "tpl-thumb" }, scaledSlide(pres.slides[0], pres, 200, { mode: "thumb", number: 1 })),
      h("div", { class: "tpl-name" }, name),
      desc ? h("div", { class: "tpl-desc muted small" }, desc) : null));
  };
  const def = S.settings?.defaultTheme ?? "office";
  const blanks = [...BLANKS].sort((a, b) => (a.theme === def ? -1 : b.theme === def ? 1 : 0));
  tile("Blank presentation", "", () => buildFromTemplate({ theme: blanks[0].theme }, size));
  for (const t of TEMPLATES) tile(t.name, t.description, () => buildFromTemplate(t, size), t.name);
  for (const b of blanks.slice(1, limit ? Math.max(1, limit - TEMPLATES.length - 1) : undefined)) tile(b.name, "", () => buildFromTemplate({ theme: b.theme }, size));
  return grid;
}

async function show(id: string) {
  root.querySelectorAll<HTMLElement>("[data-bs]").forEach((b) => b.classList.toggle("active", b.dataset.bs === id));
  content.innerHTML = "";
  switch (id) {
    case "home":
    case "new": {
      content.append(h("h1", {}, id === "home" ? greeting() : "New"), templateGallery((pres, name) => {
        closeBackstage();
        files.newPresentation({ pres, name });
      }, id === "home" ? 8 : undefined));
      if (id === "home") content.append(h("h2", {}, "Recent"), await recentList());
      break;
    }
    case "open":
      content.append(
        h("h1", {}, "Open"),
        h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("file.open"); } }, icon("FolderOpen", 28),
          h("div", {}, h("strong", {}, "Browse"), h("div", { class: "muted small" }, "PowerPoint presentations (.pptx), shows (.ppsx) and templates (.potx)"))),
        h("h2", {}, "Recent"),
        await recentList());
      break;
    case "info":
      content.append(infoView());
      break;
    case "export":
      content.append(
        h("h1", {}, "Export"),
        ...([
          ["file.pdf", "PDF", "Fixed layout for sharing and printing: one slide per page.", "FileDown"],
          ["file.export.pptx", "PowerPoint presentation (.pptx)", "Opens in Microsoft PowerPoint, Google Slides, Keynote and LibreOffice.", "Presentation"],
          ["file.export.png", "Pictures (.png)", "Every slide as a picture, ready for documents, websites and social media.", "Image"],
          ["file.export.jpg", "JPEG pictures (.jpg)", "Smaller picture files, best for photos.", "FileImage"],
          ["file.export.pngOne", "This slide as a picture", "Just the current slide, as a PNG.", "ImageDown"],
          ["file.export.html", "Web page (.html)", "A single page that plays the slides in any web browser.", "Globe"],
        ] as const).map(([cmd, title, desc, ico]) =>
          h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run(cmd); } }, icon(ico, 28), h("div", {}, h("strong", {}, title), h("div", { class: "muted small" }, desc)))));
      break;
    case "print":
      content.append(printView());
      break;
    case "history":
      closeBackstage();
      files.showVersionHistory();
      break;
  }
}

function greeting() {
  const hr = new Date().getHours();
  const name = S.settings.authorName ? `, ${S.settings.authorName.split(" ")[0]}` : "";
  return `${hr < 12 ? "Good morning" : hr < 18 ? "Good afternoon" : "Good evening"}${name}`;
}

async function recentList(): Promise<HTMLElement> {
  const recent = await window.api.getRecent();
  const list = h("div", { class: "recent-list" });
  if (!recent.length) list.append(h("p", { class: "muted" }, "Presentations you open or save will appear here."));
  for (const p of recent) {
    const name = p.split(/[\\/]/).pop() ?? p;
    list.append(h("button", { class: "recent-item", onclick: () => { closeBackstage(); files.openPresentation(p); } },
      icon("Presentation", 20), h("div", {}, h("div", {}, name), onPhone() ? null : h("div", { class: "muted small" }, p))));
  }
  return list;
}

function infoView(): HTMLElement {
  const pres = S.pres;
  let words = 0;
  for (const s of pres.slides) for (const e of s.els) if ((e.type === "text" || e.type === "shape") && e.text) for (const p of e.text.paras) for (const r of p.runs) words += r.text.split(/\s+/).filter(Boolean).length;
  const row = (k: string, v: string) => h("div", { class: "info-row" }, h("span", { class: "muted" }, k), h("span", {}, v));
  return h("div", {},
    h("h1", {}, "Info"),
    h("div", { class: "info-grid" },
      h("div", {},
        h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("rev.accessibility"); } }, icon("Accessibility", 28), h("div", {}, h("strong", {}, "Check accessibility"), h("div", { class: "muted small" }, "Find missing alt text, titles and hard-to-read text."))),
        h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("file.history"); } }, icon("History", 28), h("div", {}, h("strong", {}, "Version history"), h("div", { class: "muted small" }, "Go back to an earlier saved version."))),
        h("button", { class: "bs-tile", onclick: () => { closeBackstage(); run("file.properties"); } }, icon("Tags", 28), h("div", {}, h("strong", {}, "Properties"), h("div", { class: "muted small" }, "Title and author.")))),
      h("div", { class: "info-props" },
        h("h2", {}, "Properties"),
        row("File", S.file.path ? (onPhone() ? S.file.name : S.file.path) : "Not saved yet"),
        row("Title", pres.title || "—"),
        row("Author", pres.author || S.settings.authorName || "—"),
        row("Slides", `${pres.slides.length}${pres.slides.some((s) => s.hidden) ? ` (${pres.slides.filter((s) => s.hidden).length} hidden)` : ""}`),
        row("Words", words.toLocaleString("en-GB")),
        row("Slide size", `${pres.width === 960 ? "Standard (4:3)" : pres.width === 1280 ? "Widescreen (16:9)" : "Custom"}`),
        row("Theme", pres.theme.name))));
}

// ---------- Print (settings on the left, live preview on the right) ----------

let lastPrinter = "";
let previewUrl = "";

function printView(): HTMLElement {
  const settings = files.printSettings;
  const printer = h("select", { class: "input" }, h("option", { value: "" }, "Loading printers…")) as HTMLSelectElement;
  const copies = h("input", { class: "input", type: "number", min: "1", max: "99", value: "1", style: "width:70px" }) as HTMLInputElement;
  const pages = h("input", { class: "input", placeholder: "All pages (or e.g. 1-3, 5)" }) as HTMLInputElement;
  const layout = h("select", { class: "input" },
    h("option", { value: "slides" }, "Full page slides"),
    h("option", { value: "notes" }, "Notes pages"),
    h("option", { value: "handout3" }, "Handouts: 3 slides per page"),
    h("option", { value: "handout6" }, "Handouts: 6 slides per page")) as HTMLSelectElement;
  layout.value = settings.layout;
  const hidden = h("input", { type: "checkbox", checked: settings.hidden }) as HTMLInputElement;
  const frame = h("input", { type: "checkbox", checked: settings.frame }) as HTMLInputElement;
  const preview = h("div", { class: "print-preview" }, h("div", { class: "muted" }, "Preparing preview…"));
  const sync = () => {
    settings.layout = layout.value as files.PrintLayout;
    settings.hidden = hidden.checked;
    settings.frame = frame.checked;
  };
  const doPrint = async (showDialog: boolean) => {
    sync();
    lastPrinter = printer.value;
    closeBackstage();
    await files.printPresentation({ deviceName: printer.value || undefined, copies: +copies.value || 1, pages: pages.value, showDialog });
  };
  window.api.listPrinters().then((list) => {
    printer.innerHTML = "";
    if (!list.length) printer.append(h("option", { value: "" }, "Choose in the Windows print window"));
    const pick = lastPrinter || list.find((x) => x.isDefault)?.name || list[0]?.name || "";
    for (const x of list) printer.append(h("option", { value: x.name, selected: x.name === pick }, x.displayName + (x.isDefault ? " (default)" : "")));
  });
  const renderPreview = async () => {
    sync();
    preview.innerHTML = "";
    preview.append(h("div", { class: "muted" }, "Preparing preview…"));
    try {
      if (previewUrl) URL.revokeObjectURL(previewUrl);
      previewUrl = await files.printPreviewUrl();
      preview.innerHTML = "";
      preview.append(h("embed", { src: `${previewUrl}#toolbar=0&navpanes=0&view=Fit`, type: "application/pdf", class: "print-embed" }));
    } catch {
      preview.innerHTML = "";
      preview.append(h("div", { class: "muted" }, "Preview isn't available, but you can still print."));
    }
  };
  for (const c of [layout, hidden, frame]) c.addEventListener("change", renderPreview);
  setTimeout(renderPreview, 50);

  return h("div", { class: "print-layout" },
    h("div", { class: "print-side" },
      h("h1", {}, "Print"),
      h("div", { class: "row gap", style: "align-items:flex-end" },
        h("button", { class: "print-big", onclick: () => doPrint(false) }, icon("Printer", 30), h("span", {}, "Print")),
        h("label", { class: "field" }, h("span", {}, "Copies"), copies)),
      h("label", { class: "field" }, h("span", {}, "Printer"), printer),
      h("label", { class: "field" }, h("span", {}, "Layout"), layout),
      h("label", { class: "field" }, h("span", {}, "Slides"), pages),
      h("label", { class: "check" }, hidden, " Print hidden slides"),
      h("label", { class: "check" }, frame, " Frame slides"),
      h("div", { class: "print-actions" },
        h("button", { class: "btn", onclick: () => { sync(); closeBackstage(); files.exportPdf(); } }, icon("FileDown", 15), " Export this as PDF"),
        h("button", { class: "btn", onclick: () => doPrint(true) }, icon("SlidersHorizontal", 15), " Printer properties…"),
        h("button", { class: "btn", onclick: () => { sync(); closeBackstage(); files.printViaPdf(); } }, icon("FileDown", 15), " Print from PDF viewer"))),
    preview);
}
