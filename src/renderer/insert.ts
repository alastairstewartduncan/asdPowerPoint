// Inserting pictures, tables, charts, shapes, icons, symbols, dates and WordArt.
import { icons } from "lucide";
import { isLine, newId, type MediaEl, type ChartEl, type ChartKind, type El, type ShapeKind, type TableEl } from "./model";
import { S, curSlide } from "./state";
import * as ops from "./ops";
import * as text from "./editor/text";
import { SHAPES, shapeIcon } from "./shapes";
import { h, icon, onPhone, openDialog, popupMenu, toast, alertBox } from "./ui/dom";
import { chartSvg } from "./chartsvg";

const closePopups = () => document.querySelectorAll(".popup").forEach((p) => p.remove());

export function startInsert(mode: NonNullable<typeof S.insert>) {
  if (S.editing) text.commitEdit();
  S.insert = mode;
  S.sel = [];
  if (S.view !== "normal") S.view = "normal";
  if (onPhone()) toast(mode.kind === "text" ? "Tap the slide where the text box should go." : "Tap the slide to add the shape, or drag to draw it.");
  else toast(mode.kind === "text" ? "Click on the slide to add a text box, or drag to set its width." : "Drag on the slide to draw the shape (Shift keeps it in proportion).");
  S.refresh();
}

// ---------- shapes ----------

export function shapesMenu(anchor?: HTMLElement, change = false) {
  const groups = [...new Set(SHAPES.map((s) => s.group))];
  const body = h("div", { class: "shape-gallery" });
  for (const g of groups) {
    if (change && g === "Lines") continue;
    body.append(h("div", { class: "popup-title" }, g), h("div", { class: "shape-grid" }, ...SHAPES.filter((s) => s.group === g).map((s) =>
      h("button", { class: "shape-btn", title: s.label, onclick: () => {
        closePopups();
        if (change) ops.update("Change Shape", (e) => { if (e.type === "shape" && !isLine(e)) { e.shape = s.kind; delete e.geom; delete e.radius; } });
        else startInsert({ kind: "shape", shape: s.kind as ShapeKind });
      } }, shapeIcon(s.kind as ShapeKind, 22)))));
  }
  popupMenu(anchor ?? document.querySelector<HTMLElement>(".ribbon")!, [body], { className: "shape-popup" });
}

// ---------- pictures ----------

function imageSize(src: string): Promise<{ w: number; h: number }> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ w: img.naturalWidth || 400, h: img.naturalHeight || 300 });
    img.onerror = () => resolve({ w: 400, h: 300 });
    img.src = src;
  });
}

/** Shrinks very large pictures so presentations stay a sensible size. */
export async function downscale(src: string, max = 2400): Promise<string> {
  const { w, h: hh } = await imageSize(src);
  if (Math.max(w, hh) <= max || /^data:image\/(svg|gif)/.test(src)) return src;
  const r = max / Math.max(w, hh);
  const c = document.createElement("canvas");
  c.width = Math.round(w * r);
  c.height = Math.round(hh * r);
  const img = new Image();
  img.src = src;
  await img.decode().catch(() => undefined);
  c.getContext("2d")!.drawImage(img, 0, 0, c.width, c.height);
  return /^data:image\/png/.test(src) ? c.toDataURL("image/png") : c.toDataURL("image/jpeg", 0.9);
}

export async function insertPictureData(dataUrl: string, target: El | null = ops.placeholderTarget()) {
  const src = await downscale(dataUrl);
  const { w, h: hh } = await imageSize(src);
  const box = target ? { x: target.x, y: target.y, w: target.w, h: target.h } : undefined;
  // A picture placeholder is filled; a content placeholder keeps the picture's shape, centred in the box.
  if (target && target.ph !== "pic") {
    const r = Math.min(target.w / w, target.h / hh);
    const iw = Math.round(w * r), ih = Math.round(hh * r);
    const el = ops.makeImage(src, w, hh);
    Object.assign(el, { x: Math.round(target.x + (target.w - iw) / 2), y: Math.round(target.y + (target.h - ih) / 2), w: iw, h: ih });
    ops.insertEl(el, target);
    return;
  }
  ops.insertEl(ops.makeImage(src, w, hh, box), target);
}

export async function insertPicture(target: El | null = ops.placeholderTarget()) {
  const f = await window.api.pickImage();
  if (f) await insertPictureData(f.dataUrl, target);
}

export async function changePicture() {
  const el = ops.selEls().find((e) => e.type === "image");
  if (!el) return;
  const f = await window.api.pickImage();
  if (!f) return;
  const src = await downscale(f.dataUrl);
  const { w, h: hh } = await imageSize(src);
  ops.update("Change Picture", (e) => {
    if (e.type !== "image") return;
    e.src = src;
    // Keep the box; crop the new picture to fill it.
    const r = Math.max(e.w / w, e.h / hh);
    const iw = w * r, ih = hh * r;
    const cx = (iw - e.w) / 2 / iw, cy = (ih - e.h) / 2 / ih;
    e.crop = cx || cy ? [cx, cy, cx, cy] : undefined;
  }, [el]);
}

export function pictureToBackground() {
  const el = ops.selEls().find((e) => e.type === "image");
  if (!el || el.type !== "image") return;
  ops.tx("Picture as Background", () => {
    const s = curSlide();
    s.bg = { ...(s.bg ?? {}), image: el.src };
    s.els = s.els.filter((e) => e.id !== el.id);
    S.sel = [];
  }, { structure: true });
}

// ---------- video and sound ----------

const MAX_MEDIA_MB = 50;

export function insertMedia(kind: "video" | "audio") {
  const input = h("input", { type: "file", accept: kind === "video" ? "video/*" : "audio/*", style: "display:none" }) as HTMLInputElement;
  input.addEventListener("change", () => {
    const f = input.files?.[0];
    if (f) void insertMediaFile(f, kind);
    input.remove();
  });
  input.addEventListener("cancel", () => input.remove());
  document.body.append(input);
  input.click();
}

/** Loads a video or sound far enough to know its size, and takes a picture of a video near its start. */
function lookAt(url: string, kind: "video" | "audio"): Promise<{ w: number; h: number; poster?: string } | null> {
  return new Promise((resolve) => {
    const m = document.createElement(kind);
    const timer = setTimeout(() => done(null), 15000);
    const done = (r: { w: number; h: number; poster?: string } | null) => {
      clearTimeout(timer);
      m.onerror = m.onseeked = m.onloadeddata = m.onloadedmetadata = null;
      m.removeAttribute("src");
      m.load();
      resolve(r);
    };
    m.muted = true;
    m.preload = "auto";
    m.onerror = () => done(null);
    if (m instanceof HTMLVideoElement) {
      m.onloadeddata = () => {
        // A file with sound but no picture this device can show has no size.
        if (!m.videoWidth) return done(null);
        m.onseeked = () => {
          const k = Math.min(1, 1280 / Math.max(m.videoWidth, m.videoHeight));
          const c = document.createElement("canvas");
          c.width = Math.round(m.videoWidth * k);
          c.height = Math.round(m.videoHeight * k);
          c.getContext("2d")!.drawImage(m, 0, 0, c.width, c.height);
          done({ w: m.videoWidth, h: m.videoHeight, poster: c.toDataURL("image/jpeg", 0.85) });
        };
        m.currentTime = Math.min(1, (Number.isFinite(m.duration) ? m.duration : 1) / 4);
      };
    } else m.onloadedmetadata = () => done({ w: 72, h: 72 });
    m.src = url;
  });
}

export async function insertMediaFile(f: File, kind: "video" | "audio" = f.type.startsWith("audio/") ? "audio" : "video") {
  if (f.size > MAX_MEDIA_MB * 1024 * 1024) {
    return alertBox("That file is too big", `Videos and sounds can be up to ${MAX_MEDIA_MB} MB, and this one is ${Math.round(f.size / 1024 / 1024)} MB. Trim it or save it at a lower quality first.`);
  }
  const mime = /\.mov$/i.test(f.name) ? "video/quicktime" : f.type || (kind === "video" ? "video/mp4" : "audio/mpeg");
  // Same change of name as when it plays: see renderMedia.
  const url = URL.createObjectURL(new Blob([f], { type: mime === "video/quicktime" ? "video/mp4" : mime }));
  const info = await lookAt(url, kind);
  URL.revokeObjectURL(url);
  if (!info) return alertBox("Couldn't add the file", kind === "video" ? "This video can't be played here. Save it as an MP4 (H.264) video and try again." : "This sound can't be played here. Save it as an MP3 file and try again.");
  const src = await new Promise<string>((res) => {
    const r = new FileReader();
    r.onload = () => res(String(r.result).replace(/^data:[^,]*,/, `data:${mime};base64,`));
    r.readAsDataURL(f);
  });
  const k = kind === "video" ? Math.min((S.pres.width * 0.6) / info.w, (S.pres.height * 0.6) / info.h) : 1;
  const w = Math.round(info.w * k), hh = Math.round(info.h * k);
  const el: MediaEl = { id: newId(), type: "media", media: kind, src, x: Math.round((S.pres.width - w) / 2), y: Math.round((S.pres.height - hh) / 2), w, h: hh, ...(info.poster ? { poster: info.poster } : {}) };
  ops.insertEl(el);
  toast(`${kind === "video" ? "Video" : "Sound"} added. It plays in the slide show.`);
}

/** Uses a picture of the user's choice as the still for a video. */
export async function changePoster() {
  const el = ops.selEls().find((e) => e.type === "media" && e.media === "video");
  const f = el && (await window.api.pickImage());
  if (!el || !f) return;
  let poster = await downscale(f.dataUrl);
  if (!/^data:image\/(png|jpeg)/.test(poster)) {
    const img = new Image();
    img.src = poster;
    await img.decode().catch(() => undefined);
    const c = document.createElement("canvas");
    c.width = img.naturalWidth || 1280;
    c.height = img.naturalHeight || 720;
    c.getContext("2d")!.drawImage(img, 0, 0, c.width, c.height);
    poster = c.toDataURL("image/png");
  }
  ops.update("Poster", (e) => { if (e.type === "media") e.poster = poster; }, [el]);
}

// ---------- tables ----------

export function tableMenu(anchor?: HTMLElement, target: El | null = ops.placeholderTarget()) {
  const label = h("div", { class: "popup-title" }, "Insert Table");
  const grid = h("div", { class: "table-grid" });
  for (let r = 0; r < 8; r++) for (let c = 0; c < 10; c++) {
    const cell = h("div", { class: "tg-cell", "data-r": r, "data-c": c });
    cell.addEventListener("mouseenter", () => {
      grid.querySelectorAll<HTMLElement>(".tg-cell").forEach((x) => x.classList.toggle("on", +x.dataset.r! <= r && +x.dataset.c! <= c));
      label.textContent = `${c + 1} × ${r + 1} Table`;
    });
    cell.addEventListener("click", () => { closePopups(); insertTable(r + 1, c + 1, target); });
    grid.append(cell);
  }
  popupMenu(anchor ?? document.querySelector<HTMLElement>(".ribbon")!, [label, grid, "sep", { label: "Insert Table…", icon: "Table", run: () => tableDialog(target) }]);
}

async function tableDialog(target: El | null) {
  const cols = h("input", { class: "input", type: "number", min: "1", max: "20", value: "4" }) as HTMLInputElement;
  const rows = h("input", { class: "input", type: "number", min: "1", max: "50", value: "4" }) as HTMLInputElement;
  const d = openDialog("Insert Table", [h("div", { class: "grid2" }, h("label", { class: "field" }, h("span", {}, "Columns"), cols), h("label", { class: "field" }, h("span", {}, "Rows"), rows))],
    [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 320 });
  if ((await d.result) === "ok") insertTable(Math.max(1, Math.min(50, +rows.value || 2)), Math.max(1, Math.min(20, +cols.value || 2)), target);
}

export function insertTable(rows: number, cols: number, target: El | null = ops.placeholderTarget()) {
  const t = ops.makeTable(rows, cols, target ? { x: target.x, y: target.y, w: target.w } : undefined);
  ops.insertEl(t, target);
}

type TableAction = "rowAbove" | "rowBelow" | "colLeft" | "colRight" | "delRow" | "delCol" | "distribute";

/** Changes the selected table at the cell being edited (or the last row/column). */
export function tableEdit(action: TableAction) {
  const el = ops.selEls().find((e) => e.type === "table") as TableEl | undefined;
  if (!el) return toast("Select a table first.");
  const td = document.querySelector<HTMLElement>(`.slide .el[data-id="${el.id}"] td.cell-editing`);
  const r = td ? +td.dataset.r! : el.rows.length - 1;
  const c = td ? +td.dataset.c! : el.rows[0].length - 1;
  if (S.editing) text.commitEdit();
  ops.update("Table", (e) => {
    if (e.type !== "table") return;
    const rowH = e.h / Math.max(1, e.rows.length);
    switch (action) {
      case "rowAbove": case "rowBelow":
        e.rows.splice(action === "rowAbove" ? r : r + 1, 0, e.rows[0].map(() => ({ text: "" })));
        e.h += rowH;
        break;
      case "colLeft": case "colRight": {
        const at = action === "colLeft" ? c : c + 1;
        e.rows.forEach((row) => row.splice(at, 0, { text: "" }));
        const w = e.w / (e.colW.length + 1);
        e.colW = e.colW.map((x) => x * (1 - 1 / (e.colW.length + 1)));
        e.colW.splice(at, 0, w);
        break;
      }
      case "delRow":
        if (e.rows.length > 1) { e.rows.splice(r, 1); e.h -= rowH; }
        break;
      case "delCol":
        if (e.colW.length > 1) {
          e.rows.forEach((row) => row.splice(c, 1));
          const gone = e.colW.splice(c, 1)[0];
          e.colW = e.colW.map((x) => x + gone / e.colW.length);
        }
        break;
      case "distribute":
        e.colW = e.colW.map(() => e.w / e.colW.length);
        break;
    }
  }, [el]);
}

// ---------- charts ----------

const CHART_TYPES: [ChartKind, string, string][] = [["column", "Column", "ChartColumn"], ["bar", "Bar", "ChartBar"], ["line", "Line", "ChartLine"], ["area", "Area", "ChartArea"], ["pie", "Pie", "ChartPie"], ["doughnut", "Doughnut", "Donut"]];

export async function insertChartDialog(target: El | null = ops.placeholderTarget()) {
  let kind: ChartKind = "column";
  const preview = h("div", { class: "chart-preview" });
  const types = h("div", { class: "chart-types" });
  const draw = () => {
    types.querySelectorAll(".chart-type").forEach((b) => b.classList.toggle("active", (b as HTMLElement).dataset.k === kind));
    preview.innerHTML = "";
    const c = ops.makeChart(kind, { x: 0, y: 0, w: 520, h: 280 });
    preview.append(chartSvg(c, S.pres.theme, "#333333", S.pres.theme.fonts.body));
  };
  for (const [k, label, ico] of CHART_TYPES) types.append(h("button", { class: "chart-type", "data-k": k, onclick: () => { kind = k; draw(); } }, icon(ico, 22), label));
  draw();
  const d = openDialog("Insert Chart", [types, preview, h("p", { class: "muted small" }, "You can type your own figures next.")], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 600 });
  if ((await d.result) !== "ok") return;
  const c = ops.makeChart(kind, target ? { x: target.x, y: target.y, w: target.w, h: target.h } : undefined);
  ops.insertEl(c, target);
  editChart(c);
}

/** A small spreadsheet for a chart's figures. */
export async function editChart(el: El) {
  if (el.type !== "chart") return;
  const c = JSON.parse(JSON.stringify(el)) as ChartEl;
  const title = h("input", { class: "input", value: c.title ?? "", placeholder: "Chart title" }) as HTMLInputElement;
  const table = h("table", { class: "chart-data" });
  const render = () => {
    table.innerHTML = "";
    const head = h("tr", {}, h("th", {}, ""), ...c.series.map((s, i) => h("th", {}, cellInput(s.name, (v) => (c.series[i].name = v)), c.series.length > 1 ? h("button", { class: "icon-btn", title: "Remove series", onclick: () => { c.series.splice(i, 1); render(); } }, icon("X", 12)) : null)));
    table.append(head);
    c.categories.forEach((cat, ri) => {
      table.append(h("tr", {}, h("th", {}, cellInput(cat, (v) => (c.categories[ri] = v))),
        ...c.series.map((s) => h("td", {}, cellInput(String(s.values[ri] ?? ""), (v) => (s.values[ri] = parseFloat(v.replace(/[£$€,%\s]/g, "")) || 0), true))),
        h("td", {}, c.categories.length > 1 ? h("button", { class: "icon-btn", title: "Remove row", onclick: () => { c.categories.splice(ri, 1); c.series.forEach((s) => s.values.splice(ri, 1)); render(); } }, icon("X", 12)) : null)));
    });
  };
  const cellInput = (v: string, set: (v: string) => void, num = false) => {
    const i = h("input", { class: "cell-in" + (num ? " num" : ""), value: v }) as HTMLInputElement;
    i.addEventListener("input", () => set(i.value));
    i.addEventListener("paste", (e) => {
      // Paste a block copied from Excel: rows of tab-separated values.
      const t = e.clipboardData?.getData("text/plain") ?? "";
      if (!t.includes("\t") && !t.includes("\n")) return;
      e.preventDefault();
      const rows = t.trim().split(/\r?\n/).map((r) => r.split("\t"));
      c.categories = rows.slice(1).map((r) => r[0]);
      c.series = rows[0].slice(1).map((name, si) => ({ name, values: rows.slice(1).map((r) => parseFloat((r[si + 1] ?? "").replace(/[£$€,%\s]/g, "")) || 0) }));
      render();
    });
    return i;
  };
  render();
  const d = openDialog("Chart Data", [
    title, table,
    h("div", { class: "row gap" },
      h("button", { class: "btn", onclick: () => { c.categories.push(`Item ${c.categories.length + 1}`); c.series.forEach((s) => s.values.push(0)); render(); } }, icon("Plus", 14), " Row"),
      h("button", { class: "btn", onclick: () => { c.series.push({ name: `Series ${c.series.length + 1}`, values: c.categories.map(() => 0) }); render(); } }, icon("Plus", 14), " Series")),
    h("p", { class: "muted small" }, "Tip: copy a block of cells in Excel and paste it into any box to replace all the figures."),
  ], [{ label: "Cancel", value: "cancel" }, { label: "OK", value: "ok", primary: true }], { width: 620 });
  if ((await d.result) !== "ok") return;
  ops.update("Chart Data", (e) => {
    if (e.type !== "chart") return;
    e.title = title.value.trim() || undefined;
    e.categories = c.categories;
    e.series = c.series;
  }, [el]);
}

// ---------- icons, symbols, dates, WordArt ----------

/** Lucide icons, inserted as pictures coloured with the theme's first accent colour. */
export async function iconsDialog() {
  const names = Object.keys(icons);
  const search = h("input", { class: "input", placeholder: "Search icons (e.g. phone, star, chart)" }) as HTMLInputElement;
  const grid = h("div", { class: "icon-grid" });
  let chosen: string | null = null;
  const render = () => {
    const q = search.value.trim().toLowerCase();
    grid.innerHTML = "";
    const list = (q ? names.filter((n) => n.toLowerCase().includes(q)) : names).slice(0, 240);
    for (const n of list) {
      const b = h("button", { class: "icon-cell" + (chosen === n ? " active" : ""), title: n.replace(/([a-z])([A-Z])/g, "$1 $2"), onclick: () => { chosen = n; render(); } }, icon(n, 26));
      grid.append(b);
    }
  };
  search.addEventListener("input", render);
  render();
  const d = openDialog("Insert Icon", [search, grid], [{ label: "Cancel", value: "cancel" }, { label: "Insert", value: "ok", primary: true }], { width: 640 });
  if ((await d.result) !== "ok" || !chosen) return;
  const svg = icon(chosen, 256);
  svg.setAttribute("stroke", S.pres.theme.colors.accents[0]);
  svg.setAttribute("stroke-width", "1.75");
  svg.setAttribute("xmlns", "http://www.w3.org/2000/svg");
  const src = await svgToPng(svg.outerHTML, 512);
  const el = ops.makeImage(src, 160, 160);
  el.name = `Icon: ${chosen}`;
  ops.insertEl(el);
}

/** Pictures saved as PNG work everywhere (PowerPoint, PDFs, other apps). */
export function svgToPng(svg: string, size: number): Promise<string> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement("canvas");
      c.width = size;
      c.height = size;
      c.getContext("2d")!.drawImage(img, 0, 0, size, size);
      resolve(c.toDataURL("image/png"));
    };
    img.onerror = reject;
    img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
  });
}

const SYMBOLS = "©®™§¶†‡•…–—‘’“”«»€£$¥¢°±×÷≠≈≤≥∞√∑πΩµαβγδλσ←→↑↓↔⇒✓✗★☆♥♦♣♠☺☼♪✉☎⚠½¼¾²³".split("");

export function symbolMenu(anchor?: HTMLElement) {
  const grid = h("div", { class: "symbol-grid" }, ...SYMBOLS.map((s) => h("button", { class: "sym", title: s, onclick: () => { closePopups(); insertText(s); } }, s)));
  popupMenu(anchor!, [grid]);
}

/** Types text at the caret, or adds a text box when nothing is being edited. */
export function insertText(t: string) {
  if (S.editing && text.isEditing()) {
    text.editingInner()?.focus();
    document.execCommand("insertText", false, t);
    return;
  }
  const el = ops.selEls().find((e) => e.type === "text" || e.type === "shape");
  if (el) {
    text.startEdit(el.id);
    document.execCommand("insertText", false, t);
    return;
  }
  const box = ops.makeTextBox(Math.round(S.pres.width / 2 - 200), Math.round(S.pres.height / 2 - 23), 400, 46, t);
  ops.addEls([box]);
}

export function insertDate() {
  insertText(new Date().toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric" }));
}

export function insertWordArt() {
  const el = ops.makeTextBox(Math.round(S.pres.width * 0.15), Math.round(S.pres.height * 0.38), Math.round(S.pres.width * 0.7), 120, "Your text here");
  el.text.size = 66;
  el.text.b = true;
  el.text.color = "@accent1";
  el.text.paras[0].align = "center";
  el.shadow = true;
  ops.addEls([el]);
  setTimeout(() => text.startEdit(el.id, { selectAll: true }), 0);
}

void newId;
void alertBox;
