// Renderer entry point: builds the window chrome, the slides pane, the canvas and the notes, and wires everything together.
import "./slide.css";
import "./styles.css";
import { S, curSlide } from "./state";
import { hasText, isAnimated, outerGroup, stackUnits, type El } from "./model";
import { h, icon, popupMenu } from "./ui/dom";
import { buildRibbon, updateRibbon, loadSystemFonts, selectTab } from "./ui/ribbon";
import { buildBackstage, openBackstage, closeBackstage } from "./ui/backstage";
import { buildNotesPane, buildOutline, buildSlidesPane, buildSorter, updateNotes, updateOutline, updateSlidesPane, updateSorter } from "./ui/slides";
import { COMMANDS, handleShortcut, comboOf, run, setZoom } from "./commands";
import { buildAiPanel, updateProviderBadge, updateAiContext } from "./panels/ai";
import { canvasHooks, createCanvas, focusCanvas, isCellEditing, renderCanvas } from "./editor/canvas";
import * as text from "./editor/text";
import * as ops from "./ops";
import * as files from "./fileops";
import * as ins from "./insert";
import { initClipboard } from "./clipboard";
import logoMark from "./assets/logo-mark.png";

async function boot() {
  if (new URLSearchParams(location.search).get("audience") === "1") {
    document.getElementById("splash")?.remove();
    const m = await import("./features/show");
    m.runAudience();
    return;
  }
  S.settings = await window.api.getSettings();
  S.pres = files.blankPresentation();

  const app = document.getElementById("app")!;
  const ribbon = h("div", { class: "ribbon", id: "ribbon" });

  // ----- title bar with quick access toolbar -----
  const qat = h("div", { class: "qat" },
    ...["file.save", "edit.undo", "edit.redo", "show.start"].map((id) => {
      const c = COMMANDS.get(id)!;
      return h("button", { class: "qat-btn", "data-cmd": id, title: `${c.label}${c.shortcut ? ` (${c.shortcut})` : ""}`, onclick: () => run(id) }, icon(c.icon!, 15));
    }));
  const titlebar = h("header", { class: "titlebar" },
    h("img", { class: "logo", src: logoMark, alt: "", title: "A.S.D PowerPoint" }),
    qat,
    h("div", { class: "title-text", id: "title-text" }),
    h("button", { class: "tell-me", title: "Search for commands (Ctrl+Shift+P)", onclick: () => run("view.palette") }, icon("Search", 14), h("span", {}, "Search"), h("kbd", {}, "Ctrl+Shift+P")),
    h("span", { class: "flex" }),
    h("button", { class: "title-btn", title: "Slide show from the current slide (Shift+F5)", onclick: () => run("show.current") }, icon("Play", 15), h("span", {}, "Present")),
    h("button", { class: "title-btn accent", title: "AI Assistant (Ctrl+Shift+A)", onclick: () => run("ai.pane") }, icon("Sparkles", 15), h("span", {}, "AI")),
    h("div", { class: "user-badge", id: "user-badge", title: "Options", onclick: () => run("file.options") }));

  // ----- editing area -----
  const canvasHost = h("div", { class: "canvas-host", id: "canvas-host" });
  const editor = h("div", { class: "editor-col" }, canvasHost, buildNotesPane());
  const normal = h("div", { class: "view-normal" }, buildSlidesPane(), editor);
  const views = h("div", { class: "views" }, normal, buildSorter(), buildOutline());

  // ----- status bar -----
  const zoomSlider = h("input", { type: "range", class: "zoom-slider", min: "10", max: "400", step: "5", value: "100", title: "Zoom" }) as HTMLInputElement;
  zoomSlider.addEventListener("input", () => setZoom(+zoomSlider.value / 100));
  const status = h("footer", { class: "statusbar" },
    h("span", { class: "st-item", id: "st-slide" }),
    h("span", { class: "st-item muted", id: "st-lang" }, "English (United Kingdom)"),
    h("span", { class: "st-item muted", id: "autosave-state" }),
    h("span", { class: "flex" }),
    h("button", { class: "st-btn", id: "st-notes", title: "Show or hide the notes", onclick: () => run("view.notes") }, icon("NotebookPen", 14), " Notes"),
    h("button", { class: "st-icon", "data-view": "normal", title: "Normal", onclick: () => run("view.normal") }, icon("PanelLeft", 15)),
    h("button", { class: "st-icon", "data-view": "sorter", title: "Slide sorter", onclick: () => run("view.sorter") }, icon("LayoutGrid", 15)),
    h("button", { class: "st-icon", "data-view": "outline", title: "Outline view", onclick: () => run("view.outline") }, icon("ListTree", 15)),
    h("button", { class: "st-icon", title: "Slide show (F5)", onclick: () => run("show.current") }, icon("Presentation", 15)),
    h("span", { class: "st-sep" }),
    h("button", { class: "st-icon", title: "Zoom out", onclick: () => run("view.zoomOut") }, icon("Minus", 14)),
    zoomSlider,
    h("button", { class: "st-icon", title: "Zoom in", onclick: () => run("view.zoomIn") }, icon("Plus", 14)),
    h("button", { class: "st-item st-btn zoom-pct", id: "st-zoom", title: "Zoom to 100%", onclick: () => run("view.zoom100") }),
    h("button", { class: "st-icon", title: "Fit slide to window", onclick: () => run("view.fit") }, icon("Scan", 14)));

  const workspace = h("main", { class: "workspace" }, views, buildAiPanel());
  app.append(titlebar, ribbon, workspace, status, buildBackstage());

  createCanvas(canvasHost);
  wireCanvasHooks();
  buildRibbon(ribbon, () => openBackstage());
  initClipboard();
  S.refresh = scheduleRefresh;
  ops.hooks.changed = () => {
    files.markDirty(true);
    files.scheduleBackgroundSaves();
  };
  (window as unknown as { asd: unknown }).asd = { S, run, ops, files, commands: COMMANDS }; // handy for debugging and tests

  wireKeyboard();

  window.api.onMenu(async (cmd) => {
    if (cmd === "saveAndClose" && (await files.savePresentation())) window.api.closeWindow();
  });
  window.api.onOpenPath((p) => files.openPresentation(p));

  // Drag and drop: presentations open, pictures, videos and sounds go on the slide.
  document.addEventListener("dragover", (e) => {
    if (e.dataTransfer?.types.includes("Files")) e.preventDefault();
  });
  document.addEventListener("drop", async (e) => {
    const f = e.dataTransfer?.files?.[0];
    if (!f) return;
    if (/\.(pptx|pptm|ppsx|potx)$/i.test(f.name)) {
      e.preventDefault();
      const path = window.api.pathForFile(f);
      if (path) files.openPresentation(path);
    } else if (f.type.startsWith("image/")) {
      e.preventDefault();
      const url = await new Promise<string>((res) => {
        const r = new FileReader();
        r.onload = () => res(String(r.result));
        r.readAsDataURL(f);
      });
      ins.insertPictureData(url, null);
    } else if (/^(video|audio)\//.test(f.type)) {
      e.preventDefault();
      ins.insertMediaFile(f);
    }
  });

  files.markDirty(false);
  ops.clearHistory();
  refreshNow();
  ops.refit(true);
  focusCanvas();
  loadSystemFonts();
  import("./features/updates").then((m) => m.initUpdates());
  updateProviderBadge();
  const splash = document.getElementById("splash");
  if (splash) {
    splash.classList.add("hide");
    setTimeout(() => splash.remove(), 700);
  }
  await files.checkRecovery();
}

// ---------- canvas hooks ----------

function menuAt(x: number, y: number, items: Parameters<typeof popupMenu>[1]) {
  const anchor = h("div", { style: `position:fixed;left:${x}px;top:${y}px;width:0;height:0` });
  document.body.append(anchor);
  popupMenu(anchor, items, { className: "context" });
  anchor.remove();
}

function cmdItem(id: string, label?: string) {
  const c = COMMANDS.get(id)!;
  return { label: label ?? c.label, icon: c.icon, hint: c.shortcut, run: () => { run(id); focusCanvas(); } };
}

function wireCanvasHooks() {
  canvasHooks.insertInPlaceholder = (kind, ph) => {
    if (kind === "picture") ins.insertPicture(ph);
    else if (kind === "table") ins.tableMenu(undefined, ph);
    else ins.insertChartDialog(ph);
  };
  canvasHooks.editChart = (el) => ins.editChart(el);
  canvasHooks.contextMenu = (e, el) => objectMenu(e, el);
}

function objectMenu(e: MouseEvent, el: El | null) {
  const clip = [cmdItem("edit.cut"), cmdItem("edit.copy"), cmdItem("edit.paste"), cmdItem("edit.pasteText")];
  if (!el) {
    menuAt(e.clientX, e.clientY, [...clip.slice(2), "sep", cmdItem("slide.layout", "Layout"), cmdItem("slide.reset"), cmdItem("slide.background"), "sep", cmdItem("slide.new"), cmdItem("slide.duplicate"), cmdItem("slide.hide"), "sep", cmdItem("view.grid"), cmdItem("design.ideas")]);
    return;
  }
  const items: Parameters<typeof popupMenu>[1] = [...clip, "sep"];
  if (hasText(el)) items.push({ label: "Edit text", icon: "TextCursorInput", run: () => text.startEdit(el.id, { selectAll: false }) });
  if (el.type === "chart") items.push(cmdItem("chart.data"), cmdItem("chart.type"));
  if (el.type === "table") items.push(cmdItem("tbl.rowBelow"), cmdItem("tbl.colRight"), cmdItem("tbl.delRow"), cmdItem("tbl.delCol"));
  if (el.type === "image") items.push(cmdItem("pic.change"), cmdItem("pic.crop"), cmdItem("pic.background"));
  if (el.type === "media") items.push(cmdItem("media.autoplay"), cmdItem("media.loop"));
  if (el.type === "shape" && !el.geom) items.push(cmdItem("shape.change"));
  if (ops.canGroup()) items.push(cmdItem("arr.group"));
  if (ops.canUngroup()) items.push(cmdItem("arr.ungroup"));
  items.push("sep",
    { label: "Bring to Front", icon: "BringToFront", run: () => run("arr.front") },
    { label: "Send to Back", icon: "SendToBack", run: () => run("arr.back") },
    "sep", cmdItem("ins.link", el.link ? "Edit link" : "Link"), cmdItem("shape.alt", "Edit alt text"), cmdItem("shape.size", "Size and position…"),
    "sep", { label: isAnimated(el) ? "Animation…" : "Animate", icon: "Star", run: () => selectTab("animations") },
    cmdItem("edit.duplicate"), cmdItem("edit.delete"));
  menuAt(e.clientX, e.clientY, items);
}

// ---------- keyboard ----------

function wireKeyboard() {
  document.addEventListener("keydown", (e) => {
    if (document.body.classList.contains("showing")) return;
    if (document.body.classList.contains("show-backstage")) {
      if (e.key === "Escape") closeBackstage();
      return;
    }
    if (document.querySelector(".overlay")) return;
    const t = e.target as HTMLElement;
    if (S.editing || isCellEditing()) {
      // Typing in a box: global shortcuts still work (save, bold, undo…), the rest is text.
      if (e.key === "Escape") return;
      handleShortcut(e, false);
      return;
    }
    const inField = t.matches?.("input, textarea, select, [contenteditable='true']");
    if (inField) {
      if (["ctrl+s", "ctrl+shift+p", "ctrl+shift+a", "f1", "f5", "shift+f5", "alt+f5"].includes(comboOf(e))) handleShortcut(e, false);
      return;
    }
    if (handleShortcut(e, true)) return;
    if (t.closest(".thumb-list, .sorter")) return;
    canvasKeys(e);
  }, true);
}

function canvasKeys(e: KeyboardEvent) {
  if (S.view !== "normal") return;
  const els = ops.selEls();
  const k = e.key;
  const ctrl = e.ctrlKey || e.metaKey;
  if (k.startsWith("Arrow")) {
    if (!els.length) {
      if (k === "ArrowDown" || k === "ArrowRight") ops.goToSlide(S.cur + 1);
      else ops.goToSlide(S.cur - 1);
      e.preventDefault();
      return;
    }
    const step = ctrl ? 1 : e.shiftKey ? 50 : 8;
    const dx = k === "ArrowLeft" ? -step : k === "ArrowRight" ? step : 0;
    const dy = k === "ArrowUp" ? -step : k === "ArrowDown" ? step : 0;
    if (e.altKey && (dx || dy)) ops.rotateBy(dx > 0 || dy > 0 ? 15 : -15);
    else ops.nudge(dx, dy);
    e.preventDefault();
    return;
  }
  if (k === "Escape") {
    if (S.insert) S.insert = null;
    ops.select([]);
    e.preventDefault();
    return;
  }
  if (k === "Tab") {
    const slide = curSlide();
    if (!slide.els.length) return;
    // Inside a group, Tab goes through its objects; otherwise it goes from one group or object to the next.
    const g = els.length === 1 ? outerGroup(els[0]) : undefined;
    const units = g ? slide.els.filter((x) => outerGroup(x) === g).map((x) => [x]) : stackUnits(slide.els);
    const i = els.length ? units.findIndex((u) => u.includes(els[0])) : -1;
    const n = units.length;
    ops.select(units[((i + (e.shiftKey ? -1 : 1)) % n + n) % n].map((x) => x.id));
    e.preventDefault();
    return;
  }
  if ((k === "Enter" || k === "F2") && els.length === 1) {
    const el = els[0];
    if (hasText(el)) text.startEdit(el.id, { selectAll: k === "F2" ? false : true });
    else if (el.type === "chart") ins.editChart(el);
    e.preventDefault();
    return;
  }
  if ((k === "Home" || k === "End") && !els.length) {
    ops.goToSlide(k === "Home" ? 0 : S.pres.slides.length - 1);
    e.preventDefault();
    return;
  }
  // Typing with a text object selected replaces its text, as in PowerPoint.
  const altGr = e.ctrlKey && e.altKey;
  if (k.length === 1 && (!ctrl || altGr) && !(e.altKey && !altGr) && els.length === 1 && hasText(els[0])) {
    e.preventDefault();
    text.startEdit(els[0].id, { selectAll: true, type: k });
  }
}

// ---------- refresh ----------

let refreshQueued = false;
function scheduleRefresh() {
  if (refreshQueued) return;
  refreshQueued = true;
  requestAnimationFrame(() => {
    refreshQueued = false;
    refreshNow();
  });
}

function refreshNow() {
  document.body.classList.toggle("dark", S.settings.darkMode);
  document.body.classList.toggle("hide-notes", !S.showNotes);
  document.body.dataset.view = S.view;
  document.getElementById("title-text")!.textContent = `${S.file.name}${S.dirty ? "" : " · Saved"}`;
  document.title = `${S.file.name} – A.S.D PowerPoint`;
  const initials = (S.settings.authorName || "?").split(/\s+/).map((p) => p[0]).join("").slice(0, 2).toUpperCase();
  document.getElementById("user-badge")!.textContent = initials;

  if (S.cur >= S.pres.slides.length) S.cur = Math.max(0, S.pres.slides.length - 1);
  if (!S.slideSel.length) S.slideSel = [S.cur];
  const hidden = curSlide()?.hidden ? " (hidden)" : "";
  document.getElementById("st-slide")!.textContent = `Slide ${S.cur + 1} of ${S.pres.slides.length}${hidden}`;
  document.querySelectorAll<HTMLElement>("button[data-view]").forEach((b) => b.classList.toggle("active", b.dataset.view === S.view));
  document.getElementById("st-notes")!.classList.toggle("active", S.showNotes);
  document.getElementById("st-zoom")!.textContent = `${Math.round(S.zoomNow * 100)}%`;
  (document.querySelector(".zoom-slider") as HTMLInputElement).value = String(Math.round(S.zoomNow * 100));
  const as = document.getElementById("autosave-state");
  if (as && S.dirty) as.textContent = files.canAutosave() ? "AutoSave on" : S.settings.autosave && S.file.path ? "Press Save to keep your changes" : "";

  updateRibbon();
  updateSlidesPane();
  updateSorter();
  updateOutline();
  updateNotes();
  updateAiContext();
  renderCanvas();
  document.getElementById("st-zoom")!.textContent = `${Math.round(S.zoomNow * 100)}%`;
}

// Toolbar buttons must not steal focus (and end an edit).
document.addEventListener("mousedown", (e) => {
  const t = e.target as HTMLElement;
  if (t.closest(".ribbon button, .qat button, .statusbar button, .popup button") && !t.closest("input, select, textarea")) e.preventDefault();
}, true);

boot().catch((err) => {
  document.body.innerHTML = `<pre style="padding:20px;color:#b00">Startup failed:\n${String(err?.stack ?? err)}</pre>`;
});
