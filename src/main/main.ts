import { app, BrowserWindow, dialog, ipcMain, Menu, screen, shell, session, type MenuItemConstructorOptions } from "electron";
import { createHash } from "node:crypto";
import { promises as fs } from "node:fs";
import path from "node:path";
import type { AiRequest, DeckFormat, ImageExportRequest, OpenedFile, PageSpec, PdfRequest, PrintRequest, PrintResult, SaveRequest, MenuCommand, SaveFormat, ShowMessage } from "../shared/types";
import { addRecent, getRecent, getSettings, setApiKey, updateSettings } from "./settings";
import { listModels, pullOllamaModel, streamAi } from "./ai";
import { initUpdater, checkForUpdates, installUpdate } from "./updater";

const isE2E = !!process.env.ASD_E2E_DIR;
let win: BrowserWindow | null = null;
let audience: BrowserWindow | null = null;
let dirty = false;
let forceClose = false;
const aiJobs = new Map<string, AbortController>();

const FORMAT_BY_EXT: Record<string, DeckFormat> = {
  ".pptx": "pptx", ".pptm": "pptx", ".ppsx": "pptx", ".potx": "pptx",
};
const BG = "#f3f3f3";


function send(cmd: MenuCommand) {
  win?.webContents.send("menu", cmd);
}

// ---------- window ----------

function createWindow() {
  win = new BrowserWindow({
    width: 1400,
    height: 900,
    minWidth: 900,
    minHeight: 600,
    title: "A.S.D PowerPoint",
    backgroundColor: BG,
    show: false,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      spellcheck: true,
      plugins: true, // built-in PDF viewer for the print preview
    },
  });

  win.loadFile(path.join(__dirname, "../renderer/index.html"));
  win.once("ready-to-show", () => {
    win?.maximize();
    win?.show();
  });

  // Links open in the user's browser, never inside the app.
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//i.test(url)) shell.openExternal(url);
    return { action: "deny" };
  });
  win.webContents.on("will-navigate", (e, url) => {
    if (!url.startsWith("file://")) {
      e.preventDefault();
      if (/^https?:\/\//i.test(url)) shell.openExternal(url);
    }
  });

  // Right-click menu for text being edited (the slide shows its own menu otherwise).
  win.webContents.on("context-menu", (_e, params) => {
    const items: MenuItemConstructorOptions[] = [];
    if (params.misspelledWord) {
      for (const s of params.dictionarySuggestions.slice(0, 5)) items.push({ label: s, click: () => win?.webContents.replaceMisspelling(s) });
      if (!params.dictionarySuggestions.length) items.push({ label: "No suggestions", enabled: false });
      items.push({ label: "Add to dictionary", click: () => win?.webContents.session.addWordToSpellCheckerDictionary(params.misspelledWord) }, { type: "separator" });
    }
    if (params.isEditable) {
      items.push({ role: "cut" }, { role: "copy" }, { role: "paste" }, { type: "separator" }, { role: "selectAll" });
    } else if (params.selectionText) {
      items.push({ role: "copy" });
    }
    if (!app.isPackaged) items.push({ type: "separator" }, { label: "Inspect", click: () => win?.webContents.inspectElement(params.x, params.y) });
    if (items.length) Menu.buildFromTemplate(items).popup();
  });

  win.on("close", async (e) => {
    if (forceClose || !dirty || isE2E) return;
    e.preventDefault();
    const choice = await askDiscard();
    if (choice === "discard") {
      forceClose = true;
      win?.close();
    } else if (choice === "save") {
      send("saveAndClose");
    }
  });
  win.on("closed", () => {
    win = null;
    audience?.destroy();
  });
}

async function askDiscard(): Promise<"save" | "discard" | "cancel"> {
  if (!win) return "discard";
  const { response } = await dialog.showMessageBox(win, {
    type: "warning",
    buttons: ["Save", "Don't Save", "Cancel"],
    defaultId: 0,
    cancelId: 2,
    title: "Unsaved changes",
    message: "Do you want to save your changes to this presentation?",
    detail: "Your changes will be lost if you don't save them.",
  });
  return (["save", "discard", "cancel"] as const)[response];
}

// ---------- file helpers ----------

function e2ePath(name: string) {
  return path.join(process.env.ASD_E2E_DIR!, name);
}

async function readDoc(filePath: string): Promise<OpenedFile> {
  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".ppt" || ext === ".pps" || ext === ".pot") {
    throw new Error("Old PowerPoint 97–2003 files (.ppt) can't be opened. Open the file in PowerPoint and save it as .pptx first.");
  }
  const format = FORMAT_BY_EXT[ext];
  if (!format) throw new Error(`Unsupported file type: ${ext || "(none)"}`);
  const buf = await fs.readFile(filePath);
  return { path: filePath, name: path.basename(filePath), format, data: buf.toString("base64") };
}

const FILTERS: Record<SaveFormat | "pdf" | "png" | "jpeg", Electron.FileFilter> = {
  pptx: { name: "PowerPoint Presentation", extensions: ["pptx"] },
  html: { name: "Web Page", extensions: ["html", "htm"] },
  pdf: { name: "PDF", extensions: ["pdf"] },
  png: { name: "PNG Picture", extensions: ["png"] },
  jpeg: { name: "JPEG Picture", extensions: ["jpg"] },
};

function withExt(name: string, ext: string) {
  return name.replace(/\.[^.\\/]+$/, "") + "." + ext;
}

// ---------- IPC ----------

function registerIpc() {
  ipcMain.handle("file:open", async (_e, filePath?: string) => {
    let target = filePath;
    if (!target) {
      const res = await dialog.showOpenDialog(win!, {
        title: "Open",
        properties: ["openFile"],
        filters: [
          { name: "PowerPoint Presentations", extensions: ["pptx", "pptm", "ppsx", "potx"] },
          { name: "All Files", extensions: ["*"] },
        ],
      });
      if (res.canceled || !res.filePaths[0]) return null;
      target = res.filePaths[0];
    }
    return readDoc(target);
  });

  ipcMain.handle("file:save", async (_e, req: SaveRequest) => {
    let target = req.path ?? null;
    if (!target) {
      const suggested = withExt(req.suggestedName || "Presentation1", req.format);
      if (isE2E) target = e2ePath(suggested);
      else {
        const res = await dialog.showSaveDialog(win!, {
          title: "Save As",
          defaultPath: suggested,
          filters: [FILTERS[req.format]],
        });
        if (res.canceled || !res.filePath) return null;
        target = res.filePath;
      }
    }
    const buf = req.encoding === "base64" ? Buffer.from(req.data, "base64") : Buffer.from(req.data, "utf8");
    await fs.writeFile(target, buf);
    return { path: target, name: path.basename(target), format: req.format };
  });

  ipcMain.handle("file:exportPdf", async (_e, req: PdfRequest) => {
    const suggested = withExt(req.suggestedName || "Presentation1", "pdf");
    let target: string;
    if (isE2E) target = e2ePath(suggested);
    else {
      const res = await dialog.showSaveDialog(win!, { title: "Export PDF", defaultPath: suggested, filters: [FILTERS.pdf] });
      if (res.canceled || !res.filePath) return null;
      target = res.filePath;
    }
    await fs.writeFile(target, await renderPdf(req));
    if (!isE2E) shell.openPath(target);
    return target;
  });

  // Print preview: the same PDF the printer gets, shown in the File ▸ Print page.
  ipcMain.handle("print:preview", async (_e, req: PdfRequest) => {
    const pdf = await renderPdf(req);
    return pdf.toString("base64");
  });

  ipcMain.handle("print:printers", async () => {
    try {
      const list = await win!.webContents.getPrintersAsync();
      return list.map((p) => ({ name: p.name, displayName: p.displayName || p.name, isDefault: !!(p as { isDefault?: boolean }).isDefault }));
    } catch {
      return [];
    }
  });

  ipcMain.handle("file:print", async (_e, req: PrintRequest) => {
    // Named page sizes are the most reliable across Windows printer drivers; custom
    // micron sizes make some drivers fail without showing anything.
    win!.setBackgroundColor("#ffffff");
    return new Promise<PrintResult>((resolve) => {
      win!.webContents.print(
        {
          silent: !!req.deviceName && !req.showDialog,
          deviceName: req.deviceName || undefined,
          copies: Math.max(1, Math.min(99, req.copies || 1)),
          printBackground: true,
          landscape: req.page.orientation === "landscape",
          pageSize: printPageSize(req.page),
          margins: { top: 0, bottom: 0, left: 0, right: 0 },
          ...(req.pageRanges?.length ? { pageRanges: req.pageRanges } : {}),
        },
        (success, failureReason) => {
          win?.setBackgroundColor(BG);
          resolve(success ? { ok: true } : { ok: false, reason: failureReason || "unknown" });
        },
      );
    });
  });

  // Fallback: open the document as a PDF in the default PDF app (Edge, Acrobat…), which can always print.
  ipcMain.handle("print:viaPdf", async (_e, req: PdfRequest) => {
    const name = withExt((req.suggestedName || "Presentation1").replace(/[\\/:*?"<>|]/g, "_"), "pdf");
    const target = path.join(app.getPath("temp"), `ASD-PowerPoint-print-${Date.now()}-${name}`);
    await fs.writeFile(target, await renderPdf(req));
    if (!isE2E) {
      const err = await shell.openPath(target);
      if (err) throw new Error(err);
    }
    return target;
  });

  ipcMain.handle("file:pickImage", async () => {
    const res = await dialog.showOpenDialog(win!, {
      title: "Insert Picture",
      properties: ["openFile"],
      filters: [{ name: "Images", extensions: ["png", "jpg", "jpeg", "gif", "bmp", "webp"] }],
    });
    if (res.canceled || !res.filePaths[0]) return null;
    const p = res.filePaths[0];
    const ext = path.extname(p).slice(1).toLowerCase();
    const mime = ext === "jpg" ? "jpeg" : ext;
    const data = await fs.readFile(p);
    return { name: path.basename(p), dataUrl: `data:image/${mime};base64,${data.toString("base64")}` };
  });

  ipcMain.handle("settings:get", () => getSettings());
  ipcMain.handle("settings:set", async (_e, patch) => {
    const s = await updateSettings(patch);
    return s;
  });
  ipcMain.handle("settings:setApiKey", async (_e, provider: string, key: string | null) => {
    await setApiKey(provider, key);
    return getSettings();
  });
  ipcMain.handle("ai:listModels", (_e, provider: string, opts: { url?: string; freeOnly?: boolean }) => listModels(provider, opts));
  ipcMain.handle("ai:ollamaPull", (e, model: string, url?: string) =>
    pullOllamaModel(model, url, (p) => {
      if (!e.sender.isDestroyed()) e.sender.send("ai:ollamaPull", p);
    }),
  );
  ipcMain.handle("app:version", () => app.getVersion());
  ipcMain.handle("update:check", (_e, manual: boolean) => checkForUpdates(manual));
  ipcMain.on("update:install", () => installUpdate());

  ipcMain.on("ai:start", (e, req: AiRequest) => {
    const ctrl = new AbortController();
    aiJobs.set(req.id, ctrl);
    const reply = (msg: unknown) => {
      if (!e.sender.isDestroyed()) e.sender.send("ai:event", msg);
    };
    streamAi(req, ctrl.signal, (text) => reply({ id: req.id, type: "text", text }))
      .then(() => reply({ id: req.id, type: "done" }))
      .catch((err: unknown) => {
        if (ctrl.signal.aborted) reply({ id: req.id, type: "done" });
        else reply({ id: req.id, type: "error", message: friendlyError(err) });
      })
      .finally(() => aiJobs.delete(req.id));
  });
  ipcMain.on("ai:cancel", (_e, id: string) => aiJobs.get(id)?.abort());

  ipcMain.on("doc:dirty", (_e, isDirty: boolean, title: string) => {
    dirty = isDirty;
    win?.setTitle(`${isDirty ? "• " : ""}${title} – A.S.D PowerPoint`);
  });
  ipcMain.handle("doc:confirmDiscard", () => askDiscard());
  ipcMain.handle("doc:addRecent", (_e, p: string) => addRecent(p));
  ipcMain.handle("doc:getRecent", () => getRecent());
  ipcMain.on("win:fullscreen", () => win?.setFullScreen(!win.isFullScreen()));
  ipcMain.on("win:setFullscreen", (_e, on: boolean) => win?.setFullScreen(!!on));

  ipcMain.handle("export:images", (_e, req: ImageExportRequest) => exportImages(req));

  // Slide show on a second screen: the audience window shows the slides while this window shows the presenter view.
  ipcMain.handle("show:openAudience", async () => {
    const displays = screen.getAllDisplays();
    if (displays.length < 2 || !win) return false;
    const current = screen.getDisplayMatching(win.getBounds());
    const other = displays.find((d) => d.id !== current.id) ?? displays[1];
    audience?.destroy();
    audience = new BrowserWindow({
      x: other.bounds.x,
      y: other.bounds.y,
      width: other.bounds.width,
      height: other.bounds.height,
      fullscreen: true,
      frame: false,
      backgroundColor: "#000000",
      title: "A.S.D PowerPoint Slide Show",
      webPreferences: { preload: path.join(__dirname, "preload.js"), contextIsolation: true, nodeIntegration: false, sandbox: true, autoplayPolicy: "no-user-gesture-required" },
    });
    audience.setMenu(null);
    audience.loadFile(path.join(__dirname, "../renderer/index.html"), { query: { audience: "1" } });
    audience.on("closed", () => {
      audience = null;
      if (win && !win.isDestroyed()) win.webContents.send("show:audienceClosed");
    });
    await new Promise<void>((resolve) => audience!.webContents.once("did-finish-load", () => resolve()));
    return true;
  });
  ipcMain.on("show:closeAudience", () => {
    audience?.destroy();
    audience = null;
  });
  ipcMain.on("show:send", (_e, msg: ShowMessage) => {
    if (audience && !audience.isDestroyed()) audience.webContents.send("show:msg", msg);
  });
  // Keys pressed in the audience window drive the presenter.
  ipcMain.on("show:fromAudience", (_e, msg: ShowMessage) => {
    if (win && !win.isDestroyed()) win.webContents.send("show:msg", msg);
  });

  const recoveryFile = () => path.join(app.getPath("userData"), "recovery.json");
  ipcMain.handle("recovery:write", async (_e, json: string | null) => {
    if (json === null) await fs.rm(recoveryFile(), { force: true });
    else await fs.writeFile(recoveryFile(), json, "utf8");
  });
  ipcMain.handle("recovery:read", async () => {
    try {
      return await fs.readFile(recoveryFile(), "utf8");
    } catch {
      return null;
    }
  });

  const versionDir = (key: string) =>
    path.join(app.getPath("userData"), "versions", createHash("sha1").update(key).digest("hex").slice(0, 16));
  ipcMain.handle("versions:add", async (_e, key: string, json: string) => {
    const dir = versionDir(key);
    await fs.mkdir(dir, { recursive: true });
    await fs.writeFile(path.join(dir, `${Date.now()}.json`), json, "utf8");
    const files = (await fs.readdir(dir)).filter((f) => f.endsWith(".json")).sort();
    // Up to 50 versions, or fewer when videos make them big.
    const MAX_BYTES = 300 * 1024 * 1024;
    let total = 0;
    let kept = 0;
    for (const f of files.reverse()) {
      total += (await fs.stat(path.join(dir, f))).size;
      if (kept < 3 || (kept < 50 && total <= MAX_BYTES)) kept++;
      else await fs.rm(path.join(dir, f), { force: true });
    }
  });
  ipcMain.handle("versions:list", async (_e, key: string) => {
    try {
      const dir = versionDir(key);
      const files = (await fs.readdir(dir)).filter((f) => /^\d+\.json$/.test(f)).sort().reverse();
      return Promise.all(
        files.map(async (f) => ({ id: f, date: new Date(parseInt(f, 10)).toISOString(), size: (await fs.stat(path.join(dir, f))).size })),
      );
    } catch {
      return [];
    }
  });
  ipcMain.handle("versions:get", async (_e, key: string, id: string) => {
    if (!/^\d+\.json$/.test(id)) return null;
    try {
      return await fs.readFile(path.join(versionDir(key), id), "utf8");
    } catch {
      return null;
    }
  });
  ipcMain.on("win:close", () => {
    forceClose = true;
    win?.close();
  });
  ipcMain.on("shell:openExternal", (_e, url: string) => {
    if (/^https?:\/\//i.test(url)) shell.openExternal(url);
  });
}

/** Paper or slide size for printToPDF (inches). */
function pdfPageSize(page: PageSpec) {
  return typeof page.size === "string" ? page.size : { width: page.size.width, height: page.size.height };
}

/** Paper or slide size for webContents.print (microns for custom sizes). */
function printPageSize(page: PageSpec) {
  if (typeof page.size === "string") return page.size;
  // print() wants portrait dimensions plus the landscape flag.
  const w = Math.min(page.size.width, page.size.height), h = Math.max(page.size.width, page.size.height);
  return { width: Math.round(w * 25400), height: Math.round(h * 25400) };
}

async function renderPdf(req: PdfRequest): Promise<Buffer> {
  // The page margins are painted with the window background, so make it white while rendering.
  win!.setBackgroundColor("#ffffff");
  try {
    return await win!.webContents.printToPDF({
      pageSize: pdfPageSize(req.page),
      landscape: typeof req.page.size === "string" && req.page.orientation === "landscape",
      printBackground: true,
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
      preferCSSPageSize: true,
    });
  } finally {
    win!.setBackgroundColor(BG);
  }
}

/** Saves slides as pictures by loading each one in a hidden window and capturing it. */
async function exportImages(req: ImageExportRequest): Promise<string | null> {
  const fmt = req.format;
  const ext = fmt === "jpeg" ? "jpg" : "png";
  let target: string;
  if (isE2E) target = e2ePath(withExt(req.suggestedName, ext));
  else {
    const res = await dialog.showSaveDialog(win!, {
      title: req.pages.length > 1 ? "Export slides as pictures (one file per slide)" : "Save slide as picture",
      defaultPath: withExt(req.suggestedName, ext),
      filters: [FILTERS[fmt]],
    });
    if (res.canceled || !res.filePath) return null;
    target = res.filePath;
  }
  const off = new BrowserWindow({
    show: false,
    width: req.width,
    height: req.height,
    useContentSize: true,
    webPreferences: { offscreen: true, sandbox: true, contextIsolation: true, javascript: false },
  });
  off.webContents.setZoomFactor(1);
  const tmp = path.join(app.getPath("temp"), `asd-pp-slide-${process.pid}.html`);
  const written: string[] = [];
  try {
    for (let i = 0; i < req.pages.length; i++) {
      await fs.writeFile(tmp, req.pages[i], "utf8");
      await off.loadFile(tmp);
      // Give fonts and pictures a moment to settle.
      await off.webContents.executeJavaScript("document.fonts ? document.fonts.ready.then(() => true) : true").catch(() => true);
      await new Promise((r) => setTimeout(r, 120));
      const img = await off.webContents.capturePage({ x: 0, y: 0, width: req.width, height: req.height });
      const sized = img.getSize().width === req.width ? img : img.resize({ width: req.width, height: req.height, quality: "best" });
      const buf = fmt === "jpeg" ? sized.toJPEG(92) : sized.toPNG();
      const file = req.pages.length > 1 ? target.replace(/(\.[^.\\/]+)$/, ` - Slide ${i + 1}$1`) : target;
      await fs.writeFile(file, buf);
      written.push(file);
    }
  } finally {
    off.destroy();
    await fs.rm(tmp, { force: true });
  }
  if (!isE2E && written.length) shell.showItemInFolder(written[0]);
  return written[0] ?? null;
}

function friendlyError(err: unknown): string {
  const status = (err as { status?: number })?.status;
  if (err instanceof Error && err.name === "AiError") return err.message;
  if (status === 401) return "The API key was rejected. Check it in AI ▸ AI Settings.";
  if (status === 429) return "Too many requests right now. Wait a moment and try again.";
  if (status && status >= 500) return "The AI service is having trouble. Try again shortly.";
  const msg = err instanceof Error ? err.message : String(err);
  if (/fetch failed|ECONNREFUSED/i.test(msg)) return "Couldn't reach the AI service. Check your internet connection, or that your local AI app is running.";
  return msg;
}

// ---------- startup ----------

function fileArg(argv: string[]): string | null {
  const candidate = argv.slice(app.isPackaged ? 1 : 2).find((a) => !a.startsWith("-") && FORMAT_BY_EXT[path.extname(a).toLowerCase()]);
  return candidate ? path.resolve(candidate) : null;
}

if (!app.requestSingleInstanceLock() && !isE2E) {
  app.quit();
} else {
  app.on("second-instance", (_e, argv) => {
    const f = fileArg(argv);
    if (win) {
      if (win.isMinimized()) win.restore();
      win.focus();
      if (f) win.webContents.send("open-path", f);
    }
  });

  app.whenReady().then(async () => {
    session.defaultSession.setSpellCheckerLanguages(["en-GB"]);
    // Allow the page to list installed fonts (Local Font Access API).
    session.defaultSession.setPermissionRequestHandler((_wc, permission, cb) => {
        // Clipboard reading lets the ribbon's Paste button work (Ctrl+V uses the paste event instead);
      // full screen is used by slide shows.
      cb((permission as string) === "local-fonts" || permission === "clipboard-sanitized-write" || permission === "clipboard-read" || permission === "fullscreen");
    });
    session.defaultSession.setPermissionCheckHandler((_wc, permission) => ["local-fonts", "clipboard-read", "clipboard-sanitized-write"].includes(permission as string));
    registerIpc();
    // The ribbon replaces the menu bar; shortcuts are handled in the page.
    Menu.setApplicationMenu(null);
    createWindow();
    initUpdater(() => win);
    const f = fileArg(process.argv);
    if (f) win!.webContents.once("did-finish-load", () => win?.webContents.send("open-path", f));
  });

  app.on("window-all-closed", () => {
    for (const c of aiJobs.values()) c.abort();
    audience?.destroy();
    app.quit();
  });
}
