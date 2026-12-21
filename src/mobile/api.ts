// window.api for the Android app. The editor talks to this exactly as it talks to the
// Electron main process on Windows; here the work is done by the phone instead.
import type { AiEvent, Api, MenuCommand, OllamaPullProgress, OpenedFile, SaveFormat, UpdateStatus } from "../shared/types";
import { listModels, pullOllamaModel, streamAi } from "../main/ai";
import { Native, type NativeFile } from "./native";
import { pagePicture, printRootPdf } from "./pictures";
import * as settings from "./settings";
import { kvDelete, kvGet, kvKeys, kvSet } from "./store";
import { h, openDialog, toast } from "../renderer/ui/dom";

const REPO = "alastairstewartduncan/asdPowerPoint";

const OOXML = "application/vnd.openxmlformats-officedocument.presentationml";
/** Extensions for files whose name doesn't have one (some apps share them that way). */
const EXT_BY_MIME: Record<string, string> = {
  [`${OOXML}.presentation`]: "pptx",
  [`${OOXML}.slideshow`]: "ppsx",
  [`${OOXML}.template`]: "potx",
  "application/vnd.ms-powerpoint.presentation.macroEnabled.12": "pptm",
};
const MIME: Record<SaveFormat | "pdf", string> = {
  pptx: `${OOXML}.presentation`,
  html: "text/html",
  pdf: "application/pdf",
};
const OPEN_TYPES = [...Object.keys(EXT_BY_MIME), "application/vnd.ms-powerpoint", "application/octet-stream"];

// ---------- helpers ----------

/** Recent-file entries keep the file's name after "#/" so the list can show it. */
function recentEntry(uri: string, name: string) {
  return `${uri}#/${name}`;
}
function uriOf(path: string) {
  const i = path.indexOf("#/");
  return i >= 0 ? path.slice(0, i) : path;
}

function withoutExt(name: string) {
  return name.replace(/\.(pptx|pptm|ppsx|potx|pdf|html?|png|jpe?g)$/i, "");
}
function withExt(name: string, ext: string) {
  return `${withoutExt(name)}.${ext}`;
}

/** The presentation's name for the print queue. */
let docTitle = "Presentation";
function printName() {
  return withoutExt(docTitle);
}

function utf8ToBase64(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

function toOpened(f: NativeFile): OpenedFile {
  let name = f.name || "Presentation";
  const ext = (name.match(/\.([^.]+)$/)?.[1] ?? "").toLowerCase();
  if (/^(ppt|pps|pot)$/.test(ext)) {
    throw new Error("Old PowerPoint 97–2003 files (.ppt) can't be opened. Open the file in PowerPoint and save it as .pptx first.");
  }
  if (!/^(pptx|pptm|ppsx|potx)$/.test(ext)) {
    const byType = EXT_BY_MIME[f.mimeType ?? ""];
    if (!byType) throw new Error(`This app opens PowerPoint presentations (.pptx, .ppsx and .potx). "${name}" isn't one of those.`);
    name = `${name}.${byType}`;
  }
  return { path: recentEntry(f.uri!, name), name, format: "pptx", data: f.data ?? "" };
}

/** Asks where to save, then writes the file. Null when the user cancels. */
async function saveNew(name: string, mimeType: string, data: string): Promise<{ uri: string; name: string } | null> {
  const f = await Native.createDocument({ name, mimeType });
  if (!f.uri) return null;
  await Native.writeDocument({ uri: f.uri, data });
  return { uri: f.uri, name: f.name || name };
}

/** Lets the user pick a file with the phone's file picker, without keeping access to it. */
function pickWithInput(accept: string): Promise<File | null> {
  return new Promise((resolve) => {
    const input = h("input", { type: "file", accept, style: "display:none" }) as HTMLInputElement;
    input.addEventListener("change", () => {
      resolve(input.files?.[0] ?? null);
      input.remove();
    });
    input.addEventListener("cancel", () => {
      resolve(null);
      input.remove();
    });
    document.body.append(input);
    input.click();
  });
}

function fileToDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result));
    r.onerror = () => reject(r.error);
    r.readAsDataURL(file);
  });
}

function clearToast() {
  document.getElementById("toast")?.classList.remove("show");
}

function emitter<T>() {
  const subs = new Set<(v: T) => void>();
  return {
    emit: (v: T) => subs.forEach((cb) => cb(v)),
    on: (cb: (v: T) => void) => {
      subs.add(cb);
      return () => void subs.delete(cb);
    },
  };
}

const aiEvents = emitter<AiEvent>();
const updateEvents = emitter<UpdateStatus>();
const pullEvents = emitter<OllamaPullProgress>();
const openPathEvents = emitter<string>();
const menuEvents = emitter<MenuCommand>();
const aiJobs = new Map<string, AbortController>();
let fullscreen = false;

function friendlyError(err: unknown): string {
  const status = (err as { status?: number })?.status;
  if (err instanceof Error && err.name === "AiError") return err.message;
  if (status === 401) return "The API key was rejected. Check it in AI ▸ AI Settings.";
  if (status === 429) return "Too many requests right now. Wait a moment and try again.";
  if (status && status >= 500) return "The AI service is having trouble. Try again shortly.";
  const msg = err instanceof Error ? err.message : String(err);
  if (/fetch failed|network|connect|resolve host|timeout/i.test(msg)) return "Couldn't reach the AI service. Check your internet connection, or that your local AI app is running and reachable from the phone.";
  return msg;
}

function hashKey(key: string): string {
  let h1 = 0x811c9dc5;
  for (let i = 0; i < key.length; i++) {
    h1 ^= key.charCodeAt(i);
    h1 = Math.imul(h1, 0x01000193);
  }
  return (h1 >>> 0).toString(16).padStart(8, "0");
}

function newer(a: string, b: string): boolean {
  const pa = a.replace(/^v/, "").split(/[.-]/).map((x) => parseInt(x, 10) || 0);
  const pb = b.replace(/^v/, "").split(/[.-]/).map((x) => parseInt(x, 10) || 0);
  for (let i = 0; i < 3; i++) if ((pa[i] ?? 0) !== (pb[i] ?? 0)) return (pa[i] ?? 0) > (pb[i] ?? 0);
  return false;
}

async function checkUpdates(): Promise<UpdateStatus> {
  try {
    const res = await fetch(`https://api.github.com/repos/${REPO}/releases/latest`, {
      headers: { Accept: "application/vnd.github+json" },
      signal: AbortSignal.timeout(15000),
    });
    if (res.status === 404) return { state: "none", version: __APP_VERSION__, message: `You have the latest version (${__APP_VERSION__}).` };
    if (!res.ok) throw new Error(`GitHub returned ${res.status}`);
    const rel = (await res.json()) as { tag_name: string; html_url: string; assets?: { name: string; browser_download_url: string }[] };
    const version = rel.tag_name.replace(/^v/, "");
    const apk = rel.assets?.find((a) => /\.apk$/i.test(a.name));
    if (!newer(version, __APP_VERSION__) || !apk) {
      return { state: "none", version: __APP_VERSION__, message: `You have the latest version (${__APP_VERSION__}).` };
    }
    return { state: "portable", version, url: apk.browser_download_url };
  } catch (err) {
    return { state: "error", message: err instanceof Error ? err.message : String(err) };
  }
}

// ---------- the API ----------

export const androidApi: Api = {
  platform: "android",

  async openFile(path) {
    const f = path ? await Native.readDocument({ uri: uriOf(path) }) : await Native.openDocument({ mimeTypes: OPEN_TYPES });
    if (!f.uri) return null;
    return toOpened(f);
  },

  async saveFile(req) {
    const data = req.encoding === "base64" ? req.data : utf8ToBase64(req.data);
    if (req.path) {
      try {
        const res = await Native.writeDocument({ uri: uriOf(req.path), data });
        return { path: recentEntry(res.uri, res.name), name: res.name, format: req.format };
      } catch (err) {
        // Files opened from an email or a chat are often read-only, so offer Save As. AutoSave
        // (which gives no name) mustn't open the file picker by itself.
        if (!req.suggestedName) throw err;
        toast("This file can't be changed where it is. Choose where to save a copy.", 4500);
      }
    }
    const res = await saveNew(withExt(req.suggestedName || "Presentation1", req.format), MIME[req.format], data);
    return res && { path: recentEntry(res.uri, res.name), name: res.name, format: req.format };
  },

  async exportPdf(req) {
    toast("Making the PDF…", 20000);
    const pdf = await printRootPdf();
    const res = await saveNew(withExt(req.suggestedName || "Presentation1", "pdf"), MIME.pdf, pdf.data);
    clearToast();
    return res && res.uri;
  },

  async exportImages(req) {
    const type = `image/${req.format}`;
    const ext = req.format === "jpeg" ? "jpg" : "png";
    if (req.pages.length === 1) {
      const res = await saveNew(withExt(req.suggestedName, ext), type, await pagePicture(req.pages[0], req.width, req.height, req.format));
      return res && res.uri;
    }
    toast("Choose a folder for the pictures.", 3500);
    const folder = (await Native.pickFolder()).uri;
    if (!folder) return null;
    for (let i = 0; i < req.pages.length; i++) {
      toast(`Saving picture ${i + 1} of ${req.pages.length}…`, 20000);
      const data = await pagePicture(req.pages[i], req.width, req.height, req.format);
      await Native.writeInFolder({ folder, name: `${req.suggestedName} - Slide ${i + 1}.${ext}`, mimeType: type, data });
    }
    return folder;
  },

  async print(req) {
    try {
      toast("Preparing the pages…", 20000);
      const pdf = await printRootPdf(req.pageRanges);
      const res = await Native.printPdf({ name: printName(), ...pdf });
      clearToast();
      return res.cancelled ? { ok: false, reason: "cancelled" } : { ok: true };
    } catch (err) {
      return { ok: false, reason: err instanceof Error ? err.message : String(err) };
    }
  },

  async printPreview() {
    // Android's print screen has its own preview.
    throw new Error("unavailable");
  },

  async listPrinters() {
    return [];
  },

  async printViaPdf(req) {
    await Native.printPdf({ name: withoutExt(req.suggestedName || "Presentation1"), ...(await printRootPdf()) });
    return "";
  },

  async pickImage() {
    const file = await pickWithInput("image/*");
    if (!file) return null;
    return { name: file.name, dataUrl: await fileToDataUrl(file) };
  },

  getSettings: () => settings.getSettings(),
  setSettings: (patch) => settings.updateSettings(patch),
  async setApiKey(provider, key) {
    await settings.setApiKey(provider, key);
    return settings.getSettings();
  },
  listModels: (provider, opts) => listModels(provider, opts ?? {}),
  pullOllamaModel: (model, url) => pullOllamaModel(model, url, (p) => pullEvents.emit(p)),
  onOllamaPull: (cb) => pullEvents.on(cb),

  async checkForUpdates() {
    const s = await checkUpdates();
    return s;
  },
  installUpdate() {
    /* updates are downloaded from the "portable" bar's link */
  },
  onUpdateStatus: (cb) => updateEvents.on(cb),
  appVersion: async () => __APP_VERSION__,

  aiStart(req) {
    const ctrl = new AbortController();
    aiJobs.set(req.id, ctrl);
    streamAi(req, ctrl.signal, (text) => aiEvents.emit({ id: req.id, type: "text", text }))
      .then(() => aiEvents.emit({ id: req.id, type: "done" }))
      .catch((err: unknown) => {
        if (ctrl.signal.aborted) aiEvents.emit({ id: req.id, type: "done" });
        else aiEvents.emit({ id: req.id, type: "error", message: friendlyError(err) });
      })
      .finally(() => aiJobs.delete(req.id));
  },
  aiCancel: (id) => aiJobs.get(id)?.abort(),
  onAiEvent: (cb) => aiEvents.on(cb),
  onMenu: (cb) => menuEvents.on(cb),
  onOpenPath: (cb) => openPathEvents.on(cb),

  setDirty(dirty, title) {
    docTitle = title;
    document.title = `${dirty ? "• " : ""}${title} – A.S.D PowerPoint`;
  },

  async confirmDiscard() {
    const d = openDialog(
      "Unsaved changes",
      h("p", {}, "Do you want to save your changes to this presentation? Your changes will be lost if you don't save them."),
      [
        { label: "Cancel", value: "cancel" },
        { label: "Don't save", value: "discard" },
        { label: "Save", value: "save", primary: true },
      ],
      { width: 420 },
    );
    const v = await d.result;
    return v === "save" || v === "discard" ? v : "cancel";
  },

  addRecent: (p) => settings.addRecent(p),
  getRecent: () => settings.getRecent(),
  closeWindow: () => void Native.minimize(),

  async writeRecovery(json) {
    if (json === null) await kvDelete("recovery");
    else await kvSet("recovery", json);
  },
  async readRecovery() {
    return (await kvGet<string>("recovery")) ?? null;
  },

  // The size is part of the key, so listing versions doesn't have to load them all.
  async addVersion(key, json) {
    const prefix = `ver:${hashKey(key)}:`;
    await kvSet(`${prefix}${Date.now()}:${json.length}`, json);
    // Up to 50 versions, or fewer when videos make them big.
    const MAX_CHARS = 100 * 1024 * 1024;
    let total = 0;
    let kept = 0;
    for (const k of (await kvKeys(prefix)).sort().reverse()) {
      total += +k.split(":").pop()!;
      if (kept < 2 || (kept < 50 && total <= MAX_CHARS)) kept++;
      else await kvDelete(k);
    }
  },
  async listVersions(key) {
    const prefix = `ver:${hashKey(key)}:`;
    return (await kvKeys(prefix)).sort().reverse().map((k) => {
      const id = k.slice(prefix.length);
      const [time, size] = id.split(":").map(Number);
      return { id, date: new Date(time).toISOString(), size };
    });
  },
  async getVersion(key, id) {
    return (await kvGet<string>(`ver:${hashKey(key)}:${id}`)) ?? null;
  },

  toggleFullscreen() {
    fullscreen = !fullscreen;
    void Native.setFullscreen({ on: fullscreen });
  },
  /** Slide shows: full screen, sideways, and the screen stays on. */
  setFullscreen(on) {
    fullscreen = false;
    void Native.setFullscreen({ on, show: on });
  },
  pathForFile: () => "",
  openExternal(url) {
    if (/^https?:\/\//i.test(url)) void Native.openExternal({ url }).catch(() => toast("No web browser was found on this device."));
  },

  // Presenter view shares the phone's screen; there is no separate audience window.
  openAudience: async () => false,
  closeAudience() {},
  sendShow() {},
  onShow: () => () => {},
  onAudienceClosed: () => () => {},
};

// ---------- things the phone does on its own ----------

/** Presentations opened from other apps (Files, Gmail, Drive…). */
export async function watchIncomingFiles() {
  await Native.addListener("openUri", (e) => openPathEvents.emit(e.uri));
  const { uri } = await Native.takeLaunchUri();
  if (uri) openPathEvents.emit(uri);
}

/** Checks GitHub for a newer phone app a little after start-up. */
export function scheduleUpdateCheck() {
  setTimeout(async () => {
    const s = await checkUpdates();
    if (s.state === "portable") updateEvents.emit(s);
  }, 8000);
}

/** Shares the presentation through the phone's share sheet (email, WhatsApp, Drive…). */
export async function sharePresentation(name: string, data: string) {
  await Native.share({ name: withExt(name || "Presentation", "pptx"), mimeType: MIME.pptx, data });
}
