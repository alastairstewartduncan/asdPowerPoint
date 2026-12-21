import { contextBridge, ipcRenderer, webUtils, type IpcRendererEvent } from "electron";
import type { AiEvent, Api, MenuCommand, OllamaPullProgress, ShowMessage, UpdateStatus } from "../shared/types";

function listen<T>(channel: string, cb: (v: T) => void) {
  const handler = (_e: IpcRendererEvent, v: T) => cb(v);
  ipcRenderer.on(channel, handler);
  return () => {
    ipcRenderer.removeListener(channel, handler);
  };
}

function isAudience() {
  return new URLSearchParams(globalThis.location?.search ?? "").get("audience") === "1";
}

const api: Api = {
  platform: process.platform,
  openFile: (path) => ipcRenderer.invoke("file:open", path),
  saveFile: (req) => ipcRenderer.invoke("file:save", req),
  exportPdf: (req) => ipcRenderer.invoke("file:exportPdf", req),
  exportImages: (req) => ipcRenderer.invoke("export:images", req),
  print: (req) => ipcRenderer.invoke("file:print", req),
  printPreview: (req) => ipcRenderer.invoke("print:preview", req),
  listPrinters: () => ipcRenderer.invoke("print:printers"),
  printViaPdf: (req) => ipcRenderer.invoke("print:viaPdf", req),
  pickImage: () => ipcRenderer.invoke("file:pickImage"),
  getSettings: () => ipcRenderer.invoke("settings:get"),
  setSettings: (patch) => ipcRenderer.invoke("settings:set", patch),
  setApiKey: (provider, key) => ipcRenderer.invoke("settings:setApiKey", provider, key),
  listModels: (provider, opts) => ipcRenderer.invoke("ai:listModels", provider, opts ?? {}),
  pullOllamaModel: (model, url) => ipcRenderer.invoke("ai:ollamaPull", model, url),
  onOllamaPull: (cb) => listen<OllamaPullProgress>("ai:ollamaPull", cb),
  checkForUpdates: (manual) => ipcRenderer.invoke("update:check", manual),
  installUpdate: () => ipcRenderer.send("update:install"),
  onUpdateStatus: (cb) => listen<UpdateStatus>("update:status", cb),
  appVersion: () => ipcRenderer.invoke("app:version"),
  aiStart: (req) => ipcRenderer.send("ai:start", req),
  aiCancel: (id) => ipcRenderer.send("ai:cancel", id),
  onAiEvent: (cb) => listen<AiEvent>("ai:event", cb),
  onMenu: (cb) => listen<MenuCommand>("menu", cb),
  onOpenPath: (cb) => listen<string>("open-path", cb),
  setDirty: (dirty, title) => ipcRenderer.send("doc:dirty", dirty, title),
  confirmDiscard: () => ipcRenderer.invoke("doc:confirmDiscard"),
  addRecent: (path) => ipcRenderer.invoke("doc:addRecent", path),
  getRecent: () => ipcRenderer.invoke("doc:getRecent"),
  writeRecovery: (json) => ipcRenderer.invoke("recovery:write", json),
  readRecovery: () => ipcRenderer.invoke("recovery:read"),
  addVersion: (key, json) => ipcRenderer.invoke("versions:add", key, json),
  listVersions: (key) => ipcRenderer.invoke("versions:list", key),
  getVersion: (key, id) => ipcRenderer.invoke("versions:get", key, id),
  toggleFullscreen: () => ipcRenderer.send("win:fullscreen"),
  setFullscreen: (on) => ipcRenderer.send("win:setFullscreen", on),
  pathForFile: (file) => webUtils.getPathForFile(file),
  closeWindow: () => ipcRenderer.send("win:close"),
  openExternal: (url) => ipcRenderer.send("shell:openExternal", url),
  openAudience: () => ipcRenderer.invoke("show:openAudience"),
  closeAudience: () => ipcRenderer.send("show:closeAudience"),
  // The audience window passes its messages back to the presenter; the presenter sends them on to the audience.
  sendShow: (msg) => ipcRenderer.send(isAudience() ? "show:fromAudience" : "show:send", msg),
  onShow: (cb) => listen<ShowMessage>("show:msg", cb),
  onAudienceClosed: (cb) => listen<void>("show:audienceClosed", cb),
};

contextBridge.exposeInMainWorld("api", api);
