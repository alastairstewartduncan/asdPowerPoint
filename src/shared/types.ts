// Types shared by the main process, the preload bridge and the renderer.
import type { ModelInfo } from "./providers";

/** Formats the app can open. */
export type DeckFormat = "pptx";
/** Formats the app can save or export (PDF and images are handled separately). */
export type SaveFormat = "pptx" | "html";

export interface OpenedFile {
  path: string;
  name: string;
  format: DeckFormat;
  /** Base64 of the file's bytes. */
  data: string;
}

export interface SaveRequest {
  /** Existing path to overwrite; omitted or null asks with a Save As dialog. */
  path?: string | null;
  suggestedName?: string;
  format: SaveFormat;
  data: string;
  encoding: "base64" | "utf8";
}

export interface SaveResult {
  path: string;
  name: string;
  format: SaveFormat;
}

export interface VersionInfo {
  id: string;
  date: string;
  size: number;
}

/** A page for printing or PDF: a named paper size, or a custom size in inches (slides). */
export interface PageSpec {
  size: "A4" | "A3" | "Letter" | "Legal" | "A5" | { width: number; height: number };
  orientation: "portrait" | "landscape";
}

export interface PdfRequest {
  suggestedName?: string;
  page: PageSpec;
}

export interface PrintRequest {
  page: PageSpec;
  /** Printer name; empty means show the Windows print dialog. */
  deviceName?: string;
  copies?: number;
  showDialog?: boolean;
  pageRanges?: { from: number; to: number }[];
}

export type PrintResult = { ok: true } | { ok: false; reason: string };

export interface PrinterInfo {
  name: string;
  displayName: string;
  isDefault: boolean;
}

/** Slides rendered as standalone HTML pages, to be saved as pictures. */
export interface ImageExportRequest {
  suggestedName: string;
  /** Pixel size of each picture. */
  width: number;
  height: number;
  pages: string[];
  format: "png" | "jpeg";
}

export interface AiSettings {
  /** Provider id from shared/providers.ts. */
  provider: string;
  /** Chosen model for each provider. */
  models: Record<string, string>;
  /** Address overrides for local and custom providers. */
  urls: Record<string, string>;
  /** Only list free models where the provider says which are free. */
  freeOnly: boolean;
  /** Which providers have a saved key (the keys themselves never reach the renderer). */
  keys: Record<string, boolean>;
}

export interface OllamaPullProgress {
  model: string;
  status: string;
  /** 0–1 when known. */
  progress?: number;
  done?: boolean;
  error?: string;
}

export interface UpdateStatus {
  state: "idle" | "checking" | "none" | "available" | "downloading" | "ready" | "error" | "portable";
  version?: string;
  progress?: number;
  message?: string;
  url?: string;
}

export interface AppSettings {
  ai: AiSettings;
  authorName: string;
  autosave: boolean;
  darkMode: boolean;
  /** Theme for new presentations. */
  defaultTheme: string;
  /** Slide size for new presentations. */
  defaultSize: "16:9" | "4:3";
  /** Show the presenter view during slide shows. */
  presenterView: boolean;
  /** Check spelling as you type. */
  spellcheck: boolean;
}

export interface AiRequest {
  id: string;
  /** System instructions for the assistant. */
  system: string;
  /** The user's request, including any content from the presentation. */
  prompt: string;
}

export type AiEvent =
  | { id: string; type: "text"; text: string }
  | { id: string; type: "done" }
  | { id: string; type: "error"; message: string };

export type MenuCommand = "saveAndClose";

/** Messages from the presenter window to the audience window during a slide show. */
/** A line drawn on a slide during a show, in slide pixels. */
export interface InkStroke {
  color: string;
  width: number;
  pts: [number, number][];
  /** A highlighter: what's underneath shows through. */
  see?: boolean;
}

export type ShowMessage =
  | { type: "load"; deck: string; slide: number; step: number }
  | { type: "goto"; slide: number; step: number }
  | { type: "screen"; mode: "normal" | "black" | "white" }
  | { type: "pointer"; x: number; y: number; visible: boolean }
  | { type: "ink"; slide: number; strokes: InkStroke[] }
  | { type: "zoom"; k: number; x: number; y: number }
  | { type: "media"; id: string; play: boolean; time: number }
  | { type: "link"; to: string }
  | { type: "nav"; dir: 1 | -1 }
  | { type: "end" };

export interface Api {
  platform: string;
  openFile(path?: string): Promise<OpenedFile | null>;
  saveFile(req: SaveRequest): Promise<SaveResult | null>;
  exportPdf(req: PdfRequest): Promise<string | null>;
  exportImages(req: ImageExportRequest): Promise<string | null>;
  print(req: PrintRequest): Promise<PrintResult>;
  printPreview(req: PdfRequest): Promise<string>;
  listPrinters(): Promise<PrinterInfo[]>;
  printViaPdf(req: PdfRequest): Promise<string>;
  pickImage(): Promise<{ name: string; dataUrl: string } | null>;
  getSettings(): Promise<AppSettings>;
  setSettings(patch: Partial<Omit<AppSettings, "ai">> & { ai?: Partial<AiSettings> }): Promise<AppSettings>;
  setApiKey(provider: string, key: string | null): Promise<AppSettings>;
  listModels(provider: string, opts?: { url?: string; freeOnly?: boolean }): Promise<ModelInfo[]>;
  pullOllamaModel(model: string, url?: string): Promise<void>;
  onOllamaPull(cb: (p: OllamaPullProgress) => void): () => void;
  checkForUpdates(manual: boolean): Promise<UpdateStatus>;
  installUpdate(): void;
  onUpdateStatus(cb: (s: UpdateStatus) => void): () => void;
  appVersion(): Promise<string>;
  aiStart(req: AiRequest): void;
  aiCancel(id: string): void;
  onAiEvent(cb: (e: AiEvent) => void): () => void;
  onMenu(cb: (cmd: MenuCommand) => void): () => void;
  onOpenPath(cb: (path: string) => void): () => void;
  setDirty(dirty: boolean, title: string): void;
  confirmDiscard(): Promise<"save" | "discard" | "cancel">;
  addRecent(path: string): Promise<string[]>;
  getRecent(): Promise<string[]>;
  closeWindow(): void;
  writeRecovery(json: string | null): Promise<void>;
  readRecovery(): Promise<string | null>;
  addVersion(key: string, json: string): Promise<void>;
  listVersions(key: string): Promise<VersionInfo[]>;
  getVersion(key: string, id: string): Promise<string | null>;
  toggleFullscreen(): void;
  setFullscreen(on: boolean): void;
  pathForFile(file: File): string;
  openExternal(url: string): void;
  /** Opens a full-screen audience window on a second display; false when there is only one display. */
  openAudience(): Promise<boolean>;
  closeAudience(): void;
  sendShow(msg: ShowMessage): void;
  onShow(cb: (msg: ShowMessage) => void): () => void;
  /** Fires in the presenter window when the audience window closes. */
  onAudienceClosed(cb: () => void): () => void;
}
