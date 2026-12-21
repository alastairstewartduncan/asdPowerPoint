// Shared application state for the renderer.
import type { AppSettings, SaveFormat } from "../shared/types";
import { SIZE_16_9, type Presentation, type ShapeKind, type Slide } from "./model";
import { THEMES } from "./themes";

export interface CurrentFile {
  path: string | null;
  name: string;
  format: SaveFormat;
}

export type ViewMode = "normal" | "sorter" | "outline";

export const S = {
  pres: { ...SIZE_16_9, theme: THEMES[0], slides: [] } as Presentation,
  settings: null as unknown as AppSettings,
  file: { path: null, name: "Presentation1", format: "pptx" } as CurrentFile,
  dirty: false,
  /** Index of the slide shown in the editor. */
  cur: 0,
  /** Slides selected in the slides pane or sorter (indexes), always including cur. */
  slideSel: [] as number[],
  /** Selected element ids on the current slide. */
  sel: [] as string[],
  /** Element whose text is being edited. */
  editing: null as string | null,
  /** Drawing a new text box or shape with the mouse. */
  insert: null as null | { kind: "text" } | { kind: "shape"; shape: ShapeKind },
  view: "normal" as ViewMode,
  /** Zoom of the editing canvas; null fits the slide to the window. */
  zoom: null as number | null,
  /** The zoom actually in use (after fitting). */
  zoomNow: 1,
  showNotes: true,
  showRuler: false,
  showGrid: false,
  untitledCounter: 1,
  /** Called whenever anything that the UI reflects changes. */
  refresh: () => {},
};

export function curSlide(): Slide {
  return S.pres.slides[Math.min(S.cur, S.pres.slides.length - 1)];
}

export function docKey() {
  return S.file.path ?? `untitled:${S.file.name}`;
}

export function authorName() {
  return S.settings.authorName || "Author";
}
