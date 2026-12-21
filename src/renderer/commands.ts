// Every action in the app, used by the ribbon, the keyboard shortcuts and the command palette.
import { hasText, isLine, type El, type Run } from "./model";
import { S, curSlide } from "./state";
import * as ops from "./ops";
import * as files from "./fileops";
import * as ins from "./insert";
import * as dlg from "./dialogs";
import * as clip from "./clipboard";
import * as ai from "./panels/ai";
import * as text from "./editor/text";
import { onPhone, toast } from "./ui/dom";

export interface Command {
  id: string;
  label: string;
  icon?: string;
  group: string;
  shortcut?: string;
  run: (anchor?: HTMLElement) => unknown;
  active?: () => boolean;
  enabled?: () => boolean;
  /** Hidden from the command palette. */
  hidden?: boolean;
}

export const FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];

/** Text formatting where the user is working: the caret while editing, else the selected box. */
export function textStyle() {
  if (S.editing && text.isEditing()) return text.currentRunStyle();
  return ops.runStyleOf(ops.selEls()[0]);
}

const hasSel = () => S.sel.length > 0;
const textSel = () => !!S.editing || ops.selEls().some((e) => hasText(e) || e.type === "table");
const shapeSel = () => ops.selEls().some((e) => e.type === "shape" || e.type === "text");

function stepFont(dir: 1 | -1) {
  const cur = textStyle().size ?? 18;
  const next = dir > 0 ? FONT_SIZES.find((x) => x > cur) ?? cur + 4 : [...FONT_SIZES].reverse().find((x) => x < cur) ?? Math.max(1, cur - 1);
  ops.applyRun(dir > 0 ? "Increase Font Size" : "Decrease Font Size", { size: next });
}

function toggle(key: "b" | "i" | "u" | "s", label: string) {
  const on = !!(textStyle() as Partial<Run>)[key];
  ops.applyRun(label, { [key]: !on });
}

function listToggle(kind: "bullet" | "number") {
  const cur = textStyle().bullet;
  ops.applyPara(kind === "bullet" ? "Bullets" : "Numbering", { bullet: cur === kind ? "none" : kind });
}

function indent(dir: 1 | -1) {
  ops.applyPara("Indent", (p) => ({ level: Math.max(0, Math.min(4, (p.level ?? 0) + dir)) }));
}

let painter: { run: Partial<Run>; fill?: El["type"] extends never ? never : unknown; el?: El } | null = null;
function formatPainter() {
  if (painter) {
    painter = null;
    S.refresh();
    return;
  }
  const el = ops.selEls()[0];
  if (!el) return toast("Select something whose formatting you want to copy.");
  const st = textStyle();
  painter = { run: { b: st.b, i: st.i, u: st.u, s: st.s, color: st.color, size: st.size, font: st.font }, el: JSON.parse(JSON.stringify({ ...el, src: undefined, poster: undefined })) };
  toast(`Format Painter: ${onPhone() ? "tap" : "click"} the object to format.`);
  const once = (ev: PointerEvent) => {
    if (!(ev.target as HTMLElement).closest(".slide-frame")) return;
    window.removeEventListener("pointerup", once, true);
    setTimeout(() => {
      if (!painter) return;
      const p = painter;
      painter = null;
      const src = p.el!;
      ops.update("Format Painter", (e) => {
        if ((e.type === "shape" || e.type === "text") && (src.type === "shape" || src.type === "text")) {
          (e as { fill?: unknown }).fill = (src as { fill?: unknown }).fill;
          (e as { line?: unknown }).line = (src as { line?: unknown }).line;
          e.shadow = src.shadow;
        }
      });
      const run = Object.fromEntries(Object.entries(p.run).filter(([, v]) => v !== undefined)) as Partial<Run>;
      if (Object.keys(run).length) ops.applyRun("Format Painter", { b: false, i: false, u: false, s: false, ...run });
    }, 0);
  };
  setTimeout(() => window.addEventListener("pointerup", once, true), 0);
  S.refresh();
}

export function setZoom(z: number | null) {
  S.zoom = z === null ? null : Math.max(0.1, Math.min(4, Math.round(z * 100) / 100));
  S.refresh();
}

export function setDark(on: boolean) {
  S.settings.darkMode = on;
  window.api.setSettings({ darkMode: on });
  S.refresh();
}

function setView(v: typeof S.view) {
  if (S.editing) text.commitEdit();
  S.view = v;
  S.refresh();
}

const C: Command[] = [
  // File
  { id: "file.new", label: "New presentation", icon: "FilePlus", group: "File", shortcut: "Ctrl+N", run: () => files.newPresentation() },
  { id: "file.open", label: "Open…", icon: "FolderOpen", group: "File", shortcut: "Ctrl+O", run: () => files.openPresentation() },
  { id: "file.save", label: "Save", icon: "Save", group: "File", shortcut: "Ctrl+S", run: () => files.savePresentation() },
  { id: "file.saveAs", label: "Save As…", icon: "Save", group: "File", shortcut: "F12", run: () => files.savePresentation(true) },
  { id: "file.print", label: "Print…", icon: "Printer", group: "File", shortcut: "Ctrl+P", run: () => import("./ui/backstage").then((m) => m.openBackstage("print")) },
  { id: "file.pdf", label: "Export as PDF", icon: "FileDown", group: "File", run: () => files.exportPdf() },
  { id: "file.export.pptx", label: "Export as PowerPoint (.pptx)", icon: "Presentation", group: "File", run: () => files.exportAs("pptx") },
  { id: "file.export.html", label: "Export as web page (.html)", icon: "Globe", group: "File", run: () => files.exportAs("html") },
  { id: "file.export.png", label: "Export slides as pictures (.png)", icon: "Image", group: "File", run: () => files.exportImages("png", "all") },
  { id: "file.export.pngOne", label: "Save this slide as a picture (.png)", icon: "ImageDown", group: "File", run: () => files.exportImages("png", "current") },
  { id: "file.export.jpg", label: "Export slides as JPEG pictures", icon: "Image", group: "File", run: () => files.exportImages("jpeg", "all") },
  { id: "file.history", label: "Version history…", icon: "History", group: "File", run: () => files.showVersionHistory() },
  { id: "file.properties", label: "Presentation properties…", icon: "Info", group: "File", run: () => dlg.showProperties() },
  { id: "file.options", label: "Options…", icon: "Settings", group: "File", run: () => dlg.showOptions() },

  // Edit
  { id: "edit.undo", label: "Undo", icon: "Undo2", group: "Edit", shortcut: "Ctrl+Z", run: () => ops.undo(), enabled: () => ops.canUndo() || !!S.editing },
  { id: "edit.redo", label: "Redo", icon: "Redo2", group: "Edit", shortcut: "Ctrl+Y", run: () => ops.redo(), enabled: () => ops.canRedo() },
  { id: "edit.cut", label: "Cut", icon: "Scissors", group: "Edit", shortcut: "Ctrl+X", run: () => clip.cut() },
  { id: "edit.copy", label: "Copy", icon: "Copy", group: "Edit", shortcut: "Ctrl+C", run: () => clip.copy() },
  { id: "edit.paste", label: "Paste", icon: "ClipboardPaste", group: "Edit", shortcut: "Ctrl+V", run: () => clip.pasteFromButton() },
  { id: "edit.pasteText", label: "Paste as plain text", icon: "ClipboardType", group: "Edit", shortcut: "Ctrl+Shift+V", run: () => clip.pasteFromButton(true) },
  { id: "edit.painter", label: "Format Painter", icon: "Paintbrush", group: "Edit", run: () => formatPainter(), active: () => !!painter },
  { id: "edit.duplicate", label: "Duplicate", icon: "CopyPlus", group: "Edit", shortcut: "Ctrl+D", run: () => (S.sel.length ? ops.duplicateSelected() : ops.duplicateSlides()) },
  { id: "edit.delete", label: "Delete", icon: "Trash2", group: "Edit", shortcut: "Delete", run: () => ops.deleteSelected(), enabled: hasSel },
  { id: "edit.selectAll", label: "Select all", icon: "SquareDashed", group: "Edit", shortcut: "Ctrl+A", run: () => ops.selectAll() },
  { id: "edit.selectionPane", label: "Selection pane…", icon: "Layers", group: "Edit", run: () => dlg.showSelectionPane() },
  { id: "edit.find", label: "Find…", icon: "Search", group: "Edit", shortcut: "Ctrl+F", run: () => dlg.showFindReplace(false) },
  { id: "edit.replace", label: "Replace…", icon: "Replace", group: "Edit", shortcut: "Ctrl+H", run: () => dlg.showFindReplace(true) },

  // Slides
  { id: "slide.new", label: "New slide", icon: "SquarePlus", group: "Slides", shortcut: "Ctrl+M", run: () => ops.addSlide() },
  { id: "slide.duplicate", label: "Duplicate slide", icon: "Copy", group: "Slides", run: () => ops.duplicateSlides() },
  { id: "slide.delete", label: "Delete slide", icon: "Trash2", group: "Slides", run: () => ops.deleteSlides() },
  { id: "slide.hide", label: "Hide slide", icon: "EyeOff", group: "Slides", run: () => ops.toggleHidden(), active: () => !!curSlide()?.hidden },
  { id: "slide.reset", label: "Reset slide", icon: "RotateCcw", group: "Slides", run: () => ops.resetSlide() },
  { id: "slide.layout", label: "Layout…", icon: "LayoutTemplate", group: "Slides", run: (a) => dlg.layoutMenu(a, (l) => ops.setLayout(l)) },
  { id: "slide.up", label: "Move slide up", icon: "ArrowUp", group: "Slides", shortcut: "Ctrl+Shift+Up", run: () => ops.moveSlideBy(-1) },
  { id: "slide.down", label: "Move slide down", icon: "ArrowDown", group: "Slides", shortcut: "Ctrl+Shift+Down", run: () => ops.moveSlideBy(1) },
  { id: "slide.next", label: "Next slide", icon: "ChevronDown", group: "Slides", shortcut: "Page Down", run: () => ops.goToSlide(S.cur + 1) },
  { id: "slide.prev", label: "Previous slide", icon: "ChevronUp", group: "Slides", shortcut: "Page Up", run: () => ops.goToSlide(S.cur - 1) },
  { id: "slide.background", label: "Format background…", icon: "PaintBucket", group: "Design", run: () => dlg.showBackground() },
  { id: "slide.size", label: "Slide size…", icon: "RectangleHorizontal", group: "Design", run: (a) => dlg.slideSizeMenu(a) },
  { id: "slide.footer", label: "Header & footer…", icon: "PanelBottom", group: "Insert", run: () => dlg.showHeaderFooter() },

  // Font
  { id: "fmt.bold", label: "Bold", icon: "Bold", group: "Format", shortcut: "Ctrl+B", run: () => toggle("b", "Bold"), active: () => !!textStyle().b, enabled: textSel },
  { id: "fmt.italic", label: "Italic", icon: "Italic", group: "Format", shortcut: "Ctrl+I", run: () => toggle("i", "Italic"), active: () => !!textStyle().i, enabled: textSel },
  { id: "fmt.underline", label: "Underline", icon: "Underline", group: "Format", shortcut: "Ctrl+U", run: () => toggle("u", "Underline"), active: () => !!textStyle().u, enabled: textSel },
  { id: "fmt.strike", label: "Strikethrough", icon: "Strikethrough", group: "Format", run: () => toggle("s", "Strikethrough"), active: () => !!textStyle().s, enabled: textSel },
  { id: "fmt.sup", label: "Superscript", icon: "Superscript", group: "Format", shortcut: "Ctrl+Shift+=", run: () => ops.applyRun("Superscript", { sup: true }), enabled: () => !!S.editing },
  { id: "fmt.sub", label: "Subscript", icon: "Subscript", group: "Format", shortcut: "Ctrl+=", run: () => ops.applyRun("Subscript", { sub: true }), enabled: () => !!S.editing },
  { id: "fmt.grow", label: "Increase font size", icon: "AArrowUp", group: "Format", shortcut: "Ctrl+]", run: () => stepFont(1), enabled: textSel },
  { id: "fmt.shrink", label: "Decrease font size", icon: "AArrowDown", group: "Format", shortcut: "Ctrl+[", run: () => stepFont(-1), enabled: textSel },
  { id: "fmt.clear", label: "Clear formatting", icon: "RemoveFormatting", group: "Format", shortcut: "Ctrl+Space", run: () => {
    if (S.editing) { document.execCommand("removeFormat"); return; }
    ops.applyRun("Clear Formatting", { b: undefined, i: undefined, u: undefined, s: undefined, color: undefined, size: undefined, font: undefined, highlight: undefined });
  }, enabled: textSel },
  { id: "fmt.case.upper", label: "UPPERCASE", icon: "CaseUpper", group: "Format", run: () => dlg.changeCase("upper") },
  { id: "fmt.case.lower", label: "lowercase", icon: "CaseLower", group: "Format", run: () => dlg.changeCase("lower") },
  { id: "fmt.case.sentence", label: "Sentence case.", icon: "CaseSensitive", group: "Format", run: () => dlg.changeCase("sentence") },
  { id: "fmt.case.title", label: "Capitalise Each Word", icon: "CaseSensitive", group: "Format", run: () => dlg.changeCase("title") },

  // Paragraph
  { id: "para.bullets", label: "Bullets", icon: "List", group: "Paragraph", run: () => listToggle("bullet"), active: () => textStyle().bullet === "bullet", enabled: textSel },
  { id: "para.numbers", label: "Numbering", icon: "ListOrdered", group: "Paragraph", run: () => listToggle("number"), active: () => textStyle().bullet === "number", enabled: textSel },
  { id: "para.indent", label: "Increase list level", icon: "IndentIncrease", group: "Paragraph", shortcut: "Alt+Shift+Right", run: () => indent(1), enabled: textSel },
  { id: "para.outdent", label: "Decrease list level", icon: "IndentDecrease", group: "Paragraph", shortcut: "Alt+Shift+Left", run: () => indent(-1), enabled: textSel },
  { id: "para.left", label: "Align left", icon: "AlignLeft", group: "Paragraph", shortcut: "Ctrl+L", run: () => ops.applyPara("Align", { align: "left" }), active: () => textStyle().align === "left", enabled: textSel },
  { id: "para.center", label: "Centre", icon: "AlignCenter", group: "Paragraph", shortcut: "Ctrl+E", run: () => ops.applyPara("Align", { align: "center" }), active: () => textStyle().align === "center", enabled: textSel },
  { id: "para.right", label: "Align right", icon: "AlignRight", group: "Paragraph", shortcut: "Ctrl+R", run: () => ops.applyPara("Align", { align: "right" }), active: () => textStyle().align === "right", enabled: textSel },
  { id: "para.justify", label: "Justify", icon: "AlignJustify", group: "Paragraph", shortcut: "Ctrl+J", run: () => ops.applyPara("Align", { align: "justify" }), active: () => textStyle().align === "justify", enabled: textSel },
  { id: "para.top", label: "Align text to top", icon: "AlignVerticalJustifyStart", group: "Paragraph", run: () => ops.setVAlign("top"), enabled: shapeSel },
  { id: "para.middle", label: "Align text to middle", icon: "AlignVerticalJustifyCenter", group: "Paragraph", run: () => ops.setVAlign("middle"), enabled: shapeSel },
  { id: "para.bottom", label: "Align text to bottom", icon: "AlignVerticalJustifyEnd", group: "Paragraph", run: () => ops.setVAlign("bottom"), enabled: shapeSel },
  { id: "para.spacing", label: "Line spacing…", icon: "ArrowUpDown", group: "Paragraph", run: (a) => dlg.lineSpacingMenu(a), enabled: textSel },
  { id: "para.columns", label: "Columns…", icon: "Columns2", group: "Paragraph", run: (a) => dlg.columnsMenu(a), enabled: shapeSel },
  { id: "para.autofit", label: "Shrink text on overflow", icon: "Shrink", group: "Paragraph", run: () => dlg.toggleAutofit(), active: () => { const e = ops.selEls()[0]; return !!e && e.type === "text" && !e.text.noAutofit; }, enabled: () => ops.selEls().some((e) => e.type === "text") },

  // Insert
  { id: "ins.textbox", label: "Text box", icon: "TextCursorInput", group: "Insert", run: () => ins.startInsert({ kind: "text" }), active: () => S.insert?.kind === "text" },
  { id: "ins.picture", label: "Pictures…", icon: "Image", group: "Insert", run: () => ins.insertPicture() },
  { id: "ins.video", label: "Video…", icon: "Film", group: "Insert", run: () => ins.insertMedia("video") },
  { id: "ins.audio", label: "Audio…", icon: "Volume2", group: "Insert", run: () => ins.insertMedia("audio") },
  { id: "ins.table", label: "Table…", icon: "Table", group: "Insert", run: (a) => ins.tableMenu(a) },
  { id: "ins.chart", label: "Chart…", icon: "ChartColumn", group: "Insert", run: () => ins.insertChartDialog() },
  { id: "ins.shapes", label: "Shapes", icon: "Shapes", group: "Insert", run: (a) => ins.shapesMenu(a) },
  { id: "ins.icons", label: "Icons…", icon: "Smile", group: "Insert", run: () => ins.iconsDialog() },
  { id: "ins.link", label: "Link…", icon: "Link", group: "Insert", shortcut: "Ctrl+K", run: () => dlg.editLink() },
  { id: "ins.symbol", label: "Symbol", icon: "Omega", group: "Insert", run: (a) => ins.symbolMenu(a) },
  { id: "ins.date", label: "Date & time", icon: "CalendarDays", group: "Insert", run: () => ins.insertDate() },
  { id: "ins.slideNumber", label: "Slide number", icon: "Hash", group: "Insert", run: () => dlg.showHeaderFooter() },
  { id: "ins.wordart", label: "WordArt", icon: "Type", group: "Insert", run: () => ins.insertWordArt() },

  // Arrange
  { id: "arr.group", label: "Group", icon: "Group", group: "Arrange", shortcut: "Ctrl+G", run: () => ops.group(), enabled: () => ops.canGroup() },
  { id: "arr.ungroup", label: "Ungroup", icon: "Ungroup", group: "Arrange", shortcut: "Ctrl+Shift+G", run: () => ops.ungroup(), enabled: () => ops.canUngroup() },
  { id: "arr.front", label: "Bring to front", icon: "BringToFront", group: "Arrange", shortcut: "Ctrl+Shift+]", run: () => ops.order("front"), enabled: hasSel },
  { id: "arr.back", label: "Send to back", icon: "SendToBack", group: "Arrange", shortcut: "Ctrl+Shift+[", run: () => ops.order("back"), enabled: hasSel },
  { id: "arr.forward", label: "Bring forward", icon: "ArrowUpFromLine", group: "Arrange", run: () => ops.order("forward"), enabled: hasSel },
  { id: "arr.backward", label: "Send backward", icon: "ArrowDownToLine", group: "Arrange", run: () => ops.order("backward"), enabled: hasSel },
  { id: "arr.alignLeft", label: "Align left", icon: "AlignStartVertical", group: "Arrange", run: () => ops.align("left"), enabled: hasSel },
  { id: "arr.alignCenter", label: "Align centre", icon: "AlignCenterVertical", group: "Arrange", run: () => ops.align("center"), enabled: hasSel },
  { id: "arr.alignRight", label: "Align right", icon: "AlignEndVertical", group: "Arrange", run: () => ops.align("right"), enabled: hasSel },
  { id: "arr.alignTop", label: "Align top", icon: "AlignStartHorizontal", group: "Arrange", run: () => ops.align("top"), enabled: hasSel },
  { id: "arr.alignMiddle", label: "Align middle", icon: "AlignCenterHorizontal", group: "Arrange", run: () => ops.align("middle"), enabled: hasSel },
  { id: "arr.alignBottom", label: "Align bottom", icon: "AlignEndHorizontal", group: "Arrange", run: () => ops.align("bottom"), enabled: hasSel },
  { id: "arr.distH", label: "Distribute horizontally", icon: "AlignHorizontalSpaceAround", group: "Arrange", run: () => ops.distribute("h"), enabled: () => S.sel.length > 2 },
  { id: "arr.distV", label: "Distribute vertically", icon: "AlignVerticalSpaceAround", group: "Arrange", run: () => ops.distribute("v"), enabled: () => S.sel.length > 2 },
  { id: "arr.rotR", label: "Rotate right 90°", icon: "RotateCw", group: "Arrange", run: () => ops.rotateBy(90), enabled: hasSel },
  { id: "arr.rotL", label: "Rotate left 90°", icon: "RotateCcw", group: "Arrange", run: () => ops.rotateBy(-90), enabled: hasSel },
  { id: "arr.flipH", label: "Flip horizontal", icon: "FlipHorizontal2", group: "Arrange", run: () => ops.flip("h"), enabled: hasSel },
  { id: "arr.flipV", label: "Flip vertical", icon: "FlipVertical2", group: "Arrange", run: () => ops.flip("v"), enabled: hasSel },

  // Shape format
  { id: "shape.fill", label: "Shape fill", icon: "PaintBucket", group: "Shape Format", run: (a) => dlg.fillMenu(a), enabled: () => ops.selEls().some((e) => (e.type === "shape" && !isLine(e)) || e.type === "text") },
  { id: "shape.outline", label: "Shape outline", icon: "PenLine", group: "Shape Format", run: (a) => dlg.outlineMenu(a), enabled: () => ops.selEls().some((e) => e.type !== "chart" && e.type !== "table" && e.type !== "media") },
  { id: "shape.styles", label: "Shape styles", icon: "Palette", group: "Shape Format", run: (a) => dlg.shapeStylesMenu(a), enabled: () => ops.selEls().some((e) => e.type === "shape" || e.type === "text") },
  { id: "shape.shadow", label: "Shadow", icon: "Layers2", group: "Shape Format", run: () => ops.update("Shadow", (e) => (e.shadow = !e.shadow || undefined)), active: () => !!ops.selEls()[0]?.shadow, enabled: hasSel },
  { id: "shape.change", label: "Change shape", icon: "Shapes", group: "Shape Format", run: (a) => ins.shapesMenu(a, true), enabled: () => ops.selEls().some((e) => e.type === "shape" && !isLine(e)) },
  { id: "shape.size", label: "Size and position…", icon: "Ruler", group: "Shape Format", run: () => dlg.showSizePosition(), enabled: hasSel },
  { id: "shape.alt", label: "Alt text…", icon: "Accessibility", group: "Shape Format", run: () => dlg.editAltText(), enabled: hasSel },
  { id: "pic.mask", label: "Picture shape", icon: "Circle", group: "Picture Format", run: (a) => dlg.pictureShapeMenu(a), enabled: () => ops.selEls().some((e) => e.type === "image") },
  { id: "pic.transparency", label: "Transparency", icon: "Blend", group: "Picture Format", run: (a) => dlg.transparencyMenu(a), enabled: hasSel },
  { id: "pic.resetCrop", label: "Reset picture crop", icon: "Crop", group: "Picture Format", run: () => ops.update("Reset Crop", (e) => { if (e.type === "image") delete e.crop; }), enabled: () => ops.selEls().some((e) => e.type === "image") },
  { id: "pic.crop", label: "Crop…", icon: "Crop", group: "Picture Format", run: () => dlg.showCrop(), enabled: () => ops.selEls().some((e) => e.type === "image") },
  { id: "pic.change", label: "Change picture…", icon: "ImageUp", group: "Picture Format", run: () => ins.changePicture(), enabled: () => ops.selEls().some((e) => e.type === "image") },
  { id: "pic.background", label: "Use as slide background", icon: "Wallpaper", group: "Picture Format", run: () => ins.pictureToBackground(), enabled: () => ops.selEls().some((e) => e.type === "image") },

  // Video and sound
  { id: "media.autoplay", label: "Start automatically", icon: "Play", group: "Media", run: () => ops.update("Start automatically", (e) => { if (e.type === "media") e.autoplay = !e.autoplay || undefined; }), active: () => { const e = ops.selEls().find((x) => x.type === "media"); return e?.type === "media" && !!e.autoplay; }, enabled: () => ops.selEls().some((e) => e.type === "media") },
  { id: "media.loop", label: "Loop until stopped", icon: "Repeat", group: "Media", run: () => ops.update("Loop until stopped", (e) => { if (e.type === "media") e.loop = !e.loop || undefined; }), active: () => { const e = ops.selEls().find((x) => x.type === "media"); return e?.type === "media" && !!e.loop; }, enabled: () => ops.selEls().some((e) => e.type === "media") },
  { id: "media.muted", label: "Mute", icon: "VolumeX", group: "Media", run: () => ops.update("Mute", (e) => { if (e.type === "media") e.muted = !e.muted || undefined; }), active: () => { const e = ops.selEls().find((x) => x.type === "media"); return e?.type === "media" && !!e.muted; }, enabled: () => ops.selEls().some((e) => e.type === "media") },
  { id: "media.poster", label: "Poster picture…", icon: "ImagePlay", group: "Media", run: () => ins.changePoster(), enabled: () => ops.selEls().some((e) => e.type === "media" && e.media === "video") },

  // Table
  { id: "tbl.header", label: "Header row", icon: "PanelTop", group: "Table", run: () => ops.update("Table Style", (e) => { if (e.type === "table") e.header = !e.header; }), active: () => { const e = ops.selEls()[0]; return e?.type === "table" && e.header; } },
  { id: "tbl.banded", label: "Banded rows", icon: "Rows3", group: "Table", run: () => ops.update("Table Style", (e) => { if (e.type === "table") e.banded = !e.banded; }), active: () => { const e = ops.selEls()[0]; return e?.type === "table" && e.banded; } },
  { id: "tbl.color", label: "Table colour", icon: "Palette", group: "Table", run: (a) => dlg.tableColorMenu(a) },
  { id: "tbl.rowAbove", label: "Insert row above", icon: "BetweenHorizontalStart", group: "Table", run: () => ins.tableEdit("rowAbove") },
  { id: "tbl.rowBelow", label: "Insert row below", icon: "BetweenHorizontalEnd", group: "Table", run: () => ins.tableEdit("rowBelow") },
  { id: "tbl.colLeft", label: "Insert column left", icon: "BetweenVerticalStart", group: "Table", run: () => ins.tableEdit("colLeft") },
  { id: "tbl.colRight", label: "Insert column right", icon: "BetweenVerticalEnd", group: "Table", run: () => ins.tableEdit("colRight") },
  { id: "tbl.delRow", label: "Delete row", icon: "Rows2", group: "Table", run: () => ins.tableEdit("delRow") },
  { id: "tbl.delCol", label: "Delete column", icon: "Columns2", group: "Table", run: () => ins.tableEdit("delCol") },
  { id: "tbl.distribute", label: "Distribute columns", icon: "MoveHorizontal", group: "Table", run: () => ins.tableEdit("distribute") },

  // Chart
  { id: "chart.data", label: "Edit chart data…", icon: "Table2", group: "Chart", run: () => { const e = ops.selEls().find((x) => x.type === "chart"); if (e) ins.editChart(e); } },
  { id: "chart.type", label: "Change chart type", icon: "ChartPie", group: "Chart", run: (a) => dlg.chartTypeMenu(a) },
  { id: "chart.legend", label: "Legend", icon: "ListCollapse", group: "Chart", run: () => ops.update("Chart", (e) => { if (e.type === "chart") e.legend = !e.legend; }), active: () => { const e = ops.selEls()[0]; return e?.type === "chart" && e.legend; } },
  { id: "chart.labels", label: "Data labels", icon: "Tag", group: "Chart", run: () => ops.update("Chart", (e) => { if (e.type === "chart") e.labels = !e.labels; }), active: () => { const e = ops.selEls()[0]; return e?.type === "chart" && e.labels; } },
  { id: "chart.stacked", label: "Stacked", icon: "ChartColumnStacked", group: "Chart", run: () => ops.update("Chart", (e) => { if (e.type === "chart") e.stacked = !e.stacked; }), active: () => { const e = ops.selEls()[0]; return e?.type === "chart" && !!e.stacked; } },

  // Design
  { id: "design.themes", label: "Themes…", icon: "Palette", group: "Design", run: (a) => dlg.themeMenu(a) },
  { id: "design.variants", label: "Colour variants", icon: "SwatchBook", group: "Design", run: (a) => dlg.variantMenu(a) },
  { id: "design.fonts", label: "Theme fonts…", icon: "Type", group: "Design", run: (a) => dlg.themeFontsMenu(a) },
  { id: "design.deco", label: "Hide background graphics", icon: "EyeOff", group: "Design", run: () => ops.tx("Background Graphics", () => { const s = curSlide(); s.hideDeco = !s.hideDeco || undefined; }, { structure: true }), active: () => !!curSlide()?.hideDeco },
  { id: "design.ideas", label: "Design ideas (AI)", icon: "Sparkles", group: "Design", run: () => ai.designIdeas() },

  // Transitions & animations
  { id: "trans.preview", label: "Preview transition", icon: "Play", group: "Transitions", run: () => import("./features/show").then((m) => m.previewTransition()) },
  { id: "trans.applyAll", label: "Apply transition to all slides", icon: "CopyCheck", group: "Transitions", run: () => ops.setTransition(curSlide().transition, true) },
  { id: "trans.options", label: "Effect options", icon: "SlidersHorizontal", group: "Transitions", run: (a) => dlg.transitionOptionsMenu(a) },
  { id: "anim.preview", label: "Preview animations", icon: "Play", group: "Animations", run: () => import("./features/show").then((m) => m.previewAnimations()) },
  { id: "anim.emphasis", label: "Emphasis animation", icon: "Activity", group: "Animations", run: (a) => dlg.effectMenu("emph", a), enabled: hasSel },
  { id: "anim.exit", label: "Exit animation", icon: "LogOut", group: "Animations", run: (a) => dlg.effectMenu("exit", a), enabled: hasSel },
  { id: "anim.options", label: "Effect options", icon: "SlidersHorizontal", group: "Animations", run: (a) => dlg.effectOptionsMenu(a), enabled: () => ops.selEls().some((e) => e.anim) },
  { id: "anim.pane", label: "Animation pane…", icon: "ListVideo", group: "Animations", run: () => dlg.showAnimationPane() },
  { id: "anim.earlier", label: "Move animation earlier", icon: "ArrowUp", group: "Animations", run: () => ops.reorderAnimation(-1) },
  { id: "anim.later", label: "Move animation later", icon: "ArrowDown", group: "Animations", run: () => ops.reorderAnimation(1) },
  { id: "anim.none", label: "Remove animation", icon: "Ban", group: "Animations", run: () => ops.setAnimation(null) },

  // Slide show
  { id: "show.start", label: "Slide show from beginning", icon: "Play", group: "Slide Show", shortcut: "F5", run: () => import("./features/show").then((m) => m.startShow(0)) },
  { id: "show.current", label: "Slide show from current slide", icon: "MonitorPlay", group: "Slide Show", shortcut: "Shift+F5", run: () => import("./features/show").then((m) => m.startShow(S.cur)) },
  { id: "show.presenter", label: "Presenter view", icon: "Presentation", group: "Slide Show", shortcut: "Alt+F5", run: () => import("./features/show").then((m) => m.startShow(S.cur, { presenter: true })) },
  { id: "show.usePresenter", label: "Use presenter view", icon: "MonitorSpeaker", group: "Slide Show", run: () => { S.settings.presenterView = !S.settings.presenterView; window.api.setSettings({ presenterView: S.settings.presenterView }); S.refresh(); }, active: () => S.settings.presenterView },
  { id: "show.loop", label: "Loop continuously until Esc", icon: "Repeat", group: "Slide Show", run: () => ops.tx("Set Up Show", () => { S.pres.show = { loop: !S.pres.show?.loop, useTimings: S.pres.show?.useTimings ?? true }; }), active: () => !!S.pres.show?.loop },
  { id: "show.rehearse", label: "Rehearse timings", icon: "Timer", group: "Slide Show", run: () => import("./features/show").then((m) => m.startShow(0, { rehearse: true })) },

  // Review
  { id: "rev.spelling", label: "Check spelling as you type", icon: "SpellCheck", group: "Review", run: () => { S.settings.spellcheck = !S.settings.spellcheck; window.api.setSettings({ spellcheck: S.settings.spellcheck }); S.refresh(); }, active: () => S.settings.spellcheck },
  { id: "rev.stats", label: "Presentation statistics", icon: "ChartNoAxesColumn", group: "Review", run: () => dlg.showStatistics() },
  { id: "rev.check", label: "Slide Check", icon: "ListChecks", group: "Review", shortcut: "F7", run: () => import("./features/check").then((m) => m.showSlideCheck()) },
  { id: "rev.accessibility", label: "Check accessibility", icon: "Accessibility", group: "Review", run: () => dlg.checkAccessibility() },

  // View
  { id: "view.normal", label: "Normal view", icon: "PanelLeft", group: "View", run: () => setView("normal"), active: () => S.view === "normal" },
  { id: "view.sorter", label: "Slide sorter", icon: "LayoutGrid", group: "View", run: () => setView("sorter"), active: () => S.view === "sorter" },
  { id: "view.outline", label: "Outline view", icon: "ListTree", group: "View", run: () => setView("outline"), active: () => S.view === "outline" },
  { id: "view.notes", label: "Notes", icon: "NotebookPen", group: "View", run: () => { S.showNotes = !S.showNotes; S.refresh(); }, active: () => S.showNotes },
  { id: "view.grid", label: "Gridlines", icon: "Grid3x3", group: "View", run: () => { S.showGrid = !S.showGrid; S.refresh(); }, active: () => S.showGrid },
  { id: "view.zoomIn", label: "Zoom in", icon: "ZoomIn", group: "View", shortcut: "Ctrl+Alt+=", run: () => setZoom(S.zoomNow * 1.1) },
  { id: "view.zoomOut", label: "Zoom out", icon: "ZoomOut", group: "View", shortcut: "Ctrl+Alt+-", run: () => setZoom(S.zoomNow / 1.1) },
  { id: "view.fit", label: "Fit slide to window", icon: "Scan", group: "View", run: () => setZoom(null), active: () => S.zoom === null },
  { id: "view.zoom100", label: "Zoom to 100%", icon: "Search", group: "View", run: () => setZoom(1) },
  { id: "view.dark", label: "Dark mode", icon: "Moon", group: "View", run: () => setDark(!S.settings.darkMode), active: () => S.settings.darkMode },
  { id: "view.fullscreen", label: "Full screen", icon: "Maximize", group: "View", shortcut: "F11", run: () => window.api.toggleFullscreen() },
  { id: "view.palette", label: "Command palette", icon: "Command", group: "View", shortcut: "Ctrl+Shift+P", run: () => import("./ui/palette").then((m) => m.openPalette()) },

  // AI
  { id: "ai.pane", label: "AI Assistant", icon: "Sparkles", group: "AI", shortcut: "Ctrl+Shift+A", run: () => ai.toggleAiPane(), active: () => document.body.classList.contains("show-ai") },
  { id: "ai.deck", label: "AI: Create a presentation…", icon: "Wand2", group: "AI", run: () => ai.createDeckDialog() },
  { id: "ai.slides", label: "AI: Add slides about…", icon: "SquarePlus", group: "AI", run: () => ai.addSlidesDialog() },
  { id: "ai.rewrite", label: "AI: Improve this slide", icon: "PenLine", group: "AI", run: () => ai.rewriteSlide("improve") },
  { id: "ai.shorten", label: "AI: Make this slide shorter", icon: "Shrink", group: "AI", run: () => ai.rewriteSlide("shorten") },
  { id: "ai.proofread", label: "AI: Proofread all slides", icon: "SpellCheck2", group: "AI", run: () => ai.proofread() },
  { id: "ai.notes", label: "AI: Write speaker notes for this slide", icon: "NotebookPen", group: "AI", run: () => ai.speakerNotes(false) },
  { id: "ai.notesAll", label: "AI: Write speaker notes for every slide", icon: "NotebookText", group: "AI", run: () => ai.speakerNotes(true) },
  { id: "ai.summary", label: "AI: Summarise the presentation", icon: "ScrollText", group: "AI", run: () => ai.summarise() },
  { id: "ai.translate", label: "AI: Translate this slide…", icon: "Languages", group: "AI", run: () => ai.translateDialog() },
  { id: "ai.settings", label: "AI settings…", icon: "Settings", group: "AI", run: () => dlg.showOptions("ai") },

  // Help
  { id: "help.shortcuts", label: "Keyboard shortcuts", icon: "Keyboard", group: "Help", shortcut: "F1", run: () => dlg.showShortcuts() },
  { id: "help.updates", label: "Check for updates", icon: "RefreshCw", group: "Help", run: () => import("./features/updates").then((m) => m.checkForUpdatesNow()) },
  { id: "help.about", label: "About A.S.D PowerPoint", icon: "Info", group: "Help", run: () => dlg.showAbout() },
];

export const COMMANDS = new Map(C.map((c) => [c.id, c]));

export function run(id: string, anchor?: HTMLElement) {
  const c = COMMANDS.get(id);
  if (!c) throw new Error(`Unknown command ${id}`);
  if (c.enabled && !c.enabled()) return;
  return c.run(anchor);
}

// ---------- keyboard shortcuts ----------

/** Shortcuts that work everywhere, including while typing in a text box. */
const KEYMAP: Record<string, string> = {
  "ctrl+n": "file.new", "ctrl+o": "file.open", "ctrl+s": "file.save", "f12": "file.saveAs", "ctrl+p": "file.print",
  "ctrl+z": "edit.undo", "ctrl+y": "edit.redo", "ctrl+shift+z": "edit.redo",
  "ctrl+f": "edit.find", "ctrl+h": "edit.replace", "ctrl+m": "slide.new",
  "ctrl+b": "fmt.bold", "ctrl+i": "fmt.italic", "ctrl+u": "fmt.underline",
  "ctrl+]": "fmt.grow", "ctrl+[": "fmt.shrink", "ctrl+shift+>": "fmt.grow", "ctrl+shift+<": "fmt.shrink", "ctrl+shift+.": "fmt.grow", "ctrl+shift+,": "fmt.shrink",
  "ctrl+l": "para.left", "ctrl+e": "para.center", "ctrl+r": "para.right", "ctrl+j": "para.justify",
  "ctrl+shift+=": "fmt.sup", "ctrl+shift++": "fmt.sup", "ctrl+=": "fmt.sub",
  "alt+shift+arrowright": "para.indent", "alt+shift+arrowleft": "para.outdent",
  "ctrl+k": "ins.link", "f5": "show.start", "shift+f5": "show.current", "alt+f5": "show.presenter",
  "ctrl+shift+a": "ai.pane", "ctrl+shift+p": "view.palette", "f11": "view.fullscreen", "f1": "help.shortcuts",
  "ctrl+alt+=": "view.zoomIn", "ctrl+alt+-": "view.zoomOut", "f7": "rev.check",
};

/** Shortcuts for slides and objects (not while typing). */
const OBJECT_KEYS: Record<string, string> = {
  "ctrl+d": "edit.duplicate", "ctrl+a": "edit.selectAll", "delete": "edit.delete", "backspace": "edit.delete",
  "ctrl+shift+]": "arr.front", "ctrl+shift+[": "arr.back", "ctrl+shift+}": "arr.front", "ctrl+shift+{": "arr.back",
  "ctrl+g": "arr.group", "ctrl+shift+g": "arr.ungroup",
  "pagedown": "slide.next", "pageup": "slide.prev", "ctrl+shift+arrowup": "slide.up", "ctrl+shift+arrowdown": "slide.down",
  "ctrl+shift+v": "edit.pasteText", "ctrl+ ": "fmt.clear",
};

export function comboOf(ev: KeyboardEvent) {
  const k = ev.key.length === 1 ? ev.key.toLowerCase() : ev.key.toLowerCase();
  return `${ev.ctrlKey || ev.metaKey ? "ctrl+" : ""}${ev.altKey ? "alt+" : ""}${ev.shiftKey ? "shift+" : ""}${k}`;
}

export function handleShortcut(ev: KeyboardEvent, objects: boolean): boolean {
  if (document.querySelector(".overlay")) return false;
  const combo = comboOf(ev);
  const id = KEYMAP[combo] ?? (objects ? OBJECT_KEYS[combo] : undefined);
  if (!id) return false;
  ev.preventDefault();
  run(id);
  return true;
}

export function shortcutFor(id: string) {
  return COMMANDS.get(id)?.shortcut;
}
