// The ribbon: tabs, groups and controls laid out the way PowerPoint users expect.
import { S, curSlide } from "../state";
import { COMMANDS, FONT_SIZES, run, textStyle } from "../commands";
import { h, icon, onPhone, popupMenu } from "./dom";
import { colorMenu } from "./colors";
import { ANIMATIONS, TRANSITIONS, themePreview } from "../dialogs";
import { THEMES } from "../themes";
import { focusCanvas } from "../editor/canvas";
import * as ops from "../ops";
import { animOf, type Anim, type Transition } from "../model";

type Control = HTMLElement;
type MenuItem = Parameters<typeof popupMenu>[1][number];

function cmdButton(id: string, size: "big" | "small" | "tiny" = "small", label?: string): Control {
  const c = COMMANDS.get(id);
  if (!c) throw new Error(id);
  const text = label ?? c.label;
  const tip = `${c.label}${c.shortcut ? ` (${c.shortcut})` : ""}`;
  return h("button",
    { class: `rb rb-${size}`, "data-cmd": id, title: tip, "aria-label": c.label, onmousedown: (e: MouseEvent) => keepEditing(e), onclick: (ev: MouseEvent) => { run(id, ev.currentTarget as HTMLElement); refocus(); } },
    icon(c.icon ?? "Square", size === "big" ? 26 : 16),
    size === "tiny" ? null : h("span", { class: "rb-label" }, text));
}

/** Ribbon clicks shouldn't take the caret out of the text being edited. */
function keepEditing(e: MouseEvent) {
  if (S.editing) e.preventDefault();
}

/** After a ribbon click, keys should go back to the slide. */
function refocus() {
  if (S.editing) return;
  setTimeout(() => {
    if (!document.querySelector(".overlay, .popup") && !document.body.classList.contains("show-backstage") && !document.activeElement?.closest(".notes-pane, .ai-pane, #ai-pane")) focusCanvas();
  }, 0);
}

function dropButton(label: string, ico: string, onOpen: (anchor: HTMLElement) => void, size: "big" | "small" = "big", title?: string, cmd?: string): Control {
  const btn: HTMLButtonElement = h("button",
    { class: `rb rb-${size} rb-drop`, title: title ?? label, "data-cmd": cmd, onmousedown: (e: MouseEvent) => keepEditing(e), onclick: () => onOpen(btn) },
    icon(ico, size === "big" ? 26 : 16),
    h("span", { class: "rb-label" }, label, icon("ChevronDown", 10)));
  return btn;
}

/** A command button with a drop-down arrow beside it. */
function splitButton(id: string, items: () => MenuItem[], size: "tiny" | "small" = "tiny", label?: string): Control {
  const main = cmdButton(id, size, label);
  const arrow: HTMLButtonElement = h("button", { class: "rb rb-arrow", title: "More options", onmousedown: (e: MouseEvent) => keepEditing(e), onclick: () => popupMenu(arrow, items()) }, icon("ChevronDown", 10));
  return h("div", { class: "rb-split" }, main, arrow);
}

/** A big button with its drop-down underneath, like PowerPoint's Paste and New Slide. */
function bigSplit(id: string, label: string, onArrow: (anchor: HTMLElement) => void): Control {
  const c = COMMANDS.get(id)!;
  const main = h("button", { class: "rb rb-big", "data-cmd": id, title: `${c.label}${c.shortcut ? ` (${c.shortcut})` : ""}`, onmousedown: (e: MouseEvent) => keepEditing(e), onclick: () => { run(id); refocus(); } }, icon(c.icon ?? "Square", 26));
  const arrow: HTMLButtonElement = h("button", { class: "rb rb-arrow-big", title: `${label} options`, onmousedown: (e: MouseEvent) => keepEditing(e), onclick: () => onArrow(arrow) }, label, icon("ChevronDown", 10));
  return h("div", { class: "rb-split-big" }, main, arrow);
}

function menuItems(ids: string[]): MenuItem[] {
  return ids.map((id) => {
    if (id === "sep") return "sep";
    const c = COMMANDS.get(id)!;
    return { label: c.label, icon: c.icon, hint: c.shortcut, run: () => { run(id); refocus(); }, checked: c.active?.() };
  });
}

function group(name: string, ...controls: (Control | Control[])[]): HTMLElement {
  return h("div", { class: "rb-group" }, h("div", { class: "rb-group-body" }, ...controls.flat()), h("div", { class: "rb-group-name" }, name));
}

function stack(...controls: Control[]): HTMLElement {
  return h("div", { class: "rb-stack" }, ...controls);
}

function row(...controls: Control[]): HTMLElement {
  return h("div", { class: "rb-row" }, ...controls);
}

// ---------- font controls ----------

const COMMON_FONTS = [
  "Aptos", "Aptos Display", "Aptos Narrow", "Arial", "Arial Black", "Bahnschrift", "Calibri", "Calibri Light", "Cambria", "Candara", "Century Gothic",
  "Comic Sans MS", "Consolas", "Constantia", "Corbel", "Courier New", "Franklin Gothic Medium", "Garamond", "Georgia", "Gill Sans MT",
  "Impact", "Lucida Console", "Palatino Linotype", "Segoe UI", "Segoe UI Light", "Segoe UI Semibold", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana",
];

let fontList: string[] = COMMON_FONTS;

export async function loadSystemFonts() {
  try {
    if (!window.queryLocalFonts) return;
    const fonts = await window.queryLocalFonts();
    const families = [...new Set(fonts.map((f) => f.family))].sort((a, b) => a.localeCompare(b));
    if (families.length) fontList = families;
  } catch {
    /* permission refused: keep the common list */
  }
}

/** An editable drop-down like PowerPoint's font boxes: type a value or pick one from the list. */
function comboBox(opts: { id: string; className: string; title: string; items: () => string[]; renderItem?: (v: string) => HTMLElement | string; onPick: (v: string) => void }): HTMLElement {
  const input = h("input", { class: `rb-input ${opts.className}`, id: opts.id, title: opts.title, spellcheck: false, autocomplete: "off" }) as HTMLInputElement;
  const list = h("div", { class: "combo-list", role: "listbox" });
  const arrow = h("button", { class: "combo-arrow", title: opts.title, tabindex: "-1" }, icon("ChevronDown", 12));
  const wrap = h("div", { class: `rb-combo ${opts.className}-combo` }, input, arrow);
  let open = false;
  let active = -1;
  let shown: string[] = [];
  let typed = false;
  // While editing text, remember the selection so picking a font applies to it.
  let saved: Range | null = null;
  const saveSel = () => {
    const sel = window.getSelection();
    if (S.editing && sel && sel.rangeCount) saved = sel.getRangeAt(0).cloneRange();
  };
  const restoreSel = () => {
    if (!saved || !S.editing) return;
    const inner = document.querySelector<HTMLElement>(".tb-inner[contenteditable]");
    inner?.focus();
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(saved);
    saved = null;
  };

  const render = (filter: string) => {
    const all = opts.items();
    const f = filter.trim().toLowerCase();
    shown = f && typed ? [...all.filter((v) => v.toLowerCase().startsWith(f)), ...all.filter((v) => !v.toLowerCase().startsWith(f) && v.toLowerCase().includes(f))] : all;
    list.innerHTML = "";
    shown.forEach((v) => {
      const item = h("div", { class: "combo-item", role: "option" }, opts.renderItem ? opts.renderItem(v) : v);
      item.addEventListener("mousedown", (e) => {
        e.preventDefault();
        pick(v);
      });
      list.append(item);
    });
    if (!shown.length) list.append(h("div", { class: "combo-empty" }, "No matches"));
    const cur = input.value.trim().toLowerCase();
    active = typed ? (shown.length ? 0 : -1) : shown.findIndex((v) => v.toLowerCase() === cur);
    highlight();
  };
  const highlight = () => {
    list.querySelectorAll(".combo-item").forEach((el, i) => el.classList.toggle("active", i === active));
    (list.children[active] as HTMLElement | undefined)?.scrollIntoView({ block: "nearest" });
  };
  const place = () => {
    const r = wrap.getBoundingClientRect();
    Object.assign(list.style, { left: `${r.left}px`, minWidth: `${Math.max(r.width, opts.className === "font-family" ? 240 : 60)}px` });
    list.style.top = `${Math.max(8, Math.min(r.bottom + 1, window.innerHeight - list.offsetHeight - 8))}px`;
  };
  const show = () => {
    if (!open) {
      document.querySelectorAll(".combo-list").forEach((l) => l.remove());
      document.body.append(list);
      open = true;
    }
    render(input.value);
    place();
    (list.children[active] as HTMLElement | undefined)?.scrollIntoView({ block: "center" });
  };
  const hide = () => {
    list.remove();
    open = false;
    typed = false;
  };
  const pick = (v: string) => {
    input.value = v;
    hide();
    restoreSel();
    opts.onPick(v);
    refocus();
  };
  arrow.addEventListener("mousedown", (e) => {
    e.preventDefault();
    saveSel();
    if (open) hide();
    else {
      typed = false;
      input.focus();
      input.select();
      show();
    }
  });
  input.addEventListener("mousedown", () => {
    saveSel();
    if (!open) setTimeout(() => { typed = false; show(); }, 0);
  });
  input.addEventListener("focus", () => input.select());
  input.addEventListener("blur", () => setTimeout(hide, 120));
  input.addEventListener("input", () => {
    typed = true;
    if (!open) show();
    else render(input.value);
  });
  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault();
      if (!open) return show();
      if (!shown.length) return;
      active = e.key === "ArrowDown" ? Math.min(shown.length - 1, active + 1) : Math.max(0, active - 1);
      highlight();
      input.value = shown[active];
      input.select();
    } else if (e.key === "Enter") {
      e.preventDefault();
      const v = open && active >= 0 && typed ? shown[active] : input.value.trim();
      if (v) pick(v);
      else hide();
    } else if (e.key === "Escape") {
      e.preventDefault();
      hide();
      restoreSel();
      refocus();
    } else if (e.key === "Tab") hide();
  });
  // On a phone the window resizes when the keyboard goes away, which opening this list does.
  window.addEventListener("resize", () => (onPhone() ? open && place() : hide()));
  return wrap;
}

function fontFamilyBox(): HTMLElement {
  return comboBox({
    id: "font-family", className: "font-family", title: "Font",
    items: () => [`${S.pres.theme.fonts.heading} (Headings)`, `${S.pres.theme.fonts.body} (Body)`, ...fontList],
    renderItem: (v) => h("span", { style: `font-family:"${v.replace(/ \((Headings|Body)\)$/, "").replace(/"/g, "")}", "Segoe UI", sans-serif;font-size:14px` }, v),
    onPick: (v) => ops.applyRun("Font", { font: v.replace(/ \((Headings|Body)\)$/, "") }),
  });
}

function fontSizeBox(): HTMLElement {
  return comboBox({
    id: "font-size", className: "font-size", title: "Font size",
    items: () => FONT_SIZES.map(String),
    onPick: (raw) => {
      const v = parseFloat(raw);
      if (v > 0 && v <= 4000) ops.applyRun("Font Size", { size: v });
    },
  });
}

function colorSplit(kind: "text" | "highlight"): HTMLElement {
  let last = kind === "text" ? "#c00000" : "#ffff00";
  const bar = h("span", { class: "color-bar", style: `background:${last}` });
  const apply = (c: string | null) => {
    if (c) {
      last = c;
      bar.style.background = c.startsWith("@") ? "currentColor" : c;
    }
    ops.applyRun(kind === "text" ? "Font Colour" : "Highlight", kind === "text" ? { color: c ?? undefined } : { highlight: c ?? undefined });
  };
  const main = h("button", { class: "rb rb-tiny", title: kind === "text" ? "Font colour" : "Text highlight colour", onmousedown: (e: MouseEvent) => keepEditing(e), onclick: () => apply(last) },
    h("span", { class: "color-ico" }, icon(kind === "text" ? "Baseline" : "Highlighter", 16), bar));
  const arrow: HTMLButtonElement = h("button", { class: "rb rb-arrow", title: "More colours", onmousedown: (e: MouseEvent) => keepEditing(e), onclick: () => {
    colorMenu(arrow, (c) => apply(c), [{ label: kind === "text" ? "Automatic" : "No colour", icon: "Ban", value: null }]);
  } }, icon("ChevronDown", 10));
  return h("div", { class: "rb-split" }, main, arrow);
}

// ---------- galleries ----------

function themeGallery(): HTMLElement {
  const wrap = h("div", { class: "rb-gallery theme-strip" });
  for (const t of THEMES.slice(0, 8)) {
    const tile = h("button", { class: "theme-tile", "data-theme": t.id, title: t.name, onclick: () => ops.setTheme(t) }, themePreview(t, 92));
    wrap.append(tile);
  }
  wrap.append(h("button", { class: "rb rb-arrow gallery-more", title: "All themes", onclick: (e: Event) => run("design.themes", e.currentTarget as HTMLElement) }, icon("ChevronDown", 12)));
  return wrap;
}

function currentTransition(): Transition {
  return curSlide()?.transition ?? { type: "none", dur: 700 };
}

function transitionGallery(): HTMLElement {
  const wrap = h("div", { class: "rb-gallery fx-strip" });
  for (const t of TRANSITIONS) {
    wrap.append(h("button", { class: "fx-tile", "data-transition": t.id, title: t.label, onclick: () => {
      const cur = currentTransition();
      ops.setTransition(t.id === "none" && !cur.advanceAfter ? undefined : { ...cur, type: t.id, dur: cur.type === "none" ? 700 : cur.dur });
      if (t.id !== "none") import("../features/show").then((m) => m.previewTransition());
    } }, icon(t.icon, 22), h("span", {}, t.label)));
  }
  return wrap;
}

function numberBox(id: string, label: string, opts: { min: number; max: number; step: number; suffix: string }, onChange: (v: number) => void): HTMLElement {
  const input = h("input", { class: "rb-input num", id, type: "number", min: String(opts.min), max: String(opts.max), step: String(opts.step), title: label }) as HTMLInputElement;
  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Enter") input.blur();
  });
  input.addEventListener("change", () => {
    const v = parseFloat(input.value);
    if (!isNaN(v)) onChange(Math.max(opts.min, Math.min(opts.max, v)));
    refocus();
  });
  return h("label", { class: "rb-field" }, h("span", {}, label), input, h("span", { class: "muted" }, opts.suffix));
}

function animationGallery(): HTMLElement {
  const wrap = h("div", { class: "rb-gallery fx-strip" });
  wrap.append(h("button", { class: "fx-tile", "data-anim": "none", title: "None", onclick: () => ops.setAnimation(null) }, icon("Ban", 22), h("span", {}, "None")));
  for (const a of ANIMATIONS) {
    wrap.append(h("button", { class: "fx-tile", "data-anim": a.id, title: a.label, onclick: () => {
      ops.setAnimation(a.id);
      import("../features/show").then((m) => m.previewAnimations());
    } }, icon(a.icon, 22), h("span", {}, a.label)));
  }
  return wrap;
}

function animTiming(patch: Partial<Anim>, label: string) {
  ops.updateAnim(label, ops.selEls(), null, patch);
}

function triggerBox(): HTMLElement {
  const sel = h("select", { class: "rb-input", id: "anim-trigger", title: "Start" },
    h("option", { value: "click" }, "On click"), h("option", { value: "with" }, "With previous"), h("option", { value: "after" }, "After previous")) as HTMLSelectElement;
  sel.addEventListener("change", () => {
    animTiming(({ trigger: sel.value as Anim["trigger"] }), "Animation Start");
    refocus();
  });
  return h("label", { class: "rb-field" }, h("span", {}, "Start:"), sel);
}

// ---------- tabs ----------

export interface Tab {
  id: string;
  label: string;
  build: () => HTMLElement[];
  contextual?: () => boolean;
}

const selType = (t: string) => () => ops.selEls().some((e) => e.type === t);

export const TABS: Tab[] = [
  {
    id: "home",
    label: "Home",
    build: () => [
      group("Clipboard",
        bigSplit("edit.paste", "Paste", (a) => popupMenu(a, menuItems(["edit.paste", "edit.pasteText"]))),
        stack(cmdButton("edit.cut"), cmdButton("edit.copy"), cmdButton("edit.painter"))),
      group("Slides",
        bigSplit("slide.new", "New Slide", (a) => import("../dialogs").then((d) => d.layoutMenu(a, (l) => ops.addSlide(l)))),
        stack(dropButton("Layout", "LayoutTemplate", (a) => run("slide.layout", a), "small"), cmdButton("slide.reset", "small", "Reset"), cmdButton("slide.duplicate", "small", "Duplicate"))),
      group("Font",
        stack(
          row(fontFamilyBox(), fontSizeBox(), cmdButton("fmt.grow", "tiny"), cmdButton("fmt.shrink", "tiny"), cmdButton("fmt.clear", "tiny")),
          row(cmdButton("fmt.bold", "tiny"), cmdButton("fmt.italic", "tiny"), cmdButton("fmt.underline", "tiny"), cmdButton("fmt.strike", "tiny"),
            cmdButton("fmt.sup", "tiny"), cmdButton("fmt.sub", "tiny"),
            dropButton("Aa", "CaseSensitive", (a) => popupMenu(a, menuItems(["fmt.case.sentence", "fmt.case.lower", "fmt.case.upper", "fmt.case.title"])), "small", "Change case"),
            colorSplit("highlight"), colorSplit("text")))),
      group("Paragraph",
        stack(
          row(cmdButton("para.bullets", "tiny"), cmdButton("para.numbers", "tiny"), cmdButton("para.outdent", "tiny"), cmdButton("para.indent", "tiny"),
            dropButton("", "ArrowUpDown", (a) => run("para.spacing", a), "small", "Line spacing", "para.spacing"),
            dropButton("", "Columns2", (a) => run("para.columns", a), "small", "Columns", "para.columns")),
          row(cmdButton("para.left", "tiny"), cmdButton("para.center", "tiny"), cmdButton("para.right", "tiny"), cmdButton("para.justify", "tiny"),
            dropButton("", "AlignVerticalJustifyCenter", (a) => popupMenu(a, menuItems(["para.top", "para.middle", "para.bottom"])), "small", "Align text"),
            cmdButton("para.autofit", "tiny")))),
      group("Drawing",
        dropButton("Shapes", "Shapes", (a) => run("ins.shapes", a)),
        dropButton("Arrange", "Layers", (a) => popupMenu(a, menuItems(["arr.group", "arr.ungroup", "sep", "arr.front", "arr.back", "arr.forward", "arr.backward", "sep", "arr.alignLeft", "arr.alignCenter", "arr.alignRight", "arr.alignTop", "arr.alignMiddle", "arr.alignBottom", "sep", "arr.distH", "arr.distV", "sep", "arr.rotR", "arr.rotL", "arr.flipH", "arr.flipV", "sep", "edit.selectionPane"]))),
        dropButton("Quick Styles", "Palette", (a) => run("shape.styles", a), "big", undefined, "shape.styles"),
        stack(dropButton("Shape Fill", "PaintBucket", (a) => run("shape.fill", a), "small", undefined, "shape.fill"), dropButton("Shape Outline", "PenLine", (a) => run("shape.outline", a), "small", undefined, "shape.outline"), cmdButton("shape.shadow", "small", "Shadow"))),
      group("Editing", stack(cmdButton("edit.find", "small", "Find"), cmdButton("edit.replace", "small", "Replace"), dropButton("Select", "MousePointer2", (a) => popupMenu(a, menuItems(["edit.selectAll", "edit.selectionPane"])), "small"))),
      group("AI", cmdButton("ai.pane", "big", "AI Assistant"), cmdButton("design.ideas", "big", "Designer")),
    ],
  },
  {
    id: "insert",
    label: "Insert",
    build: () => [
      group("Slides", bigSplit("slide.new", "New Slide", (a) => import("../dialogs").then((d) => d.layoutMenu(a, (l) => ops.addSlide(l))))),
      group("Tables", dropButton("Table", "Table", (a) => run("ins.table", a))),
      group("Images", cmdButton("ins.picture", "big", "Pictures"), cmdButton("ins.icons", "big", "Icons")),
      group("Illustrations", dropButton("Shapes", "Shapes", (a) => run("ins.shapes", a)), cmdButton("ins.chart", "big", "Chart")),
      group("Media", cmdButton("ins.video", "big", "Video"), cmdButton("ins.audio", "big", "Audio")),
      group("Links", cmdButton("ins.link", "big", "Link")),
      group("Text", cmdButton("ins.textbox", "big", "Text Box"), cmdButton("slide.footer", "big", "Header & Footer"), cmdButton("ins.wordart", "big", "WordArt"),
        stack(cmdButton("ins.date", "small", "Date & Time"), cmdButton("ins.slideNumber", "small", "Slide Number"), dropButton("Symbol", "Omega", (a) => run("ins.symbol", a), "small"))),
      group("AI", cmdButton("ai.slides", "big", "Add Slides with AI")),
    ],
  },
  {
    id: "design",
    label: "Design",
    build: () => [
      group("Themes", themeGallery()),
      group("Variants", dropButton("Colours", "SwatchBook", (a) => run("design.variants", a)), dropButton("Fonts", "Type", (a) => run("design.fonts", a))),
      group("Customise", dropButton("Slide Size", "RectangleHorizontal", (a) => run("slide.size", a)), cmdButton("slide.background", "big", "Format Background"), cmdButton("design.deco", "big", "Hide Graphics")),
      group("Designer", cmdButton("design.ideas", "big", "Design Ideas")),
    ],
  },
  {
    id: "transitions",
    label: "Transitions",
    build: () => [
      group("Preview", cmdButton("trans.preview", "big", "Preview")),
      group("Transition to This Slide", transitionGallery(), dropButton("Effect Options", "SlidersHorizontal", (a) => run("trans.options", a), "big", undefined, "trans.options")),
      group("Timing",
        stack(
          numberBox("trans-dur", "Duration:", { min: 0.1, max: 10, step: 0.1, suffix: "s" }, (v) => {
            const cur = currentTransition();
            ops.setTransition({ ...cur, dur: Math.round(v * 1000) });
          }),
          numberBox("trans-after", "After:", { min: 0, max: 3600, step: 1, suffix: "s" }, (v) => {
            const cur = currentTransition();
            ops.setTransition(!v && cur.type === "none" ? undefined : { ...cur, advanceAfter: v || undefined });
          }),
          cmdButton("trans.applyAll", "small", "Apply To All"))),
    ],
  },
  {
    id: "animations",
    label: "Animations",
    build: () => [
      group("Preview", cmdButton("anim.preview", "big", "Preview")),
      group("Entrance", animationGallery()),
      group("More Effects", dropButton("Emphasis", "Activity", (a) => run("anim.emphasis", a), "big", undefined, "anim.emphasis"), dropButton("Exit", "LogOut", (a) => run("anim.exit", a), "big", undefined, "anim.exit"),
        dropButton("Effect Options", "SlidersHorizontal", (a) => run("anim.options", a), "big", undefined, "anim.options")),
      group("Advanced", cmdButton("anim.pane", "big", "Animation Pane")),
      group("Timing",
        stack(triggerBox(),
          numberBox("anim-dur", "Duration:", { min: 0.1, max: 20, step: 0.1, suffix: "s" }, (v) => animTiming(({ dur: Math.round(v * 1000) }), "Animation Duration")),
          numberBox("anim-delay", "Delay:", { min: 0, max: 60, step: 0.25, suffix: "s" }, (v) => animTiming(({ delay: Math.round(v * 1000) }), "Animation Delay"))),
        stack(cmdButton("anim.earlier", "small", "Move Earlier"), cmdButton("anim.later", "small", "Move Later"))),
    ],
  },
  {
    id: "show",
    label: "Slide Show",
    build: () => [
      group("Start Slide Show", cmdButton("show.start", "big", "From Beginning"), cmdButton("show.current", "big", "From Current Slide")),
      group("Set Up", cmdButton("slide.hide", "big", "Hide Slide"), cmdButton("show.rehearse", "big", "Rehearse Timings"), stack(cmdButton("show.loop", "small", "Loop until Esc"))),
      group("Monitors", cmdButton("show.presenter", "big", "Presenter View"), stack(cmdButton("show.usePresenter", "small", "Use Presenter View"))),
    ],
  },
  {
    id: "review",
    label: "Review",
    build: () => [
      group("Check", cmdButton("rev.check", "big", "Slide Check")),
      group("Proofing", cmdButton("rev.spelling", "big", "Spelling"), cmdButton("ai.proofread", "big", "Proofread with AI")),
      group("Accessibility", cmdButton("rev.accessibility", "big", "Check Accessibility"), cmdButton("shape.alt", "big", "Alt Text")),
      group("Insights", cmdButton("rev.stats", "big", "Statistics"), cmdButton("ai.summary", "big", "Summarise")),
      group("Language", cmdButton("ai.translate", "big", "Translate")),
      group("History", cmdButton("file.history", "big", "Version History")),
    ],
  },
  {
    id: "view",
    label: "View",
    build: () => [
      group("Presentation Views", cmdButton("view.normal", "big", "Normal"), cmdButton("view.outline", "big", "Outline View"), cmdButton("view.sorter", "big", "Slide Sorter")),
      group("Show", stack(cmdButton("view.grid", "small", "Gridlines"), cmdButton("view.notes", "small", "Notes"))),
      group("Zoom", cmdButton("view.zoom100", "big", "100%"), cmdButton("view.fit", "big", "Fit to Window"), stack(cmdButton("view.zoomIn"), cmdButton("view.zoomOut"))),
      group("Window", cmdButton("view.fullscreen", "big", "Full Screen"), cmdButton("view.dark", "big", "Dark Mode")),
      group("Commands", cmdButton("view.palette", "big", "Command Palette"), cmdButton("help.shortcuts", "big", "Shortcuts"), cmdButton("help.updates", "big", "Check for Updates")),
    ],
  },
  {
    id: "ai",
    label: "AI",
    build: () => [
      group("Assistant", cmdButton("ai.pane", "big", "AI Assistant")),
      group("Create", cmdButton("ai.deck", "big", "Create Presentation"), cmdButton("ai.slides", "big", "Add Slides")),
      group("Edit", cmdButton("ai.rewrite", "big", "Improve Slide"), cmdButton("ai.shorten", "big", "Shorten"), cmdButton("ai.translate", "big", "Translate"), cmdButton("design.ideas", "big", "Design Ideas")),
      group("Review", cmdButton("ai.proofread", "big", "Proofread"), cmdButton("ai.summary", "big", "Summarise")),
      group("Speaker Notes", cmdButton("ai.notes", "big", "This Slide"), cmdButton("ai.notesAll", "big", "Every Slide")),
      group("Settings", cmdButton("ai.settings", "big", "AI Settings")),
    ],
  },
  {
    id: "shape",
    label: "Shape Format",
    contextual: () => ops.selEls().some((e) => e.type === "shape" || e.type === "text"),
    build: () => [
      group("Insert Shapes", dropButton("Shapes", "Shapes", (a) => run("ins.shapes", a)), cmdButton("ins.textbox", "big", "Text Box"), dropButton("Change Shape", "Pentagon", (a) => run("shape.change", a), "big", undefined, "shape.change")),
      group("Shape Styles", dropButton("Quick Styles", "Palette", (a) => run("shape.styles", a)),
        stack(dropButton("Shape Fill", "PaintBucket", (a) => run("shape.fill", a), "small", undefined, "shape.fill"), dropButton("Shape Outline", "PenLine", (a) => run("shape.outline", a), "small", undefined, "shape.outline"), cmdButton("shape.shadow", "small", "Shadow"))),
      group("Text", stack(cmdButton("para.autofit", "small", "Shrink on Overflow"), dropButton("Text Direction & Columns", "Columns2", (a) => run("para.columns", a), "small"))),
      group("Accessibility", cmdButton("shape.alt", "big", "Alt Text")),
      group("Arrange", stack(cmdButton("arr.forward", "small", "Bring Forward"), cmdButton("arr.backward", "small", "Send Backward"), cmdButton("edit.selectionPane", "small", "Selection Pane")),
        stack(cmdButton("arr.group", "small", "Group"), cmdButton("arr.ungroup", "small", "Ungroup")),
        stack(dropButton("Align", "AlignHorizontalJustifyCenter", (a) => popupMenu(a, menuItems(["arr.alignLeft", "arr.alignCenter", "arr.alignRight", "arr.alignTop", "arr.alignMiddle", "arr.alignBottom", "sep", "arr.distH", "arr.distV"])), "small"),
          dropButton("Rotate", "RotateCw", (a) => popupMenu(a, menuItems(["arr.rotR", "arr.rotL", "arr.flipH", "arr.flipV"])), "small"))),
      group("Size", cmdButton("shape.size", "big", "Size & Position")),
    ],
  },
  {
    id: "picture",
    label: "Picture Format",
    contextual: selType("image"),
    build: () => [
      group("Adjust", cmdButton("pic.change", "big", "Change Picture"), dropButton("Transparency", "Blend", (a) => run("pic.transparency", a))),
      group("Picture Styles", dropButton("Picture Shape", "Circle", (a) => run("pic.mask", a)), dropButton("Picture Border", "PenLine", (a) => run("shape.outline", a)), cmdButton("shape.shadow", "big", "Shadow")),
      group("Accessibility", cmdButton("shape.alt", "big", "Alt Text")),
      group("Arrange", stack(cmdButton("arr.forward", "small", "Bring Forward"), cmdButton("arr.backward", "small", "Send Backward"), cmdButton("pic.background", "small", "Set as Background"))),
      group("Size", cmdButton("pic.crop", "big", "Crop"), stack(cmdButton("pic.resetCrop", "small", "Reset Crop"), cmdButton("shape.size", "small", "Size & Position"))),
    ],
  },
  {
    id: "media",
    label: "Playback",
    contextual: selType("media"),
    build: () => [
      group("Playback", stack(cmdButton("media.autoplay", "small"), cmdButton("media.loop", "small"), cmdButton("media.muted", "small"))),
      group("Picture", cmdButton("media.poster", "big", "Poster")),
      group("Accessibility", cmdButton("shape.alt", "big", "Alt Text")),
      group("Arrange", stack(cmdButton("arr.forward", "small", "Bring Forward"), cmdButton("arr.backward", "small", "Send Backward"))),
      group("Size", cmdButton("shape.size", "big", "Size & Position")),
    ],
  },
  {
    id: "table",
    label: "Table Design",
    contextual: selType("table"),
    build: () => [
      group("Table Style Options", stack(cmdButton("tbl.header", "small", "Header Row"), cmdButton("tbl.banded", "small", "Banded Rows"))),
      group("Table Styles", dropButton("Colour", "Palette", (a) => run("tbl.color", a))),
      group("Rows & Columns", stack(cmdButton("tbl.rowAbove", "small", "Insert Above"), cmdButton("tbl.rowBelow", "small", "Insert Below")),
        stack(cmdButton("tbl.colLeft", "small", "Insert Left"), cmdButton("tbl.colRight", "small", "Insert Right")),
        stack(cmdButton("tbl.delRow", "small", "Delete Row"), cmdButton("tbl.delCol", "small", "Delete Column"))),
      group("Cell Size", cmdButton("tbl.distribute", "big", "Distribute Columns")),
    ],
  },
  {
    id: "chart",
    label: "Chart Design",
    contextual: selType("chart"),
    build: () => [
      group("Data", cmdButton("chart.data", "big", "Edit Data")),
      group("Type", dropButton("Change Chart Type", "ChartPie", (a) => run("chart.type", a))),
      group("Chart Elements", stack(cmdButton("chart.legend", "small", "Legend"), cmdButton("chart.labels", "small", "Data Labels"), cmdButton("chart.stacked", "small", "Stacked"))),
    ],
  },
];

// ---------- build & update ----------

let activeTab = "home";
const panels = new Map<string, HTMLElement>();

export function buildRibbon(container: HTMLElement, onFile: () => void) {
  const tabsBar = h("div", { class: "rb-tabs", role: "tablist" });
  tabsBar.append(h("button", { class: "rb-tab file-tab", onclick: onFile }, "File"));
  for (const t of TABS) tabsBar.append(h("button", { class: `rb-tab${t.contextual ? " contextual" : ""}`, role: "tab", "data-tab": t.id, onmousedown: (e: MouseEvent) => keepEditing(e), onclick: () => selectTab(t.id) }, t.label));
  tabsBar.append(h("span", { class: "flex" }),
    h("button", { class: "rb-collapse", title: "Collapse the ribbon", onclick: () => { document.body.classList.toggle("ribbon-collapsed"); S.refresh(); } }, icon("ChevronUp", 14)));
  const body = h("div", { class: "rb-body" });
  for (const t of TABS) {
    const p = h("div", { class: "rb-panel", "data-panel": t.id, role: "tabpanel" }, ...t.build());
    panels.set(t.id, p);
    body.append(p);
  }
  container.append(tabsBar, body);
  body.addEventListener("wheel", (e) => {
    const p = body.querySelector<HTMLElement>(".rb-panel.active");
    if (p && p.scrollWidth > p.clientWidth && !(e.target as HTMLElement).closest("select, .rb-gallery")) {
      p.scrollLeft += e.deltaY || e.deltaX;
      e.preventDefault();
    }
  }, { passive: false });
  selectTab("home");
  document.addEventListener("mousedown", (e) => {
    if (document.body.classList.contains("ribbon-peek") && !(e.target as HTMLElement).closest(".ribbon, .popup")) document.body.classList.remove("ribbon-peek");
  });
}

export function selectTab(id: string) {
  activeTab = id;
  document.body.classList.remove("ribbon-peek");
  if (document.body.classList.contains("ribbon-collapsed")) document.body.classList.add("ribbon-peek");
  document.querySelectorAll<HTMLElement>(".rb-tab[data-tab]").forEach((b) => b.classList.toggle("active", b.dataset.tab === id));
  panels.forEach((p, k) => p.classList.toggle("active", k === id));
}

let lastContext = "";

export function updateRibbon() {
  document.querySelectorAll<HTMLElement>("[data-cmd]").forEach((el) => {
    const c = COMMANDS.get(el.dataset.cmd!);
    if (!c) return;
    el.classList.toggle("active", !!c.active?.());
    if (c.enabled) (el as HTMLButtonElement).disabled = !c.enabled();
  });
  // Contextual tabs appear with the selection, and the ribbon jumps to them when an object is first selected.
  const shown: string[] = [];
  for (const t of TABS) {
    if (!t.contextual) continue;
    const show = t.contextual();
    if (show) shown.push(t.id);
    const tabBtn = document.querySelector<HTMLElement>(`.rb-tab[data-tab="${t.id}"]`)!;
    tabBtn.style.display = show ? "" : "none";
    if (!show && activeTab === t.id) selectTab("home");
  }
  const ctx = shown.join(",");
  lastContext = ctx;

  const st = textStyle();
  const fam = document.getElementById("font-family") as HTMLInputElement | null;
  if (fam && document.activeElement !== fam) fam.value = st.font ?? "";
  const size = document.getElementById("font-size") as HTMLInputElement | null;
  if (size && document.activeElement !== size) size.value = st.size ? String(st.size) : "";

  const slide = curSlide();
  const t = slide?.transition;
  document.querySelectorAll<HTMLElement>(".fx-tile[data-transition]").forEach((b) => b.classList.toggle("active", (t?.type ?? "none") === b.dataset.transition));
  const dur = document.getElementById("trans-dur") as HTMLInputElement | null;
  if (dur && document.activeElement !== dur) dur.value = String(((t?.dur ?? 700) / 1000).toFixed(2));
  const after = document.getElementById("trans-after") as HTMLInputElement | null;
  if (after && document.activeElement !== after) after.value = t?.advanceAfter ? String(t.advanceAfter) : "";

  const sel = ops.selEls();
  const moving = sel.find((e) => ops.activeSlot(e));
  const a = moving && animOf(moving, ops.activeSlot(moving)!);
  const entrance = sel.find((e) => e.anim)?.anim;
  document.querySelectorAll<HTMLElement>(".fx-tile[data-anim]").forEach((b) => {
    b.classList.toggle("active", sel.length > 0 && (entrance?.effect ?? (a ? "" : "none")) === b.dataset.anim);
    (b as HTMLButtonElement).disabled = !sel.length;
  });
  const trig = document.getElementById("anim-trigger") as HTMLSelectElement | null;
  if (trig) {
    trig.value = a?.trigger ?? "click";
    trig.disabled = !a;
  }
  const ad = document.getElementById("anim-dur") as HTMLInputElement | null;
  if (ad && document.activeElement !== ad) {
    ad.value = a ? String((a.dur / 1000).toFixed(2)) : "";
    ad.disabled = !a;
  }
  const dl = document.getElementById("anim-delay") as HTMLInputElement | null;
  if (dl && document.activeElement !== dl) {
    dl.value = a ? String((a.delay / 1000).toFixed(2)) : "";
    dl.disabled = !a;
  }
  document.querySelectorAll<HTMLElement>(".theme-tile").forEach((b) => b.classList.toggle("active", b.dataset.theme === S.pres.theme.id));
}

export function currentContext() {
  return lastContext;
}
