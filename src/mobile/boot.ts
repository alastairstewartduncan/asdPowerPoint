// Runs before the editor starts in the Android app: installs the phone version of
// window.api and adapts the Windows layout for a touch screen.
import "./mobile.css";
import { androidApi, scheduleUpdateCheck, sharePresentation, watchIncomingFiles } from "./api";
import { installNativeFetch } from "./native-fetch";
import { Native } from "./native";

installNativeFetch();
window.api = androidApi;
document.body.classList.add("mobile");
useNativeClipboard();

// Wait for the editor's window to be built, then add the phone touches.
const ready = new Promise<void>((resolve) => {
  const check = () => (document.getElementById("st-zoom") && !document.getElementById("splash") ? resolve() : setTimeout(check, 100));
  check();
});

ready.then(async () => {
  const [dom, ops, { S }, commands, ai, backstage, ribbon, files, canvas, text] = await Promise.all([
    import("../renderer/ui/dom"),
    import("../renderer/ops"),
    import("../renderer/state"),
    import("../renderer/commands"),
    import("../renderer/panels/ai"),
    import("../renderer/ui/backstage"),
    import("../renderer/ui/ribbon"),
    import("../renderer/fileops"),
    import("../renderer/editor/canvas"),
    import("../renderer/editor/text"),
  ]);
  const { h, icon, toast, popupMenu } = dom;
  const body = document.body.classList;

  // ----- title bar: File and Share -----
  const share = async () => {
    try {
      if (S.editing) text.commitEdit();
      const { data } = await files.serialise("pptx");
      await sharePresentation(S.file.name, data);
    } catch (err) {
      toast(`Couldn't share: ${err instanceof Error ? err.message : String(err)}`, 4000);
    }
  };
  document.querySelector(".titlebar .qat")!.before(h("button", { class: "title-btn", id: "file-btn", title: "File", "aria-label": "File", onclick: () => backstage.openBackstage() }, icon("Menu", 20)));
  document.querySelector('.titlebar .title-btn[title^="Slide show"]')!.before(h("button", { class: "title-btn", title: "Share", "aria-label": "Share", onclick: share }, icon("Share2", 18)));

  // ----- the ribbon is a sheet that slides up from the bottom -----
  const ribbonEl = document.getElementById("ribbon")!;
  const sheetTitle = h("div", { class: "rb-sheet-title" });
  const setTitle = () => {
    sheetTitle.textContent = ribbonEl.querySelector<HTMLElement>(".rb-tab.active")?.textContent ?? "";
  };
  const openSheet = () => {
    // Start with the tools for whatever is selected, such as Table Design.
    const context = ribbon.currentContext().split(",").filter(Boolean)[0];
    if (context && context !== "shape") ribbon.selectTab(context);
    setTitle();
    document.getElementById("toast")?.classList.remove("show"); // it would cover the tools
    body.add("sheet-open");
  };
  const closeSheet = () => body.remove("sheet-open");
  ribbonEl.prepend(h("div", { class: "rb-sheet-head" },
    h("span", { class: "rb-sheet-grip" }),
    sheetTitle,
    h("button", { class: "icon-btn", title: "Close", "aria-label": "Close", onclick: closeSheet }, icon("X", 18))));
  document.getElementById("app")!.append(h("div", { class: "sheet-scrim", onclick: closeSheet }));
  ribbonEl.addEventListener("click", (e) => {
    const t = e.target as HTMLElement;
    if (t.closest(".rb-tab")) {
      if (t.closest(".file-tab")) closeSheet();
      else setTitle();
      return;
    }
    // One-off commands and previews close the sheet; formatting and drop-downs keep it open.
    const btn = t.closest<HTMLElement>("button");
    if (!btn || btn.closest(".rb-sheet-head") || btn.matches(".rb-tiny, .rb-arrow, .rb-arrow-big, .combo-arrow, .rb-drop, .theme-tile")) return;
    setTimeout(closeSheet, 120);
  });
  // Choosing from a menu opened by the sheet finishes with the sheet too.
  document.addEventListener("click", (e) => {
    if ((e.target as HTMLElement).closest(".popup button, .popup .tg-cell")) closeSheet();
  });
  // The font boxes offer their list without the keyboard covering it.
  document.querySelectorAll<HTMLInputElement>("#font-family, #font-size").forEach((i) => (i.inputMode = "none"));

  // ----- quick bar: the tools for what's selected, one tap away -----
  const quickbar = h("div", { class: "quickbar", id: "quickbar" });
  const qb = (id: string, label?: string, ico?: string): HTMLElement => {
    const c = commands.COMMANDS.get(id)!;
    return h("button", { class: `qb-btn${label ? " labelled" : ""}`, "data-cmd": id, title: c.label, "aria-label": c.label, onclick: (e: Event) => commands.run(id, e.currentTarget as HTMLElement) },
      icon(ico ?? c.icon ?? "Square", 21), label ? h("span", {}, label) : null);
  };
  const menu = (title: string, ico: string, ids: string[]): HTMLElement => {
    const b: HTMLElement = h("button", { class: "qb-btn", title, "aria-label": title, onclick: () =>
      popupMenu(b, ids.map((id) => {
        const c = commands.COMMANDS.get(id)!;
        return { label: c.label, icon: c.icon, checked: !!c.active?.(), run: () => void commands.run(id) };
      })) }, icon(ico, 21));
    return b;
  };
  const editText = () => h("button", { class: "qb-btn", title: "Edit text", "aria-label": "Edit text", onclick: () => text.startEdit(S.sel[0]) }, icon("TextCursorInput", 21));
  const done = () => h("button", { class: "qb-btn", title: "Done", "aria-label": "Done", onclick: () => { text.commitEdit(); canvas.focusCanvas(); } }, icon("Check", 21));
  const textTools = () => [qb("fmt.bold"), qb("fmt.italic"), qb("fmt.underline"), qb("fmt.shrink"), qb("fmt.grow"), qb("para.bullets"), menu("Alignment", "AlignLeft", ["para.left", "para.center", "para.right", "para.justify"])];
  const objectTools = () => [qb("edit.duplicate"), menu("Arrange", "Layers", ["arr.group", "arr.ungroup", "arr.front", "arr.back", "arr.forward", "arr.backward", "arr.rotR", "arr.flipH"]), qb("edit.delete")];
  const BARS: Record<string, () => HTMLElement[]> = {
    none: () => [qb("slide.new", "Slide"), qb("ins.textbox", "Text"), qb("ins.picture", "Picture"), qb("ins.shapes", "Shape"), qb("design.themes", "Theme")],
    editing: () => [done(), ...textTools()],
    text: () => [editText(), ...textTools(), ...objectTools()],
    image: () => [qb("pic.crop"), qb("pic.change"), qb("pic.mask"), qb("shape.outline"), ...objectTools()],
    table: () => [qb("tbl.rowBelow"), qb("tbl.colRight"), qb("tbl.delRow"), qb("tbl.delCol"), qb("tbl.color"), ...objectTools()],
    chart: () => [qb("chart.data"), qb("chart.type"), qb("chart.legend"), qb("chart.labels"), ...objectTools()],
    media: () => [qb("media.autoplay"), qb("media.loop"), qb("media.muted"), qb("shape.alt"), ...objectTools()],
    object: () => [qb("arr.group"), qb("arr.ungroup"), ...objectTools()],
  };
  const tools = h("div", { class: "qb-tools" });
  quickbar.append(tools, h("button", { class: "qb-btn qb-more", title: "All tools", onclick: () => (body.contains("sheet-open") ? closeSheet() : openSheet()) }, icon("LayoutGrid", 18), "Tools"));
  // Keep the keyboard and the selection when the bar is tapped.
  quickbar.addEventListener("mousedown", (e) => e.preventDefault());
  document.querySelector(".statusbar")!.before(quickbar);
  const barFor = () => {
    if (S.editing) return "editing";
    const els = ops.selEls();
    if (!els.length) return "none";
    const types = new Set(els.map((e) => (e.type === "text" || e.type === "shape" ? "text" : e.type)));
    const [type] = types;
    return els.length === 1 && type in BARS ? type : "object";
  };
  let bar = "";
  const updateBar = () => {
    const next = barFor();
    if (next === bar) return;
    bar = next;
    tools.replaceChildren(...BARS[bar]());
    tools.scrollLeft = 0;
    ribbon.updateRibbon();
  };

  // ----- typing: zoom in so small text can be read, and go back afterwards -----
  let before: { zoom: number | null } | null = null;
  const showCaret = () => {
    const sel = getSelection();
    const inner = text.editingInner();
    if (!inner || !sel?.rangeCount) return;
    let r = sel.getRangeAt(0).getBoundingClientRect();
    // An empty line has no caret rectangle, so use the line.
    if (!r.height) r = ((sel.anchorNode instanceof HTMLElement ? sel.anchorNode : sel.anchorNode?.parentElement) ?? inner).getBoundingClientRect();
    const sc = canvas.canvasScroller(), v = sc.getBoundingClientRect(), pad = 24;
    if (r.left < v.left + pad || r.left > v.right - pad) sc.scrollLeft += r.left - v.left - Math.min(pad * 2, v.width / 4);
    if (r.top < v.top + pad || r.bottom > v.bottom - pad) sc.scrollTop += r.top - v.top - (v.height - r.height) / 3;
  };
  const updateZoom = () => {
    if (S.editing && !before) {
      before = { zoom: S.zoom };
      const pt = commands.textStyle().size ?? 18;
      const readable = 16 / ((pt * 96) / 72);
      if (readable > S.zoomNow) {
        S.zoom = Math.min(1.5, readable);
        canvas.renderCanvas();
      }
      showCaret();
    } else if (!S.editing && before) {
      S.zoom = before.zoom;
      before = null;
      canvas.renderCanvas();
    }
  };

  // Everything above follows the editor's own refresh.
  const refresh = S.refresh;
  let queued = false;
  S.refresh = () => {
    refresh();
    if (queued) return;
    queued = true;
    requestAnimationFrame(() => {
      queued = false;
      updateBar();
      updateZoom();
    });
  };

  // ----- keyboard: everything but the slide and the quick bar steps aside while typing -----
  const vv = window.visualViewport;
  let fullHeight = window.innerHeight, width = window.innerWidth;
  const onResize = () => {
    const hgt = vv?.height ?? window.innerHeight;
    // Turning the phone changes the width; the keyboard doesn't.
    if (window.innerWidth !== width) {
      width = window.innerWidth;
      fullHeight = hgt;
    }
    fullHeight = Math.max(fullHeight, hgt);
    const open = fullHeight - hgt > 150;
    body.toggle("kb-notes", open && !!document.activeElement?.closest(".notes-pane"));
    if (open === body.contains("kb-open")) return;
    body.toggle("kb-open", open);
    if (S.editing) setTimeout(showCaret, 60);
  };
  vv?.addEventListener("resize", onResize);
  addEventListener("resize", onResize);

  // ----- press and hold opens the right-click menu -----
  // Web views differ in whether and when they send contextmenu for a long press, so time it here.
  let hold: { timer: number; x: number; y: number } | null = null;
  let held = false;
  const endHold = () => {
    if (hold) clearTimeout(hold.timer);
    hold = null;
  };
  document.addEventListener("touchstart", (e) => {
    endHold();
    held = false;
    const target = e.target as HTMLElement;
    // Text keeps Android's own select, copy and paste.
    if (e.touches.length !== 1 || target.closest("input, textarea, select, [contenteditable=true]")) return;
    const { clientX, clientY } = e.touches[0];
    const timer = window.setTimeout(() => {
      hold = null;
      const ev = new MouseEvent("contextmenu", { clientX, clientY, button: 2, bubbles: true, cancelable: true });
      // Selecting an object on touch redraws it, so look up what's under the finger now.
      (document.elementFromPoint(clientX, clientY) ?? target).dispatchEvent(ev);
      held = true;
    }, 500);
    hold = { timer, x: clientX, y: clientY };
  }, { capture: true, passive: true });
  document.addEventListener("touchmove", (e) => {
    if (hold && Math.hypot(e.touches[0].clientX - hold.x, e.touches[0].clientY - hold.y) > 8) endHold();
  }, { capture: true, passive: true });
  document.addEventListener("touchend", endHold, true);
  document.addEventListener("touchcancel", endHold, true);
  // The web view's own long press, if it sends one, must not open a second menu or count as a tap.
  document.addEventListener("contextmenu", (e) => {
    if (held) {
      e.preventDefault();
      e.stopImmediatePropagation();
    } else if (e.isTrusted) {
      endHold();
      held = true;
    }
  }, true);
  document.addEventListener("click", (e) => {
    if (!held) return;
    held = false;
    e.preventDefault();
    e.stopImmediatePropagation();
  }, true);

  // ----- slide shows: swipe between slides, drag the laser pointer -----
  const key = (k: string) => document.body.dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, cancelable: true }));
  let touch: { x: number; y: number } | null = null;
  let swiped = false;
  const showRoot = (e: Event) => (e.target as HTMLElement).closest?.<HTMLElement>("#show-root") ?? null;
  const pointerTo = (root: HTMLElement, t: Touch) => root.dispatchEvent(new MouseEvent("mousemove", { clientX: t.clientX, clientY: t.clientY }));
  document.addEventListener("touchstart", (e) => {
    const root = showRoot(e);
    swiped = false;
    touch = root && e.touches.length === 1 && !(e.target as HTMLElement).closest(".pv-notes, .show-grid, button") ? { x: e.touches[0].clientX, y: e.touches[0].clientY } : null;
    if (root?.classList.contains("laser-on") && touch) pointerTo(root, e.touches[0]);
  }, { passive: true });
  document.addEventListener("touchmove", (e) => {
    const root = showRoot(e);
    if (!root || !touch) return;
    if (root.classList.contains("laser-on")) {
      swiped = true;
      pointerTo(root, e.touches[0]);
    }
  }, { passive: true });
  document.addEventListener("touchend", (e) => {
    const root = showRoot(e);
    if (!root || !touch) return;
    const t = e.changedTouches[0];
    const dx = t.clientX - touch.x, dy = t.clientY - touch.y;
    const from = touch;
    touch = null;
    // Drawing and zooming follow the finger themselves; only a swipe up from the bottom still brings the buttons.
    if (root.classList.contains("tool-on")) {
      if (from.y > window.innerHeight - 60 || dy === 0) pointerTo(root, t);
      return;
    }
    if (root.classList.contains("laser-on") || Math.hypot(dx, dy) < 40) return;
    swiped = true;
    if (Math.abs(dx) > Math.abs(dy)) key(dx < 0 ? "ArrowRight" : "ArrowLeft");
    else if (dy < 0) pointerTo(root, t); // swipe up for the buttons
  }, { passive: true });
  document.addEventListener("click", (e) => {
    if (swiped && showRoot(e)) {
      e.stopPropagation();
      e.preventDefault();
    }
    swiped = false;
  }, true);
  // Press and hold shows the buttons instead of going back a slide.
  document.addEventListener("contextmenu", (e) => {
    const root = showRoot(e);
    if (!root) return;
    e.preventDefault();
    e.stopPropagation();
    root.dispatchEvent(new MouseEvent("mousemove", { clientX: e.clientX, clientY: e.clientY }));
  }, true);

  // ----- Back closes whatever is open, then leaves the app -----
  await Native.addListener("backButton", () => {
    const popup = document.querySelector(".popup, .combo-list");
    const grid = document.querySelector(".show-grid");
    if (grid) grid.remove();
    else if (body.contains("showing")) key("Escape");
    else if (popup) popup.remove();
    else if (document.querySelector(".overlay")) key("Escape");
    else if (body.contains("sheet-open")) closeSheet();
    else if (body.contains("show-backstage")) backstage.closeBackstage();
    else if (body.contains("show-ai")) ai.toggleAiPane(false);
    else if (S.editing) text.commitEdit();
    else if (S.insert || S.sel.length) {
      S.insert = null;
      ops.select([]);
    } else if (S.view !== "normal") commands.run("view.normal");
    else void Native.minimize();
  });

  // ----- keep a recovery copy when the app goes to the background -----
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState !== "hidden") return;
    if (S.editing) text.commitEdit();
    if (S.dirty) void window.api.writeRecovery(files.snapshot());
  });

  // On its side a phone is too short for the notes.
  if (window.innerHeight < 480) S.showNotes = false;
  S.refresh();
  await watchIncomingFiles();
  scheduleUpdateCheck();
});

/** Android's web view doesn't let pages read the clipboard, so the Paste buttons ask the app. */
function useNativeClipboard() {
  const read = async (): Promise<ClipboardItem[]> => {
    const c = await Native.readClipboard();
    if (c.data && c.mimeType) {
      const bytes = Uint8Array.from(atob(c.data), (x) => x.charCodeAt(0));
      return [new ClipboardItem({ [c.mimeType]: new Blob([bytes], { type: c.mimeType }) })];
    }
    if (!c.text) throw new Error("The clipboard is empty");
    return [new ClipboardItem({ "text/plain": new Blob([c.text], { type: "text/plain" }) })];
  };
  const readText = async () => {
    const { text } = await Native.readClipboard();
    if (!text) throw new Error("The clipboard has no text");
    return text;
  };
  if (navigator.clipboard) Object.defineProperties(navigator.clipboard, { read: { value: read }, readText: { value: readText } });
}
