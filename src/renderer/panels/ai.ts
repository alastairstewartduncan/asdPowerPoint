// The AI Assistant pane: create whole presentations, add slides, rewrite and shorten slides,
// proofread, write speaker notes, summarise, translate and suggest designs.
import { marked } from "marked";
import { providerById } from "../../shared/providers";
import { textOf, type Presentation, type Slide, type TextEl } from "../model";
import { LAYOUT_ALIASES, bulletParas, slideFromSpec, type SlideSpec } from "../specs";
import { THEMES, themeById } from "../themes";
import { S, curSlide } from "../state";
import * as ops from "../ops";
import { h, icon, openDialog, toast } from "../ui/dom";

const SYSTEM = `You are the assistant built into "A.S.D PowerPoint", a presentation app that works like Microsoft PowerPoint.
Use British English unless the presentation is clearly in another language or variety.
Write for slides: short, concrete bullet points (usually 3 to 6 per slide, under 12 words each), no full stops at the end of bullets, sentence case titles.
Do not add a preamble or closing remark.`;

type Mode = "answer" | "deck" | "slides" | "rewrite" | "proofread" | "notes" | "notesAll" | "translate" | "design";

let panel: HTMLElement;
let output: HTMLElement;
let outputActions: HTMLElement;
let status: HTMLElement;
let input: HTMLTextAreaElement;
let ctxLabel: HTMLElement;
let currentId: string | null = null;
let buffer = "";
let mode: Mode = "answer";
/** The slide an action was started on (by id, so it survives reordering). */
let targetSlide: string | null = null;
let deckOpts: { theme?: string; replace?: boolean } = {};

// ---------- reading the presentation ----------

function slideText(s: Slide, n: number): string {
  const lines: string[] = [`Slide ${n}${s.hidden ? " (hidden)" : ""} — layout: ${s.layout}`];
  for (const e of s.els) {
    if ((e.type === "text" || e.type === "shape") && e.text) {
      const role = e.ph === "title" || e.ph === "ctrTitle" ? "Title" : e.ph === "subTitle" ? "Subtitle" : e.ph ? "Body" : e.type === "shape" ? "Shape text" : "Text box";
      const t = e.text.paras.map((p) => `${"  ".repeat(p.level ?? 0)}${p.runs.map((r) => r.text).join("")}`).filter((l) => l.trim()).join("\n");
      if (t) lines.push(`${role}:\n${t}`);
    } else if (e.type === "table") lines.push(`Table:\n${e.rows.map((r) => r.map((c) => c.text).join(" | ")).join("\n")}`);
    else if (e.type === "chart") lines.push(`Chart (${e.chart}${e.title ? `: ${e.title}` : ""}): ${e.series.map((x) => `${x.name} = ${x.values.join(", ")}`).join("; ")} for ${e.categories.join(", ")}`);
    else if (e.type === "image") lines.push(`Picture${e.alt ? `: ${e.alt}` : ""}`);
  }
  if (s.notes) lines.push(`Speaker notes: ${s.notes}`);
  return lines.join("\n");
}

function deckText(max = 60): string {
  return S.pres.slides.slice(0, max).map((s, i) => slideText(s, i + 1)).join("\n\n");
}

// ---------- slide specs from the AI ----------

/** Finds the JSON in an answer: in a code block, or the first object or array. */
export function extractJson<T = unknown>(text: string): T | null {
  const tries: string[] = [];
  const block = /```(?:json)?\s*\n?([\s\S]*?)```/i.exec(text);
  if (block) tries.push(block[1]);
  const first = text.search(/[[{]/);
  if (first >= 0) {
    const open = text[first], close = open === "[" ? "]" : "}";
    const last = text.lastIndexOf(close);
    if (last > first) tries.push(text.slice(first, last + 1));
  }
  for (const t of tries) {
    try {
      return JSON.parse(t.trim()) as T;
    } catch {
      /* try the next */
    }
  }
  return null;
}

const SLIDE_FORMAT = `Each slide is an object with "layout" (one of "title", "section", "content", "two", "quote", "bigNumber"), "title", and as needed:
"subtitle" (title and section slides), "bullets" (array of strings; a nested array holds sub-points of the bullet before it), "left" and "right" (bullet arrays for "two"),
"quote" and "attribution" (quote slides), "number" (a short figure like "87%" for bigNumber slides), and "notes" (2 to 4 sentences of speaker notes).`;

// ---------- the pane ----------

export function buildAiPanel(): HTMLElement {
  input = h("textarea", { class: "ai-input", rows: 3, placeholder: "Ask about your presentation, or ask for slides…\ne.g. “Add a slide about next steps”" }) as HTMLTextAreaElement;
  input.addEventListener("keydown", (e) => {
    e.stopPropagation();
    if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      runPrompt();
    }
  });
  output = h("div", { class: "ai-output" });
  status = h("div", { class: "ai-status" });
  outputActions = h("div", { class: "ai-out-actions hidden" });
  ctxLabel = h("div", { class: "ai-hint muted small" });

  panel = h("aside", { class: "side-pane", id: "ai-pane" },
    h("div", { class: "pane-head" }, icon("Sparkles", 16), h("span", {}, "AI Assistant"), h("span", { class: "flex" }),
      h("button", { class: "icon-btn", title: "AI settings", onclick: () => import("../dialogs").then((m) => m.showOptions("ai")) }, icon("Settings", 15)),
      h("button", { class: "icon-btn", title: "Close", onclick: () => toggleAiPane(false) }, icon("X", 15))),
    h("div", { class: "pane-body" },
      h("div", { class: "ai-provider", id: "ai-provider" }),
      ctxLabel,
      h("div", { class: "ai-actions" },
        chip("Wand2", "Create a presentation", () => createDeckDialog()),
        chip("SquarePlus", "Add slides", () => addSlidesDialog()),
        chip("PenLine", "Improve slide", () => rewriteSlide("improve")),
        chip("Shrink", "Shorten slide", () => rewriteSlide("shorten")),
        chip("NotebookPen", "Speaker notes", () => speakerNotes(false)),
        chip("SpellCheck2", "Proofread", () => proofread()),
        chip("ScrollText", "Summarise", () => summarise()),
        chip("Languages", "Translate", () => translateDialog()),
        chip("Palette", "Design ideas", () => designIdeas())),
      h("div", { class: "ai-prompt" }, input,
        h("div", { class: "ai-prompt-row" },
          h("span", { class: "muted small" }, "Ctrl+Enter to send"),
          h("button", { class: "btn", id: "ai-stop", onclick: () => stop(), style: "display:none" }, icon("Square", 13), " Stop"),
          h("button", { class: "btn primary", onclick: () => runPrompt() }, icon("Sparkles", 14), " Ask"))),
      status, output, outputActions));

  window.api.onAiEvent((e) => {
    if (e.id !== currentId) return;
    if (e.type === "text") {
      buffer += e.text;
      renderOutput();
    } else if (e.type === "done") {
      finish();
      if (!buffer) status.textContent = "No answer came back. Try rephrasing.";
    } else if (e.type === "error") {
      finish();
      status.innerHTML = "";
      status.append(h("div", { class: "ai-error" }, icon("Info", 14), " ", e.message));
    }
  });
  return panel;
}

function chip(ic: string, label: string, run: () => void) {
  return h("button", { class: "chip", onclick: run }, icon(ic, 14), label);
}

export function updateProviderBadge() {
  const el = document.getElementById("ai-provider");
  if (!el) return;
  const ai = S.settings.ai;
  const p = providerById(ai.provider);
  const model = ai.models[p.id] || p.defaultModel;
  const label = p.suggested.find((m) => m.id === model)?.label ?? model;
  const missing = p.needsKey && !ai.keys[p.id] ? " — add an API key" : !model ? " — choose a model" : "";
  el.textContent = `${p.label.replace(/ \(.*\)$/, "")}: ${label || "no model"}${missing}`;
  el.title = "Click to change the AI provider or model";
  el.onclick = () => import("../dialogs").then((m) => m.showOptions("ai"));
}

export function updateAiContext() {
  if (!ctxLabel || !document.body.classList.contains("show-ai")) return;
  ctxLabel.textContent = `Working with slide ${S.cur + 1} of ${S.pres.slides.length}. Questions can be about the whole presentation.`;
}

export function toggleAiPane(show?: boolean) {
  const on = show ?? !document.body.classList.contains("show-ai");
  document.body.classList.toggle("show-ai", on);
  if (on) {
    updateProviderBadge();
    updateAiContext();
    setTimeout(() => input?.focus(), 50);
  }
  S.refresh();
}

/** Shows JSON answers as a tidy progress note instead of raw JSON while they stream in. */
function renderOutput() {
  if (mode !== "answer" && mode !== "notes" && mode !== "design") {
    const n = (buffer.match(/"title"\s*:/g) ?? []).length;
    output.innerHTML = "";
    output.append(h("p", { class: "muted" }, mode === "deck" || mode === "slides" ? `Writing slides… ${n ? `(${n} so far)` : ""}` : "Working…"));
    return;
  }
  const shown = mode === "design" ? buffer.replace(/```(?:json)?[\s\S]*?(```|$)/g, "").replace(/^\s*\{[\s\S]*?\}\s*/m, "") : buffer;
  output.innerHTML = marked.parse(shown, { async: false }) as string;
  output.scrollTop = output.scrollHeight;
}

function clearOutput() {
  buffer = "";
  output.innerHTML = "";
  outputActions.classList.add("hidden");
  outputActions.innerHTML = "";
  status.textContent = "";
}

function start(prompt: string, m: Mode) {
  stop();
  clearOutput();
  toggleAiPane(true);
  mode = m;
  targetSlide = curSlide()?.id ?? null;
  currentId = crypto.randomUUID();
  status.innerHTML = "";
  status.append(h("span", { class: "spinner" }), " Thinking…");
  (document.getElementById("ai-stop") as HTMLElement).style.display = "";
  window.api.aiStart({ id: currentId, system: SYSTEM, prompt });
}

function finish() {
  (document.getElementById("ai-stop") as HTMLElement).style.display = "none";
  status.textContent = "";
  currentId = null;
  if (buffer) showActions();
}

function stop() {
  if (currentId) {
    window.api.aiCancel(currentId);
    finish();
  }
}

function slideIndexOfTarget(): number {
  const i = S.pres.slides.findIndex((s) => s.id === targetSlide);
  return i >= 0 ? i : S.cur;
}

// ---------- results ----------

function showActions() {
  outputActions.innerHTML = "";
  const btn = (ic: string, label: string, run: () => void, primary = true) => h("button", { class: primary ? "btn primary" : "btn", onclick: run }, icon(ic, 14), ` ${label}`);
  const parsed = extractJson<unknown>(buffer);
  switch (mode) {
    case "deck":
    case "slides": {
      const specs = specsFrom(parsed);
      if (!specs.length) {
        output.innerHTML = "";
        output.append(h("p", {}, "The answer didn't contain slides I could read. Try again, or try a different model."));
        break;
      }
      output.innerHTML = "";
      output.append(h("ol", { class: "ai-outline" }, ...specs.map((s) => h("li", {}, s.title ?? s.quote ?? s.number ?? "Slide"))));
      if (mode === "deck") {
        outputActions.append(btn("Wand2", `Create ${specs.length} slides`, () => applyDeck(specs, parsed)));
      } else {
        outputActions.append(btn("SquarePlus", `Insert ${specs.length} slide${specs.length > 1 ? "s" : ""}`, () => insertSlides(specs)));
      }
      break;
    }
    case "rewrite":
    case "translate": {
      const spec = (Array.isArray(parsed) ? parsed[0] : parsed) as SlideSpec | null;
      if (!spec) break;
      output.innerHTML = "";
      output.append(h("p", {}, h("strong", {}, spec.title ?? "")), h("ul", {}, ...(spec.bullets ?? []).flat().map((b) => h("li", {}, String(b)))));
      outputActions.append(btn("Replace", "Replace slide text", () => replaceSlideText(spec)));
      break;
    }
    case "proofread": {
      const fixes = (Array.isArray(parsed) ? parsed : []) as { slide: number; find: string; replace: string; why?: string }[];
      output.innerHTML = "";
      if (!fixes.length) {
        output.append(h("p", {}, "No mistakes found."));
        break;
      }
      output.append(h("ul", {}, ...fixes.map((f) => h("li", {}, `Slide ${f.slide}: “${f.find}” → “${f.replace}”`, f.why ? h("span", { class: "muted" }, ` (${f.why})`) : ""))));
      outputActions.append(btn("CheckCheck", `Apply ${fixes.length} correction${fixes.length > 1 ? "s" : ""}`, () => applyFixes(fixes)));
      break;
    }
    case "notes":
      outputActions.append(btn("NotebookPen", "Use as speaker notes", () => {
        const i = slideIndexOfTarget();
        ops.tx("AI: Speaker Notes", () => (S.pres.slides[i].notes = buffer.trim()));
        toast("Notes added");
        clearOutput();
      }));
      break;
    case "notesAll": {
      const list = (Array.isArray(parsed) ? parsed : []) as { slide: number; notes: string }[];
      output.innerHTML = "";
      output.append(h("p", {}, `Notes written for ${list.length} slide${list.length === 1 ? "" : "s"}.`));
      if (list.length) outputActions.append(btn("NotebookText", "Add the notes", () => {
        ops.tx("AI: Speaker Notes", () => list.forEach((n) => {
          const s = S.pres.slides[n.slide - 1];
          if (s && n.notes) s.notes = n.notes;
        }));
        toast("Notes added");
        clearOutput();
      }));
      break;
    }
    case "design": {
      const d = parsed as { theme?: string; layout?: string } | null;
      if (d?.theme && THEMES.some((t) => t.id === d.theme)) outputActions.append(btn("Palette", `Use the ${themeById(d.theme).name} theme`, () => ops.setTheme(themeById(d.theme))));
      if (d?.layout && LAYOUT_ALIASES[d.layout.toLowerCase()]) outputActions.append(btn("LayoutTemplate", "Apply the layout", () => ops.setLayout(LAYOUT_ALIASES[d.layout!.toLowerCase()]), false));
      break;
    }
    case "answer": {
      const lines = buffer.split("\n").filter((l) => /^\s*[-*•]\s+/.test(l));
      if (lines.length >= 2) {
        const title = /^#+\s*(.+)$/m.exec(buffer)?.[1] ?? input.value.slice(0, 60);
        outputActions.append(btn("SquarePlus", "Add as a slide", () => insertSlides([{ layout: "content", title, bullets: lines.map((l) => l.replace(/^\s*[-*•]\s+/, "").replace(/\*\*/g, "")) }])));
      }
      break;
    }
  }
  outputActions.append(
    h("button", { class: "btn", title: "Copy", onclick: () => { navigator.clipboard.writeText(buffer); toast("Copied"); } }, icon("Copy", 14)),
    h("button", { class: "btn", title: "Discard", onclick: () => clearOutput() }, icon("Trash2", 14)));
  outputActions.classList.remove("hidden");
}

function specsFrom(parsed: unknown): SlideSpec[] {
  const arr = Array.isArray(parsed) ? parsed : (parsed as { slides?: unknown })?.slides;
  return Array.isArray(arr) ? (arr.filter((x) => x && typeof x === "object") as SlideSpec[]) : [];
}

function applyDeck(specs: SlideSpec[], parsed: unknown) {
  const theme = deckOpts.theme ? themeById(deckOpts.theme) : S.pres.theme;
  const title = (parsed as { title?: string })?.title;
  const build = (pres: Presentation) => specs.map((s) => slideFromSpec(s, pres));
  const empty = S.pres.slides.length === 1 && S.pres.slides[0].els.every((e) => e.type !== "text" || !textOf(e.text).trim());
  if (deckOpts.replace || empty) {
    ops.tx("AI: Create Presentation", () => {
      S.pres.theme = theme;
      S.pres.slides = build(S.pres);
      if (title) S.pres.title = title;
      S.cur = 0;
      S.slideSel = [0];
      S.sel = [];
    }, { structure: true });
  } else insertSlides(specs);
  ops.refit(true);
  toast(`${specs.length} slides created`);
  clearOutput();
}

function insertSlides(specs: SlideSpec[]) {
  const at = slideIndexOfTarget() + 1;
  ops.tx("AI: Add Slides", () => {
    const slides = specs.map((s) => slideFromSpec(s, S.pres));
    S.pres.slides.splice(at, 0, ...slides);
    S.cur = at;
    S.slideSel = [at];
    S.sel = [];
  }, { structure: true });
  ops.refit(true);
  toast(`${specs.length} slide${specs.length > 1 ? "s" : ""} added`);
  clearOutput();
}

function replaceSlideText(spec: SlideSpec) {
  const i = slideIndexOfTarget();
  ops.tx("AI: Rewrite Slide", () => {
    const s = S.pres.slides[i];
    const title = s.els.find((e) => e.ph === "title" || e.ph === "ctrTitle") as TextEl | undefined;
    if (title && spec.title) title.text = { ...title.text, paras: [{ runs: [{ text: spec.title }] }] };
    const body = s.els.find((e) => e.ph === "body" || e.ph === "subTitle") as TextEl | undefined;
    if (body && (spec.bullets?.length || spec.subtitle)) {
      body.text = { ...body.text, paras: spec.bullets?.length ? bulletParas(spec.bullets).map((p) => ({ ...p, bullet: body.text.paras[0]?.bullet })) : [{ runs: [{ text: spec.subtitle! }] }] };
    } else if (!body && spec.bullets?.length) {
      const fresh = slideFromSpec({ ...spec, layout: "content" }, S.pres);
      s.layout = "content";
      s.els = [...fresh.els, ...s.els.filter((e) => !e.ph)];
    }
    if (spec.notes && !s.notes) s.notes = spec.notes;
  }, { structure: true });
  ops.goToSlide(i);
  ops.refit();
  toast("Slide updated");
  clearOutput();
}

function applyFixes(fixes: { slide: number; find: string; replace: string }[]) {
  let n = 0;
  ops.tx("AI: Proofread", () => {
    for (const f of fixes) {
      const s = S.pres.slides[f.slide - 1];
      if (!s || !f.find) continue;
      for (const e of s.els) {
        if ((e.type !== "text" && e.type !== "shape") || !e.text) continue;
        for (const p of e.text.paras) for (const r of p.runs) {
          if (r.text.includes(f.find)) {
            r.text = r.text.split(f.find).join(f.replace);
            n++;
          }
        }
      }
    }
  }, { structure: true });
  toast(n ? `${n} correction${n > 1 ? "s" : ""} made` : "Nothing matched: the text may have changed.");
  clearOutput();
}

// ---------- actions ----------

function runPrompt() {
  const q = input.value.trim();
  if (!q) return;
  const wantsSlides = /\b(add|create|make|write|generate|insert)\b.*\bslides?\b/i.test(q);
  if (wantsSlides) {
    start(`${q}\n\nThe presentation so far:\n<deck>\n${deckText()}\n</deck>\n\nReply with JSON only: an array of slides. ${SLIDE_FORMAT}`, "slides");
    return;
  }
  start(`${q}\n\nThe current slide is slide ${S.cur + 1}. The presentation:\n<deck>\n${deckText()}\n</deck>\n\nAnswer concisely in Markdown.`, "answer");
}

export async function createDeckDialog() {
  const topic = h("textarea", { rows: 4, placeholder: "e.g. A 10-minute talk for new starters about our IT security policy" }) as HTMLTextAreaElement;
  const count = h("input", { type: "number", min: "3", max: "30", value: "8" }) as HTMLInputElement;
  const audience = h("input", { type: "text", placeholder: "e.g. Board members, customers, Year 9 pupils" }) as HTMLInputElement;
  const theme = h("select", {}, ...THEMES.map((t) => h("option", { value: t.id, selected: t.id === S.pres.theme.id ? "" : undefined }, t.name))) as HTMLSelectElement;
  const notes = h("input", { type: "checkbox", checked: "" }) as HTMLInputElement;
  const d = openDialog("Create a presentation with AI", h("div", { class: "form" },
    h("label", {}, "What is the presentation about?", topic),
    h("div", { class: "grid2" }, h("label", {}, "Number of slides", count), h("label", {}, "Theme", theme)),
    h("label", {}, "Audience (optional)", audience),
    h("label", { class: "check" }, notes, " Write speaker notes")),
    [{ label: "Cancel", value: "cancel" }, { label: "Create", value: "ok", primary: true }], { width: 520 });
  setTimeout(() => topic.focus(), 30);
  if ((await d.result) !== "ok" || !topic.value.trim()) return;
  deckOpts = { theme: theme.value };
  const n = Math.max(3, Math.min(30, +count.value || 8));
  start(`Write a presentation of about ${n} slides about:\n${topic.value.trim()}${audience.value.trim() ? `\n\nAudience: ${audience.value.trim()}` : ""}\n\nStart with a title slide and end with a summary or next-steps slide. Use section, two-column, quote and big-number slides where they suit the content, but mostly content slides.${notes.checked ? "" : " Leave out the notes."}\n\nReply with JSON only: {"title": "...", "slides": [...]}. ${SLIDE_FORMAT}`, "deck");
}

export async function addSlidesDialog() {
  const topic = h("textarea", { rows: 3, placeholder: "e.g. Three slides on the project timeline and risks" }) as HTMLTextAreaElement;
  const d = openDialog("Add slides with AI", h("div", { class: "form" }, h("label", {}, `New slides go after slide ${S.cur + 1}. What should they cover?`, topic)),
    [{ label: "Cancel", value: "cancel" }, { label: "Write slides", value: "ok", primary: true }], { width: 480 });
  setTimeout(() => topic.focus(), 30);
  if ((await d.result) !== "ok" || !topic.value.trim()) return;
  start(`Write new slides about: ${topic.value.trim()}\n\nThey will be inserted after slide ${S.cur + 1} of this presentation, so match its tone and don't repeat what's already there:\n<deck>\n${deckText()}\n</deck>\n\nReply with JSON only: an array of slides. ${SLIDE_FORMAT}`, "slides");
}

export function rewriteSlide(how: "improve" | "shorten") {
  const s = curSlide();
  if (!s) return;
  const ask = how === "improve"
    ? "Improve this slide: make the title clearer and the bullet points sharper, more parallel and more concrete. Keep the meaning and roughly the same length."
    : "Make this slide shorter: a short title and no more than 4 brief bullet points that keep the key message.";
  start(`${ask}\n\n<slide>\n${slideText(s, S.cur + 1)}\n</slide>\n\nReply with JSON only: {"title": "...", "bullets": ["..."]}.`, "rewrite");
}

export function proofread() {
  start(`Proofread every slide of this presentation for spelling, grammar, punctuation and consistency mistakes. Don't change style or meaning.\n\n<deck>\n${deckText(120)}\n</deck>\n\nReply with JSON only: an array like [{"slide": 2, "find": "exact wrong text", "replace": "corrected text", "why": "spelling"}]. "find" must be copied exactly from the slide. Reply [] if there are no mistakes.`, "proofread");
}

export function speakerNotes(all: boolean) {
  if (all) {
    start(`Write speaker notes for every slide of this presentation: what the presenter should say, 2 to 5 natural spoken sentences per slide, adding context rather than reading the bullets out.\n\n<deck>\n${deckText(120)}\n</deck>\n\nReply with JSON only: an array like [{"slide": 1, "notes": "..."}].`, "notesAll");
    return;
  }
  const s = curSlide();
  start(`Write speaker notes for this slide: what the presenter should say, 3 to 6 natural spoken sentences, adding context rather than reading the bullets out. Reply with the notes only, as plain text.\n\n<slide>\n${slideText(s, S.cur + 1)}\n</slide>\n\nThe rest of the presentation, for context:\n<deck>\n${deckText(40)}\n</deck>`, "notes");
}

export function summarise() {
  start(`Summarise this presentation in Markdown: a one-sentence overview, then the key points as bullets, then any actions or decisions it asks for.\n\n<deck>\n${deckText(120)}\n</deck>`, "answer");
}

export async function translateDialog() {
  const lang = h("input", { type: "text", value: "French", list: "ai-langs" }) as HTMLInputElement;
  const list = h("datalist", { id: "ai-langs" }, ...["French", "German", "Spanish", "Italian", "Portuguese", "Welsh", "Irish", "Polish", "Dutch", "Arabic", "Chinese (Simplified)", "Japanese", "Hindi", "Urdu"].map((l) => h("option", { value: l })));
  const d = openDialog("Translate this slide", h("div", { class: "form" }, h("label", {}, "Translate into", lang, list)),
    [{ label: "Cancel", value: "cancel" }, { label: "Translate", value: "ok", primary: true }], { width: 380 });
  if ((await d.result) !== "ok" || !lang.value.trim()) return;
  start(`Translate this slide's title and bullet points into ${lang.value.trim()}, naturally and concisely, as a native speaker would write slides.\n\n<slide>\n${slideText(curSlide(), S.cur + 1)}\n</slide>\n\nReply with JSON only: {"title": "...", "bullets": ["..."]}.`, "translate");
}

export function designIdeas() {
  const themes = THEMES.map((t) => `${t.id} (${t.name})`).join(", ");
  start(`Suggest how to make this slide look better. First line: JSON like {"theme": "ocean", "layout": "two"} where theme is one of ${themes} (for the whole presentation) and layout is one of title, content, section, two, comparison, titleOnly, quote, bigNumber, caption (for this slide). Then 3 to 5 short Markdown bullet points of design advice for this slide: layout, pictures or icons to add, what to cut, emphasis.\n\nThe current theme is ${S.pres.theme.id}.\n\n<slide>\n${slideText(curSlide(), S.cur + 1)}\n</slide>`, "design");
}
