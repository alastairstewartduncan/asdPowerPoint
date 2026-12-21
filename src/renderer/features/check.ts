// Slide Check: looks through the presentation for things an audience would notice, and puts right
// the ones it can. Everything happens on this computer; nothing is sent anywhere.
import {
  gradientMiddle, hasText, isLine, luminance, resolveColor, rgbToHex, slideBackground, stackUnits, textOf,
  type ChartEl, type El, type ImageEl, type Run, type ShapeEl, type Slide, type TableEl, type TextBody, type TextEl,
} from "../model";
import { renderSlide } from "../render";
import { S } from "../state";
import * as ops from "../ops";
import { h, icon, openDialog, toast } from "../ui/dom";

export interface Issue {
  slide: number;
  el?: string;
  text: string;
  /** Puts it right. Runs inside an undo step. */
  fix?: () => void;
}

const MIN_PT = 12;
const MAX_WORDS = 90;
const MAX_FONTS = 3;
const PX_PER_PT = 96 / 72;

function contrast(a: string, b: string): number {
  const channel = (v: number) => (v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4);
  const lum = (hex: string) => {
    const n = parseInt(hex.slice(1), 16);
    return 0.2126 * channel(((n >> 16) & 255) / 255) + 0.7152 * channel(((n >> 8) & 255) / 255) + 0.0722 * channel((n & 255) / 255);
  };
  const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p);
  return (x + 0.05) / (y + 0.05);
}

function cssHex(css: string): string {
  const m = /rgba?\(([\d.]+), ?([\d.]+), ?([\d.]+)/.exec(css);
  return m ? rgbToHex(+m[1], +m[2], +m[3]) : "#000000";
}

const covers = (a: El, b: El) => {
  const x = b.x + b.w / 2, y = b.y + b.h / 2;
  return x >= a.x && x <= a.x + a.w && y >= a.y && y <= a.y + a.h;
};

/** The colour behind an object's text, or null when it's a picture or otherwise can't be known. */
function behind(slide: Slide, el: TextEl | ShapeEl): string | null {
  const t = S.pres.theme;
  const stack = [el as El, ...slide.els.slice(0, slide.els.indexOf(el)).reverse().filter((e) => covers(e, el))];
  for (const e of stack) {
    if (e.type === "image" || e.type === "media" || e.type === "chart" || e.type === "table") return null;
    // A shape that says nothing about its fill gets the first accent colour, as when it's drawn.
    const fill = e.type === "shape" && e.fill === undefined ? { color: "@accent1" as const } : e.fill;
    if (isLine(e) || !fill) continue;
    if ((fill.alpha ?? 0) > 0.1 || (e.alpha ?? 0) > 0.1) return null;
    return fill.grad ? gradientMiddle(fill.grad, t) : resolveColor(fill.color, t);
  }
  const bg = slideBackground(slide, S.pres);
  if (bg.image) return null;
  // The theme's own panels and bands sit behind text too, and its text colours already allow for them.
  if (!slide.hideDeco && el.ph) return null;
  return bg.grad ? gradientMiddle(bg.grad, t) : bg.color;
}

const live = (slide: string, id: string): El | undefined => S.pres.slides.find((s) => s.id === slide)?.els.find((e) => e.id === id);
const bodyOf = (e: El | undefined): TextBody | undefined => (e as TextEl | undefined)?.text;

function imageSize(src: string): Promise<{ w: number; h: number } | null> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve(img.naturalWidth ? { w: img.naturalWidth, h: img.naturalHeight } : null);
    img.onerror = () => resolve(null);
    img.src = src;
  });
}

export function describe(e: ChartEl | TableEl): string {
  if (e.type === "table") return `Table with ${e.rows.length} rows and ${e.colW.length} columns${e.header ? `: ${e.rows[0].map((c) => c.text).filter(Boolean).join(", ")}` : ""}`;
  const names = e.series.map((s) => s.name).filter(Boolean).join(", ");
  return `${e.chart[0].toUpperCase()}${e.chart.slice(1)} chart${e.title ? ` titled ${e.title}` : ""}${names ? ` showing ${names}` : ""}${e.categories.length ? ` for ${e.categories.slice(0, 12).join(", ")}` : ""}`;
}

/** Checks text as it is actually drawn, so shrunk text and theme colours are seen the way the audience sees them. */
function checkText(slide: Slide, i: number, host: HTMLElement, out: Issue[]) {
  for (const el of slide.els) {
    if (!hasText(el) || !textOf((el as TextEl).text).trim()) continue;
    const e = el as TextEl | ShapeEl;
    const node = host.querySelector<HTMLElement>(`[data-id="${e.id}"]`);
    const inner = node?.querySelector<HTMLElement>(".tb-inner");
    if (!node || !inner) continue;
    const under = behind(slide, e);
    let small = false, faint = false;
    const spans = [...inner.querySelectorAll<HTMLElement>("span, a")].filter((s) => s.textContent?.trim());
    for (const s of spans) {
      const cs = getComputedStyle(s);
      const pt = parseFloat(cs.fontSize) / PX_PER_PT;
      if (pt < MIN_PT - 0.3) small = true;
      if (under) {
        const large = pt >= 18 || (pt >= 14 && +cs.fontWeight >= 700);
        const mark = cs.backgroundColor !== "rgba(0, 0, 0, 0)" ? cssHex(cs.backgroundColor) : under;
        if (contrast(cssHex(cs.color), mark) < (large ? 3 : 4.5)) faint = true;
      }
    }
    if (faint) {
      const ink = luminance(under!) > 0.45 ? "#1f1f1f" : "#ffffff";
      const best = contrast(ink, under!) >= 4.5 ? ink : contrast("#000000", under!) > contrast("#ffffff", under!) ? "#000000" : "#ffffff";
      out.push({ slide: i, el: e.id, text: "Text is hard to read against what's behind it.", fix: () => {
        const b = bodyOf(live(slide.id, e.id));
        if (!b) return;
        b.color = best;
        for (const p of b.paras) for (const r of p.runs) if (!r.highlight) delete r.color;
      } });
    }
    const crowded = !!e.text!.fit && e.text!.fit < 1;
    if (small) {
      out.push(crowded
        ? { slide: i, el: e.id, text: `There is so much text here that it has shrunk below ${MIN_PT} pt. Shorten it or split the slide.` }
        : { slide: i, el: e.id, text: `Text smaller than ${MIN_PT} pt is hard to read from a distance.`, fix: () => {
          const b = bodyOf(live(slide.id, e.id));
          if (!b) return;
          if (b.size !== undefined && b.size < MIN_PT) b.size = MIN_PT;
          for (const p of b.paras) for (const r of p.runs) if (r.size !== undefined && r.size < MIN_PT) r.size = MIN_PT;
        } });
    }
    const tb = inner.parentElement!;
    const room = (e.type === "shape" ? tb.clientHeight : e.h) - parseFloat(tb.style.paddingTop || "0") - parseFloat(tb.style.paddingBottom || "0");
    const over = inner.scrollHeight - room;
    if (over > 6 && !crowded) {
      // Some shapes, such as ellipses, only use part of their height for text.
      const need = Math.ceil(e.h + over * (e.h / Math.max(1, tb.clientHeight)));
      const fits = !e.rot && need <= S.pres.height;
      out.push({ slide: i, el: e.id, text: "Text runs over the edge of its box.", fix: e.type === "text"
        ? () => { const b = bodyOf(live(slide.id, e.id)); if (b) delete b.noAutofit; }
        : fits ? () => { const x = live(slide.id, e.id); if (x) { x.h = need; x.y = Math.min(x.y, S.pres.height - need); } } : undefined });
    }
  }
}

async function checkSlide(slide: Slide, i: number, host: HTMLElement): Promise<Issue[]> {
  const out: Issue[] = [];
  const W = S.pres.width, H = S.pres.height;
  checkText(slide, i, host, out);

  for (const e of slide.els) {
    if (e.type === "image") {
      const n = await imageSize(e.src);
      const [l, t, r, b] = e.crop ?? [0, 0, 0, 0];
      const want = n && (n.w * (1 - l - r)) / (n.h * (1 - t - b));
      if (want && Math.abs(e.w / e.h / want - 1) > 0.04) {
        out.push({ slide: i, el: e.id, text: "Picture is stretched out of shape.", fix: () => {
          const x = live(slide.id, e.id) as ImageEl | undefined;
          if (!x) return;
          // Keep the box and trim whichever way the picture sticks out.
          const shape = x.w / x.h;
          const [cl, ct, cr, cb] = x.crop ?? [0, 0, 0, 0];
          if (want > shape) {
            const cut = ((1 - cl - cr) * (1 - shape / want)) / 2;
            x.crop = [cl + cut, ct, cr + cut, cb];
          } else {
            const cut = ((1 - ct - cb) * (1 - want / shape)) / 2;
            x.crop = [cl, ct + cut, cr, cb + cut];
          }
        } });
      }
    }
    if (!e.alt && (e.type === "image" || (e.type === "media" && e.media === "video"))) {
      out.push({ slide: i, el: e.id, text: `${e.type === "image" ? "Picture" : "Video"} has no alt text for people who use a screen reader.` });
    } else if (!e.alt && (e.type === "chart" || e.type === "table")) {
      out.push({ slide: i, el: e.id, text: `${e.type === "chart" ? "Chart" : "Table"} has no alt text for people who use a screen reader.`, fix: () => {
        const x = live(slide.id, e.id);
        if (x?.type === "chart" || x?.type === "table") x.alt = describe(x);
      } });
    }
    // Pictures often run off the edge on purpose; words and figures don't.
    const words = e.type === "table" || e.type === "chart" || (hasText(e) && textOf((e as TextEl).text).trim());
    const out4 = Math.max(-e.x, -e.y, e.x + e.w - W, e.y + e.h - H);
    if (words && !e.rot && !e.group && out4 > 4) {
      out.push({ slide: i, el: e.id, text: "Part of this is off the slide.", fix: () => {
        const x = live(slide.id, e.id);
        if (!x) return;
        x.w = Math.min(x.w, W);
        x.h = Math.min(x.h, H);
        x.x = Math.max(0, Math.min(W - x.w, x.x));
        x.y = Math.max(0, Math.min(H - x.h, x.y));
      } });
    }
  }

  // Objects a few pixels out of line with each other look like a mistake.
  const units = stackUnits(slide.els).filter((u) => u.length === 1 && !u[0].rot && !isLine(u[0])).map((u) => u[0]);
  for (const axis of ["x", "y"] as const) {
    const done = new Set<string>();
    for (const a of units) {
      const off = units.filter((b) => b !== a && !done.has(b.id) && Math.abs(b[axis] - a[axis]) > 0.75 && Math.abs(b[axis] - a[axis]) <= 7);
      if (done.has(a.id) || !off.length) continue;
      for (const b of [a, ...off]) done.add(b.id);
      const to = a[axis];
      out.push({ slide: i, el: off[0].id, text: axis === "x" ? "Left edges are slightly out of line." : "Tops are slightly out of line.", fix: () => {
        for (const b of off) {
          const x = live(slide.id, b.id);
          if (x) x[axis] = to;
        }
      } });
    }
  }

  const count = slide.els.reduce((n, e) => n + (hasText(e) ? (textOf((e as TextEl).text).match(/\S+/g) ?? []).length : 0), 0);
  if (count > MAX_WORDS) out.push({ slide: i, text: `${count} words on one slide. People will read instead of listening; try moving some to the notes.` });
  return out;
}

export async function findIssues(): Promise<Issue[]> {
  const pres = S.pres;
  const out: Issue[] = [];
  const titles = new Map<string, number>();
  const host = h("div", { class: "measure-host", "aria-hidden": "true" });
  document.body.append(host);
  try {
    await document.fonts?.ready;
    for (const [i, slide] of pres.slides.entries()) {
      const t = slide.els.find((e) => e.ph === "title" || e.ph === "ctrTitle") as TextEl | undefined;
      const title = t ? textOf(t.text).trim() : "";
      if (!title) out.push({ slide: i, el: t?.id, text: "Slide has no title. Screen readers and the outline use titles to find their way." });
      else if (titles.has(title.toLowerCase())) out.push({ slide: i, el: t!.id, text: `Same title as slide ${titles.get(title.toLowerCase())! + 1}.` });
      else titles.set(title.toLowerCase(), i);
      host.replaceChildren(renderSlide(slide, pres, { mode: "print", number: i + 1 }));
      out.push(...(await checkSlide(slide, i, host)));
    }
  } finally {
    host.remove();
  }
  const fonts = new Map<string, number>();
  const eachRun = (fn: (r: Run, i: number) => void) => S.pres.slides.forEach((s, i) => s.els.forEach((e) => bodyOf(e)?.paras.forEach((p) => p.runs.forEach((r) => fn(r, i)))));
  eachRun((r, i) => {
    if (r.font && r.text.trim() && !fonts.has(r.font)) fonts.set(r.font, i);
  });
  for (const f of [pres.theme.fonts.heading, pres.theme.fonts.body]) fonts.delete(f);
  if (fonts.size + 2 > MAX_FONTS) {
    out.push({ slide: [...fonts.values()][0], text: `${fonts.size + 2} different fonts are used. Two or three look tidier.`, fix: () => eachRun((r) => delete r.font) });
  }
  return out.sort((a, b) => a.slide - b.slide);
}

function apply(issues: Issue[]) {
  ops.tx("Slide Check", () => issues.forEach((x) => x.fix?.()), { structure: true });
  ops.refit(true);
}

export async function showSlideCheck() {
  const list = h("div", { class: "check-list" });
  const summary = h("p", { class: "check-summary" });
  const all = h("button", { class: "btn primary" }) as HTMLButtonElement;
  let issues: Issue[] = [];
  const render = async () => {
    issues = await findIssues();
    const fixable = issues.filter((x) => x.fix);
    summary.textContent = issues.length ? `${issues.length} ${issues.length === 1 ? "thing" : "things"} to look at in ${S.pres.slides.length} ${S.pres.slides.length === 1 ? "slide" : "slides"}.` : "No problems found. Your slides are ready to present.";
    all.style.display = fixable.length ? "" : "none";
    all.replaceChildren(icon("Wand2", 15), ` Fix ${fixable.length === 1 ? "it" : `all ${fixable.length}`} for me`);
    list.replaceChildren(...issues.map((x) => h("div", { class: "check-row" },
      h("button", { class: "check-go", title: "Show me", onclick: () => { d.close(); ops.goToSlide(x.slide); ops.select(x.el ? [x.el] : []); } }, h("strong", {}, `Slide ${x.slide + 1}`), h("span", {}, x.text)),
      x.fix ? h("button", { class: "btn", onclick: () => { apply([x]); void render(); } }, "Fix") : null)));
  };
  all.addEventListener("click", async () => {
    const before = issues.length;
    apply(issues);
    await render();
    toast(`Fixed ${Math.max(0, before - issues.length)}. Press Undo to put things back.`, 4000);
  });
  await render();
  const d = openDialog("Slide Check", [summary, h("div", { class: "row gap" }, all), list, h("p", { class: "muted small" }, "Checked on this device. Nothing is sent anywhere.")], undefined, { width: 600 });
}

