// Saves a presentation as a PowerPoint file. PptxGenJS writes the slides; the package is then
// finished off with transitions, animations, picture cropping and a copy of the app's own model,
// so files saved here open again exactly as they were.
import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";
import {
  GROW, PT, animPlays, clone, isEmptyText, isLine, outerGroup, resolveColor, slideBackground, slideTextColor, tint,
  type Anim, type AnimPlay, type ChartEl, type Deco, type El, type Fill, type Geometry, type Gradient, type ImageEl, type Line,
  type MediaEl, type Para, type Presentation, type Run, type ShapeEl, type Slide, type TableEl, type TextBody, type TextEl, type Transition,
} from "../model";
import { baseTextStyle, phStyle } from "../layouts";
import { seriesColor } from "../chartsvg";
import { tableColors } from "../render";

export const META_PATH = "customXml/asdPowerPoint.xml";
export const META_NS = "urn:aduncan:asd-powerpoint";
const IN = 96;

const hex = (c: string) => c.replace("#", "").toUpperCase();
const inch = (px: number) => +(px / IN).toFixed(4);
const pt = (px: number) => +(px / PT).toFixed(2);

/** A quick fingerprint of a string (FNV-1a), used to see whether a slide was changed by another program. */
export function fingerprint(s: string): string {
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16).padStart(8, "0") + s.length.toString(16);
}

export function escapeXml(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;" })[c]!);
}

function lineProps(line: Line, pres: Presentation) {
  const dash = { solid: "solid", dash: "dash", dot: "sysDot", dashDot: "dashDot" }[line.dash ?? "solid"];
  return {
    color: hex(resolveColor(line.color, pres.theme)),
    width: line.width,
    dashType: dash as "solid",
    beginArrowType: line.head && line.head !== "none" ? (line.head as "arrow") : undefined,
    endArrowType: line.tail && line.tail !== "none" ? (line.tail as "arrow") : undefined,
  };
}

const SHADOW = { type: "outer" as const, blur: 5, offset: 3, angle: 90, color: "000000", opacity: 0.35 };

/** A web address, or "#slide=3" for a slide in this presentation. */
function linkTo(link: string, pres: Presentation): PptxGenJS.HyperlinkProps | undefined {
  const m = /^#slide=(\d+)$/.exec(link);
  if (!m) return { url: link };
  // A link to a slide that has been deleted would make PowerPoint repair the file.
  return +m[1] >= 1 && +m[1] <= pres.slides.length ? { slide: +m[1] } : undefined;
}

function common(el: El, pres: Presentation) {
  return {
    x: inch(el.x), y: inch(el.y), w: inch(Math.max(1, el.w)), h: inch(Math.max(1, el.h)),
    rotate: el.rot || undefined,
    flipH: el.flipH || undefined,
    flipV: el.flipV || undefined,
    objectName: `asd:${el.id}`,
    // A copy each time, because PptxGenJS converts the values in place.
    shadow: el.shadow ? { ...SHADOW } : undefined,
    hyperlink: el.link ? linkTo(el.link, pres) : undefined,
    altText: el.alt,
  };
}

/** The paragraphs of a text box as PptxGenJS runs, with every style resolved (the file doesn't rely on layouts). */
function textRuns(el: TextEl | ShapeEl, body: TextBody, slide: Slide, pres: Presentation) {
  const st = phStyle(el.ph, slide.layout, pres);
  const fit = body.fit && body.fit < 1 ? body.fit : 1;
  const caps = !!pres.theme.caps && (el.ph === "title" || el.ph === "ctrTitle");
  const out: PptxGenJS.TextProps[] = [];
  body.paras.forEach((p: Para, pi) => {
    const level = p.level ?? 0;
    const base = baseTextStyle(el, slide, pres, level);
    const bullet = p.bullet ?? (st.bullets && el.ph ? "bullet" : "none");
    const size = (body.size ?? (st.levelSizes && el.ph ? st.levelSizes[Math.min(level, 4)] : base.size)) * fit;
    const para: PptxGenJS.TextPropsOptions = {
      align: p.align ?? (base.align as "left"),
      bullet: bullet === "number" ? { type: "number" } : bullet === "bullet" ? { indent: 20 } : false,
      indentLevel: level || undefined,
      lineSpacingMultiple: p.lineSpacing && p.lineSpacing !== 1 ? p.lineSpacing : undefined,
      paraSpaceAfter: p.spaceAfter || undefined,
      paraSpaceBefore: el.ph && st.bullets && pi > 0 ? 10 * fit : undefined,
      breakLine: pi < body.paras.length - 1,
    };
    const runs = p.runs.filter((r) => r.text);
    const one = (r: Run, last: boolean): PptxGenJS.TextProps => ({
      text: caps ? r.text.toUpperCase() : r.text,
      options: {
        ...para,
        breakLine: last ? para.breakLine : false,
        bold: r.b ?? base.bold,
        italic: r.i ?? base.italic,
        underline: r.u ? { style: "sng" } : undefined,
        strike: r.s ? "sngStrike" : undefined,
        color: hex(r.color ? resolveColor(r.color, pres.theme) : r.link ? pres.theme.colors.link : base.color),
        fontSize: +((r.size ? r.size * fit : size) * (r.sup || r.sub ? 1 : 1)).toFixed(1),
        fontFace: r.font ?? base.font,
        highlight: r.highlight ? hex(r.highlight) : undefined,
        hyperlink: r.link ? linkTo(r.link, pres) : undefined,
        superscript: r.sup || undefined,
        subscript: r.sub || undefined,
      },
    });
    if (!runs.length) out.push({ text: "", options: { ...para, fontSize: +(size).toFixed(1), fontFace: base.font } });
    else runs.forEach((r, i) => out.push(one(r, i === runs.length - 1)));
  });
  return out;
}

function textOptions(el: TextEl | ShapeEl, body: TextBody, slide: Slide, pres: Presentation) {
  const base = baseTextStyle(el, slide, pres);
  const inset = body.inset ?? [9.6, 4.8, 9.6, 4.8];
  const fit: "shrink" | "resize" | "none" = body.noAutofit ? "none" : el.ph ? "shrink" : el.type === "text" ? "resize" : "none";
  return {
    valign: (body.valign ?? base.valign) as "top",
    margin: [pt(inset[0]), pt(inset[2]), pt(inset[3]), pt(inset[1])] as [number, number, number, number],
    wrap: body.wrap !== false,
    fit,
    columns: body.columns && body.columns > 1 ? body.columns : undefined,
  };
}

function addText(ps: PptxGenJS.Slide, el: TextEl, slide: Slide, pres: Presentation) {
  if (isEmptyText(el.text) && el.ph && !el.fill && !el.line) return;
  ps.addText(textRuns(el, el.text, slide, pres), {
    ...common(el, pres),
    ...textOptions(el, el.text, slide, pres),
    isTextBox: !el.ph,
    fill: el.fill ? { color: hex(resolveColor(el.fill.color, pres.theme)), transparency: Math.round((el.fill.alpha ?? 0) * 100) } : undefined,
    line: el.line ? lineProps(el.line, pres) : undefined,
  });
}

function addShape(ps: PptxGenJS.Slide, el: ShapeEl, slide: Slide, pres: Presentation) {
  const t = pres.theme;
  if (isLine(el)) {
    const line: Line = { color: "@accent1", width: 2, ...(el.line ?? {}), tail: el.line?.tail ?? (el.shape === "arrow" ? "triangle" : "none") };
    ps.addShape("line", { ...common(el, pres), w: inch(el.w), h: inch(el.h), line: lineProps(line, pres) });
    return;
  }
  const fill = el.fill === undefined ? { color: "@accent1" } : el.fill;
  const stroke = el.line === undefined ? { color: tint(resolveColor("@accent1", t), -0.3), width: 1 } : el.line;
  const opts = {
    ...common(el, pres),
    shape: el.shape as PptxGenJS.ShapeType,
    fill: fill ? { color: hex(resolveColor(fill.color, t)), transparency: Math.round((fill.alpha ?? 0) * 100) } : { type: "none" as const },
    line: stroke ? lineProps(stroke, pres) : { type: "none" as const },
  } as PptxGenJS.ShapeProps & PptxGenJS.TextPropsOptions;
  if (el.text && !isEmptyText(el.text)) ps.addText(textRuns(el, el.text, slide, pres), { ...opts, ...textOptions(el, el.text, slide, pres), fit: "none" });
  else ps.addShape(el.shape as PptxGenJS.ShapeType, opts);
}

function addImage(ps: PptxGenJS.Slide, el: ImageEl, pres: Presentation) {
  ps.addImage({
    ...common(el, pres),
    data: el.src,
    rounding: el.mask === "ellipse",
    transparency: el.alpha ? Math.round(el.alpha * 100) : undefined,
  });
}

/** The loudspeaker shown for a sound in PowerPoint. */
const AUDIO_ICON = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAGAAAABgCAYAAADimHc4AAADdklEQVR42u2dMXKzMBCFcwJ66vQcgZ7GDZUajuDejXsdwZVrV+45ghuO4IpLuMkvJusMw2D/GARvBc8zbyYTJxjeZ4S0Wq2+jDFfAShySpwyp8Jp73RwOooO8rtC/iaR/1F/bRpPKnbKnaxT6VQ7/YxULcewcsyYAPqViknVBLOHqpLPSrcOIBEj7guY/kp3OYdkSwByaRZ+lKmUc1stgGKhJsZHE1WsCcDO6RaA8V3d5NyDBfDtdAnQ+K4uci1BAWj65I8VmP/UQ65JPYCmn31dkfFdXX2PJXyan00cNIWiWq5VFYD9Bozvaq8FgN2g+U9ZNIDThs1/6oQCcKb5fzovDYDffE93Att88DOBvR1w7+jTfj4NHqbMN4B4I4Msn4O12CeAK00dFbbwAoDt/ozPgyEh5QeNnBRF/Z4C4EITvcwnjAKwo3netBsD4EbjvE5vfgSgoGneVXwCoKJhs2RbDAKQ06zZlA8BUNKoWZO/3gJIaNLsSt4B2ESouXlpCVl3Ady3AgAI4f4KQLqVb3T7BTrntA+A3cq3WQEA2wegCtX8KQBAEKougDhk86cCAEGI2wDyUI1/Z+A7YxUAyNsAbMjmvwPwv/eAEGwbQBmy+UNMVngXlG0AdcjmjzUYfBfUTwCRVlM/eY1tZsB3QQSL/xDAb1wIlnC1BIAAmqEMNvuFAqDsLihgeT9LARhzFyyZN9QAOBAADMChAXAkABiAIwEoAMAmCNwE8SEMfgizGwruhnIgBh6IMRQBDkUwGAcOxjEcDQ5Hc0JGwYQMpyTBU5KclAdPyjMtBZyWwsQscGIWUxMVpCYyORecnMv0dHB6OhdoKFigwSVK4CVKXKQHXqTHZaoKlqlyoTZ4oTZLFSgoVcBiHeBiHSxXo6BcDQs2gQs2sWSZgpJlLNo3Me/HsGwlTN7KVrJw67gJ99iwdDFM3ksX83ngsd03LF+/TKjZcAOHRXUy3MIEprPhJj5hffMNt7HCtPmGG7lhejuGWxl6HWSp28qQm3lyO9vZo5pBbGfLDZ25pbnXacSgtzTvm+gPIduiejWBHjqAdt6RxuSvsi9vZ40A2mmQFpwQfJdzSFA+IAF0U+PtQk1UJZ+Varh2LQC6Y4lcTConDu5qOYaVY8barlcjgD5F0kxk8oBs+uQH81tq5yg/7+W9TP42CuHa/gFTM3y8XkazQgAAAABJRU5ErkJggg==";
/** A 1 × 1 clear picture, for videos without a still. */
const BLANK = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";
export const MEDIA_EXT: Record<string, string> = {
  "video/mp4": "mp4", "video/webm": "webm", "video/quicktime": "mov", "video/x-ms-wmv": "wmv", "video/x-msvideo": "avi", "video/mpeg": "mpg", "video/ogg": "ogv",
  "audio/mpeg": "mp3", "audio/mp4": "m4a", "audio/wav": "wav", "audio/ogg": "ogg", "audio/aac": "aac", "audio/x-ms-wma": "wma", "audio/webm": "weba",
};

function addMedia(ps: PptxGenJS.Slide, el: MediaEl) {
  const mime = /^data:([^;,]+)/.exec(el.src)?.[1] ?? "";
  ps.addMedia({
    x: inch(el.x), y: inch(el.y), w: inch(el.w), h: inch(el.h),
    type: el.media,
    data: el.src.replace(/^data:/, ""),
    extn: MEDIA_EXT[mime] ?? (el.media === "video" ? "mp4" : "mp3"),
    cover: el.poster && /^data:image\/(png|jpeg)/.test(el.poster) ? el.poster : el.media === "audio" ? AUDIO_ICON : BLANK,
    objectName: `asd:${el.id}`,
  });
}

function addTable(ps: PptxGenJS.Slide, el: TableEl, pres: Presentation) {
  const c = tableColors(el, pres);
  const total = el.colW.reduce((a, b) => a + b, 0) || 1;
  const rows: PptxGenJS.TableRow[] = el.rows.map((row, ri) =>
    row.map((cell) => {
      const head = el.header && ri === 0;
      const band = el.header ? ri - 1 : ri;
      const bg = cell.fill === null ? null : cell.fill ? resolveColor(cell.fill, pres.theme) : head ? c.head : el.banded ? (band % 2 === 0 ? c.band1 : c.band2) : c.band2;
      return {
        text: cell.text,
        options: {
          fill: bg ? { color: hex(bg) } : undefined,
          color: hex(cell.color ? resolveColor(cell.color, pres.theme) : head ? c.headText : c.text),
          bold: head || !!cell.b,
          italic: !!cell.i,
          align: (cell.align ?? "left") as "left",
          valign: "middle" as const,
        },
      };
    }),
  );
  ps.addTable(rows, {
    ...common(el, pres),
    colW: el.colW.map((w) => inch((w / total) * el.w)),
    rowH: el.rows.map(() => inch(el.h / Math.max(1, el.rows.length))),
    fontFace: el.font ?? pres.theme.fonts.body,
    fontSize: el.size,
    border: { type: "solid", pt: 1, color: hex(c.border) },
    margin: [3, 6, 3, 6],
  });
}

function addChart(ps: PptxGenJS.Slide, pptx: PptxGenJS, el: ChartEl, slide: Slide, pres: Presentation) {
  const t = pres.theme;
  const text = hex(slideTextColor(slide, pres, "text"));
  const pie = el.chart === "pie" || el.chart === "doughnut";
  const type = { column: pptx.ChartType.bar, bar: pptx.ChartType.bar, line: pptx.ChartType.line, area: pptx.ChartType.area, pie: pptx.ChartType.pie, doughnut: pptx.ChartType.doughnut }[el.chart];
  const series = pie ? el.series.slice(0, 1) : el.series;
  const data = series.map((s) => ({ name: s.name, labels: el.categories, values: el.categories.map((_, i) => s.values[i] ?? 0) }));
  const colors = pie ? el.categories.map((_, i) => hex(t.colors.accents[i % 6])) : series.map((_, i) => hex(seriesColor(el, i, t)));
  ps.addChart(type as PptxGenJS.CHART_NAME, data, {
    ...common(el, pres),
    barDir: el.chart === "bar" ? "bar" : "col",
    barGrouping: el.stacked && (el.chart === "column" || el.chart === "bar") ? "stacked" : el.chart === "column" || el.chart === "bar" ? "clustered" : "standard",
    chartColors: colors,
    showLegend: el.legend,
    legendPos: "b",
    legendColor: text,
    legendFontFace: t.fonts.body,
    showValue: el.labels,
    showPercent: false,
    dataLabelColor: pie ? "FFFFFF" : text,
    showTitle: !!el.title,
    title: el.title,
    titleColor: text,
    titleFontFace: t.fonts.body,
    catAxisLabelColor: text,
    valAxisLabelColor: text,
    catAxisLabelFontFace: t.fonts.body,
    valAxisLabelFontFace: t.fonts.body,
    valGridLine: { color: "D9D9D9", size: 0.75 },
    holeSize: el.chart === "doughnut" ? 55 : undefined,
    lineSize: 2.5,
    lineDataSymbol: "none",
  });
}

function decoObject(d: Deco, pres: Presentation) {
  const W = pres.width, H = pres.height;
  const color = hex(resolveColor(d.color, pres.theme));
  const box = { x: inch(d.x * W), y: inch(d.y * H), w: inch(d.w * W), h: inch(d.h * H) };
  if (d.shape === "line") return { line: { ...box, line: { color, width: d.width ?? 1 } } };
  return {
    text: {
      text: "",
      options: { ...box, shape: d.shape, rotate: d.rot, flipH: d.flipH, fill: { color, transparency: Math.round((d.alpha ?? 0) * 100) }, line: { type: "none" } },
    },
  };
}

function footer(ps: PptxGenJS.Slide, slide: Slide, pres: Presentation) {
  const f = pres.footer;
  const titleLike = slide.layout === "title" || slide.layout === "section";
  if (!f || (titleLike && !f.showOnTitle)) return;
  const color = hex(slideTextColor(slide, pres, "text"));
  const y = inch(pres.height - 46), h = inch(30);
  const o = { y, h, color, fontSize: 12, fontFace: pres.theme.fonts.body, transparency: 25 };
  if (f.date) ps.addText(new Date().toLocaleDateString("en-GB"), { ...o, x: inch(pres.width * 0.07), w: inch(pres.width * 0.2), align: "left", objectName: "asd:footer-date" });
  if (f.text) ps.addText(f.text, { ...o, x: inch(pres.width * 0.3), w: inch(pres.width * 0.4), align: "center", objectName: "asd:footer-text" });
  if (f.slideNumber) ps.slideNumber = { x: inch(pres.width * 0.73), y, w: inch(pres.width * 0.2), h, color, fontSize: 12, fontFace: pres.theme.fonts.body, align: "right" };
}

// ---------- transitions and animations ----------

const DIR: Record<string, string> = { left: "l", right: "r", up: "u", down: "d" };
const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
const P14 = 'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"';

export function transitionXml(t: Transition | undefined): string {
  if (!t || (t.type === "none" && !t.advanceAfter)) return "";
  const spd = t.dur <= 500 ? "fast" : t.dur <= 900 ? "med" : "slow";
  // Directions in PowerPoint name where the new slide comes from, ours name where it moves.
  const from = DIR[{ left: "right", right: "left", up: "down", down: "up" }[t.dir ?? "left"] ?? "right"] ?? "r";
  const inner = {
    none: "",
    fade: "<p:fade/>",
    push: `<p:push dir="${from}"/>`,
    wipe: `<p:wipe dir="${from}"/>`,
    cover: `<p:cover dir="${from}"/>`,
    uncover: `<p:pull dir="${from}"/>`,
    split: '<p:split orient="vert" dir="out"/>',
    zoom: '<p:zoom dir="in"/>',
    reveal: '<p:fade thruBlk="1"/>',
    flip: '<p:zoom dir="out"/>',
    morph: "<p:fade/>",
  }[t.type];
  const adv = t.advanceAfter ? ` advTm="${Math.round(t.advanceAfter * 1000)}"` : "";
  const plain = `<p:transition spd="${spd}"${adv}>${inner}</p:transition>`;
  if (t.type === "none") return plain;
  // Newer versions read the exact duration, and the real Morph and Flip; older ones use the plain transition.
  const modern = { morph: '<p159:morph option="byObject"/>', flip: `<p14:flip dir="${from === "l" ? "l" : "r"}"/>` }[t.type as string] ?? inner;
  const needs = t.type === "morph" ? 'xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159"' : `${P14} Requires="p14"`;
  return `<mc:AlternateContent ${MC}><mc:Choice ${needs}><p:transition spd="${spd}" p14:dur="${Math.round(t.dur)}"${adv}${t.type === "morph" ? ` ${P14}` : ""}>${modern}</p:transition></mc:Choice><mc:Fallback>${plain}</mc:Fallback></mc:AlternateContent>`;
}

interface Ids { n: number }

function behaviours(a: AnimPlay["a"], cls: "entr" | "exit" | "emph", tgt: string, ids: Ids): { preset: number; sub: number; xml: string } {
  const ctn = (attrs: string, delay?: number) => `<p:cTn id="${++ids.n}" ${attrs}${delay === undefined ? "/>" : `><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>`}`;
  const names = (n: string) => `<p:attrNameLst><p:attrName>${n}</p:attrName></p:attrNameLst>`;
  if (cls === "emph") {
    const turn = (by: number, dur: number, delay: number) => `<p:animRot by="${by}"><p:cBhvr>${ctn(`dur="${dur}" fill="hold"`, delay)}${tgt}${names("r")}</p:cBhvr></p:animRot>`;
    const scale = (by: number, attrs: string) => `<p:animScale><p:cBhvr>${ctn(attrs)}${tgt}</p:cBhvr><p:by x="${by}" y="${by}"/></p:animScale>`;
    const d = Math.round(a.dur / 5);
    switch (a.effect) {
      case "spin": return { preset: 8, sub: 0, xml: turn(21600000, a.dur, 0) };
      case "grow": return { preset: 6, sub: 0, xml: scale(GROW * 100000, `dur="${a.dur}" fill="hold"`) };
      case "teeter": return { preset: 32, sub: 0, xml: [120000, -240000, 240000, -240000, 120000].map((by, i) => turn(by, d, i * d)).join("") };
      default: return { preset: 26, sub: 0, xml: scale(105000, `dur="${Math.round(a.dur / 2)}" autoRev="1" fill="hold"`) };
    }
  }
  const out = cls === "exit";
  const set = `<p:set><p:cBhvr>${ctn('dur="1" fill="hold"', out && a.effect !== "appear" ? Math.max(0, a.dur - 1) : 0)}${tgt}${names("style.visibility")}</p:cBhvr><p:to><p:strVal val="${out ? "hidden" : "visible"}"/></p:to></p:set>`;
  const fx = (filter: string) => `<p:animEffect transition="${out ? "out" : "in"}" filter="${filter}"><p:cBhvr>${ctn(`dur="${a.dur}"`)}${tgt}</p:cBhvr></p:animEffect>`;
  // Objects leave the way they would have come in.
  const prop = (attr: string, away: string, home: string) =>
    `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base">${ctn(`dur="${a.dur}" fill="hold"`)}${tgt}${names(attr)}</p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${out ? home : away}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${out ? away : home}"/></p:val></p:tav></p:tavLst></p:anim>`;
  const wrap = (preset: number, sub: number, body = "") => ({ preset, sub, xml: out ? body + set : set + body });
  switch (a.effect) {
    case "appear": return wrap(1, 0);
    case "fly-bottom": return wrap(2, 4, prop("ppt_x", "#ppt_x", "#ppt_x") + prop("ppt_y", "1+#ppt_h/2", "#ppt_y"));
    case "fly-top": return wrap(2, 1, prop("ppt_x", "#ppt_x", "#ppt_x") + prop("ppt_y", "0-#ppt_h/2", "#ppt_y"));
    case "fly-left": return wrap(2, 8, prop("ppt_x", "0-#ppt_w/2", "#ppt_x") + prop("ppt_y", "#ppt_y", "#ppt_y"));
    case "fly-right": return wrap(2, 2, prop("ppt_x", "1+#ppt_w/2", "#ppt_x") + prop("ppt_y", "#ppt_y", "#ppt_y"));
    case "zoom": return wrap(53, out ? 32 : 16, prop("ppt_w", "0", "#ppt_w") + prop("ppt_h", "0", "#ppt_h") + fx("fade"));
    case "wipe": return wrap(22, 4, fx("wipe(up)"));
    case "float": return wrap(42, 0, fx("fade") + prop("ppt_x", "#ppt_x", "#ppt_x") + prop("ppt_y", "#ppt_y+.1", "#ppt_y"));
    case "split": return wrap(16, 21, fx("barn(inVertical)"));
    default: return wrap(10, 0, fx("fade"));
  }
}

/** The slide's animations as PresentationML timing. `spids` maps element ids to shape ids in the slide XML. */
export function timingXml(slide: Slide, spids: Map<string, number>): string {
  const plays = animPlays(slide).filter((p) => spids.has(p.el.id));
  const media = slide.els.filter((e): e is MediaEl => e.type === "media" && spids.has(e.id));
  const auto = media.filter((e) => e.autoplay);
  if (!plays.length && !media.length) return "";
  const ids: Ids = { n: 2 };
  // Click groups, each made of "after previous" chains of effects that start together.
  type Item = AnimPlay | MediaEl;
  const isMedia = (i: Item): i is MediaEl => "type" in i;
  const groups: Item[][][] = auto.length ? [[auto]] : [];
  for (const p of plays) {
    const tr = p.a.trigger;
    if (tr === "click" || !groups.length) groups.push([[p]]);
    else if (tr === "with") groups[groups.length - 1][groups[groups.length - 1].length - 1].push(p);
    else groups[groups.length - 1].push([p]);
  }
  const startsOnClick = !auto.length && plays[0]?.a.trigger === "click";
  // Each effect on a text shape needs its own entry in the build list.
  const builds: string[] = [];
  const grpIds = new Map<string, number>();
  const grpOf = (p: AnimPlay) => {
    const el = p.el;
    if (el.type !== "text" && el.type !== "shape") return "";
    const key = `${el.id}:${p.slot}`;
    if (!grpIds.has(key)) {
      const n = [...grpIds.keys()].filter((k) => k.startsWith(`${el.id}:`)).length;
      grpIds.set(key, n);
      const bg = el.type === "shape" || el.fill || el.line ? ' animBg="1"' : "";
      builds.push(`<p:bldP spid="${spids.get(el.id)}" grpId="${n}"${p.paras ? ' build="p"' : bg}/>`);
    }
    return ` grpId="${grpIds.get(key)}"`;
  };
  let body = "";
  groups.forEach((group, gi) => {
    const outerId = ++ids.n;
    const byItself = gi === 0 && !startsOnClick;
    let inner = "";
    let at = 0;
    for (const chain of group) {
      const chainId = ++ids.n;
      let effects = "";
      let end = 0;
      for (const p of chain) {
        if (isMedia(p)) {
          const effId = ++ids.n;
          effects += `<p:par><p:cTn id="${effId}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="${effects ? "withEffect" : "afterEffect"}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="${++ids.n}" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="${spids.get(p.id)}"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>`;
          continue;
        }
        const { a } = p;
        const cls = p.slot === "anim" ? "entr" : p.slot;
        const node = a.trigger === "click" && !byItself ? "clickEffect" : a.trigger === "after" ? "afterEffect" : "withEffect";
        const spid = spids.get(p.el.id)!;
        // A point's sub-points come in with it.
        (p.paras ?? [null]).forEach((para, k) => {
          const effId = ++ids.n;
          const tgt = `<p:tgtEl>${para === null ? `<p:spTgt spid="${spid}"/>` : `<p:spTgt spid="${spid}"><p:txEl><p:pRg st="${para}" end="${para}"/></p:txEl></p:spTgt>`}</p:tgtEl>`;
          const b = behaviours(a, cls, tgt, ids);
          effects += `<p:par><p:cTn id="${effId}" presetID="${b.preset}" presetClass="${cls}" presetSubtype="${b.sub}" fill="hold"${grpOf(p)} nodeType="${k ? "withEffect" : node}"><p:stCondLst><p:cond delay="${a.delay}"/></p:stCondLst><p:childTnLst>${b.xml}</p:childTnLst></p:cTn></p:par>`;
        });
        end = Math.max(end, a.delay + (a.effect === "appear" ? 1 : a.dur));
      }
      inner += `<p:par><p:cTn id="${chainId}" fill="hold"><p:stCondLst><p:cond delay="${at}"/></p:stCondLst><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par>`;
      at += end;
    }
    const cond = byItself ? '<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' : '<p:cond delay="indefinite"/>';
    body += `<p:par><p:cTn id="${outerId}" fill="hold"><p:stCondLst>${cond}</p:stCondLst><p:childTnLst>${inner}</p:childTnLst></p:cTn></p:par>`;
  });
  const seq = body
    ? `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${body}</p:childTnLst></p:cTn>` +
      '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
      '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
    : "";
  const players = media.map((e) =>
    `<p:${e.media}><p:cMediaNode vol="80000"${e.muted ? ' mute="1"' : ""}><p:cTn id="${++ids.n}"${e.loop ? ' repeatCount="indefinite"' : ""} fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spids.get(e.id)}"/></p:tgtEl></p:cMediaNode></p:${e.media}>`).join("");
  return (
    `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${seq}${players}</p:childTnLst></p:cTn></p:par></p:tnLst>` +
    `${builds.length ? `<p:bldLst>${builds.join("")}</p:bldLst>` : ""}</p:timing>`
  );
}

// ---------- finishing the objects PptxGenJS can't fully describe ----------

function clrXml(color: string, alpha: number | undefined, pres: Presentation): string {
  const val = hex(resolveColor(color, pres.theme));
  return alpha ? `<a:srgbClr val="${val}"><a:alpha val="${Math.round((1 - alpha) * 100000)}"/></a:srgbClr>` : `<a:srgbClr val="${val}"/>`;
}

function gradXml(g: Gradient, pres: Presentation): string {
  const stops = [...g.stops].sort((a, b) => a.at - b.at).map((s) => `<a:gs pos="${Math.round(s.at * 100000)}">${clrXml(s.color, s.alpha, pres)}</a:gs>`).join("");
  const dir = g.radial
    ? '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>'
    : `<a:lin ang="${Math.round((((g.angle % 360) + 360) % 360) * 60000)}" scaled="0"/>`;
  return `<a:gradFill rotWithShape="1"><a:gsLst>${stops}</a:gsLst>${dir}</a:gradFill>`;
}

function geomXml(g: Geometry): string {
  // Whole numbers only, so small boxes are scaled up to keep their detail.
  const k = Math.max(1, 100000 / Math.max(g.w, g.h, 1));
  const pt = (x: string, y: string) => `<a:pt x="${Math.round(+x * k)}" y="${Math.round(+y * k)}"/>`;
  let out = "";
  for (const m of g.d.matchAll(/([MLCQZ])([^MLCQZ]*)/g)) {
    const n = m[2].match(/-?[\d.]+(?:e-?\d+)?/g) ?? [];
    const pts = Array.from({ length: n.length >> 1 }, (_, i) => pt(n[2 * i], n[2 * i + 1]));
    if (m[1] === "Z") out += "<a:close/>";
    else if (m[1] === "M") out += `<a:moveTo>${pts[0]}</a:moveTo>${pts.slice(1).map((p) => `<a:lnTo>${p}</a:lnTo>`).join("")}`;
    else if (m[1] === "L") out += pts.map((p) => `<a:lnTo>${p}</a:lnTo>`).join("");
    else {
      const size = m[1] === "C" ? 3 : 2, tag = m[1] === "C" ? "cubicBezTo" : "quadBezTo";
      for (let i = 0; i + size <= pts.length; i += size) out += `<a:${tag}>${pts.slice(i, i + size).join("")}</a:${tag}>`;
    }
  }
  return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${Math.max(1, Math.round(g.w * k))}" h="${Math.max(1, Math.round(g.h * k))}">${out}</a:path></a:pathLst></a:custGeom>`;
}

const GEOM = /<a:prstGeom prst="\w+">[\s\S]*?<\/a:prstGeom>/;
/** An object of the slide. PptxGenJS never nests them. */
const OBJECT = /<p:(sp|pic|graphicFrame|cxnSp)>[\s\S]*?<\/p:\1>/g;

function finishObject(xml: string, el: El, pres: Presentation): string {
  let out = xml;
  if (el.type === "image") {
    if (el.crop && el.crop.some((v) => v > 0)) {
      const [l, t, r, b] = el.crop.map((v) => Math.round(v * 100000));
      out = out.replace("<a:stretch>", `<a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/><a:stretch>`);
    }
    if (el.mask === "roundRect") out = out.replace(/<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom>/, '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 12000"/></a:avLst></a:prstGeom>');
    if (el.line) {
      const ln = `<a:ln w="${Math.round(el.line.width * 12700)}"><a:solidFill>${clrXml(el.line.color, el.line.alpha, pres)}</a:solidFill></a:ln>`;
      out = out.replace(GEOM, (g) => g + ln);
    }
  }
  if (el.type === "media") {
    if (el.media === "audio") out = out.replace("<a:videoFile ", "<a:audioFile ");
    if (el.rot) out = out.replace(/<a:xfrm\b/, `<a:xfrm rot="${Math.round(el.rot * 60000)}"`);
  }
  if (el.type === "shape" || el.type === "text") {
    const fill: Fill | null | undefined = el.fill;
    // The fill comes straight after the outline.
    if (fill?.grad) out = out.replace(/(<\/a:prstGeom>)<a:solidFill>[\s\S]*?<\/a:solidFill>/, (_m, g) => g + gradXml(fill.grad!, pres));
    if (el.line?.alpha) out = out.replace(/(<a:ln\b[^>]*><a:solidFill>)[\s\S]*?(<\/a:solidFill>)/, (_m, a, b) => a + clrXml(el.line!.color, el.line!.alpha, pres) + b);
  }
  if (el.type === "shape" && el.geom) {
    const geom = geomXml(el.geom);
    out = out.replace(GEOM, () => geom);
    if (!el.fill) out = out.replace(/<a:ln\b/, (m) => (/<a:noFill\/><a:ln\b/.test(out) ? m : `<a:noFill/>${m}`));
  } else if (el.type === "shape" && el.shape === "roundRect" && el.radius !== undefined) {
    out = out.replace(GEOM, `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${Math.round(Math.min(0.5, el.radius) * 100000)}"/></a:avLst></a:prstGeom>`);
  }
  // Without alt text PptxGenJS describes a picture by its file name, which screen readers would read out.
  if (!el.alt) out = out.replace(/(<p:cNvPr id="\d+" name="[^"]*") descr="[^"]*"/, "$1");
  // It writes alt text for pictures and charts only.
  if (el.alt) out = out.replace(/<p:cNvPr id="\d+" name="[^"]*"(?! descr=)/, (m) => `${m} descr="${escapeXml(el.alt!)}"`);
  return out;
}

const boxOf = (xml: string) => {
  const m = /<a:off x="(-?\d+)" y="(-?\d+)"\s*\/>\s*<a:ext cx="(\d+)" cy="(\d+)"/.exec(xml);
  return m ? { x: +m[1], y: +m[2], w: +m[3], h: +m[4] } : null;
};

/** Wraps objects that belong together in PowerPoint groups. */
function groupXml(items: { el: El; xml: string }[], depth: number, ids: { next: number }, groups: Map<string, number>): string {
  let out = "";
  for (let i = 0; i < items.length; ) {
    const g = items[i].el.group?.[depth];
    let j = i + 1;
    if (g) while (j < items.length && items[j].el.group?.[depth] === g) j++;
    const run = items.slice(i, j);
    i = j;
    const boxes = run.map((x) => boxOf(x.xml));
    // Tables can't go in a group, and one object alone isn't one.
    if (!g || run.length < 2 || boxes.some((b) => !b) || run.some((x) => x.el.type === "table")) {
      out += g && run.length > 1 ? groupXml(run, depth + 1, ids, groups) : run.map((x) => x.xml).join("");
      continue;
    }
    const b = boxes as { x: number; y: number; w: number; h: number }[];
    const x = Math.min(...b.map((v) => v.x)), y = Math.min(...b.map((v) => v.y));
    const w = Math.max(...b.map((v) => v.x + v.w)) - x, h = Math.max(...b.map((v) => v.y + v.h)) - y;
    const id = ids.next++;
    if (!depth) groups.set(g, id);
    out += `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/><a:chOff x="${x}" y="${y}"/><a:chExt cx="${w}" cy="${h}"/></a:xfrm></p:grpSpPr>${groupXml(run, depth + 1, ids, groups)}</p:grpSp>`;
  }
  return out;
}

const SAME: (keyof Anim)[] = ["effect", "dur", "delay"];

/** Whether every object of a group is animated alike and together, so the group can be animated as one. */
function movesAsOne(els: El[], slide: Slide): boolean {
  const order = animPlays(slide);
  const [first, ...rest] = els;
  return (["anim", "emph", "exit"] as const).every((k) => {
    if (els.every((e) => !e[k])) return true;
    const at = order.findIndex((p) => p.el === first && p.slot === k);
    return at >= 0 && !first[k]?.byPara && rest.every((e, i) => {
      const p = order[at + 1 + i];
      return !!p && p.slot === k && els.includes(p.el) && p.a.trigger === "with" && !!e[k] && SAME.every((f) => e[k]![f] === first[k]![f]);
    });
  });
}

/** Finishes a slide's objects, gives each its own number and puts the groups together. */
function finishSlide(xml: string, slide: Slide, pres: Presentation): { xml: string; spids: Map<string, number>; timed: Slide } {
  const byId = new Map(slide.els.map((e) => [e.id, e]));
  const spids = new Map<string, number>();
  const used = new Set<string>();
  const ids = { next: 1000 };
  const items: { el: El; xml: string }[] = [];
  const objects = [...xml.matchAll(OBJECT)];
  if (!objects.length) return { xml, spids, timed: slide };
  // Pictures of videos and sounds keep the numbers PptxGenJS gave them; anything that clashes gets a new one.
  for (const m of objects) if (m[0].includes("<p14:media")) used.add(/<p:cNvPr id="(\d+)"/.exec(m[0])![1]);
  for (const m of objects) {
    let x = m[0];
    const head = /<p:cNvPr id="(\d+)" name="([^"]*)"/.exec(x);
    let id = head?.[1] ?? "0";
    if (!x.includes("<p14:media")) {
      if (used.has(id)) {
        id = String(ids.next++);
        x = x.replace(/<p:cNvPr id="\d+"/, `<p:cNvPr id="${id}"`);
      }
      used.add(id);
    }
    const el = head?.[2].startsWith("asd:") ? byId.get(head[2].slice(4)) : undefined;
    if (el) {
      spids.set(el.id, +id);
      items.push({ el, xml: finishObject(x, el, pres) });
    } else items.push({ el: { id: "" } as El, xml: x });
  }
  // PowerPoint animates a group as a whole. Where its objects are animated separately, keep them separate.
  const loose = new Set<string>();
  for (const g of new Set(slide.els.map(outerGroup).filter(Boolean) as string[])) {
    const els = slide.els.filter((e) => outerGroup(e) === g);
    if (els.some((e) => e.anim || e.emph || e.exit) && !movesAsOne(els, slide)) loose.add(g);
  }
  const list = items.map((i) => (i.el.group && loose.has(i.el.group[0]) ? { el: { ...i.el, group: undefined } as El, xml: i.xml } : i));
  const groups = new Map<string, number>();
  const start = objects[0].index!, last = objects[objects.length - 1];
  const out = xml.slice(0, start) + groupXml(list, 0, ids, groups) + xml.slice(last.index! + last[0].length);
  // Animate the group through its first object; the rest go along.
  const lead = new Set<string>();
  const timed = { ...slide, els: slide.els.map((e) => {
    const g = outerGroup(e);
    const gid = g ? groups.get(g) : undefined;
    if (!gid) return e;
    if (lead.has(g!)) return { ...e, anim: undefined, emph: undefined, exit: undefined };
    lead.add(g!);
    spids.set(`group:${e.id}`, gid);
    return e.anim || e.emph || e.exit ? ({ ...e, id: `group:${e.id}`, type: "image" } as El) : e;
  }) };
  return { xml: out, spids, timed };
}

/** A gradient background; PptxGenJS only knows plain colours. */
function finishBackground(xml: string, slide: Slide, pres: Presentation): string {
  const { grad, image } = slideBackground(slide, pres);
  if (!grad || image) return xml;
  return xml.replace(/<p:bg>[\s\S]*?<\/p:bg>/, () => `<p:bg><p:bgPr>${gradXml(grad, pres)}<a:effectLst/></p:bgPr></p:bg>`);
}

/** Strips pictures, video and sound out of the model kept in the file: they are read back from the slides. */
function metaModel(pres: Presentation) {
  const p = clone(pres);
  for (const s of p.slides) {
    for (const e of s.els) {
      if (e.type === "image" || e.type === "media") e.src = "pptx:";
      if (e.type === "media" && e.poster) e.poster = "pptx:";
    }
    if (s.bg?.image) s.bg.image = "pptx:";
  }
  return p;
}

export interface WriteOptions {
  /** Keep the app's own copy of the model in the file (default true). */
  meta?: boolean;
}

/** Builds the .pptx file. */
export async function writePptx(pres: Presentation, opts: WriteOptions = {}): Promise<Uint8Array> {
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name: "ASD", width: pres.width / IN, height: pres.height / IN });
  pptx.layout = "ASD";
  pptx.title = pres.title ?? "";
  pptx.author = pres.author ?? "";
  pptx.company = "";
  pptx.theme = { headFontFace: pres.theme.fonts.heading, bodyFontFace: pres.theme.fonts.body };

  // One master per background and decoration, so the theme's shapes sit behind the slide content.
  const masters = new Map<string, string>();
  const masterFor = (slide: Slide) => {
    const bg = slideBackground(slide, pres);
    const titleLike = slide.layout === "title" || slide.layout === "section";
    const decos = slide.hideDeco ? [] : titleLike ? pres.theme.deco.title : pres.theme.deco.content;
    const key = `${bg.color}|${slide.hideDeco ? "none" : titleLike ? "title" : "content"}`;
    if (!masters.has(key)) {
      const name = `ASD ${masters.size + 1}`;
      pptx.defineSlideMaster({ title: name, background: { color: hex(bg.color) }, objects: decos.map((d) => decoObject(d, pres)) as PptxGenJS.SlideMasterProps["objects"] });
      masters.set(key, name);
    }
    return masters.get(key)!;
  };

  for (const slide of pres.slides) {
    const ps = pptx.addSlide({ masterName: masterFor(slide) });
    const bg = slideBackground(slide, pres);
    if (bg.image) ps.background = { data: bg.image };
    else if (slide.bg?.color) ps.background = { color: hex(bg.color) };
    if (slide.hidden) ps.hidden = true;
    for (const el of slide.els) {
      switch (el.type) {
        case "text": addText(ps, el, slide, pres); break;
        case "shape": addShape(ps, el, slide, pres); break;
        case "image": addImage(ps, el, pres); break;
        case "table": addTable(ps, el, pres); break;
        case "chart": addChart(ps, pptx, el, slide, pres); break;
        case "media": addMedia(ps, el); break;
      }
    }
    footer(ps, slide, pres);
    if (slide.notes) ps.addNotes(slide.notes);
  }

  const raw = (await pptx.write({ outputType: "uint8array" })) as Uint8Array;
  const zip = await JSZip.loadAsync(raw);
  const hashes: string[] = [];
  for (let i = 0; i < pres.slides.length; i++) {
    const slide = pres.slides[i];
    const path = `ppt/slides/slide${i + 1}.xml`;
    let xml = await zip.file(path)!.async("string");
    const done = finishSlide(finishBackground(xml, slide, pres), slide, pres);
    xml = done.xml;
    const extra = transitionXml(slide.transition) + timingXml(done.timed, done.spids);
    if (extra) xml = xml.replace("</p:sld>", () => `${extra}</p:sld>`);
    zip.file(path, xml);
    hashes.push(fingerprint(xml));
  }

  // PptxGenJS makes up content types such as "video/mov", which PowerPoint doesn't play.
  const typesPath = "[Content_Types].xml";
  let types = await zip.file(typesPath)!.async("string");
  for (const [mime, ext] of Object.entries(MEDIA_EXT)) types = types.replace(new RegExp(`(<Default Extension="${ext}" ContentType=")[^"]*"`), `$1${mime}"`);
  zip.file(typesPath, types);

  if (opts.meta !== false) {
    const json = JSON.stringify({ app: "A.S.D PowerPoint", version: 1, hashes, pres: metaModel(pres) });
    zip.file(META_PATH, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<asd xmlns="${META_NS}">${escapeXml(json)}</asd>`);
    const relsPath = "ppt/_rels/presentation.xml.rels";
    const rels = await zip.file(relsPath)!.async("string");
    const ids = [...rels.matchAll(/Id="rId(\d+)"/g)].map((m) => +m[1]);
    const rid = `rId${Math.max(0, ...ids) + 1}`;
    zip.file(relsPath, rels.replace("</Relationships>", `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../${META_PATH}"/></Relationships>`));
  }

  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
}
