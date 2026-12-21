// Saves a presentation as a PowerPoint file. PptxGenJS writes the slides; the package is then
// finished off with transitions, animations, picture cropping and a copy of the app's own model,
// so files saved here open again exactly as they were.
import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";
import {
  PT, clone, isEmptyText, isLine, resolveColor, slideBackground, slideTextColor, tint,
  type Anim, type ChartEl, type Deco, type El, type ImageEl, type Line, type Para, type Presentation, type Run,
  type ShapeEl, type Slide, type TableEl, type TextBody, type TextEl, type Transition,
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

function common(el: El) {
  return {
    x: inch(el.x), y: inch(el.y), w: inch(Math.max(1, el.w)), h: inch(Math.max(1, el.h)),
    rotate: el.rot || undefined,
    flipH: el.flipH || undefined,
    flipV: el.flipV || undefined,
    objectName: `asd:${el.id}`,
    shadow: el.shadow ? SHADOW : undefined,
    hyperlink: el.link ? { url: el.link } : undefined,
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
        hyperlink: r.link ? { url: r.link } : undefined,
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
    ...common(el),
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
    ps.addShape("line", { ...common(el), w: inch(el.w), h: inch(el.h), line: lineProps(line, pres) });
    return;
  }
  const fill = el.fill === undefined ? { color: "@accent1" } : el.fill;
  const stroke = el.line === undefined ? { color: tint(resolveColor("@accent1", t), -0.3), width: 1 } : el.line;
  const opts = {
    ...common(el),
    shape: el.shape as PptxGenJS.ShapeType,
    fill: fill ? { color: hex(resolveColor(fill.color, t)), transparency: Math.round((fill.alpha ?? 0) * 100) } : { type: "none" as const },
    line: stroke ? lineProps(stroke, pres) : { type: "none" as const },
  } as PptxGenJS.ShapeProps & PptxGenJS.TextPropsOptions;
  if (el.text && !isEmptyText(el.text)) ps.addText(textRuns(el, el.text, slide, pres), { ...opts, ...textOptions(el, el.text, slide, pres), fit: "none" });
  else ps.addShape(el.shape as PptxGenJS.ShapeType, opts);
}

function addImage(ps: PptxGenJS.Slide, el: ImageEl) {
  ps.addImage({
    ...common(el),
    data: el.src,
    rounding: el.mask === "ellipse",
    transparency: el.alpha ? Math.round(el.alpha * 100) : undefined,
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
    ...common(el),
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
    ...common(el),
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

export function transitionXml(t: Transition | undefined): string {
  if (!t || (t.type === "none" && !t.advanceAfter)) return "";
  const spd = t.dur <= 500 ? "fast" : t.dur <= 900 ? "med" : "slow";
  // Directions in PowerPoint name where the new slide comes from, ours name where it moves.
  const from = DIR[{ left: "right", right: "left", up: "down", down: "up" }[t.dir ?? "left"] ?? "right"] ?? "r";
  const inner = {
    none: "",
    fade: "<p:fade/>",
    push: `<p:push dir="${from}"/>`,
    wipe: `<p:wipe dir="${from === "l" || from === "r" ? from : from}"/>`,
    cover: `<p:cover dir="${from}"/>`,
    uncover: `<p:pull dir="${from}"/>`,
    split: '<p:split orient="vert" dir="out"/>',
    zoom: '<p:zoom dir="in"/>',
    reveal: '<p:fade thruBlk="1"/>',
    flip: '<p:zoom dir="out"/>',
    morph: "<p:fade/>",
  }[t.type];
  const adv = t.advanceAfter ? ` advTm="${Math.round(t.advanceAfter * 1000)}"` : "";
  return `<p:transition spd="${spd}"${adv}>${inner}</p:transition>`;
}

interface Ids { n: number }

function behaviours(a: Anim, spid: number, ids: Ids): { preset: number; sub: number; xml: string } {
  const tgt = `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`;
  const set = `<p:set><p:cBhvr><p:cTn id="${++ids.n}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>${tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
  const fx = (filter: string) => `<p:animEffect transition="in" filter="${filter}"><p:cBhvr><p:cTn id="${++ids.n}" dur="${a.dur}"/>${tgt}</p:cBhvr></p:animEffect>`;
  const prop = (attr: string, from: string, to: string) =>
    `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${++ids.n}" dur="${a.dur}" fill="hold"/>${tgt}<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${from}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${to}"/></p:val></p:tav></p:tavLst></p:anim>`;
  switch (a.effect) {
    case "appear": return { preset: 1, sub: 0, xml: set };
    case "fade": return { preset: 10, sub: 0, xml: set + fx("fade") };
    case "fly-bottom": return { preset: 2, sub: 4, xml: set + prop("ppt_x", "#ppt_x", "#ppt_x") + prop("ppt_y", "1+#ppt_h/2", "#ppt_y") };
    case "fly-top": return { preset: 2, sub: 1, xml: set + prop("ppt_x", "#ppt_x", "#ppt_x") + prop("ppt_y", "0-#ppt_h/2", "#ppt_y") };
    case "fly-left": return { preset: 2, sub: 8, xml: set + prop("ppt_x", "0-#ppt_w/2", "#ppt_x") + prop("ppt_y", "#ppt_y", "#ppt_y") };
    case "fly-right": return { preset: 2, sub: 2, xml: set + prop("ppt_x", "1+#ppt_w/2", "#ppt_x") + prop("ppt_y", "#ppt_y", "#ppt_y") };
    case "zoom": return { preset: 53, sub: 16, xml: set + prop("ppt_w", "0", "#ppt_w") + prop("ppt_h", "0", "#ppt_h") + fx("fade") };
    case "wipe": return { preset: 22, sub: 4, xml: set + fx("wipe(up)") };
    case "float": return { preset: 42, sub: 0, xml: set + fx("fade") + prop("ppt_x", "#ppt_x", "#ppt_x") + prop("ppt_y", "#ppt_y+.1", "#ppt_y") };
    case "split": return { preset: 16, sub: 21, xml: set + fx("barn(inVertical)") };
  }
}

/** The slide's animations as PresentationML timing. `spids` maps element ids to shape ids in the slide XML. */
export function timingXml(slide: Slide, spids: Map<string, number>): string {
  const els = slide.els.filter((e) => e.anim && spids.has(e.id)).sort((a, b) => a.anim!.order - b.anim!.order);
  if (!els.length) return "";
  const ids: Ids = { n: 2 };
  // Click groups, each made of "after previous" chains of effects that start together.
  const groups: El[][][] = [];
  for (const e of els) {
    const tr = e.anim!.trigger;
    if (tr === "click" || !groups.length) groups.push([[e]]);
    else if (tr === "with") groups[groups.length - 1][groups[groups.length - 1].length - 1].push(e);
    else groups[groups.length - 1].push([e]);
  }
  const startsOnClick = els[0].anim!.trigger === "click";
  let body = "";
  groups.forEach((group, gi) => {
    const outerId = ++ids.n;
    const auto = gi === 0 && !startsOnClick;
    let inner = "";
    let at = 0;
    for (const chain of group) {
      const chainId = ++ids.n;
      let effects = "";
      let end = 0;
      for (const e of chain) {
        const a = e.anim!;
        const node = a.trigger === "click" && !auto ? "clickEffect" : a.trigger === "after" ? "afterEffect" : "withEffect";
        const effId = ++ids.n;
        const b = behaviours(a, spids.get(e.id)!, ids);
        effects += `<p:par><p:cTn id="${effId}" presetID="${b.preset}" presetClass="entr" presetSubtype="${b.sub}" fill="hold" grpId="0" nodeType="${node}"><p:stCondLst><p:cond delay="${a.delay}"/></p:stCondLst><p:childTnLst>${b.xml}</p:childTnLst></p:cTn></p:par>`;
        end = Math.max(end, a.delay + (a.effect === "appear" ? 1 : a.dur));
      }
      inner += `<p:par><p:cTn id="${chainId}" fill="hold"><p:stCondLst><p:cond delay="${at}"/></p:stCondLst><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par>`;
      at += end;
    }
    const cond = auto ? '<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' : '<p:cond delay="indefinite"/>';
    body += `<p:par><p:cTn id="${outerId}" fill="hold"><p:stCondLst>${cond}</p:stCondLst><p:childTnLst>${inner}</p:childTnLst></p:cTn></p:par>`;
  });
  const bld = [...new Set(els.map((e) => spids.get(e.id)!))].map((id) => `<p:bldP spid="${id}" grpId="0"${els.find((e) => spids.get(e.id) === id)!.type === "text" ? ' animBg="1"' : ""}/>`).join("");
  return (
    '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>' +
    `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${body}</p:childTnLst></p:cTn>` +
    '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
    '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>' +
    `</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>${bld}</p:bldLst></p:timing>`
  );
}

/** Finishes pictures that PptxGenJS can't fully describe: cropping, rounded corners and borders. */
function finishPictures(xml: string, slide: Slide, pres: Presentation): string {
  return xml.replace(/<p:pic>[\s\S]*?<\/p:pic>/g, (pic) => {
    const m = /name="asd:([^"]+)"/.exec(pic);
    const el = m && slide.els.find((e) => e.id === m[1]);
    if (!el || el.type !== "image") return pic;
    let out = pic;
    if (el.crop && el.crop.some((v) => v > 0)) {
      const [l, t, r, b] = el.crop.map((v) => Math.round(v * 100000));
      out = out.replace("<a:stretch>", `<a:srcRect l="${l}" t="${t}" r="${r}" b="${b}"/><a:stretch>`);
    }
    if (el.mask === "roundRect") out = out.replace(/<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom>/, '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 12000"/></a:avLst></a:prstGeom>');
    if (el.line) {
      const ln = `<a:ln w="${Math.round(el.line.width * 12700)}"><a:solidFill><a:srgbClr val="${hex(resolveColor(el.line.color, pres.theme))}"/></a:solidFill></a:ln>`;
      out = out.replace(/(<a:prstGeom prst="\w+">[\s\S]*?<\/a:prstGeom>)/, `$1${ln}`);
    }
    return out;
  });
}

/** Strips picture data out of the model kept in the file: pictures are read back from the slides. */
function metaModel(pres: Presentation) {
  const p = clone(pres);
  for (const s of p.slides) {
    for (const e of s.els) if (e.type === "image") e.src = "pptx:";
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
        case "image": addImage(ps, el); break;
        case "table": addTable(ps, el, pres); break;
        case "chart": addChart(ps, pptx, el, slide, pres); break;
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
    xml = finishPictures(xml, slide, pres);
    const spids = new Map<string, number>();
    for (const m of xml.matchAll(/<p:cNvPr id="(\d+)" name="asd:([^"]+)"/g)) spids.set(m[2], +m[1]);
    const extra = transitionXml(slide.transition) + timingXml(slide, spids);
    if (extra) xml = xml.replace("</p:sld>", `${extra}</p:sld>`);
    zip.file(path, xml);
    hashes.push(fingerprint(xml));
  }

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
