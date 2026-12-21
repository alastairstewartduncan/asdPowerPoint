import { describe, expect, it, beforeAll } from "vitest";
import { DOMParser } from "@xmldom/xmldom";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { writePptx, META_PATH, transitionXml } from "../src/renderer/io/pptx-write";
import { readPptx } from "../src/renderer/io/pptx-read";
import { newSlide } from "../src/renderer/layouts";
import { themeById } from "../src/renderer/themes";
import { animSteps, plainBody, type El, type MediaEl, type Presentation, type ShapeEl, type Slide } from "../src/renderer/model";

beforeAll(() => {
  (globalThis as unknown as { DOMParser: unknown }).DOMParser = DOMParser;
});

const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAFElEQVR4nGP8z8Dwn4GBgYmBgQEAHA4CAWbVfxYAAAAASUVORK5CYII=";

function deck(): Presentation {
  const pres: Presentation = { width: 1280, height: 720, theme: themeById("ember"), slides: [], title: "Test deck" };
  const s1 = newSlide("title", pres);
  (s1.els[0] as { text: unknown }).text = plainBody("Hello world");
  (s1.els[1] as { text: unknown }).text = plainBody("A subtitle");
  s1.transition = { type: "push", dur: 600, dir: "left" };
  const s2 = newSlide("content", pres);
  (s2.els[0] as { text: unknown }).text = plainBody("Agenda");
  (s2.els[1] as { text: unknown }).text = { paras: [{ runs: [{ text: "First", b: true }] }, { runs: [{ text: "Second" }], level: 1 }] };
  s2.els[1].anim = { effect: "fade", trigger: "click", dur: 500, delay: 0, order: 0 };
  s2.els.push({ id: "pic1", type: "image", src: PNG, x: 100, y: 100, w: 200, h: 200, crop: [0.1, 0, 0, 0.1], mask: "ellipse" });
  s2.els.push({ id: "shp1", type: "shape", shape: "star5", x: 800, y: 300, w: 200, h: 200, fill: { color: "@accent2" }, line: null, text: plainBody("Star") });
  s2.els.push({ id: "ln1", type: "shape", shape: "arrow", x: 50, y: 600, w: 300, h: 40 });
  s2.els.push({ id: "tbl1", type: "table", x: 400, y: 400, w: 400, h: 120, colW: [200, 200], header: true, banded: true, color: "@accent1", size: 14,
    rows: [[{ text: "Name" }, { text: "Value" }], [{ text: "A" }, { text: "1" }]] });
  s2.els.push({ id: "ch1", type: "chart", chart: "column", x: 900, y: 50, w: 300, h: 200, categories: ["Q1", "Q2"], series: [{ name: "Sales", values: [3, 5] }], legend: true, labels: false });
  s2.notes = "Speaker notes here";
  s2.hidden = true;
  pres.slides = [s1, s2];
  return pres;
}

describe("pptx", () => {
  it("round-trips its own files exactly", async () => {
    const pres = deck();
    const bytes = await writePptx(pres);
    const { pres: back, imported } = await readPptx(bytes);
    expect(imported).toBe(0);
    expect(back.slides.length).toBe(2);
    expect(back.theme.id).toBe("ember");
    expect(JSON.stringify(back.slides)).toBe(JSON.stringify(pres.slides));
  });

  it("writes transitions, animations, notes and cropping into the XML", async () => {
    const bytes = await writePptx(deck());
    const zip = await JSZip.loadAsync(bytes);
    const s1 = await zip.file("ppt/slides/slide1.xml")!.async("string");
    const s2 = await zip.file("ppt/slides/slide2.xml")!.async("string");
    expect(s1).toContain('<p:push dir="r"/>');
    expect(s2).toContain("<p:timing>");
    expect(s2).toContain('presetID="10"');
    expect(s2).toContain("<a:srcRect");
    expect(s2).toContain('show="0"');
    expect(zip.file(META_PATH)).toBeTruthy();
    const doc = new DOMParser().parseFromString(s2, "application/xml");
    expect(doc.getElementsByTagName("p:sld").length).toBe(1);
  });

  it("reads slide XML when the app's copy is missing", async () => {
    const pres = deck();
    const bytes = await writePptx(pres, { meta: false });
    const { pres: back, imported } = await readPptx(bytes);
    expect(imported).toBe(2);
    const [s1, s2] = back.slides as [Slide, Slide];
    const texts = (s: Slide) => s.els.flatMap((e) => (e.type === "text" || e.type === "shape") && e.text ? [e.text.paras.map((p) => p.runs.map((r) => r.text).join("")).join("|")] : []);
    expect(texts(s1)).toContain("Hello world");
    expect(texts(s2)).toContain("First|Second");
    expect(texts(s2)).toContain("Star");
    expect(s1.transition?.type).toBe("push");
    expect(s1.transition?.dir).toBe("left");
    expect(s2.hidden).toBe(true);
    expect(s2.notes).toBe("Speaker notes here");
    const img = s2.els.find((e) => e.type === "image");
    expect(img && img.type === "image" && img.crop?.[0]).toBeCloseTo(0.1);
    expect(s2.els.some((e) => e.type === "table")).toBe(true);
    const chart = s2.els.find((e) => e.type === "chart");
    expect(chart && chart.type === "chart" && chart.series[0].values).toEqual([3, 5]);
    expect(s2.els.some((e) => e.type === "shape" && e.shape === "arrow")).toBe(true);
    expect(animSteps(s2).length).toBe(2);
    expect(back.theme.colors.accents.length).toBe(6);
  });

  it("opens a deck made by another program", async () => {
    const p = new PptxGenJS();
    const s = p.addSlide();
    s.addText("Plain title", { x: 1, y: 1, w: 8, h: 1, fontSize: 36, bold: true, color: "FF0000" });
    s.addShape(p.ShapeType.ellipse, { x: 2, y: 3, w: 2, h: 1, fill: { color: "00FF00" } });
    const bytes = (await p.write({ outputType: "uint8array" })) as Uint8Array;
    const { pres } = await readPptx(bytes);
    const t = pres.slides[0].els.find((e) => e.type === "text");
    expect(t && t.type === "text" && t.text.paras[0].runs[0]).toMatchObject({ text: "Plain title", size: 36, b: true, color: "#ff0000" });
    expect(pres.slides[0].els.some((e) => e.type === "shape" && e.shape === "ellipse")).toBe(true);
    expect(pres.width).toBe(960);
  });

  it("maps transition directions", () => {
    expect(transitionXml({ type: "wipe", dur: 400, dir: "up" })).toContain('dir="d"');
    expect(transitionXml(undefined)).toBe("");
  });
});

/** A presentation that did not come from this app: plain PptxGenJS output with `inject` added to its only slide. */
async function foreign(inject: string, files: Record<string, string | Uint8Array> = {}, rels = "") {
  const p = new PptxGenJS();
  p.addSlide().addText("Other program", { x: 1, y: 0.2, w: 5, h: 0.5 });
  const zip = await JSZip.loadAsync((await p.write({ outputType: "uint8array" })) as Uint8Array);
  const slide = "ppt/slides/slide1.xml";
  zip.file(slide, (await zip.file(slide)!.async("string")).replace("</p:spTree>", `${inject}</p:spTree>`));
  const relPath = "ppt/slides/_rels/slide1.xml.rels";
  zip.file(relPath, (await zip.file(relPath)!.async("string")).replace("</Relationships>", `${rels}</Relationships>`));
  for (const [name, data] of Object.entries(files)) zip.file(name, data);
  return readPptx(await zip.generateAsync({ type: "uint8array" }));
}

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const nv = (id: number, name = "x") => `<p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`;
const xfrm = (x: number, y: number, w: number, h: number, more = "") => `<a:xfrm${more}><a:off x="${x * 9525}" y="${y * 9525}"/><a:ext cx="${w * 9525}" cy="${h * 9525}"/></a:xfrm>`;
const VIDEO = "data:video/mp4;base64,AAAAIGZ0eXBpc29tAAACAGlzb21pc28yYXZjMW1wNDE=";

/** Saves without this app's own data, then opens the file as if another program had made it. */
async function viaXml(els: El[], slide: Partial<Slide> = {}) {
  const pres: Presentation = { width: 1280, height: 720, theme: themeById("ember"), slides: [{ ...newSlide("blank", { width: 1280, height: 720, theme: themeById("ember"), slides: [] }), els, hideDeco: true, ...slide }, newSlide("title", { width: 1280, height: 720, theme: themeById("ember"), slides: [] })] };
  const bytes = await writePptx(pres, { meta: false });
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file("ppt/slides/slide1.xml")!.async("string");
  const read = await readPptx(bytes);
  return { xml, zip, back: read.pres.slides[0], lost: read.lost, els: read.pres.slides[0].els };
}

const shape = (id: string, x: number, more: Partial<ShapeEl> = {}): ShapeEl => ({ id, type: "shape", shape: "rect", x, y: 100, w: 100, h: 80, fill: { color: "#ff0000" }, line: null, ...more });

describe("what other programs see", () => {
  it("keeps gradients on shapes and backgrounds", async () => {
    const grad = { angle: 90, stops: [{ at: 0, color: "#ff0000" }, { at: 0.4, color: "#00ff00", alpha: 0.5 }, { at: 1, color: "#0000ff" }] };
    const { back, els } = await viaXml([shape("a", 10, { fill: { color: "#ff0000", grad } })], { bg: { color: "#ff0000", grad: { ...grad, radial: true, angle: 0 } } });
    const got = (els[0] as ShapeEl).fill!.grad!;
    expect(got.angle).toBe(90);
    expect(got.stops.map((s) => [s.at, s.color.toLowerCase(), s.alpha ?? 0])).toEqual([[0, "#ff0000", 0], [0.4, "#00ff00", 0.5], [1, "#0000ff", 0]]);
    expect(back.bg?.grad?.radial).toBe(true);
  });

  it("keeps freeform outlines", async () => {
    const d = "M0 0 L100 0 C100 40 50 80 0 80 Z";
    const { els } = await viaXml([shape("a", 10, { geom: { w: 100, h: 80, d } })]);
    const g = (els[0] as ShapeEl).geom!;
    expect(g.d.replace(/[\d. -]+/g, "")).toBe("MLCZ");
    expect(g.w / g.h).toBeCloseTo(100 / 80, 2);
  });

  it("keeps groups inside groups", async () => {
    const { els, xml } = await viaXml([shape("a", 10, { group: ["g1"] }), shape("b", 200, { group: ["g1", "g2"] }), shape("c", 400, { group: ["g1", "g2"] }), shape("d", 700)]);
    expect(xml.match(/<p:grpSp>/g)).toHaveLength(2);
    expect(els.map((e) => e.group?.length ?? 0)).toEqual([1, 2, 2, 0]);
    expect(els[1].group).toEqual(els[2].group);
    expect(els[0].group![0]).toBe(els[1].group![0]);
    expect(els.map((e) => Math.round(e.x))).toEqual([10, 200, 400, 700]);
    const ids = [...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it("keeps videos and how they play", async () => {
    const { els, zip } = await viaXml([{ id: "v", type: "media", media: "video", src: VIDEO, poster: PNG, x: 0, y: 0, w: 320, h: 180, autoplay: true, loop: true, muted: true }]);
    expect(els[0]).toMatchObject({ type: "media", media: "video", src: VIDEO, autoplay: true, loop: true, muted: true });
    expect((els[0] as MediaEl).poster).toBe(PNG);
    expect(await zip.file("[Content_Types].xml")!.async("string")).toContain('Extension="mp4" ContentType="video/mp4"');
  });

  it("keeps entrance, emphasis and exit animations, and text by paragraph", async () => {
    const t = (n: number, trigger: "click" | "after" = "click") => ({ trigger, dur: 500, delay: 0, order: n });
    const { els, lost } = await viaXml([
      shape("a", 10, { anim: { effect: "fade", ...t(1) }, emph: { effect: "spin", ...t(2) }, exit: { effect: "fly-left", ...t(3, "after") } }),
      { id: "b", type: "text", x: 0, y: 300, w: 400, h: 200, text: plainBody("One\nTwo\nThree"), anim: { effect: "wipe", ...t(4), byPara: "click" } },
    ]);
    expect(els[0].anim).toMatchObject({ effect: "fade", trigger: "click", dur: 500 });
    expect(els[0].emph).toMatchObject({ effect: "spin", trigger: "click" });
    expect(els[0].exit).toMatchObject({ effect: "fly-left", trigger: "after" });
    expect(els[1].anim).toMatchObject({ effect: "wipe", byPara: "click" });
    expect(lost).toEqual([]);
  });

  it("writes real Morph, working slide links and undamaged shadows", async () => {
    const { xml, els, back } = await viaXml([shape("a", 10, { shadow: true, link: "#slide=2" }), shape("b", 200, { shadow: true }), shape("c", 400, { link: "https://example.com/" })], { transition: { type: "morph", dur: 1000 } });
    expect(xml).toContain("p159:morph");
    expect(back.transition?.type).toBe("morph");
    expect(els.map((e) => e.link)).toEqual(["#slide=2", undefined, "https://example.com/"]);
    const shadows = [...xml.matchAll(/<a:outerShdw[^>]*>/g)].map((m) => m[0]);
    expect(shadows).toHaveLength(2);
    expect(shadows[0]).toBe(shadows[1]);
  });

  it("round-trips the new objects exactly in its own files", async () => {
    const pres = deck();
    pres.slides[1].els.push(shape("a", 10, { group: ["g"], geom: { w: 10, h: 10, d: "M0 0 L10 10" } }), shape("b", 20, { group: ["g"] }), { id: "v", type: "media", media: "video", src: VIDEO, poster: PNG, x: 0, y: 0, w: 320, h: 180 });
    const { pres: back, imported, lost } = await readPptx(await writePptx(pres));
    expect(imported).toBe(0);
    expect(lost).toEqual([]);
    expect(JSON.stringify(back.slides)).toBe(JSON.stringify(pres.slides));
  });
});

describe("files from PowerPoint", () => {
  it("reads outlines with formulas and arcs", async () => {
    const { pres } = await foreign(`<p:sp>${nv(50)}<p:spPr>${xfrm(100, 100, 200, 200)}<a:custGeom><a:avLst/><a:gdLst><a:gd name="q" fmla="*/ w 1 4"/></a:gdLst><a:pathLst><a:path><a:moveTo><a:pt x="q" y="0"/></a:moveTo><a:lnTo><a:pt x="r" y="vc"/></a:lnTo><a:arcTo wR="wd2" hR="hd2" stAng="0" swAng="5400000"/><a:close/></a:path></a:pathLst></a:custGeom><a:solidFill><a:srgbClr val="112233"/></a:solidFill></p:spPr></p:sp>`);
    const g = (pres.slides[0].els[1] as ShapeEl).geom!;
    expect(g.d).toMatch(/^M250 0 L1000 500 C/);
    expect(g.d).toMatch(/500 1000 Z$/); // a quarter circle from the right to the bottom
  });

  it("places the parts of a turned group where they appear", async () => {
    const { pres } = await foreign(`<p:grpSp><p:nvGrpSpPr><p:cNvPr id="60" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm rot="5400000"><a:off x="952500" y="952500"/><a:ext cx="1905000" cy="952500"/><a:chOff x="0" y="0"/><a:chExt cx="1905000" cy="952500"/></a:xfrm></p:grpSpPr>
      <p:sp>${nv(61)}<p:spPr>${xfrm(0, 0, 100, 100)}<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr></p:sp>
      <p:sp>${nv(62)}<p:spPr>${xfrm(100, 0, 100, 100)}<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr></p:sp></p:grpSp>`);
    const [, a, b] = pres.slides[0].els;
    // Lying across 100–300, turned a quarter to the right: the left part goes to the top.
    expect([a.x, a.y, a.rot].map((v) => Math.round(v!))).toEqual([150, 50, 90]);
    expect([b.x, b.y, b.rot].map((v) => Math.round(v!))).toEqual([150, 150, 90]);
    expect(a.group).toEqual(b.group);
  });

  it("turns SmartArt into shapes and says so", async () => {
    const drawing = `<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${[0, 150].map((x) => `<dsp:sp><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>${xfrm(x, 0, 100, 50)}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="336699"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-GB"/><a:t>Step ${x}</a:t></a:r></a:p></dsp:txBody></dsp:sp>`).join("")}</dsp:spTree></dsp:drawing>`;
    const data = `<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:extLst><a:ext uri="x"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rId91"/></a:ext></dgm:extLst></dgm:dataModel>`;
    const { pres, lost } = await foreign(
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="70" name="SmartArt"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="952500" y="1905000"/><a:ext cx="3810000" cy="952500"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId90" r:lo="rId92" r:qs="rId93" r:cs="rId94"/></a:graphicData></a:graphic></p:graphicFrame>`,
      { "ppt/diagrams/data1.xml": data, "ppt/diagrams/drawing1.xml": drawing },
      `<Relationship Id="rId90" Type="${REL}/diagramData" Target="../diagrams/data1.xml"/><Relationship Id="rId91" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/>`);
    const parts = pres.slides[0].els.slice(1) as ShapeEl[];
    expect(parts.map((e) => [Math.round(e.x), Math.round(e.y)])).toEqual([[100, 200], [250, 200]]);
    expect(parts[1].text!.paras[0].runs[0].text).toBe("Step 150");
    expect(parts[0].group).toEqual(parts[1].group);
    expect(lost.join()).toMatch(/SmartArt.*slide 1/);
  });

  it("says what it can't keep", async () => {
    const { lost } = await foreign(
      `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="cx1"/><mc:Fallback><p:sp>${nv(80)}<p:spPr>${xfrm(0, 0, 10, 10)}</p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>This chart isn't available</a:t></a:r></a:p></p:txBody></p:sp></mc:Fallback></mc:AlternateContent>`,
      { "ppt/vbaProject.bin": "x", "ppt/comments/comment1.xml": "<x/>" },
      `<Relationship Id="rId95" Type="${REL}/comments" Target="../comments/comment1.xml"/>`);
    expect(lost.join()).toMatch(/funnel/);
    expect(lost).toContain("Macros");
    expect(lost).toContain("Comments: slide 1");
  });
});
