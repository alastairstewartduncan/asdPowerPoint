import { describe, expect, it, beforeAll } from "vitest";
import { DOMParser } from "@xmldom/xmldom";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { writePptx, META_PATH, transitionXml } from "../src/renderer/io/pptx-write";
import { readPptx } from "../src/renderer/io/pptx-read";
import { newSlide } from "../src/renderer/layouts";
import { themeById } from "../src/renderer/themes";
import { animSteps, plainBody, type Presentation, type Slide } from "../src/renderer/model";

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
