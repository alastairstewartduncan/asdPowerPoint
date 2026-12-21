// Turns slides and print pages into pictures, and pictures into a PDF. Windows has Electron
// for this; on the phone each page is drawn by the web view itself, through an SVG image.
import slideCss from "../renderer/slide.css?raw";
import appCss from "../renderer/styles.css?raw";

const SVG = "http://www.w3.org/2000/svg";
const XHTML = "http://www.w3.org/1999/xhtml";

/** Draws a self-contained element of a known size onto a canvas. */
async function draw(node: Element, css: string, width: number, height: number, scale: number): Promise<HTMLCanvasElement> {
  const w = Math.round(width * scale), h = Math.round(height * scale);
  const svg = document.createElementNS(SVG, "svg");
  svg.setAttribute("width", String(w));
  svg.setAttribute("height", String(h));
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  const holder = document.createElementNS(SVG, "foreignObject");
  holder.setAttribute("width", String(width));
  holder.setAttribute("height", String(height));
  const body = document.createElementNS(XHTML, "div");
  const style = document.createElementNS(XHTML, "style");
  style.textContent = css;
  body.append(style, document.importNode(node, true));
  holder.append(body);
  svg.append(holder);
  // Characters that XML doesn't allow would stop the whole page from drawing.
  const xml = new XMLSerializer().serializeToString(svg).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, "");
  const img = new Image();
  img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(xml)}`;
  try {
    await img.decode();
  } catch {
    throw new Error("A slide couldn't be turned into a picture.");
  }
  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  const g = canvas.getContext("2d")!;
  g.fillStyle = "#fff";
  g.fillRect(0, 0, w, h);
  g.drawImage(img, 0, 0, w, h);
  return canvas;
}

function toBase64(canvas: HTMLCanvasElement, format: "png" | "jpeg"): string {
  const url = canvas.toDataURL(`image/${format}`, 0.92);
  // Lets go of the memory now; several full-size pages at once are too much for some phones.
  canvas.width = canvas.height = 0;
  return url.slice(url.indexOf(",") + 1);
}

/** A page made by slidePage() in renderer/io/html.ts, as a base64 picture. */
export async function pagePicture(html: string, width: number, height: number, format: "png" | "jpeg"): Promise<string> {
  const doc = new DOMParser().parseFromString(html, "text/html");
  const css = [...doc.querySelectorAll("style")].map((s) => s.textContent ?? "").join("\n");
  return toBase64(await draw(doc.body.firstElementChild!, css, width, height, 1), format);
}

export interface Pdf {
  /** Base64. */
  data: string;
  pages: number;
  landscape: boolean;
}

/** A PDF of the pages laid out in #print-root, one picture per page. Ranges count from 0. */
export async function printRootPdf(ranges: { from: number; to: number }[] = []): Promise<Pdf> {
  const all = [...document.querySelectorAll<HTMLElement>("#print-root .print-page")];
  const nodes = ranges.length ? all.filter((_, i) => ranges.some((r) => i >= r.from && i <= r.to)) : all;
  if (!nodes.length) throw new Error("There are no pages to print. Check the slide numbers, or whether every slide is hidden.");
  const pages: PdfPage[] = [];
  for (const n of nodes) {
    const width = parseFloat(n.style.width), height = parseFloat(n.style.height);
    const canvas = await draw(n, `${slideCss}\n${appCss}`, width, height, 2);
    const w = canvas.width, h = canvas.height;
    pages.push({ width: width * 0.75, height: height * 0.75, w, h, jpeg: atob(toBase64(canvas, "jpeg")) });
  }
  return { data: btoa(buildPdf(pages)), pages: pages.length, landscape: pages[0].width > pages[0].height };
}

export interface PdfPage {
  /** Page size in points. */
  width: number;
  height: number;
  /** Picture size in pixels. */
  w: number;
  h: number;
  /** The JPEG file, one character per byte. */
  jpeg: string;
}

/** A PDF file (one character per byte) with a picture filling each page. */
export function buildPdf(pages: PdfPage[]): string {
  const parts: string[] = ["%PDF-1.4\n%\xe2\xe3\xcf\xd3\n"];
  const offsets: number[] = [];
  let length = parts[0].length;
  const add = (body: string) => {
    offsets.push(length);
    const s = `${offsets.length} 0 obj\n${body}\nendobj\n`;
    parts.push(s);
    length += s.length;
  };
  const n = (v: number) => String(Math.round(v * 100) / 100);
  add("<< /Type /Catalog /Pages 2 0 R >>");
  add(`<< /Type /Pages /Count ${pages.length} /Kids [${pages.map((_, i) => `${3 + i * 3} 0 R`).join(" ")}] >>`);
  pages.forEach((p, i) => {
    const id = 3 + i * 3;
    const content = `q ${n(p.width)} 0 0 ${n(p.height)} 0 0 cm /P Do Q`;
    add(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${n(p.width)} ${n(p.height)}] /Contents ${id + 1} 0 R /Resources << /XObject << /P ${id + 2} 0 R >> >> >>`);
    add(`<< /Length ${content.length} >>\nstream\n${content}\nendstream`);
    add(`<< /Type /XObject /Subtype /Image /Width ${p.w} /Height ${p.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${p.jpeg.length} >>\nstream\n${p.jpeg}\nendstream`);
  });
  const xref = offsets.map((o) => `${String(o).padStart(10, "0")} 00000 n \n`).join("");
  parts.push(`xref\n0 ${offsets.length + 1}\n0000000000 65535 f \n${xref}trailer\n<< /Size ${offsets.length + 1} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`);
  return parts.join("");
}
