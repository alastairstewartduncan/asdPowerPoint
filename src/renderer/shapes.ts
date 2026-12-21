// Shape outlines as SVG paths. The names match PowerPoint's preset shapes so they save as real shapes.
import type { Geometry, ShapeEl, ShapeKind } from "./model";

export interface ShapeInfo {
  kind: ShapeKind;
  label: string;
  group: "Lines" | "Rectangles" | "Basic Shapes" | "Block Arrows" | "Stars and Callouts";
}

export const SHAPES: ShapeInfo[] = [
  { kind: "line", label: "Line", group: "Lines" },
  { kind: "arrow", label: "Arrow", group: "Lines" },
  { kind: "rect", label: "Rectangle", group: "Rectangles" },
  { kind: "roundRect", label: "Rounded rectangle", group: "Rectangles" },
  { kind: "snip1Rect", label: "Snipped rectangle", group: "Rectangles" },
  { kind: "round2SameRect", label: "Round top rectangle", group: "Rectangles" },
  { kind: "frame", label: "Frame", group: "Rectangles" },
  { kind: "ellipse", label: "Oval", group: "Basic Shapes" },
  { kind: "triangle", label: "Triangle", group: "Basic Shapes" },
  { kind: "rtTriangle", label: "Right triangle", group: "Basic Shapes" },
  { kind: "diamond", label: "Diamond", group: "Basic Shapes" },
  { kind: "parallelogram", label: "Parallelogram", group: "Basic Shapes" },
  { kind: "trapezoid", label: "Trapezoid", group: "Basic Shapes" },
  { kind: "pentagon", label: "Pentagon", group: "Basic Shapes" },
  { kind: "hexagon", label: "Hexagon", group: "Basic Shapes" },
  { kind: "octagon", label: "Octagon", group: "Basic Shapes" },
  { kind: "donut", label: "Donut", group: "Basic Shapes" },
  { kind: "plus", label: "Plus", group: "Basic Shapes" },
  { kind: "heart", label: "Heart", group: "Basic Shapes" },
  { kind: "lightningBolt", label: "Lightning bolt", group: "Basic Shapes" },
  { kind: "moon", label: "Moon", group: "Basic Shapes" },
  { kind: "cloud", label: "Cloud", group: "Basic Shapes" },
  { kind: "can", label: "Cylinder", group: "Basic Shapes" },
  { kind: "cube", label: "Cube", group: "Basic Shapes" },
  { kind: "flowChartDecision", label: "Decision", group: "Basic Shapes" },
  { kind: "rightArrow", label: "Right arrow", group: "Block Arrows" },
  { kind: "leftArrow", label: "Left arrow", group: "Block Arrows" },
  { kind: "upArrow", label: "Up arrow", group: "Block Arrows" },
  { kind: "downArrow", label: "Down arrow", group: "Block Arrows" },
  { kind: "leftRightArrow", label: "Left-right arrow", group: "Block Arrows" },
  { kind: "chevron", label: "Chevron", group: "Block Arrows" },
  { kind: "homePlate", label: "Pentagon arrow", group: "Block Arrows" },
  { kind: "star4", label: "4-point star", group: "Stars and Callouts" },
  { kind: "star5", label: "5-point star", group: "Stars and Callouts" },
  { kind: "star6", label: "6-point star", group: "Stars and Callouts" },
  { kind: "wedgeRectCallout", label: "Speech bubble", group: "Stars and Callouts" },
  { kind: "wedgeEllipseCallout", label: "Oval speech bubble", group: "Stars and Callouts" },
];

const f = (n: number) => +n.toFixed(2);

function poly(pts: [number, number][]): string {
  return pts.map(([x, y], i) => `${i ? "L" : "M"}${f(x)} ${f(y)}`).join(" ") + " Z";
}

function star(n: number, w: number, h: number, inner: number): string {
  const pts: [number, number][] = [];
  for (let i = 0; i < n * 2; i++) {
    const a = -Math.PI / 2 + (i * Math.PI) / n;
    const r = i % 2 ? inner : 1;
    pts.push([w / 2 + (Math.cos(a) * r * w) / 2, h / 2 + (Math.sin(a) * r * h) / 2]);
  }
  return poly(pts);
}

function regular(n: number, w: number, h: number, rot = -Math.PI / 2): [number, number][] {
  const pts: [number, number][] = [];
  for (let i = 0; i < n; i++) {
    const a = rot + (i * 2 * Math.PI) / n;
    pts.push([w / 2 + (Math.cos(a) * w) / 2, h / 2 + (Math.sin(a) * h) / 2]);
  }
  return pts;
}

function ellipsePath(cx: number, cy: number, rx: number, ry: number): string {
  return `M${f(cx - rx)} ${f(cy)} A${f(rx)} ${f(ry)} 0 1 0 ${f(cx + rx)} ${f(cy)} A${f(rx)} ${f(ry)} 0 1 0 ${f(cx - rx)} ${f(cy)} Z`;
}

function roundRect(w: number, h: number, r: number, corners = [1, 1, 1, 1]): string {
  const [tl, tr, br, bl] = corners.map((c) => c * r);
  return `M${f(tl)} 0 H${f(w - tr)} ${tr ? `A${f(tr)} ${f(tr)} 0 0 1 ${f(w)} ${f(tr)}` : ""} V${f(h - br)} ${br ? `A${f(br)} ${f(br)} 0 0 1 ${f(w - br)} ${f(h)}` : ""} H${f(bl)} ${bl ? `A${f(bl)} ${f(bl)} 0 0 1 0 ${f(h - bl)}` : ""} V${f(tl)} ${tl ? `A${f(tl)} ${f(tl)} 0 0 1 ${f(tl)} 0` : ""} Z`;
}

/** The outline of a shape filling a w × h box. Lines are handled separately. */
export function shapePath(kind: ShapeKind, w: number, h: number, radius?: number): string {
  const m = Math.min(w, h);
  switch (kind) {
    case "rect": return poly([[0, 0], [w, 0], [w, h], [0, h]]);
    case "roundRect": return roundRect(w, h, m * Math.min(0.5, radius ?? 0.16667));
    case "round2SameRect": return roundRect(w, h, m * 0.16667, [1, 1, 0, 0]);
    case "snip1Rect": { const s = m * 0.16667; return poly([[0, 0], [w - s, 0], [w, s], [w, h], [0, h]]); }
    case "frame": { const t = m * 0.125; return poly([[0, 0], [w, 0], [w, h], [0, h]]) + " " + poly([[t, t], [t, h - t], [w - t, h - t], [w - t, t]]); }
    case "ellipse": return ellipsePath(w / 2, h / 2, w / 2, h / 2);
    case "triangle": return poly([[w / 2, 0], [w, h], [0, h]]);
    case "rtTriangle": return poly([[0, 0], [w, h], [0, h]]);
    case "diamond":
    case "flowChartDecision": return poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]);
    case "parallelogram": { const s = m * 0.25; return poly([[s, 0], [w, 0], [w - s, h], [0, h]]); }
    case "trapezoid": { const s = m * 0.25; return poly([[s, 0], [w - s, 0], [w, h], [0, h]]); }
    case "pentagon": return poly(regular(5, w, h).map(([x, y]) => [x, y * 1.05] as [number, number]));
    case "hexagon": { const s = m * 0.25; return poly([[s, 0], [w - s, 0], [w, h / 2], [w - s, h], [s, h], [0, h / 2]]); }
    case "octagon": { const s = m * 0.29; return poly([[s, 0], [w - s, 0], [w, s], [w, h - s], [w - s, h], [s, h], [0, h - s], [0, s]]); }
    case "donut": { const t = m * 0.25; return ellipsePath(w / 2, h / 2, w / 2, h / 2) + " " + ellipsePath(w / 2, h / 2, w / 2 - t, h / 2 - t); }
    case "plus": { const a = w * 0.25, b = h * 0.25; return poly([[a, 0], [w - a, 0], [w - a, b], [w, b], [w, h - b], [w - a, h - b], [w - a, h], [a, h], [a, h - b], [0, h - b], [0, b], [a, b]]); }
    case "heart":
      return `M${f(w / 2)} ${f(h * 0.25)} C${f(w / 2)} ${f(h * 0.05)} ${f(w * 0.1)} ${f(-h * 0.05)} ${f(w * 0.02)} ${f(h * 0.3)} C${f(-w * 0.05)} ${f(h * 0.55)} ${f(w * 0.3)} ${f(h * 0.75)} ${f(w / 2)} ${f(h)} C${f(w * 0.7)} ${f(h * 0.75)} ${f(w * 1.05)} ${f(h * 0.55)} ${f(w * 0.98)} ${f(h * 0.3)} C${f(w * 0.9)} ${f(-h * 0.05)} ${f(w / 2)} ${f(h * 0.05)} ${f(w / 2)} ${f(h * 0.25)} Z`;
    case "lightningBolt":
      return poly([[0.39, 0], [0.62, 0.33], [0.53, 0.37], [0.83, 0.63], [0.74, 0.67], [1, 1], [0.44, 0.73], [0.55, 0.69], [0.2, 0.47], [0.3, 0.42], [0, 0.18]].map(([x, y]) => [x * w, y * h]));
    case "moon":
      return `M${f(w)} 0 A${f(w)} ${f(h / 2)} 0 0 0 ${f(w)} ${f(h)} A${f(w * 0.75)} ${f(h / 2)} 0 0 1 ${f(w)} 0 Z`;
    case "cloud": {
      const c = (cx: number, cy: number, r: number) => ellipsePath(cx * w, cy * h, r * w, r * h);
      return [c(0.3, 0.55, 0.22), c(0.5, 0.35, 0.25), c(0.72, 0.5, 0.24), c(0.5, 0.68, 0.25), c(0.22, 0.38, 0.17)].join(" ");
    }
    case "can": {
      const e = h * 0.12;
      return `M0 ${f(e)} A${f(w / 2)} ${f(e)} 0 0 1 ${f(w)} ${f(e)} V${f(h - e)} A${f(w / 2)} ${f(e)} 0 0 1 0 ${f(h - e)} Z M0 ${f(e)} A${f(w / 2)} ${f(e)} 0 0 0 ${f(w)} ${f(e)}`;
    }
    case "cube": {
      const d = m * 0.25;
      return poly([[0, d], [d, 0], [w, 0], [w, h - d], [w - d, h], [0, h]]) + ` M0 ${f(d)} H${f(w - d)} V${f(h)} M${f(w - d)} ${f(d)} L${f(w)} 0`;
    }
    case "rightArrow": { const hw = Math.min(w * 0.5, h * 0.5), t = h * 0.25; return poly([[0, t], [w - hw, t], [w - hw, 0], [w, h / 2], [w - hw, h], [w - hw, h - t], [0, h - t]]); }
    case "leftArrow": { const hw = Math.min(w * 0.5, h * 0.5), t = h * 0.25; return poly([[w, t], [hw, t], [hw, 0], [0, h / 2], [hw, h], [hw, h - t], [w, h - t]]); }
    case "upArrow": { const hh = Math.min(h * 0.5, w * 0.5), t = w * 0.25; return poly([[t, h], [t, hh], [0, hh], [w / 2, 0], [w, hh], [w - t, hh], [w - t, h]]); }
    case "downArrow": { const hh = Math.min(h * 0.5, w * 0.5), t = w * 0.25; return poly([[t, 0], [w - t, 0], [w - t, h - hh], [w, h - hh], [w / 2, h], [0, h - hh], [t, h - hh]]); }
    case "leftRightArrow": { const hw = Math.min(w * 0.3, h * 0.5), t = h * 0.25; return poly([[0, h / 2], [hw, 0], [hw, t], [w - hw, t], [w - hw, 0], [w, h / 2], [w - hw, h], [w - hw, h - t], [hw, h - t], [hw, h]]); }
    case "chevron": { const s = Math.min(w * 0.5, h * 0.5); return poly([[0, 0], [w - s, 0], [w, h / 2], [w - s, h], [0, h], [s, h / 2]]); }
    case "homePlate": { const s = Math.min(w * 0.5, h * 0.5); return poly([[0, 0], [w - s, 0], [w, h / 2], [w - s, h], [0, h]]); }
    case "star4": return star(4, w, h, 0.38);
    case "star5": return star(5, w, h, 0.4);
    case "star6": return star(6, w, h, 0.55);
    case "wedgeRectCallout":
      return poly([[0, 0], [w, 0], [w, h * 0.8], [w * 0.42, h * 0.8], [w * 0.2, h * 1.05], [w * 0.25, h * 0.8], [0, h * 0.8]]);
    case "wedgeEllipseCallout":
      return `M${f(w * 0.22)} ${f(h * 0.78)} A${f(w / 2)} ${f(h * 0.4)} 0 1 1 ${f(w * 0.38)} ${f(h * 0.82)} L${f(w * 0.15)} ${f(h * 1.05)} Z`;
    default: return poly([[0, 0], [w, 0], [w, h], [0, h]]);
  }
}

/** Stretches a freeform path to a w × h box. Its commands are all absolute, so numbers alternate x and y. */
export function geomPath(g: Geometry, w: number, h: number): string {
  const sx = w / (g.w || 1), sy = h / (g.h || 1);
  let y = false;
  return g.d.replace(/[A-Z]|-?[\d.]+(?:e-?\d+)?/g, (t) => {
    if (/[A-Z]/.test(t)) {
      y = false;
      return t;
    }
    const v = f(+t * (y ? sy : sx));
    y = !y;
    return String(v);
  });
}

/** The outline of a shape object at a given size. */
export function outlineOf(el: ShapeEl, w: number, h: number): string {
  return el.geom ? geomPath(el.geom, w, h) : shapePath(el.shape, w, h, el.radius);
}

/** Where text goes inside a shape (fractions of the box). */
export function textArea(kind: ShapeKind): [number, number, number, number] {
  switch (kind) {
    case "ellipse": case "wedgeEllipseCallout": return [0.15, 0.15, 0.85, 0.85];
    case "triangle": return [0.25, 0.45, 0.75, 1];
    case "diamond": case "flowChartDecision": return [0.25, 0.25, 0.75, 0.75];
    case "wedgeRectCallout": return [0, 0, 1, 0.8];
    case "star5": case "star4": case "star6": return [0.25, 0.3, 0.75, 0.75];
    case "chevron": return [0.25, 0, 0.75, 1];
    case "can": return [0, 0.25, 1, 1];
    case "cube": return [0, 0.25, 0.75, 1];
    default: return [0, 0, 1, 1];
  }
}

/** A small preview of a shape for galleries. */
export function shapeIcon(kind: ShapeKind, size = 22): SVGSVGElement {
  const ns = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(ns, "svg");
  svg.setAttribute("width", String(size));
  svg.setAttribute("height", String(size));
  svg.setAttribute("viewBox", "-2 -2 28 28");
  svg.classList.add("shape-ico");
  if (kind === "line" || kind === "arrow") {
    const l = document.createElementNS(ns, "path");
    l.setAttribute("d", kind === "arrow" ? "M2 22 L20 4 M12 4 H20 V12" : "M2 22 L22 2");
    l.setAttribute("fill", "none");
    l.setAttribute("stroke", "currentColor");
    l.setAttribute("stroke-width", "1.8");
    svg.append(l);
    return svg;
  }
  const p = document.createElementNS(ns, "path");
  p.setAttribute("d", shapePath(kind, 24, 24));
  p.setAttribute("fill", "none");
  p.setAttribute("fill-rule", "evenodd");
  p.setAttribute("stroke", "currentColor");
  p.setAttribute("stroke-width", "1.5");
  svg.append(p);
  return svg;
}
