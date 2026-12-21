// Draws charts as SVG for the slide, thumbnails, slide shows and exports.
import { resolveColor, type ChartEl, type Theme } from "./model";

const NS = "http://www.w3.org/2000/svg";

function el<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number>, text?: string): SVGElementTagNameMap[K] {
  const e = document.createElementNS(NS, tag);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, String(v));
  if (text !== undefined) e.textContent = text;
  return e;
}

export function seriesColor(c: ChartEl, i: number, theme: Theme): string {
  const s = c.series[i];
  if (s?.color) return resolveColor(s.color, theme);
  return theme.colors.accents[i % 6];
}

function niceStep(range: number, ticks = 5): number {
  if (range <= 0) return 1;
  const raw = range / ticks;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const n = raw / mag;
  return (n < 1.5 ? 1 : n < 3 ? 2 : n < 7 ? 5 : 10) * mag;
}

export function fmtNum(v: number): string {
  if (!isFinite(v)) return "";
  if (Math.abs(v) >= 1e6) return `${+(v / 1e6).toFixed(1)}m`;
  if (Math.abs(v) >= 1e4) return `${+(v / 1e3).toFixed(1)}k`;
  return v.toLocaleString("en-GB", { maximumFractionDigits: 2 });
}

export function chartSvg(c: ChartEl, theme: Theme, textColor: string, font: string): SVGSVGElement {
  const W = Math.max(40, c.w), H = Math.max(40, c.h);
  const svg = el("svg", { width: W, height: H, viewBox: `0 0 ${W} ${H}`, class: "chart-svg" });
  svg.style.fontFamily = `"${font}", "Segoe UI", sans-serif`;
  const fs = Math.max(10, Math.min(18, Math.round(Math.min(W, H) / 22)));
  const muted = textColor;
  let top = 8;
  if (c.title) {
    svg.append(el("text", { x: W / 2, y: top + fs * 1.3, "text-anchor": "middle", "font-size": fs * 1.35, fill: textColor, "font-weight": 600 }, c.title));
    top += fs * 2;
  }
  const series = c.series.filter((s) => s.values.length);
  const cats = c.categories;
  let bottom = H - 6;
  let right = W - 8;
  // Legend at the bottom.
  if (c.legend) {
    const names = c.chart === "pie" || c.chart === "doughnut" ? cats : series.map((s) => s.name);
    const items = names.map((n, i) => ({ n, color: c.chart === "pie" || c.chart === "doughnut" ? theme.colors.accents[i % 6] : seriesColor(c, i, theme) }));
    const widths = items.map((it) => it.n.length * fs * 0.55 + fs * 2);
    const total = widths.reduce((a, b) => a + b, 0);
    let x = Math.max(4, (W - total) / 2);
    const y = H - fs * 0.8;
    items.forEach((it, i) => {
      svg.append(el("rect", { x, y: y - fs * 0.7, width: fs * 0.75, height: fs * 0.75, fill: it.color, rx: 1.5 }));
      svg.append(el("text", { x: x + fs, y, "font-size": fs, fill: muted }, it.n));
      x += widths[i];
    });
    bottom = H - fs * 2.2;
  }

  if (c.chart === "pie" || c.chart === "doughnut") {
    const vals = (series[0]?.values ?? []).map((v) => Math.max(0, v || 0));
    const sum = vals.reduce((a, b) => a + b, 0) || 1;
    const cx = W / 2, cy = (top + bottom) / 2;
    const r = Math.max(10, Math.min(W / 2 - 10, (bottom - top) / 2 - 4));
    let a0 = -Math.PI / 2;
    vals.forEach((v, i) => {
      const a1 = a0 + (v / sum) * Math.PI * 2;
      const large = a1 - a0 > Math.PI ? 1 : 0;
      const color = (c.series[0] && c.series[0].color && i === 0 ? resolveColor(c.series[0].color, theme) : null) ?? theme.colors.accents[i % 6];
      const d = vals.length === 1 || v >= sum
        ? `M${cx - r} ${cy} A${r} ${r} 0 1 1 ${cx + r} ${cy} A${r} ${r} 0 1 1 ${cx - r} ${cy} Z`
        : `M${cx} ${cy} L${cx + r * Math.cos(a0)} ${cy + r * Math.sin(a0)} A${r} ${r} 0 ${large} 1 ${cx + r * Math.cos(a1)} ${cy + r * Math.sin(a1)} Z`;
      svg.append(el("path", { d, fill: color, stroke: "#ffffff", "stroke-width": 1.5 }));
      if (c.labels && v > 0) {
        const mid = (a0 + a1) / 2;
        const lr = c.chart === "doughnut" ? r * 0.78 : r * 0.62;
        svg.append(el("text", { x: cx + lr * Math.cos(mid), y: cy + lr * Math.sin(mid) + fs * 0.35, "text-anchor": "middle", "font-size": fs, fill: "#ffffff", "font-weight": 600 }, `${Math.round((v / sum) * 100)}%`));
      }
      a0 = a1;
    });
    if (c.chart === "doughnut") svg.append(el("circle", { cx, cy, r: r * 0.55, fill: "var(--chart-hole, #ffffff)" }));
    return svg;
  }

  // Axes charts.
  const horizontal = c.chart === "bar";
  const stacked = !!c.stacked && (c.chart === "column" || c.chart === "bar" || c.chart === "area");
  let min = 0, max = 0;
  if (stacked) {
    cats.forEach((_, i) => {
      let pos = 0, neg = 0;
      series.forEach((s) => { const v = s.values[i] || 0; if (v >= 0) pos += v; else neg += v; });
      max = Math.max(max, pos);
      min = Math.min(min, neg);
    });
  } else {
    for (const s of series) for (const v of s.values) if (isFinite(v)) { max = Math.max(max, v); min = Math.min(min, v); }
  }
  if (max === min) max = min + 1;
  const step = niceStep(max - min);
  max = Math.ceil(max / step) * step;
  min = Math.floor(min / step) * step;
  const labelW = Math.max(...[min, max].map((v) => fmtNum(v).length)) * fs * 0.6 + 8;
  const catLabelW = horizontal ? Math.min(W * 0.3, Math.max(...cats.map((x) => x.length), 1) * fs * 0.55 + 8) : 0;
  const left = 8 + (horizontal ? catLabelW : labelW);
  const plotBottom = bottom - (horizontal ? fs * 1.6 : fs * 1.8);
  right -= 4;
  const pw = right - left, ph = plotBottom - top - 4;
  const plotTop = top + 4;
  const scale = (v: number) => (horizontal ? left + ((v - min) / (max - min)) * pw : plotBottom - ((v - min) / (max - min)) * ph);

  for (let v = min; v <= max + step / 2; v += step) {
    const p = scale(v);
    if (horizontal) {
      svg.append(el("line", { x1: p, y1: plotTop, x2: p, y2: plotBottom, stroke: muted, "stroke-opacity": 0.18 }));
      svg.append(el("text", { x: p, y: plotBottom + fs * 1.2, "text-anchor": "middle", "font-size": fs * 0.9, fill: muted, "fill-opacity": 0.85 }, fmtNum(v)));
    } else {
      svg.append(el("line", { x1: left, y1: p, x2: right, y2: p, stroke: muted, "stroke-opacity": 0.18 }));
      svg.append(el("text", { x: left - 6, y: p + fs * 0.35, "text-anchor": "end", "font-size": fs * 0.9, fill: muted, "fill-opacity": 0.85 }, fmtNum(v)));
    }
  }
  const n = Math.max(1, cats.length);
  const band = (horizontal ? ph : pw) / n;
  cats.forEach((cat, i) => {
    const mid = (horizontal ? plotTop : left) + band * (i + 0.5);
    if (horizontal) svg.append(el("text", { x: left - 6, y: mid + fs * 0.35, "text-anchor": "end", "font-size": fs * 0.9, fill: muted }, cat));
    else svg.append(el("text", { x: mid, y: plotBottom + fs * 1.25, "text-anchor": "middle", "font-size": fs * 0.9, fill: muted }, cat.length > 14 && n > 6 ? cat.slice(0, 12) + "…" : cat));
  });

  if (c.chart === "column" || c.chart === "bar") {
    const groupW = band * 0.72;
    const barW = stacked ? groupW : groupW / Math.max(1, series.length);
    cats.forEach((_, i) => {
      let pos = 0, neg = 0;
      series.forEach((s, si) => {
        const v = s.values[i] || 0;
        let a: number, b: number;
        if (stacked) {
          if (v >= 0) { a = pos; b = pos + v; pos = b; } else { a = neg; b = neg + v; neg = b; }
        } else { a = 0; b = v; }
        const p1 = scale(Math.max(min, Math.min(a, b))), p2 = scale(Math.max(a, b));
        const off = (horizontal ? plotTop : left) + band * i + (band - groupW) / 2 + (stacked ? 0 : barW * si);
        const color = seriesColor(c, si, theme);
        if (horizontal) svg.append(el("rect", { x: Math.min(p1, p2), y: off, width: Math.max(0.5, Math.abs(p2 - p1)), height: barW * 0.92, fill: color }));
        else svg.append(el("rect", { x: off, y: Math.min(p1, p2), width: barW * 0.92, height: Math.max(0.5, Math.abs(p2 - p1)), fill: color }));
        if (c.labels && v) {
          if (horizontal) svg.append(el("text", { x: Math.max(p1, p2) + 4, y: off + barW * 0.46 + fs * 0.32, "font-size": fs * 0.85, fill: textColor }, fmtNum(v)));
          else svg.append(el("text", { x: off + barW * 0.46, y: Math.min(p1, p2) - 4, "text-anchor": "middle", "font-size": fs * 0.85, fill: textColor }, fmtNum(v)));
        }
      });
    });
  } else {
    // Line and area.
    const base = new Array(cats.length).fill(0);
    series.forEach((s, si) => {
      const color = seriesColor(c, si, theme);
      const pts = cats.map((_, i) => {
        const v = (s.values[i] || 0) + (stacked ? base[i] : 0);
        return [left + band * (i + 0.5), scale(v)] as [number, number];
      });
      if (c.chart === "area") {
        const lower = cats.map((_, i) => [left + band * (i + 0.5), scale(stacked ? base[i] : Math.max(min, 0))] as [number, number]).reverse();
        svg.append(el("path", { d: `M${[...pts, ...lower].map((p) => p.join(" ")).join(" L")} Z`, fill: color, "fill-opacity": 0.7 }));
      } else {
        svg.append(el("path", { d: `M${pts.map((p) => p.join(" ")).join(" L")}`, fill: "none", stroke: color, "stroke-width": Math.max(2, fs / 5), "stroke-linejoin": "round", "stroke-linecap": "round" }));
        for (const [x, y] of pts) svg.append(el("circle", { cx: x, cy: y, r: Math.max(2.5, fs / 4.5), fill: color }));
      }
      if (c.labels) pts.forEach(([x, y], i) => svg.append(el("text", { x, y: y - 7, "text-anchor": "middle", "font-size": fs * 0.85, fill: textColor }, fmtNum(s.values[i] || 0))));
      if (stacked) cats.forEach((_, i) => (base[i] += s.values[i] || 0));
    });
  }
  // Axis line.
  if (horizontal) svg.append(el("line", { x1: scale(Math.max(min, 0)), y1: plotTop, x2: scale(Math.max(min, 0)), y2: plotBottom, stroke: muted, "stroke-opacity": 0.5 }));
  else svg.append(el("line", { x1: left, y1: scale(Math.max(min, 0)), x2: right, y2: scale(Math.max(min, 0)), stroke: muted, "stroke-opacity": 0.5 }));
  return svg;
}
