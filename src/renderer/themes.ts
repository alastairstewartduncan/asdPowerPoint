// Built-in design themes: colours, fonts and the decorative shapes behind the slides.
import type { Theme } from "./model";

const accents = (...a: string[]) => a as Theme["colors"]["accents"];

export const THEMES: Theme[] = [
  {
    id: "office",
    name: "Office",
    fonts: { heading: "Aptos Display", body: "Aptos" },
    colors: { bg: "#ffffff", bg2: "#ffffff", text: "#262626", title: "#1f1f1f", onAccent: "#ffffff", link: "#0563c1",
      accents: accents("#156082", "#e97132", "#196b24", "#0f9ed5", "#a02b93", "#4ea72e") },
    deco: { title: [], content: [] },
  },
  {
    id: "ember",
    name: "Ember",
    fonts: { heading: "Segoe UI Semibold", body: "Segoe UI" },
    colors: { bg: "#ffffff", bg2: "#c43e1c", text: "#2b2b2b", title: "#9a2f14", onAccent: "#ffffff", link: "#c43e1c",
      accents: accents("#c43e1c", "#f0a30a", "#5b3a29", "#e86e3a", "#7a7a7a", "#2f6f8f") },
    darkTitle: true,
    deco: {
      title: [
        { shape: "ellipse", x: 0.68, y: -0.35, w: 0.55, h: 0.98, color: "#ffffff", alpha: 0.9 },
        { shape: "ellipse", x: 0.78, y: 0.55, w: 0.3, h: 0.53, color: "#f0a30a", alpha: 0.75 },
      ],
      content: [
        { shape: "rect", x: 0, y: 0, w: 0.012, h: 1, color: "@accent1" },
        { shape: "rect", x: 0.93, y: 0.94, w: 0.07, h: 0.06, color: "@accent2" },
      ],
    },
  },
  {
    id: "ocean",
    name: "Ocean",
    fonts: { heading: "Segoe UI Light", body: "Segoe UI" },
    colors: { bg: "#f7fbfe", bg2: "#0b3c5d", text: "#1d2d3a", title: "#0b3c5d", onAccent: "#ffffff", link: "#1170b8",
      accents: accents("#1170b8", "#2bb3c0", "#f2a541", "#0b3c5d", "#7bc67e", "#e4572e") },
    darkTitle: true,
    deco: {
      title: [
        { shape: "rect", x: 0, y: 0.82, w: 1, h: 0.18, color: "#1170b8", alpha: 0.6 },
        { shape: "rect", x: 0, y: 0.9, w: 1, h: 0.1, color: "#2bb3c0", alpha: 0.4 },
      ],
      content: [
        { shape: "rect", x: 0, y: 0.965, w: 1, h: 0.035, color: "@accent1" },
        { shape: "rect", x: 0, y: 0.955, w: 0.35, h: 0.045, color: "@accent2" },
      ],
    },
  },
  {
    id: "forest",
    name: "Forest",
    fonts: { heading: "Georgia", body: "Segoe UI" },
    colors: { bg: "#fbfaf5", bg2: "#1e4d2b", text: "#26302a", title: "#1e4d2b", onAccent: "#ffffff", link: "#2e7d32",
      accents: accents("#2e7d32", "#a5c94a", "#c8963e", "#1e4d2b", "#6d8b74", "#b5523b") },
    darkTitle: true,
    deco: {
      title: [
        { shape: "triangle", x: 0.62, y: 0.38, w: 0.32, h: 0.62, color: "#a5c94a", alpha: 0.35 },
        { shape: "triangle", x: 0.75, y: 0.2, w: 0.3, h: 0.8, color: "#ffffff", alpha: 0.85 },
      ],
      content: [
        { shape: "line", x: 0.07, y: 0.215, w: 0.12, h: 0, color: "@accent2", width: 4 },
      ],
    },
  },
  {
    id: "slate",
    name: "Slate",
    fonts: { heading: "Segoe UI Semibold", body: "Segoe UI" },
    colors: { bg: "#1f2329", bg2: "#14171b", text: "#e6e9ee", title: "#ffffff", onAccent: "#ffffff", link: "#6cb6ff",
      accents: accents("#3d8bfd", "#20c997", "#fd7e14", "#d63384", "#ffc107", "#6f42c1") },
    darkTitle: true,
    deco: {
      title: [
        { shape: "rect", x: 0.1, y: 0.6, w: 0.12, h: 0.012, color: "@accent1" },
        { shape: "ellipse", x: 0.82, y: -0.12, w: 0.3, h: 0.53, color: "#3d8bfd", alpha: 0.82 },
      ],
      content: [
        { shape: "rect", x: 0.07, y: 0.205, w: 0.06, h: 0.008, color: "@accent1" },
      ],
    },
  },
  {
    id: "midnight",
    name: "Midnight",
    fonts: { heading: "Palatino Linotype", body: "Segoe UI" },
    colors: { bg: "#0f1b33", bg2: "#0a1224", text: "#e8ecf5", title: "#f1c96b", onAccent: "#0f1b33", link: "#f1c96b",
      accents: accents("#f1c96b", "#5aa9e6", "#e07a5f", "#81b29a", "#c9a7eb", "#f2cc8f") },
    darkTitle: true,
    deco: {
      title: [
        // A thin gold frame (four slim rectangles) and a rule under the title.
        { shape: "rect", x: 0.04, y: 0.06, w: 0.92, h: 0.003, color: "#f1c96b", alpha: 0.4 },
        { shape: "rect", x: 0.04, y: 0.937, w: 0.92, h: 0.003, color: "#f1c96b", alpha: 0.4 },
        { shape: "rect", x: 0.04, y: 0.06, w: 0.0017, h: 0.88, color: "#f1c96b", alpha: 0.4 },
        { shape: "rect", x: 0.9583, y: 0.06, w: 0.0017, h: 0.88, color: "#f1c96b", alpha: 0.4 },
        { shape: "line", x: 0.3, y: 0.6, w: 0.4, h: 0, color: "#f1c96b", width: 1.5 },
      ],
      content: [
        { shape: "line", x: 0.07, y: 0.22, w: 0.86, h: 0, color: "#f1c96b", width: 1, alpha: 0.5 },
      ],
    },
    titleAlign: "left",
  },
  {
    id: "berry",
    name: "Berry",
    fonts: { heading: "Trebuchet MS", body: "Trebuchet MS" },
    colors: { bg: "#fff8fb", bg2: "#7b1f4f", text: "#3a2230", title: "#7b1f4f", onAccent: "#ffffff", link: "#b8327a",
      accents: accents("#b8327a", "#7b1f4f", "#f28fb5", "#5d4e9c", "#f6a04d", "#2a9d8f") },
    darkTitle: true,
    deco: {
      title: [
        { shape: "ellipse", x: -0.08, y: 0.62, w: 0.28, h: 0.5, color: "#f28fb5", alpha: 0.55 },
        { shape: "ellipse", x: 0.86, y: -0.1, w: 0.22, h: 0.39, color: "#b8327a", alpha: 0.5 },
      ],
      content: [
        { shape: "ellipse", x: 0.93, y: -0.06, w: 0.12, h: 0.21, color: "@accent3", alpha: 0.5 },
      ],
    },
  },
  {
    id: "paper",
    name: "Paper",
    fonts: { heading: "Georgia", body: "Georgia" },
    colors: { bg: "#f8f4ea", bg2: "#f8f4ea", text: "#3b3228", title: "#2b241c", onAccent: "#ffffff", link: "#8a5a2b",
      accents: accents("#8a5a2b", "#c0392b", "#4f6d7a", "#a3a380", "#d6a84f", "#6b4e71") },
    deco: {
      title: [
        { shape: "line", x: 0.2, y: 0.56, w: 0.6, h: 0, color: "#8a5a2b", width: 1 },
        { shape: "line", x: 0.2, y: 0.575, w: 0.6, h: 0, color: "#8a5a2b", width: 0.5 },
      ],
      content: [
        { shape: "line", x: 0.07, y: 0.215, w: 0.86, h: 0, color: "#8a5a2b", width: 0.75 },
      ],
    },
  },
  {
    id: "bold",
    name: "Bold",
    fonts: { heading: "Arial Black", body: "Arial" },
    colors: { bg: "#ffffff", bg2: "#111111", text: "#111111", title: "#111111", onAccent: "#111111", link: "#0057b8",
      accents: accents("#ffd400", "#111111", "#ff5a36", "#0057b8", "#00a878", "#8f8f8f") },
    darkTitle: true,
    caps: true,
    deco: {
      title: [
        { shape: "rect", x: 0, y: 0, w: 0.06, h: 1, color: "#ffd400" },
      ],
      content: [
        { shape: "rect", x: 0, y: 0, w: 1, h: 0.025, color: "#ffd400" },
      ],
    },
    titleAlign: "left",
  },
  {
    id: "mint",
    name: "Mint",
    fonts: { heading: "Century Gothic", body: "Century Gothic" },
    colors: { bg: "#f4fbf8", bg2: "#e0f4ec", text: "#23413a", title: "#11695b", onAccent: "#ffffff", link: "#11695b",
      accents: accents("#11a37f", "#11695b", "#f7b32b", "#5c80bc", "#e86a92", "#7d8491") },
    deco: {
      title: [
        { shape: "roundRect", x: 0.05, y: 0.08, w: 0.9, h: 0.84, color: "#ffffff", alpha: 0.1 },
      ],
      content: [
        { shape: "rect", x: 0.97, y: 0, w: 0.03, h: 1, color: "@accent1", alpha: 0.85 },
      ],
    },
  },
  {
    id: "sunset",
    name: "Sunset",
    fonts: { heading: "Bahnschrift", body: "Segoe UI" },
    colors: { bg: "#fffaf3", bg2: "#2d1e3e", text: "#2d1e3e", title: "#2d1e3e", onAccent: "#ffffff", link: "#e85d3f",
      accents: accents("#e85d3f", "#f7a440", "#7b4b94", "#2d1e3e", "#3fa7a0", "#f2d0a4") },
    darkTitle: true,
    deco: {
      title: [
        { shape: "ellipse", x: 0.6, y: 0.45, w: 0.5, h: 0.89, color: "#e85d3f", alpha: 0.15 },
        { shape: "ellipse", x: 0.7, y: 0.6, w: 0.34, h: 0.6, color: "#f7a440", alpha: 0.15 },
      ],
      content: [
        { shape: "rect", x: 0, y: 0, w: 0.33, h: 0.012, color: "@accent1" },
        { shape: "rect", x: 0.33, y: 0, w: 0.33, h: 0.012, color: "@accent2" },
        { shape: "rect", x: 0.66, y: 0, w: 0.34, h: 0.012, color: "@accent3" },
      ],
    },
  },
  {
    id: "gallery",
    name: "Gallery",
    fonts: { heading: "Segoe UI Light", body: "Segoe UI" },
    colors: { bg: "#ffffff", bg2: "#f2f2f2", text: "#3a3a3a", title: "#111111", onAccent: "#ffffff", link: "#3366cc",
      accents: accents("#3a3a3a", "#c9a227", "#6c8ea0", "#a35d6a", "#7f9c6b", "#9a8873") },
    deco: {
      title: [
        { shape: "rect", x: 0.06, y: 0.1, w: 0.88, h: 0.8, color: "#ffffff" },
      ],
      content: [],
    },
  },
];

// The Mint and Gallery title cards sit on the second background colour.
for (const id of ["mint", "gallery"]) THEMES.find((t) => t.id === id)!.darkTitle = true;

export function themeById(id: string | undefined): Theme {
  return THEMES.find((t) => t.id === id) ?? THEMES[0];
}

/** Colour variants offered for every theme (Design ▸ Variants). */
export const VARIANTS: { name: string; accents: Theme["colors"]["accents"] }[] = [
  { name: "Blue", accents: accents("#156082", "#0f9ed5", "#e97132", "#196b24", "#a02b93", "#4ea72e") },
  { name: "Orange", accents: accents("#c43e1c", "#f0a30a", "#5b3a29", "#e86e3a", "#7a7a7a", "#2f6f8f") },
  { name: "Green", accents: accents("#2e7d32", "#a5c94a", "#c8963e", "#1e4d2b", "#6d8b74", "#b5523b") },
  { name: "Purple", accents: accents("#6f42c1", "#d63384", "#20c997", "#fd7e14", "#3d8bfd", "#ffc107") },
  { name: "Teal", accents: accents("#11a37f", "#11695b", "#f7b32b", "#5c80bc", "#e86a92", "#7d8491") },
  { name: "Grey", accents: accents("#3a3a3a", "#7f7f7f", "#c9a227", "#6c8ea0", "#a35d6a", "#7f9c6b") },
];
