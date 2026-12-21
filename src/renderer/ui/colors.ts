// Colour pickers with the theme's colours (which follow theme changes) and standard colours.
import { resolveColor, tint, type Color } from "../model";
import { S } from "../state";
import { h, icon, popupMenu } from "./dom";

export const STANDARD = ["#c00000", "#ff0000", "#ffc000", "#ffff00", "#92d050", "#00b050", "#00b0f0", "#0070c0", "#002060", "#7030a0"];

const THEME_SLOTS: Color[] = ["@bg", "@text", "@accent1", "@accent2", "@accent3", "@accent4", "@accent5", "@accent6"];

let recent: string[] = [];

/** Opens a colour menu. `extra` adds items such as "No fill" or "Automatic". */
export function colorMenu(anchor: HTMLElement, onPick: (c: Color | null) => void, extra: { label: string; icon: string; value?: Color | null; run?: () => void }[] = []) {
  const close = () => document.querySelectorAll(".popup").forEach((p) => p.remove());
  const pick = (c: Color | null) => {
    close();
    if (c && c[0] === "#") recent = [c, ...recent.filter((x) => x !== c)].slice(0, 10);
    onPick(c);
  };
  const t = S.pres.theme;
  const sw = (c: Color, title: string) => h("button", { class: "swatch", style: `background:${resolveColor(c, t)}`, title, onclick: () => pick(c) });
  const themeGrid = h("div", { class: "swatches theme-swatches" },
    ...THEME_SLOTS.map((c) => sw(c, c === "@bg" ? "Background" : c === "@text" ? "Text" : `Accent ${c.slice(-1)}`)),
    // Lighter and darker shades of each theme colour, stored as plain colours.
    ...[0.8, 0.6, 0.4, -0.25, -0.5].flatMap((amt) => THEME_SLOTS.map((c) => {
      const hex = tint(resolveColor(c, t), amt);
      return h("button", { class: "swatch", style: `background:${hex}`, title: `${amt > 0 ? "Lighter" : "Darker"} ${Math.round(Math.abs(amt) * 100)}%`, onclick: () => pick(hex) });
    })));
  const std = h("div", { class: "swatches" }, ...STANDARD.map((c) => sw(c, c)));
  const rec = recent.length ? h("div", { class: "swatches" }, ...recent.map((c) => sw(c, c))) : null;
  const custom = h("input", { type: "color", value: "#c43e1c", onchange: (e: Event) => pick((e.target as HTMLInputElement).value) });
  popupMenu(anchor, [
    h("div", { class: "popup-title" }, "Theme colours"), themeGrid,
    h("div", { class: "popup-title" }, "Standard colours"), std,
    ...(rec ? [h("div", { class: "popup-title" }, "Recent colours"), rec] : []),
    "sep",
    ...extra.map((x) => ({ label: x.label, icon: x.icon, run: x.run ?? (() => onPick(x.value ?? null)) })),
    h("label", { class: "popup-item" }, icon("Palette", 16), h("span", { class: "popup-label" }, "More colours…"), custom),
  ], { className: "wide color-popup" });
}
