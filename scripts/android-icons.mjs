// Draws the Android launcher icons from one drawing: node scripts/android-icons.mjs
// (only needed when the artwork changes; the pictures are kept in the repository).
import { chromium } from "playwright";
import { mkdirSync } from "node:fs";

const res = "android/app/src/main/res";
const star = (x, y, r) => `<path transform="translate(${x} ${y}) scale(${r})" d="M0-1C.09-.25.25-.09 1 0 .25.09.09.25 0 1-.09.25-.25.09-1 0-.25-.09-.09-.25 0-1Z" fill="#ffc42e"/>`;
// The artwork on Android's 108-unit icon canvas; the middle 66 are always visible.
const art = `
  <g transform="translate(51.5 53) rotate(-8)">
    <rect x="-23" y="-15.5" width="46" height="31" rx="2" fill="#5a1a0a" opacity=".28" transform="translate(.8 1.8)"/>
    <rect x="-23" y="-15.5" width="46" height="31" rx="2" fill="#faf8f7"/>
    <rect x="-19.5" y="-12" width="25" height="4" rx=".8" fill="#a3321a"/>
    ${[-3, 2.6, 8.2].map((y, i) => `<circle cx="-18" cy="${y}" r="1.2" fill="#e8663a"/><rect x="-15.2" y="${y - 1}" width="${[16, 13, 10][i]}" height="2" rx=".7" fill="#f6cdbf"/>`).join("")}
    <circle cx="11.5" cy="1.6" r="8.4" fill="#e8663a"/>
    <path d="M11.5 1.6 5.2-4A8.4 8.4 0 0 0 4.2 5.8Z" fill="#a3321a"/><path d="M11.5 1.6V-6.8A8.4 8.4 0 0 0 5.2-4Z" fill="#ffc42e"/>
  </g>
  <circle cx="70" cy="69.5" r="9.2" fill="#5a1a0a" opacity=".22"/><circle cx="70" cy="68.8" r="9.2" fill="#fff"/><path d="M67 64.2v9.2l7.8-4.6Z" fill="#a3321a"/>
  ${star(72, 33, 6.2)}${star(79.5, 42.5, 2.9)}`;
const bg = `<defs><linearGradient id="g" x2="1" y2="1"><stop stop-color="#e0602f"/><stop offset=".55" stop-color="#c43e1c"/><stop offset="1" stop-color="#982d14"/></linearGradient></defs>`;
const svg = (view, inner) => `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${view}" width="100%" height="100%">${bg}${inner}</svg>`;
const kinds = {
  ic_launcher_foreground: [108, svg("0 0 108 108", art)],
  ic_launcher: [48, svg("18 18 72 72", `<rect x="21" y="21" width="66" height="66" rx="15" fill="url(#g)"/>${art}`)],
  ic_launcher_round: [48, svg("18 18 72 72", `<circle cx="54" cy="54" r="34.5" fill="url(#g)"/>${art}`)],
};

const browser = await chromium.launch({ executablePath: process.env.CHROMIUM_PATH || undefined });
for (const [density, scale] of Object.entries({ mdpi: 1, hdpi: 1.5, xhdpi: 2, xxhdpi: 3, xxxhdpi: 4 })) {
  mkdirSync(`${res}/mipmap-${density}`, { recursive: true });
  for (const [name, [size, content]] of Object.entries(kinds)) {
    const page = await browser.newPage({ viewport: { width: size * scale, height: size * scale } });
    await page.setContent(`<style>*{margin:0}svg{display:block}</style>${content}`);
    await page.screenshot({ path: `${res}/mipmap-${density}/${name}.png`, omitBackground: true });
    await page.close();
  }
}
await browser.close();
