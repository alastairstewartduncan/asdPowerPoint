// End-to-end smoke test: launches the built app, types on slides, applies a theme, inserts
// shapes, a table and a chart, adds transitions, saves .pptx/.pdf/.html/.png, re-opens the
// presentation, runs the slide show and presenter view, and takes screenshots.
import { _electron as electron } from "playwright";
import { mkdirSync, statSync, existsSync, rmSync, readFileSync, readdirSync } from "node:fs";
import path from "node:path";

const out = path.resolve("test-output");
rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });
const userData = path.join(out, "userdata");

const app = await electron.launch({
  args: [".", "--no-sandbox", `--user-data-dir=${userData}`],
  env: { ...process.env, ASD_E2E_DIR: out, ELECTRON_DISABLE_SECURITY_WARNINGS: "1" },
});
const win = await app.firstWindow();
const errors = [];
win.on("pageerror", (e) => errors.push(String(e)));
win.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
await win.setViewportSize({ width: 1500, height: 950 });
await win.waitForSelector(".slide-frame");
await win.waitForTimeout(800);
await win.keyboard.press("Escape");

const failures = [];
const check = (label, ok, detail = "") => {
  console.log(`${ok ? "PASS" : "FAIL"}  ${label}${detail ? `  (${detail})` : ""}`);
  if (!ok) failures.push(label);
};
const shot = (name) => win.screenshot({ path: path.join(out, `${name}.png`) });
const fileOk = (name, min) => { const f = path.join(out, name); return existsSync(f) && statSync(f).size > min; };

check("Starts with one title slide", await win.evaluate(() => window.asd.S.pres.slides.length === 1));

// Type a title: click the title placeholder and type.
const title = win.locator(".canvas-stage .slide-frame [data-id]").first();
await title.click();
await win.keyboard.type("Quarterly review");
await win.keyboard.press("Escape");
await win.keyboard.press("Escape");
await win.waitForTimeout(200);
const typed = await win.evaluate(() => JSON.stringify(window.asd.S.pres.slides[0].els.map((e) => e.text?.paras?.map((p) => p.runs.map((r) => r.text).join("")))));
check("Typed into the title placeholder", typed.includes("Quarterly review"), typed);

// New slides with Ctrl+M, then a bulleted body via the model.
await win.keyboard.press("Control+m");
await win.waitForTimeout(200);
const content = await win.evaluate(() => {
  const { S, ops } = window.asd;
  const els = S.pres.slides[S.cur].els;
  const put = (el, lines) => ops.tx("Type", () => { el.text.paras = lines.map((t, i) => ({ ...(el.text.paras[0] ?? {}), runs: [{ text: t }], level: i > 1 ? 1 : 0 })); });
  put(els[0], ["Highlights"]);
  if (els[1]) put(els[1], ["Revenue up 12%", "Two new markets", "Customer churn down"]);
  return { n: S.pres.slides.length, layout: S.pres.slides[S.cur].layout, els: els.length };
});
check("Ctrl+M adds a Title and Content slide", content.n === 2 && content.els >= 2, JSON.stringify(content));

// Shapes, a table and a chart on a third slide.
const inserted = await win.evaluate(() => {
  const { S, ops } = window.asd;
  ops.addSlide("titleOnly");
  ops.addEls([ops.makeShape("roundRect", 120, 220, 300, 160), ops.makeShape("ellipse", 480, 220, 200, 200)]);
  ops.addEls([ops.makeTable(3, 3, { x: 760, y: 220, w: 420 })]);
  ops.addSlide("titleOnly");
  ops.addEls([ops.makeChart("bar", { x: 160, y: 180, w: 960, h: 480 })]);
  return S.pres.slides.map((s) => s.els.map((e) => e.type).join(","));
});
check("Inserted shapes, table and chart", inserted[2].includes("shape") && inserted[2].includes("table") && inserted[3].includes("chart"), JSON.stringify(inserted));
await shot("chart-slide");

// Apply a theme from the Design tab.
await win.click('.rb-tab[data-tab="design"]');
await win.waitForTimeout(200);
await win.click('.theme-tile[data-theme="ocean"]');
await win.waitForTimeout(400);
check("Applied the Ocean theme", await win.evaluate(() => window.asd.S.pres.theme.id === "ocean"));
await shot("design-tab");

// Transition and animation.
await win.evaluate(() => window.asd.ops.goToSlide(2));
await win.click('.rb-tab[data-tab="transitions"]');
await win.waitForTimeout(150);
await win.click('.fx-tile[data-transition="push"]');
await win.waitForTimeout(300);
await win.evaluate(() => { window.asd.ops.select([window.asd.S.pres.slides[2].els.find((e) => e.type === "shape").id]); });
await win.click('.rb-tab[data-tab="animations"]');
await win.waitForTimeout(150);
await win.click('.fx-tile[data-anim="fade"]');
await win.waitForTimeout(300);
const fx = await win.evaluate(() => ({ t: window.asd.S.pres.slides[2].transition?.type, a: window.asd.S.pres.slides[2].els.filter((e) => e.anim).length }));
check("Push transition and Fade animation applied", fx.t === "push" && fx.a === 1, JSON.stringify(fx));
await win.evaluate(() => { window.asd.S.pres.slides[1].notes = "Mention the new markets."; window.asd.ops.goToSlide(1); });
await win.click('.rb-tab[data-tab="home"]');
await win.waitForTimeout(300);
await shot("main");

// Save (Ctrl+S writes into test-output in test mode) and export.
await win.keyboard.press("Control+s");
await win.waitForTimeout(2000);
check("Saved Presentation1.pptx", fileOk("Presentation1.pptx", 10000), existsSync(path.join(out, "Presentation1.pptx")) ? `${statSync(path.join(out, "Presentation1.pptx")).size} bytes` : "missing");

await win.evaluate(() => window.asd.files.exportPdf());
await win.waitForTimeout(3000);
check("Exported PDF", fileOk("Presentation1.pdf", 5000));

await win.evaluate(() => window.asd.run("file.export.html"));
await win.waitForTimeout(1000);
const html = path.join(out, "Presentation1.html");
check("Exported web page", existsSync(html) && /Quarterly review/.test(readFileSync(html, "utf8")));

await win.evaluate(() => window.asd.files.exportImages("png", "current"));
await win.waitForTimeout(3000);
const pngs = readdirSync(out).filter((f) => /^Presentation1.*\.png$/.test(f));
check("Saved a slide as a picture", pngs.length >= 1, pngs.join(", "));

// Re-open and compare.
const before = await win.evaluate(() => JSON.stringify(window.asd.S.pres.slides.map((s) => [s.layout, s.els.length, s.transition?.type ?? "", s.notes ?? ""])));
await win.evaluate(() => window.asd.files.newPresentation());
await win.waitForTimeout(500);
await win.evaluate((p) => window.asd.files.openPresentation(p), path.join(out, "Presentation1.pptx"));
await win.waitForTimeout(1500);
const after = await win.evaluate(() => ({ slides: JSON.stringify(window.asd.S.pres.slides.map((s) => [s.layout, s.els.length, s.transition?.type ?? "", s.notes ?? ""])), theme: window.asd.S.pres.theme.id }));
check("Re-opened presentation matches", after.slides === before && after.theme === "ocean", `${before} vs ${after.slides}`);

// Slide show.
await win.evaluate(() => window.asd.run("show.start"));
await win.waitForSelector("#show-root .show-stage, #show-root", { timeout: 5000 });
await win.waitForTimeout(800);
await shot("slideshow");
await win.keyboard.press("ArrowRight");
await win.waitForTimeout(900);
const showState = await win.evaluate(() => !!document.querySelector("#show-root") && getComputedStyle(document.querySelector("#show-root")).display !== "none");
check("Slide show runs", showState);
await win.keyboard.press("Escape");
await win.waitForTimeout(400);

await win.evaluate(() => window.asd.run("show.presenter"));
await win.waitForTimeout(1000);
await shot("presenter");
check("Presenter view shows notes and next slide", await win.evaluate(() => !!document.querySelector(".pv-player") && !!document.querySelector("[class*='pv-next']")));
await win.keyboard.press("Escape");
await win.waitForTimeout(400);

// Views.
await win.evaluate(() => window.asd.run("view.sorter"));
await win.waitForTimeout(500);
await shot("sorter");
await win.evaluate(() => window.asd.run("view.normal"));
await win.waitForTimeout(300);

// AI pane and backstage.
await win.evaluate(() => window.asd.run("ai.pane"));
await win.waitForTimeout(500);
check("AI pane opens", await win.evaluate(() => document.body.classList.contains("show-ai")));
await shot("ai-pane");
await win.evaluate(() => window.asd.run("ai.pane"));

await win.click(".file-tab");
await win.waitForTimeout(400);
await shot("backstage");
await win.locator(".tpl-tile").nth(2).click();
await win.waitForTimeout(800);
check("Template creates a deck", await win.evaluate(() => window.asd.S.pres.slides.length > 2));
await shot("template");

await win.evaluate(() => { document.body.classList.add("dark"); window.asd.S.settings.darkMode = true; });
await win.waitForTimeout(300);
await shot("dark");

const realErrors = errors.filter((e) => !/Autofill|DevTools|ERR_FILE_NOT_FOUND|net::/.test(e));
check("No errors in the console", realErrors.length === 0, realErrors.slice(0, 3).join(" | "));
await app.close();
console.log(failures.length ? `\n${failures.length} check(s) failed` : "\nAll checks passed");
process.exit(failures.length ? 1 : 0);
