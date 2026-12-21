// Tests grouping, gradients, video, animations, drawing and zooming in a show, Slide Check and
// the care taken with files from PowerPoint, all in the built app: npm run test:e2e.
import { _electron as electron } from "playwright";
import { mkdirSync, rmSync, readFileSync, writeFileSync, existsSync } from "node:fs";
import path from "node:path";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";

const out = path.resolve("test-output/features");
rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });

const app = await electron.launch({
  args: [".", "--no-sandbox", `--user-data-dir=${path.join(out, "userdata")}`],
  env: { ...process.env, ASD_E2E_DIR: out, ELECTRON_DISABLE_SECURITY_WARNINGS: "1" },
});
const win = await app.firstWindow();
win.setDefaultTimeout(6000);
const errors = [];
win.on("pageerror", (e) => errors.push(String(e)));
win.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
await win.setViewportSize({ width: 1500, height: 950 });
await win.waitForSelector(".slide-frame");
await win.waitForTimeout(800);

const failures = [];
const check = (label, ok, detail = "") => {
  console.log(`${ok ? "PASS" : "FAIL"}  ${label}${detail ? `  (${detail})` : ""}`);
  if (!ok) failures.push(label);
};
const shot = (name) => win.screenshot({ path: path.join(out, `${name}.png`) });
const state = (fn, arg) => win.evaluate(fn, arg);
const pause = (ms = 300) => win.waitForTimeout(ms);
const tab = (id) => win.click(`.rb-tab[data-tab="${id}"]`);
const boxOf = (i) => win.locator(`.canvas-stage .slide-frame .el[data-id="${i}"]`).boundingBox();
const mid = (b) => [b.x + b.width / 2, b.y + b.height / 2];

async function features() {
  // ----- groups -----
  const ids = await state(() => {
    const { S, ops } = window.asd;
    ops.addSlide("blank");
    ops.addEls([ops.makeShape("roundRect", 150, 150, 200, 120), ops.makeShape("ellipse", 420, 170, 160, 160), ops.makeShape("star5", 900, 400, 160, 160)]);
    const [a, b, c] = S.pres.slides[1].els.map((e) => e.id);
    ops.select([a, b]);
    return [a, b, c];
  });
  await pause();
  await win.keyboard.press("Control+g");
  await pause();
  check("Ctrl+G groups", await state(() => { const e = window.asd.S.pres.slides[1].els; return !!e[0].group && e[0].group[0] === e[1].group?.[0] && !e[2].group; }));
  await state(() => window.asd.ops.select([]));
  await pause();
  let [x, y] = mid(await boxOf(ids[0]));
  await win.mouse.click(x, y);
  await pause();
  check("A click selects the whole group", await state(() => window.asd.S.sel.length === 2));
  await shot("group");
  const xs = () => state(() => window.asd.S.pres.slides[1].els.map((e) => e.x));
  const x0 = await xs();
  await win.mouse.move(x, y);
  await win.mouse.down();
  await win.mouse.move(x + 60, y + 90, { steps: 6 });
  await win.mouse.up();
  await pause();
  const x1 = await xs();
  check("Dragging moves the group together", x1[0] > x0[0] + 30 && Math.abs(x1[0] - x0[0] - (x1[1] - x0[1])) < 0.01 && x1[2] === x0[2], `${x0} to ${x1}`);
  const se = await win.locator(".sel-box.multi .h-se").boundingBox();
  const w0 = await state(() => window.asd.S.pres.slides[1].els.map((e) => e.w));
  await win.mouse.move(se.x + 3, se.y + 3);
  await win.mouse.down();
  await win.mouse.move(se.x + 120, se.y + 80, { steps: 6 });
  await win.mouse.up();
  await pause();
  const w1 = await state(() => window.asd.S.pres.slides[1].els.map((e) => e.w));
  check("Its corner resizes everything in it", w1[0] / w0[0] > 1.1 && Math.abs(w1[0] / w0[0] - w1[1] / w0[1]) < 0.02, `${w0} to ${w1}`);
  await win.keyboard.press("Control+Shift+g");
  await pause();
  check("Ctrl+Shift+G ungroups", await state(() => window.asd.S.pres.slides[1].els.every((e) => !e.group)));

  // ----- gradients -----
  await state((c) => window.asd.ops.select([c]), ids[2]);
  await tab("shape");
  await win.locator('.rb-panel.active [data-cmd="shape.fill"]').click();
  await win.locator(".popup-item", { hasText: "Gradient" }).click();
  await win.locator(".grad-swatch").nth(13).click();
  await shot("gradient-dialog");
  await win.locator(".overlay .btn.primary").click();
  await pause();
  check("A gradient fills the shape", await state(() => window.asd.S.pres.slides[1].els[2].fill?.grad?.stops.length === 2) && (await win.locator(".slide-frame linearGradient").count()) === 1);

  // ----- video -----
  await tab("insert");
  const [chooser] = await Promise.all([win.waitForEvent("filechooser"), win.locator('.rb-panel.active [data-cmd="ins.video"]').click()]);
  await chooser.setFiles(path.resolve("test/fixtures/clip.mp4"));
  await win.waitForFunction(() => window.asd.S.pres.slides[1].els.some((e) => e.type === "media"), null, { timeout: 15000 });
  const v = await state(() => { const e = window.asd.S.pres.slides[1].els.find((x) => x.type === "media"); return { id: e.id, r: e.w / e.h, poster: (e.poster ?? "").length, src: e.src.slice(0, 22) }; });
  check("A video goes on the slide with its picture", Math.abs(v.r - 16 / 9) < 0.02 && v.poster > 1000 && v.src === "data:video/mp4;base64,", JSON.stringify(v));
  await state((id) => window.asd.ops.update("Move", (e) => { e.x = 60; e.y = 420; e.w = 400; e.h = 225; }, window.asd.S.pres.slides[1].els.filter((e) => e.id === id)), v.id);
  await tab("media");
  await win.locator('.rb-panel.active [data-cmd="media.autoplay"]').click();
  await pause();
  await shot("video");

  // ----- animations -----
  await state(() => {
    const { S, ops } = window.asd;
    ops.addEls([ops.makeTextBox(700, 60, 460, 200, "One\nTwo\nThree")]);
    const t = S.pres.slides[1].els.at(-1);
    ops.select([t.id]);
    ops.setAnimation("fade");
    ops.updateAnim("x", [t], "anim", { byPara: "click", dur: 100 });
    ops.refit(); // opening a file sizes text boxes to their text too
  });
  await state((c) => window.asd.ops.select([c]), ids[2]);
  await tab("animations");
  await win.locator('.rb-panel.active [data-cmd="anim.emphasis"]').click();
  await win.locator(".popup-item", { hasText: "Grow" }).click();
  await pause(200);
  await win.locator('.rb-panel.active [data-cmd="anim.exit"]').click({ force: true });
  await win.locator(".popup-item", { hasText: "Fade out" }).click();
  await pause(400);
  await win.waitForSelector(".preview-overlay", { state: "detached", timeout: 15000 });
  await state(() => void window.asd.run("anim.pane"));
  await pause();
  check("The pane lists each animation", (await win.locator(".overlay .sel-row").count()) === 3);
  await shot("animation-pane");
  await win.keyboard.press("Escape");
  await pause();

  // ----- the show -----
  await state(() => {
    const { S, ops } = window.asd;
    ops.tx("Link", () => { S.pres.slides[1].els[0].link = "#slide=1"; });
    window.asd.run("show.current");
  });
  await win.waitForSelector(".show-slide");
  await pause(700);
  const look = (id) => state((i) => { const n = document.querySelector(`.show-slide [data-id="${i}"]`); return { vis: n.style.visibility, scale: n.style.scale, paras: [...n.querySelectorAll(".para")].map((p) => p.style.visibility) }; }, id);
  const textId = await state(() => window.asd.S.pres.slides[1].els.at(-1).id);
  check("The video starts by itself", await state(() => { const m = document.querySelector(".show-slide video"); return !m.paused && m.currentTime > 0; }));
  check("Animated text starts hidden", (await look(textId)).vis === "hidden");
  await win.keyboard.press("ArrowRight");
  await pause(400);
  check("A click brings in one paragraph", JSON.stringify((await look(textId)).paras) === '["","hidden","hidden"]', JSON.stringify(await look(textId)));
  await win.keyboard.press("ArrowRight");
  await win.keyboard.press("ArrowRight");
  await pause(400);
  check("Then the others", (await look(textId)).paras.every((p) => p === ""));
  await win.keyboard.press("ArrowRight");
  await pause(1300);
  check("Emphasis makes the star grow, and it stays", (await look(ids[2])).scale === "1.5");
  await win.keyboard.press("ArrowRight");
  await pause(800);
  check("Exit takes it away", (await look(ids[2])).vis === "hidden");
  await win.keyboard.press("ArrowLeft");
  await pause(200);
  check("Going back returns it", (await look(ids[2])).vis === "" && (await look(ids[2])).scale === "1.5");

  // Clicking a video plays or pauses it rather than moving on.
  const vb = await win.locator(".show-slide video").boundingBox();
  const was = await state(() => document.querySelector(".show-slide video").paused);
  await win.mouse.click(...mid(vb));
  await pause(200);
  check("Clicking the video plays or pauses it", (await state(() => document.querySelector(".show-slide video").paused)) !== was && (await look(ids[2])).vis === "");

  // Drawing.
  await win.keyboard.press("Control+p");
  await win.mouse.move(600, 500);
  await win.mouse.down();
  await win.mouse.move(800, 560, { steps: 8 });
  await win.mouse.move(900, 480, { steps: 8 });
  await win.mouse.up();
  await win.keyboard.press("Control+i");
  await win.mouse.move(700, 150);
  await win.mouse.down();
  await win.mouse.move(1000, 160, { steps: 8 });
  await win.mouse.up();
  await pause();
  check("The pen and highlighter draw", (await win.locator(".show-ink path").count()) === 2 && (await win.locator(".show-ink .see-through").count()) === 1);
  await shot("show-ink");
  await win.keyboard.press("Control+e");
  await win.mouse.click(800, 560);
  await pause();
  check("The eraser rubs out a line", (await win.locator(".show-ink path").count()) === 1);
  await win.keyboard.press("Escape");
  check("Esc puts the tool down without ending the show", (await win.locator(".show-slide").count()) === 1);

  // Zoom.
  const stageW = () => state(() => document.querySelector(".show-stage").getBoundingClientRect().width);
  const sw = await stageW();
  await win.keyboard.press("z");
  await win.mouse.click(300, 300);
  await pause();
  check("The magnifier zooms in", (await stageW()) / sw > 2.4);
  await shot("show-zoom");
  await win.keyboard.press("Escape");
  await pause();
  check("Esc zooms back out", Math.abs((await stageW()) / sw - 1) < 0.01);

  // Links on objects.
  const link = await win.locator(`.show-slide [data-id="${ids[0]}"]`).boundingBox();
  await win.mouse.click(...mid(link));
  await pause(500);
  check("Clicking an object with a link follows it", await state(() => document.querySelector(".show-slide").dataset.slide === window.asd.S.pres.slides[0].id));
  await win.keyboard.press("Escape");
  await pause(400);
  check("The show asks about the drawings", (await win.locator(".overlay").innerText()).includes("Keep"));
  await win.locator(".overlay .btn.primary").click();
  await pause();
  check("Kept drawings become shapes", await state(() => window.asd.S.pres.slides[1].els.at(-1).geom?.d.startsWith("M")));
  await state(() => window.asd.ops.goToSlide(1));
  await pause();
  await shot("kept-ink");

  // Presenter view has the same tools.
  await state(() => void window.asd.run("show.presenter"));
  await win.waitForSelector(".pv-player .show-slide");
  await pause(700);
  await win.locator('.pv-btn[title="Pen"]').click();
  await shot("presenter-pen");
  check("Presenter view has a pen and colours", (await win.locator(".pv-bar .ink-color").count()) > 3);
  await win.keyboard.press("Escape");
  await win.keyboard.press("Escape");
  await pause(400);

  // ----- saving and opening again -----
  const before = await state(() => JSON.stringify(window.asd.S.pres.slides));
  await win.keyboard.press("Control+s");
  await pause(1500);
  const file = await state(() => window.asd.S.file.path);
  await state((p) => window.asd.files.openPresentation(p), file);
  await pause(1000);
  const after = await state(() => JSON.stringify(window.asd.S.pres.slides));
  let at = 0;
  while (at < before.length && before[at] === after[at]) at++;
  check("Everything is there after saving and opening", after === before, after === before ? "" : `${before.slice(Math.max(0, at - 80), at + 80)} vs ${after.slice(Math.max(0, at - 80), at + 80)}`);
  await state(() => window.asd.run("file.export.html"));
  await pause(1000);
  const html = path.join(out, "Presentation1.html");
  check("The web page has the video and link", existsSync(html) && /<video[^>]+data-autoplay/.test(readFileSync(html, "utf8")) && readFileSync(html, "utf8").includes('data-link="#slide=1"'));
  return file;
}

async function slideCheck() {
  await state(() => window.asd.files.newPresentation());
  await pause();
  await state(() => {
    const { S, ops } = window.asd;
    const c = document.createElement("canvas");
    c.width = 200; c.height = 100;
    const g = c.getContext("2d");
    g.fillStyle = "#0a7"; g.fillRect(0, 0, 200, 100);
    ops.addSlide("blank");
    const pale = ops.makeTextBox(100, 100, 500, 46, "Pale words on white");
    pale.text.paras[0].runs[0].color = "#eeeeee";
    const tiny = ops.makeTextBox(104, 200, 500, 46, "Very small words");
    tiny.text.paras[0].runs[0].size = 8;
    const off = ops.makeTextBox(1100, 300, 400, 46, "Half way off");
    const pic = ops.makeImage(c.toDataURL(), 200, 100, { x: 200, y: 400, w: 200, h: 100 });
    pic.h = 200;
    const box = ops.makeShape("rect", 700, 420, 160, 60);
    box.text = { paras: [{ runs: [{ text: "Far too many words to fit inside such a small box on the slide, however hard you try to push them in" }] }] };
    ops.addEls([pale, tiny, off, pic, box, ops.makeChart("column", { x: 900, y: 420, w: 300, h: 200 })]);
  });
  await pause();
  await win.keyboard.press("F7");
  await win.waitForSelector(".check-row");
  const text = await win.locator(".check-list").innerText();
  await shot("slide-check");
  for (const [what, re] of [["pale text", /hard to read against/], ["small text", /Text smaller than 12/], ["text off the slide", /off the slide/], ["a stretched picture", /stretched/], ["overflowing text", /runs over/], ["crooked edges", /Left edges/], ["missing alt text", /Chart has no alt text/], ["missing titles", /no title/]]) check(`Slide Check finds ${what}`, re.test(text));
  await win.locator(".overlay .btn.primary", { hasText: "Fix all" }).click();
  await pause(600);
  const left = await win.locator(".check-list").innerText();
  await shot("slide-check-fixed");
  check("Fix all puts right everything it offered to", (await win.locator(".check-row .btn").count()) === 0, left.replace(/\s+/g, " "));
  check("It leaves white text on a dark shape alone", await state(() => !window.asd.S.pres.slides[1].els[4].text.color));
  await win.keyboard.press("Escape");
  await pause();
  await shot("slide-check-after");
  await win.keyboard.press("Control+z");
  await pause();
  check("One undo puts it all back", await state(() => window.asd.S.pres.slides[1].els[0].text.paras[0].runs[0].color === "#eeeeee"));
}

/** A file from another program with a comment, which can't be kept. */
async function foreign() {
  const p = new PptxGenJS();
  p.addSlide().addText("From PowerPoint", { x: 1, y: 1, w: 6, h: 1 });
  const zip = await JSZip.loadAsync(await p.write({ outputType: "nodebuffer" }));
  const plain = path.join(out, "plain.pptx");
  writeFileSync(plain, await zip.generateAsync({ type: "nodebuffer" }));
  const rels = "ppt/slides/_rels/slide1.xml.rels";
  zip.file(rels, (await zip.file(rels).async("string")).replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/></Relationships>'));
  zip.file("ppt/comments/comment1.xml", "<x/>");
  const rich = path.join(out, "rich.pptx");
  writeFileSync(rich, await zip.generateAsync({ type: "nodebuffer" }));
  const bytes = readFileSync(rich);

  await state(() => { window.asd.S.dirty = false; });
  await state((f) => window.asd.files.openPresentation(f), plain);
  await pause(500);
  check("AutoSave leaves another program's file alone until it's saved", await state(() => window.asd.S.settings.autosave && !window.asd.files.canAutosave()));
  check("A file that keeps everything opens without a warning", (await win.locator(".overlay").count()) === 0);
  await win.keyboard.press("Control+s");
  await pause(1200);
  check("After that AutoSave works", await state(() => window.asd.files.canAutosave()));

  await state((f) => window.asd.files.openPresentation(f), rich);
  await win.waitForSelector(".overlay");
  await shot("cant-keep");
  check("Opening says what can't be kept", (await win.locator(".overlay").innerText()).includes("Comments: slide 1"));
  await win.keyboard.press("Escape");
  await pause();
  await win.keyboard.press("Control+s");
  await win.waitForSelector(".overlay");
  await shot("keep-original");
  await win.locator(".overlay .btn.primary").click();
  await pause(1500);
  const saved = await state(() => window.asd.S.file.name);
  check("Save a copy leaves the original as it was", /copy/.test(saved) && readFileSync(rich).equals(bytes), saved);
}

for (const part of [features, slideCheck, foreign]) {
  try {
    await part();
  } catch (e) {
    check(`${part.name} ran to the end`, false, String(e.stack ?? e).slice(0, 700));
    await shot(`stopped-${part.name}`);
    await state(() => { document.querySelectorAll(".overlay").forEach((o) => o.remove()); window.asd.S.dirty = false; });
  }
}
const real = errors.filter((e) => !/Autofill|DevTools|ERR_FILE_NOT_FOUND|net::/.test(e));
check("No errors in the console", real.length === 0, real.slice(0, 3).join(" | "));
await app.close();
console.log(failures.length ? `\n${failures.length} check(s) failed` : "\nAll checks passed");
process.exit(failures.length ? 1 : 0);
