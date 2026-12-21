// Tests the Android app's page in Chromium with real touch events, at phone and tablet size:
// npm run test:mobile. The native plugin is replaced by src/mobile/native-web.ts, where saved
// files arrive as downloads. Set CHROMIUM_PATH to use a browser Playwright didn't install.
import { chromium } from "playwright";
import { createServer } from "node:http";
import { mkdirSync, readFileSync, rmSync } from "node:fs";
import path from "node:path";

const out = path.resolve("test-output/mobile");
rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });

const root = path.resolve("dist/mobile");
const TYPES = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".png": "image/png" };
const server = createServer((req, res) => {
  if (req.url === "/favicon.ico") return res.writeHead(204).end();
  const file = path.join(root, new URL(req.url, "http://x").pathname.replace(/\/$/, "/index.html"));
  try {
    const data = readFileSync(file);
    res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] ?? "application/octet-stream" });
    res.end(data);
  } catch {
    res.writeHead(404).end();
  }
}).listen(0);
const url = `http://localhost:${server.address().port}/`;
const browser = await chromium.launch({ executablePath: process.env.CHROMIUM_PATH || undefined });

const failures = [];
let saved = 0;

async function open(name, viewport) {
  const ctx = await browser.newContext({ viewport, deviceScaleFactor: 2, isMobile: true, hasTouch: true, acceptDownloads: true });
  const page = await ctx.newPage();
  page.setDefaultTimeout(6000);
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  // Only the update check calls out, and a browser page isn't allowed to.
  page.on("console", (m) => m.type() === "error" && !m.text().includes("api.github.com") && errors.push(m.text()));
  await page.goto(url);
  await page.waitForSelector("#quickbar .qb-tools button", { timeout: 15000 });
  const cdp = await ctx.newCDPSession(page);
  const send = (type, pts) => cdp.send("Input.dispatchTouchEvent", { type, touchPoints: pts.map(([x, y], id) => ({ x, y, id })) });
  const t = {
    page,
    errors,
    check(label, ok, detail = "") {
      console.log(`${ok ? "PASS" : "FAIL"}  ${name}: ${label}${detail ? `  (${detail})` : ""}`);
      if (!ok) failures.push(`${name}: ${label}`);
    },
    shot: (n) => page.screenshot({ path: path.join(out, `${name}-${n}.png`) }),
    state: (fn, arg) => page.evaluate(fn, arg),
    pause: (ms = 250) => page.waitForTimeout(ms),
    /** Moves one or two fingers from one place to another. */
    async drag(from, to, steps = 8) {
      await send("touchStart", from);
      for (let i = 1; i <= steps; i++) await send("touchMove", from.map(([x, y], k) => [x + ((to[k][0] - x) * i) / steps, y + ((to[k][1] - y) * i) / steps]));
      await send("touchEnd", []);
      await page.waitForTimeout(200);
    },
    async hold(x, y) {
      await send("touchStart", [[x, y]]);
      await page.waitForTimeout(900);
      await send("touchEnd", []);
      await page.waitForTimeout(200);
    },
    /** Middle of an object on the slide. */
    middle: (i) => page.evaluate((k) => {
      const { S } = window.asd;
      const r = document.querySelector(`.slide-frame .el[data-id="${S.pres.slides[S.cur].els[k].id}"]`).getBoundingClientRect();
      return [r.left + r.width / 2, r.top + r.height / 2];
    }, i),
    async download(action) {
      const [d] = await Promise.all([page.waitForEvent("download", { timeout: 20000 }), action()]);
      const file = path.join(out, `${name}-${++saved}-${d.suggestedFilename()}`);
      await d.saveAs(file);
      return { name: d.suggestedFilename(), file, data: readFileSync(file) };
    },
  };
  return t;
}

const fits = (page) => page.evaluate(() => document.documentElement.scrollWidth <= innerWidth && document.querySelector(".statusbar").getBoundingClientRect().bottom <= innerHeight + 1);

async function editing() {
  const t = await open("phone", { width: 412, height: 860 });
  const { page, check, shot, state, pause } = t;
  await shot("start");
  check("fits the screen", await fits(page));
  check("placeholders say Tap", /Tap to add title/.test(await page.locator(".slide-frame").innerText()));

  // Type a title.
  let [x, y] = await t.middle(0);
  await page.touchscreen.tap(x, y);
  await pause();
  check("tapping an empty title starts typing", await state(() => !!window.asd.S.editing));
  await page.keyboard.type("Quarterly review");
  await shot("typing");
  check("the quick bar has text tools while typing", (await page.locator('#quickbar [data-cmd="fmt.bold"]').count()) === 1);
  await page.locator('#quickbar [title="Done"]').tap();
  await pause();
  check("the title is kept", (await state(() => window.asd.S.pres.slides[0].els[0].text.paras[0].runs[0]?.text)) === "Quarterly review");
  check("the zoom goes back afterwards", await state(() => window.asd.S.zoom === null));

  // Finger drags: an unselected object stays put, a selected one moves, its handle resizes.
  const pos = () => state(() => { const e = window.asd.S.pres.slides[0].els[0]; return [e.x, e.y, e.w, e.h]; });
  await state(() => window.asd.ops.select([]));
  await pause();
  [x, y] = await t.middle(0);
  const p0 = await pos();
  await t.drag([[x, y]], [[x + 30, y + 40]]);
  check("dragging an unselected object doesn't move it", String(await pos()) === String(p0));
  await page.touchscreen.tap(x, y);
  await pause();
  check("a tap selects", await state(() => window.asd.S.sel.length === 1 && !window.asd.S.editing));
  await shot("selected");
  await t.drag([[x, y]], [[x + 30, y + 40]]);
  const p1 = await pos();
  check("dragging the selected object moves it", p1[0] > p0[0] && p1[1] > p0[1], `${p0} to ${p1}`);
  const hd = await page.locator(".handle.h-se").boundingBox();
  // Start just outside the dot, where a finger is likely to land.
  await t.drag([[hd.x + 24, hd.y + 24]], [[hd.x - 40, hd.y + 60]]);
  const p2 = await pos();
  check("dragging the corner resizes it", p2[2] < p1[2] && p2[3] > p1[3], `${p1} to ${p2}`);
  await t.hold(...(await t.middle(0)));
  check("press and hold opens the menu", (await page.locator(".popup.context").count()) === 1);
  await shot("menu");
  await page.touchscreen.tap(390, 100);
  await pause();
  check("tapping elsewhere closes the menu", (await page.locator(".popup").count()) === 0);

  // Slides: new, swipe, strip.
  await state(() => window.asd.ops.select([]));
  await pause();
  await page.locator('#quickbar [data-cmd="slide.new"]').tap();
  await pause();
  check("New slide adds a slide", await state(() => window.asd.S.pres.slides.length === 2 && window.asd.S.cur === 1));
  const fr = await page.locator(".slide-frame").boundingBox();
  const mid = fr.y + fr.height / 2;
  await t.drag([[120, mid]], [[300, mid]]);
  check("swiping right goes to the slide before", await state(() => window.asd.S.cur === 0));
  await t.drag([[300, mid]], [[120, mid]]);
  check("swiping left goes to the next slide", await state(() => window.asd.S.cur === 1));
  await t.drag([[180, mid], [230, mid]], [[80, mid], [330, mid]]);
  const z = await state(() => [window.asd.S.zoom, window.asd.S.cur]);
  check("pinching zooms in", z[0] > 0.5 && z[1] === 1, String(z));
  const before = await state(() => document.querySelector(".canvas-scroll").scrollLeft);
  await t.drag([[300, mid]], [[200, mid]]);
  check("one finger scrolls when zoomed in", (await state(() => document.querySelector(".canvas-scroll").scrollLeft)) > before + 50);
  await shot("zoomed");
  await t.drag([[60, mid], [350, mid]], [[190, mid], [220, mid]]);
  check("pinching back fits the slide", await state(() => window.asd.S.zoom === null));
  await page.locator(".thumb").first().tap();
  await pause();
  check("tapping a thumbnail opens the slide", await state(() => window.asd.S.cur === 0));
  await t.hold(...(await page.locator(".thumb").nth(1).boundingBox().then((b) => [b.x + 40, b.y + 40])));
  check("holding a thumbnail opens its menu", (await page.locator(".popup").innerText()).includes("Move Up"));
  await page.touchscreen.tap(390, 100);
  await pause();

  // Insert by tapping.
  await state(() => window.asd.ops.goToSlide(1));
  await state(() => window.asd.ops.select([]));
  await pause();
  await page.locator('#quickbar [data-cmd="ins.shapes"]').tap();
  await pause();
  await shot("shapes");
  await page.locator(".shape-btn").nth(4).tap();
  await pause();
  await page.touchscreen.tap(200, mid);
  await pause();
  check("tapping the slide adds the shape", await state(() => window.asd.S.pres.slides[1].els.some((e) => e.type === "shape")));

  // The tools sheet.
  await page.locator(".qb-more").tap();
  await pause(400);
  await shot("tools");
  for (const tab of ["insert", "design", "transitions", "animations", "view", "shape"]) {
    await page.locator(`.rb-tab[data-tab="${tab}"]`).tap();
    await pause(100);
    const over = await state(() => { const p = document.querySelector(".rb-panel.active"); return p.scrollWidth - p.clientWidth; });
    check(`the ${tab} tools fit the width`, over <= 1, `${over}px over`);
    await shot(`tools-${tab}`);
  }
  await page.locator('.rb-tab[data-tab="home"]').tap();
  await page.locator("#font-size").tap();
  await pause();
  const list = await page.locator(".combo-list").boundingBox();
  check("the font size list is on screen", list && list.y >= 0 && list.y + list.height <= 860, JSON.stringify(list));
  await page.locator(".combo-item", { hasText: "28" }).tap();
  await page.locator('.rb-sheet-head [title="Close"]').tap();
  await pause(400);

  // Notes, other views and File.
  await page.locator(".notes-input").tap();
  await page.keyboard.type("Say hello");
  await page.locator(".thumb").first().tap();
  await pause(300);
  check("notes are kept", await state(() => window.asd.S.pres.slides[1].notes === "Say hello"));
  for (const v of ["sorter", "outline", "normal"]) {
    await state((id) => window.asd.run(`view.${id}`), v);
    await pause(200);
    if (v !== "normal") await shot(v);
  }
  await page.locator("#file-btn").tap();
  await pause(300);
  await shot("file");
  await page.locator('[data-bs="print"]').tap();
  await pause(300);
  await shot("print");
  await page.locator(".bs-back").tap();
  await state(() => window.asd.run("ai.pane"));
  await pause(200);
  await shot("ai");
  await state(() => window.asd.run("ai.pane"));
  await state(() => void window.asd.run("file.options"));
  await pause(200);
  await shot("options");
  await page.locator(".dlg-x").tap();
  check("no errors", !t.errors.length, t.errors.slice(0, 3).join(" | "));
}

async function filesAndShow() {
  const t = await open("landscape", { width: 890, height: 412 });
  const { page, check, shot, state, pause } = t;
  check("fits the screen", await fits(page));
  await page.locator("#file-btn").tap();
  await page.locator(".tpl-tile").nth(1).tap();
  await pause(500);
  const n = await state(() => window.asd.S.pres.slides.length);
  check("a template opens", n > 2);
  await shot("editor");
  await state(() => {
    const { S, ops } = window.asd;
    const c = document.createElement("canvas");
    c.width = c.height = 60;
    c.getContext("2d").fillStyle = "#0af";
    c.getContext("2d").fillRect(0, 0, 60, 60);
    ops.addSlide("titleOnly");
    ops.addEls([ops.makeChart("bar", { x: 160, y: 180, w: 500, h: 400 }), ops.makeImage(c.toDataURL(), 300, 300, { x: 800, y: 200, w: 300, h: 300 })]);
    S.pres.slides[0].notes = "Welcome everyone & <thank> you";
  });
  await pause();

  const pptx = await t.download(() => state(() => void window.asd.run("file.save")));
  check("saves a .pptx", pptx.name.endsWith(".pptx") && pptx.data.subarray(0, 2).toString() === "PK", `${pptx.name}, ${pptx.data.length} bytes`);
  await pause();
  check("the presentation counts as saved", await state(() => !window.asd.S.dirty && window.asd.S.file.path.startsWith("web:")));
  await state(() => window.asd.files.openPresentation(window.asd.S.file.path));
  await pause(800);
  check("opens it again", (await state(() => window.asd.S.pres.slides.length)) === n + 1);

  const pdf = await t.download(() => state(() => void window.asd.files.exportPdf()));
  const text = pdf.data.toString("latin1");
  check("exports a PDF with a page per slide", pdf.name.endsWith(".pdf") && text.includes(`/Count ${n + 1} `) && text.includes("/MediaBox [0 0 960 540]"), `${pdf.name}, ${pdf.data.length} bytes`);
  const handout = await t.download(() => state(() => void window.asd.files.printPresentation({ pages: "1" }, { layout: "notes", hidden: false, frame: false })));
  check("prints notes pages for a range", handout.data.toString("latin1").includes("/Count 1 "), handout.name);
  await state((i) => window.asd.ops.goToSlide(i), n);
  const png = await t.download(() => state(() => void window.asd.files.exportImages("png", "current")));
  check("saves a slide as a picture", png.data.readUInt32BE(16) === 1920 && png.data.readUInt32BE(20) === 1080, png.name);

  // Slide show with taps and swipes.
  await state(() => { window.asd.S.pres.slides.forEach((s) => { delete s.transition; s.els.forEach((e) => delete e.anim); }); window.asd.run("show.start"); });
  await pause(600);
  await shot("show");
  const at = () => state(() => document.querySelector(".show-slide:last-of-type, .show-stage > :last-child")?.dataset.slide);
  const ids = await state(() => window.asd.S.pres.slides.map((s) => s.id));
  check("the show starts on slide 1", (await at()) === ids[0]);
  await page.touchscreen.tap(700, 200);
  await pause(400);
  check("a tap goes on", (await at()) === ids[1]);
  await t.drag([[600, 200]], [[300, 200]]);
  await pause(300);
  check("a swipe left goes on one slide", (await at()) === ids[2]);
  await t.drag([[300, 200]], [[600, 200]]);
  await pause(300);
  check("a swipe right goes back", (await at()) === ids[1]);
  await t.drag([[400, 300]], [[400, 150]]);
  check("a swipe up shows the buttons", (await at()) === ids[1] && (await state(() => document.getElementById("show-root").classList.contains("pointer-active"))));
  await shot("show-buttons");
  await pause(700); // Chromium ignores a tap that comes straight after a flick
  await page.locator('.show-tb-btn[title^="Laser"]').tap();
  await t.drag([[300, 200]], [[500, 250]]);
  check("a finger moves the laser pointer", (await at()) === ids[1] && (await state(() => document.querySelector(".laser").style.display === "block")));
  await pause(700);
  await page.locator('.show-tb-btn[title^="End"]').tap();
  await pause(300);
  check("the show ends", (await page.locator("#show-root").count()) === 0);
  await state(() => { window.asd.ops.goToSlide(0); window.asd.run("show.presenter"); });
  await pause(600);
  await shot("presenter");
  check("presenter view shows the notes", (await page.locator(".pv-notes").innerText()).includes("Welcome everyone"));
  await page.locator(".pv-btn").last().tap();
  check("no errors", !t.errors.length, t.errors.slice(0, 3).join(" | "));
}

async function tablet() {
  const t = await open("tablet", { width: 1280, height: 800 });
  const { page, check, shot, state, pause } = t;
  check("fits the screen", await fits(page));
  await page.locator("#file-btn").tap();
  await pause(300);
  await shot("file");
  await page.locator(".tpl-tile").nth(2).tap();
  await pause(500);
  await page.locator(".qb-more").tap();
  await pause(400);
  await shot("tools");
  await page.locator('.rb-sheet-head [title="Close"]').tap();
  await state(() => window.asd.run("view.dark"));
  await pause(400);
  await shot("dark");
  check("no errors", !t.errors.length, t.errors.slice(0, 3).join(" | "));
}

async function newTools() {
  const t = await open("tools", { width: 412, height: 860 });
  const { page, check, shot, state, pause } = t;
  await state(() => {
    const { S, ops } = window.asd;
    ops.addSlide("blank");
    ops.addEls([ops.makeShape("rect", 100, 100, 300, 200), ops.makeShape("ellipse", 600, 100, 300, 200)]);
    ops.select(S.pres.slides[1].els.map((e) => e.id));
  });
  await pause();
  await page.locator('#quickbar [data-cmd="arr.group"]').tap();
  await pause();
  check("the quick bar groups", await state(() => window.asd.S.pres.slides[1].els.every((e) => e.group)));
  await shot("group");
  const x0 = await state(() => window.asd.S.pres.slides[1].els.map((e) => e.x));
  const [x, y] = await t.middle(0);
  await t.drag([[x, y]], [[x + 40, y + 30]]);
  const x1 = await state(() => window.asd.S.pres.slides[1].els.map((e) => e.x));
  check("a finger moves the whole group", x1[0] > x0[0] + 20 && Math.abs(x1[0] - x0[0] - x1[1] + x0[1]) < 0.01, `${x0} to ${x1}`);
  const hd = await page.locator(".sel-box.multi .h-se").boundingBox();
  const w0 = await state(() => window.asd.S.pres.slides[1].els[0].w);
  await t.drag([[hd.x + hd.width / 2, hd.y + hd.height / 2]], [[hd.x - 60, hd.y - 30]]);
  check("and resizes it", (await state(() => window.asd.S.pres.slides[1].els[0].w)) < w0 - 20);

  await state(() => window.asd.ops.select([]));
  await page.locator(".qb-more").tap();
  await pause(400);
  await page.locator('.rb-tab[data-tab="insert"]').tap();
  const [chooser] = await Promise.all([page.waitForEvent("filechooser"), page.locator('.rb-panel.active [data-cmd="ins.video"]').tap()]);
  await chooser.setFiles({ name: "beep.wav", mimeType: "audio/wav", buffer: wav() });
  await page.waitForFunction(() => window.asd.S.pres.slides[1].els.length === 3 || document.querySelector(".overlay"));
  check("a sound isn't taken for a video", await page.locator(".overlay").innerText().then((s) => s.includes("can't be played")));
  await page.locator(".dlg-x").tap();
  // Choosing a command closes the tools a moment later; opening them before that would be undone.
  await page.waitForFunction(() => !document.body.classList.contains("sheet-open"));
  await page.locator(".qb-more").tap();
  await pause(400);
  const [again] = await Promise.all([page.waitForEvent("filechooser"), page.locator('.rb-panel.active [data-cmd="ins.audio"]').tap()]);
  await again.setFiles({ name: "beep.wav", mimeType: "audio/wav", buffer: wav() });
  await page.waitForFunction(() => window.asd.S.pres.slides[1].els.some((e) => e.type === "media"));
  await pause();
  check("a sound can be added", (await page.locator('#quickbar [data-cmd="media.autoplay"]').count()) === 1);
  await shot("sound");

  await state(() => { document.querySelectorAll(".rb-sheet-head [title=Close]").forEach((b) => b.click()); void window.asd.run("rev.check"); });
  await page.waitForSelector(".check-list");
  await pause();
  await shot("check");
  const dlg = await state(() => { const l = document.querySelector(".check-list"); return l.scrollWidth - l.clientWidth; });
  check("Slide Check fits the width", dlg <= 1, `${dlg}px over`);
  await page.locator(".dlg-x").tap();

  // Drawing with a finger doesn't change slides.
  await page.setViewportSize({ width: 860, height: 412 });
  await state(() => void window.asd.run("show.current"));
  await page.waitForSelector(".show-slide");
  await pause(500);
  await t.drag([[400, 300]], [[400, 150]]);
  await pause(700);
  await shot("show-buttons");
  const bar = await page.locator(".show-toolbar").evaluate((b) => [...b.querySelectorAll("button")].every((x) => { const r = x.getBoundingClientRect(); return r.left >= 0 && r.right <= innerWidth && r.bottom <= innerHeight; }));
  check("all the show buttons are on screen", bar);
  await page.locator('.show-tb-btn[title^="Pen"]').tap();
  const slide = () => state(() => document.querySelector(".show-slide").dataset.slide);
  const s0 = await slide();
  await t.drag([[250, 100]], [[600, 180]]);
  await pause();
  check("a finger draws with the pen", (await page.locator(".show-ink path").count()) === 1 && (await slide()) === s0);
  await shot("pen");
  await page.setViewportSize({ width: 412, height: 860 });
  await pause();
  await shot("show-upright");
  check("the show buttons fit an upright phone too", await page.locator(".show-toolbar").evaluate((b) => [...b.querySelectorAll("button")].every((x) => { const r = x.getBoundingClientRect(); return r.left >= 0 && r.right <= innerWidth; })));
  await page.keyboard.press("Escape");
  await page.keyboard.press("Escape");
  await page.locator(".overlay .btn", { hasText: "Cancel" }).tap();
  await pause();
  check("drawings can be thrown away", await state(() => window.asd.S.pres.slides[1].els.length === 3));
  check("no errors", !t.errors.length, t.errors.slice(0, 3).join(" | "));
}

/** Half a second of a quiet tone. */
function wav() {
  const n = 4000, b = Buffer.alloc(44 + n);
  b.write("RIFF", 0); b.writeUInt32LE(36 + n, 4); b.write("WAVEfmt ", 8); b.writeUInt32LE(16, 16); b.writeUInt16LE(1, 20); b.writeUInt16LE(1, 22);
  b.writeUInt32LE(8000, 24); b.writeUInt32LE(8000, 28); b.writeUInt16LE(1, 32); b.writeUInt16LE(8, 34); b.write("data", 36); b.writeUInt32LE(n, 40);
  for (let i = 0; i < n; i++) b[44 + i] = 128 + Math.round(20 * Math.sin(i / 3));
  return b;
}

const results = await Promise.allSettled([editing(), filesAndShow(), tablet(), newTools()]);
for (const r of results) if (r.status === "rejected") {
  console.log(`FAIL  ${r.reason?.stack ?? r.reason}`);
  failures.push("stopped early");
}
await browser.close();
server.close();
console.log(failures.length ? `\n${failures.length} check(s) failed` : "\nAll checks passed");
process.exit(failures.length ? 1 : 0);
