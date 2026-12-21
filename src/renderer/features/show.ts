// Slide shows: full-screen playback with transitions and animations, presenter view (on a second
// screen when there is one), black and white screens, a laser pointer, drawing on slides, zooming in,
// videos and sounds, and rehearsed timings.
import type { InkStroke, ShowMessage } from "../../shared/types";
import { GROW, PT, animSteps, clickSteps, clone, newId, paraGroups, type AnimPlay, type El, type Geometry, type Presentation, type ShapeEl, type Slide, type Transition } from "../model";
import { renderSlide, scaledSlide } from "../render";
import { S } from "../state";
import * as ops from "../ops";
import { h, icon, confirmBox, onPhone, toast } from "../ui/dom";

const reduceMotion = () => window.matchMedia?.("(prefers-reduced-motion: reduce)").matches;

// ---------- player: draws one slide at a time into a box ----------

type ScreenMode = "normal" | "black" | "white";

const part = (node: HTMLElement, id: string) => node.querySelector<HTMLElement>(`[data-id="${id}"]`);

/** A drawn line as a smooth path, measured from (ox, oy). */
function inkPath(pts: [number, number][], ox = 0, oy = 0): string {
  const f = (v: number) => String(+v.toFixed(1));
  const at = (x: number, y: number) => `${f(x - ox)} ${f(y - oy)}`;
  const [first, ...rest] = pts;
  let d = `M${at(...first)}`;
  if (!rest.length) return `${d} L${at(first[0] + 0.1, first[1])}`;
  // Curves through the points in between, so that quick strokes don't look angular.
  for (let i = 0; i < rest.length - 1; i++) d += ` Q${at(...rest[i])} ${at((rest[i][0] + rest[i + 1][0]) / 2, (rest[i][1] + rest[i + 1][1]) / 2)}`;
  return `${d} L${at(...rest[rest.length - 1])}`;
}

export class Player {
  stage: HTMLDivElement;
  cur: HTMLDivElement | null = null;
  slideIndex = -1;
  step = 0;
  private screenEl: HTMLDivElement;
  private laserEl: HTMLDivElement;
  private ro: ResizeObserver;
  private running: Animation[] = [];
  private inkEl: SVGSVGElement;
  /** What has been drawn, by slide index. */
  ink = new Map<number, InkStroke[]>();
  /** How far the show is zoomed in, and the point (as fractions of the slide) in the middle. */
  zoom = { k: 1, x: 0.5, y: 0.5 };

  /** `sound` is off for the presenter's own copy when the audience window plays, and "none" stops videos starting at all. */
  constructor(public host: HTMLElement, public pres: Presentation, private sound: "on" | "muted" | "none" = "on") {
    this.stage = h("div", { class: "show-stage" });
    this.screenEl = h("div", { class: "show-screen" });
    this.laserEl = h("div", { class: "laser" });
    host.append(this.stage, this.screenEl, this.laserEl);
    this.inkEl = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    this.inkEl.setAttribute("class", "show-ink");
    this.inkEl.setAttribute("viewBox", `0 0 ${pres.width} ${pres.height}`);
    this.ro = new ResizeObserver(() => this.fit());
    this.ro.observe(host);
  }

  destroy() {
    this.ro.disconnect();
    this.finishAll();
    this.pauseMedia();
    this.stage.remove();
    this.screenEl.remove();
    this.laserEl.remove();
  }

  get scale() {
    const r = this.host.getBoundingClientRect();
    return Math.min(r.width / this.pres.width, r.height / this.pres.height) || 1;
  }

  fit() {
    const k = this.scale;
    const r = this.host.getBoundingClientRect();
    this.stage.style.width = `${this.pres.width}px`;
    this.stage.style.height = `${this.pres.height}px`;
    const z = k * this.zoom.k;
    // Zoomed in, the chosen point is in the middle, but never so far over that the slide's edge comes away from the side.
    const place = (box: number, size: number, at: number) => (size <= box ? (box - size) / 2 : Math.min(0, Math.max(box - size, box / 2 - at * size)));
    this.stage.style.transform = `translate(${place(r.width, this.pres.width * z, this.zoom.x)}px, ${place(r.height, this.pres.height * z, this.zoom.y)}px) scale(${z})`;
  }

  setZoom(k: number, x: number, y: number) {
    this.zoom = { k, x: Math.max(0, Math.min(1, x)), y: Math.max(0, Math.min(1, y)) };
    this.fit();
  }

  // ----- drawing -----

  drawInk() {
    this.stage.append(this.inkEl);
    this.inkEl.replaceChildren(...(this.ink.get(this.slideIndex) ?? []).map((k) => {
      const p = document.createElementNS("http://www.w3.org/2000/svg", "path");
      p.setAttribute("d", inkPath(k.pts));
      p.setAttribute("stroke", k.color);
      p.setAttribute("stroke-width", String(k.width));
      if (k.see) p.setAttribute("class", "see-through");
      return p;
    }));
  }

  // ----- videos and sounds -----

  private media(node: HTMLElement | null = this.cur) {
    return node ? [...node.querySelectorAll<HTMLMediaElement>(".media-live")] : [];
  }

  pauseMedia(node: HTMLElement | null = this.cur) {
    for (const m of this.media(node)) m.pause();
  }

  /** Starts the videos and sounds that play by themselves, once they are on the slide. */
  private startMedia() {
    if (this.sound === "none") return;
    for (const m of this.media()) {
      if (!m.dataset.autoplay || m.dataset.started || m.closest<HTMLElement>("[data-id]")?.style.visibility === "hidden") continue;
      m.dataset.started = "1";
      void m.play().catch(() => {});
    }
  }

  /** Plays or pauses a video or sound, and says what it did. */
  playMedia(id: string, play?: boolean, time?: number): { play: boolean; time: number } | null {
    const m = this.cur && part(this.cur, id)?.querySelector<HTMLMediaElement>(".media-live");
    if (!m) return null;
    const on = play ?? m.paused;
    if (time !== undefined && Math.abs(m.currentTime - time) > 0.5) m.currentTime = time;
    if (on) void m.play().catch(() => {});
    else m.pause();
    return { play: on, time: m.currentTime };
  }

  private build(slideIndex: number, step: number): HTMLDivElement {
    const slide = this.pres.slides[slideIndex];
    const node = renderSlide(slide, this.pres, { mode: "show", number: slideIndex + 1 });
    node.classList.add("show-slide");
    if (this.sound === "muted") for (const m of this.media(node)) m.muted = true;
    this.settle(node, slide, step);
    return node;
  }

  /** Puts everything where it is once the animations up to a step have played. */
  private settle(node: HTMLElement, slide: Slide, step: number, exits = true) {
    const steps = animSteps(slide);
    const seen = new Set<string>();
    for (const p of steps.flat()) {
      if (seen.has(p.el.id) || p.slot === "emph") continue;
      seen.add(p.el.id);
      const n = part(node, p.el.id);
      if (!n) continue;
      // Objects that come in start hidden.
      n.style.visibility = p.slot === "anim" ? "hidden" : "";
      n.style.scale = "";
      if (p.paras) for (const x of this.paras(n, paraGroups(p.el).flat())) x.style.visibility = "hidden";
    }
    steps.slice(0, step + 1).forEach((group, i) => {
      for (const p of group) {
        const n = part(node, p.el.id);
        if (!n) continue;
        if (p.slot === "anim") {
          n.style.visibility = "";
          if (p.paras) for (const x of this.paras(n, p.paras)) x.style.visibility = "";
        } else if (p.slot === "emph") {
          if (p.a.effect === "grow") n.style.scale = String(GROW);
        } else if (exits || i < step) n.style.visibility = "hidden";
      }
    });
    for (const m of this.media(node)) if (m.closest<HTMLElement>("[data-id]")?.style.visibility === "hidden") m.pause();
  }

  private paras(n: HTMLElement, which: number[]): HTMLElement[] {
    const all = n.querySelectorAll<HTMLElement>(".para");
    return which.map((i) => all[i]).filter(Boolean);
  }

  finishAll() {
    for (const a of this.running) a.finish();
    this.running = [];
  }

  private track(a: Animation) {
    this.running.push(a);
    a.finished.then(() => (this.running = this.running.filter((x) => x !== a))).catch(() => {});
    return a;
  }

  /** Shows a slide at a step. `how` says whether to play the slide's transition, the step's animations, or neither. */
  async go(slideIndex: number, step: number, how: "transition" | "step" | "none" = "none") {
    this.finishAll();
    const slide = this.pres.slides[slideIndex];
    if (!slide) return;
    if (how === "step" && slideIndex === this.slideIndex && step === this.step + 1 && this.cur) {
      this.step = step;
      await this.playStep(this.cur, slide, step);
      return;
    }
    const startStep = how === "transition" ? 0 : step;
    // Step 0 (animations that start with the slide) plays after the transition.
    const next = this.build(slideIndex, how === "transition" ? -1 : startStep);
    const old = this.cur;
    const prevSlide = this.pres.slides[this.slideIndex];
    this.pauseMedia(old);
    this.stage.append(next);
    this.cur = next;
    this.slideIndex = slideIndex;
    this.step = startStep;
    this.zoom = { k: 1, x: 0.5, y: 0.5 };
    this.fit();
    this.drawInk();
    if (how === "transition" && old && slide.transition && slide.transition.type !== "none" && !reduceMotion()) {
      await this.transition(old, next, slide.transition, prevSlide);
    } else if (how === "transition" && !old && slide.transition && slide.transition.type !== "none" && !reduceMotion()) {
      await this.transition(null, next, slide.transition, prevSlide);
    }
    if (old && old !== next) old.remove();
    // Someone may have clicked on already.
    if (this.cur !== next) return;
    if (how === "transition" && this.step === 0) await this.playStep(next, slide, 0);
    else this.startMedia();
  }

  private async transition(old: HTMLDivElement | null, next: HTMLDivElement, t: Transition, prevSlide: Slide | undefined) {
    const d = Math.max(100, t.dur);
    const dir = t.dir ?? "left";
    const off = { left: ["100%", "0"], right: ["-100%", "0"], up: ["0", "100%"], down: ["0", "-100%"] }[dir];
    const away = { left: ["-100%", "0"], right: ["100%", "0"], up: ["0", "-100%"], down: ["0", "100%"] }[dir];
    const ease = "cubic-bezier(.4,0,.2,1)";
    const anims: Animation[] = [];
    const a = (el: Element, k: Keyframe[], o: KeyframeAnimationOptions = {}) => anims.push(this.track(el.animate(k, { duration: d, easing: ease, fill: "both", ...o })));
    switch (t.type) {
      case "fade":
        a(next, [{ opacity: 0 }, { opacity: 1 }]);
        break;
      case "push":
        a(next, [{ transform: `translate(${off[0]}, ${off[1]})` }, { transform: "none" }]);
        if (old) a(old, [{ transform: "none" }, { transform: `translate(${away[0]}, ${away[1]})` }]);
        break;
      case "cover":
        a(next, [{ transform: `translate(${off[0]}, ${off[1]})` }, { transform: "none" }]);
        break;
      case "uncover":
        if (old) {
          this.stage.append(old);
          a(old, [{ transform: "none" }, { transform: `translate(${away[0]}, ${away[1]})` }]);
        }
        break;
      case "wipe": {
        const from = { left: "inset(0 0 0 100%)", right: "inset(0 100% 0 0)", up: "inset(100% 0 0 0)", down: "inset(0 0 100% 0)" }[dir];
        a(next, [{ clipPath: from }, { clipPath: "inset(0 0 0 0)" }]);
        break;
      }
      case "split":
        a(next, [{ clipPath: "inset(0 50% 0 50%)" }, { clipPath: "inset(0 0% 0 0%)" }]);
        break;
      case "zoom":
        a(next, [{ transform: "scale(.25)", opacity: 0 }, { transform: "none", opacity: 1 }]);
        break;
      case "reveal":
        if (old) a(old, [{ opacity: 1 }, { opacity: 0 }], { duration: d / 2 });
        a(next, [{ opacity: 0 }, { opacity: 1 }], { duration: d / 2, delay: d / 2 });
        break;
      case "flip":
        this.stage.style.perspective = "2000px";
        if (old) a(old, [{ transform: "none" }, { transform: "rotateY(-90deg)" }], { duration: d / 2, easing: "ease-in" });
        a(next, [{ transform: "rotateY(90deg)", visibility: "hidden" }, { transform: "rotateY(90deg)", visibility: "visible", offset: 0.5 }, { transform: "none" }], { easing: "ease-out" });
        break;
      case "morph":
        if (old && prevSlide) this.morph(old, next, prevSlide, d, a);
        else a(next, [{ opacity: 0 }, { opacity: 1 }]);
        break;
    }
    await Promise.all(anims.map((x) => x.finished.catch(() => {})));
    for (const x of anims) x.cancel();
    this.stage.style.perspective = "";
  }

  /** Morph: matching objects glide from where they were to where they are; the rest fade. */
  private morph(old: HTMLDivElement, next: HTMLDivElement, prevSlide: Slide, d: number, a: (el: Element, k: Keyframe[], o?: KeyframeAnimationOptions) => void) {
    const slide = this.pres.slides[this.slideIndex];
    const key = (e: El) => e.name ? `n:${e.name}` : e.type === "text" || e.type === "shape" ? `t:${e.type}:${(e.text?.paras ?? []).map((p) => p.runs.map((r) => r.text).join("")).join("\n")}` : e.type === "image" ? `i:${e.src.slice(-64)}` : `x:${e.type}`;
    const before = new Map<string, El>();
    for (const e of prevSlide.els) if (!before.has(key(e))) before.set(key(e), e);
    const used = new Set<El>();
    a(old, [{ opacity: 1 }, { opacity: 0 }]);
    for (const e of slide.els) {
      const node = next.querySelector<HTMLElement>(`[data-id="${e.id}"]`);
      if (!node) continue;
      const o = before.get(key(e)) ?? prevSlide.els.find((p) => p.id === e.id);
      if (o && !used.has(o)) {
        used.add(o);
        const oldNode = old.querySelector<HTMLElement>(`[data-id="${o.id}"]`);
        if (oldNode) oldNode.style.visibility = "hidden";
        const sx = o.w / Math.max(1, e.w), sy = o.h / Math.max(1, e.h);
        const dx = o.x + o.w / 2 - (e.x + e.w / 2), dy = o.y + o.h / 2 - (e.y + e.h / 2);
        const rot = (o.rot ?? 0) - (e.rot ?? 0);
        const base = node.style.transform || "";
        a(node, [{ transform: `translate(${dx}px, ${dy}px) rotate(${rot}deg) scale(${sx}, ${sy}) ${base}` }, { transform: base || "none" }]);
      } else a(node, [{ opacity: 0 }, { opacity: 1 }]);
    }
    next.style.background = "transparent";
    a(next, [{ backgroundColor: getComputedStyle(old).backgroundColor }, { backgroundColor: getComputedStyle(next).backgroundColor || "transparent" }]);
    setTimeout(() => (next.style.background = ""), d);
  }

  private async playStep(node: HTMLDivElement, slide: Slide, step: number) {
    const group = animSteps(slide)[step] ?? [];
    // Everything goes where it ends up, except what is leaving, and the animations play over that.
    this.settle(node, slide, step, false);
    this.startMedia();
    // "After previous" effects wait for the ones before them.
    let at = 0;
    let end = 0;
    const plays: Promise<unknown>[] = [];
    for (const p of group) {
      if (p.a.trigger === "after") at = end;
      const n = part(node, p.el.id);
      if (!n) continue;
      const start = at + p.a.delay;
      end = Math.max(end, start + (p.a.effect === "appear" ? 0 : p.a.dur));
      plays.push(this.animate(n, p, start));
    }
    await Promise.all(plays);
    if (this.cur === node && this.step === step) this.settle(node, slide, step);
    // What has left is hidden now, so its animation no longer has to hold it out of sight.
    for (const a of node.getAnimations({ subtree: true })) if (a.playState === "finished") a.cancel();
  }

  private async animate(n: HTMLElement, p: AnimPlay, delay: number): Promise<void> {
    const { el: e, a: an } = p;
    const dur = reduceMotion() || an.effect === "appear" ? 1 : an.dur;
    const play = (el: Element, frames: Keyframe[], o: KeyframeAnimationOptions) => this.track(el.animate(frames, { duration: dur, delay, ...o })).finished.catch(() => {});
    if (p.slot === "emph") {
      const k = n.style.scale || "1";
      const frames: Record<string, Keyframe[]> = {
        pulse: [{ scale: k }, { scale: String(+k * 1.08), opacity: 0.6 }, { scale: k }],
        spin: [{ rotate: "0deg" }, { rotate: "360deg" }],
        grow: [{ scale: "1" }, { scale: String(GROW) }],
        teeter: [{ rotate: "0deg" }, { rotate: "4deg" }, { rotate: "-4deg" }, { rotate: "4deg" }, { rotate: "-4deg" }, { rotate: "0deg" }],
      };
      await play(n, frames[an.effect] ?? frames.pulse, { easing: "ease-in-out", fill: "backwards" });
      return;
    }
    const H = this.pres.height, W = this.pres.width;
    const base = n.style.transform || "";
    const still = { transform: base || "none" };
    const frames: Keyframe[] = (() => {
      switch (an.effect) {
        case "fly-bottom": return [{ transform: `translateY(${H - e.y + 10}px) ${base}` }, still];
        case "fly-top": return [{ transform: `translateY(${-(e.y + e.h + 10)}px) ${base}` }, still];
        case "fly-left": return [{ transform: `translateX(${-(e.x + e.w + 10)}px) ${base}` }, still];
        case "fly-right": return [{ transform: `translateX(${W - e.x + 10}px) ${base}` }, still];
        case "zoom": return [{ transform: `${base} scale(.1)`, opacity: 0 }, still];
        case "wipe": return [{ clipPath: "inset(100% 0 0 0)" }, { clipPath: "inset(0 0 0 0)" }];
        case "float": return [{ transform: `translateY(40px) ${base}`, opacity: 0 }, still];
        case "split": return [{ clipPath: "inset(0 50% 0 50%)" }, { clipPath: "inset(0 0% 0 0%)" }];
        // The end is left out so that see-through objects fade to their own strength.
        default: return [{ opacity: 0, offset: 0 }];
      }
    })();
    const easing = an.effect.startsWith("fly") ? "cubic-bezier(.2,.7,.3,1)" : "ease-out";
    if (p.slot === "exit") {
      await play(n, frames, { easing, direction: "reverse", fill: "forwards" });
      return;
    }
    if (p.paras) {
      const moves = an.effect.startsWith("fly") || an.effect === "float";
      await Promise.all(this.paras(n, p.paras).map((x) => play(x, moves ? [{ opacity: 0, transform: "translateY(30px)" }, { opacity: 1, transform: "none" }] : frames, { easing, fill: "backwards" })));
      return;
    }
    await play(n, frames, { easing, fill: "backwards" });
  }

  setScreen(mode: ScreenMode) {
    this.screenEl.className = `show-screen ${mode === "normal" ? "" : mode}`;
  }

  /** Laser pointer position as fractions of the slide. */
  pointer(x: number, y: number, visible: boolean) {
    const r = this.stage.getBoundingClientRect();
    const hr = this.host.getBoundingClientRect();
    this.laserEl.style.display = visible ? "block" : "none";
    this.laserEl.style.left = `${r.left - hr.left + x * r.width}px`;
    this.laserEl.style.top = `${r.top - hr.top + y * r.height}px`;
  }

  /** Where a mouse event falls on the slide, as fractions. */
  toSlide(ev: MouseEvent) {
    const r = this.stage.getBoundingClientRect();
    return { x: (ev.clientX - r.left) / r.width, y: (ev.clientY - r.top) / r.height };
  }
}

// ---------- the slide show ----------

interface ShowOpts {
  presenter?: boolean;
  rehearse?: boolean;
}

type Tool = "none" | "laser" | "pen" | "highlighter" | "eraser" | "zoom";

const INK_COLORS = ["#e81224", "#0078d4", "#107c10", "#ffb900", "#000000", "#ffffff"];
const HIGHLIGHTS = ["#ffeb3b", "#8ef58e", "#7fdfff", "#ff9ed1"];

let active: Show | null = null;

export function isShowing() {
  return !!active;
}

class Show {
  root: HTMLDivElement;
  player!: Player;
  order: number[];
  pos = 0;
  ended = false;
  screen: ScreenMode = "normal";
  tool: Tool = "none";
  private colors = { pen: INK_COLORS[0], highlighter: HIGHLIGHTS[0] };
  private colorRows: HTMLElement[] = [];
  private toolButtons: [Tool, HTMLElement][] = [];
  audience = false;
  presenterUi: Presenter | null = null;
  timer: number | undefined;
  typed = "";
  startedAt = Date.now();
  slideStarted = Date.now();
  rehearse: number[] | null = null;
  private offs: (() => void)[] = [];
  private endEl: HTMLDivElement;
  private hint: HTMLDivElement;
  private rehearseEl: HTMLDivElement | null = null;

  constructor(public pres: Presentation, start: number, public opts: ShowOpts) {
    this.order = pres.slides.map((_, i) => i).filter((i) => !pres.slides[i].hidden || i === start);
    this.pos = Math.max(0, this.order.indexOf(start));
    this.root = h("div", { id: "show-root", tabindex: "-1" });
    this.endEl = h("div", { class: "show-end" }, `End of slide show. ${onPhone() ? "Tap" : "Click"} to exit.`);
    this.hint = h("div", { class: "show-toolbar" });
    document.body.append(this.root);
    document.body.classList.add("showing");
    this.root.append(this.endEl, this.hint);
    if (opts.rehearse) {
      this.rehearse = pres.slides.map(() => 0);
      this.rehearseEl = h("div", { class: "rehearse-box" });
      this.root.append(this.rehearseEl);
    }
    this.buildToolbar();
    this.bind();
  }

  async begin() {
    window.api.setFullscreen(true);
    if (this.opts.presenter) {
      this.audience = await window.api.openAudience().catch(() => false);
      this.presenterUi = new Presenter(this);
      this.player = new Player(this.presenterUi.holder, this.pres, this.audience ? "muted" : "on");
      if (this.audience) {
        window.api.sendShow({ type: "load", deck: JSON.stringify(this.pres), slide: this.order[this.pos], step: 0 });
      }
    }
    if (!this.player) this.player = new Player(this.root, this.pres);
    this.root.focus();
    await this.show("transition");
    this.tick();
  }

  get slideIndex() {
    return this.order[this.pos];
  }

  get slide() {
    return this.pres.slides[this.slideIndex];
  }

  private bind() {
    const onKey = (ev: KeyboardEvent) => this.key(ev);
    window.addEventListener("keydown", onKey, true);
    this.offs.push(() => window.removeEventListener("keydown", onKey, true));
    this.root.addEventListener("click", (ev) => {
      const t = ev.target as HTMLElement;
      const a = t.closest("a");
      if (a) ev.preventDefault();
      if (t.closest(".show-toolbar, .presenter button, .pv-notes")) return;
      if (this.presenterUi && !t.closest(".pv-current")) return;
      if (this.ended) return this.stop();
      // Drawing, rubbing out and zooming use the pointer themselves.
      if (this.tool !== "none" && this.tool !== "laser") return;
      const link = a?.getAttribute("href") ?? t.closest<HTMLElement>("[data-link]")?.dataset.link;
      if (link) return this.follow(link);
      const media = t.closest(".media-live")?.closest<HTMLElement>("[data-id]")?.dataset.id;
      if (media) return this.toggleMedia(media);
      this.next();
    });
    this.root.addEventListener("contextmenu", (ev) => {
      ev.preventDefault();
      if (this.tool === "none" || this.tool === "laser") this.prev();
    });
    this.bindTools();
    this.root.addEventListener("mousemove", (ev) => {
      this.root.classList.add("pointer-active");
      clearTimeout(this.idle);
      this.idle = window.setTimeout(() => this.root.classList.remove("pointer-active"), 2500);
      if (this.tool !== "laser") return;
      const p = this.player.toSlide(ev);
      this.player.pointer(p.x, p.y, true);
      if (this.audience) window.api.sendShow({ type: "pointer", x: p.x, y: p.y, visible: true });
    });
    this.root.addEventListener("wheel", (ev) => {
      if ((ev.target as HTMLElement).closest(".pv-notes, .show-grid")) return;
      void (ev.deltaY > 0 ? this.next() : this.prev());
    }, { passive: true });
    this.offs.push(window.api.onShow((m) => {
      if (m.type === "nav") void (m.dir > 0 ? this.next() : this.prev());
      else if (m.type === "end") this.stop();
      else if (m.type === "link") this.follow(m.to);
      else if (m.type === "media") this.player.playMedia(m.id, m.play, m.time);
    }));
    this.offs.push(window.api.onAudienceClosed(() => {
      if (this.audience) this.stop();
    }));
  }
  private idle: number | undefined;

  // ----- links, videos and sounds -----

  /** Follows a link on the slide: to another slide, or out to the web. */
  private follow(link: string) {
    const jump = /^#slide=(\d+)$/.exec(link);
    if (jump) void this.goto(+jump[1] - 1);
    else window.api.openExternal(link);
  }

  private toggleMedia(id: string) {
    const did = this.player.playMedia(id);
    if (did && this.audience) window.api.sendShow({ type: "media", id, ...did });
  }

  // ----- pen, highlighter, eraser and zoom -----

  private bindTools() {
    let stroke: InkStroke | null = null;
    let drag: { x: number; y: number; zx: number; zy: number; moved: boolean } | null = null;
    const at = (ev: PointerEvent): [number, number] => {
      const p = this.player.toSlide(ev);
      return [p.x * this.pres.width, p.y * this.pres.height];
    };
    this.root.addEventListener("pointerdown", (ev) => {
      if (this.tool === "none" || this.tool === "laser" || ev.button !== 0 || this.ended) return;
      if (!(ev.target as HTMLElement).closest(".show-stage")) return;
      ev.preventDefault();
      this.root.setPointerCapture(ev.pointerId);
      if (this.tool === "zoom") {
        drag = { x: ev.clientX, y: ev.clientY, zx: this.player.zoom.x, zy: this.player.zoom.y, moved: false };
      } else if (this.tool === "eraser") {
        drag = { x: 0, y: 0, zx: 0, zy: 0, moved: true };
        this.rub(at(ev));
      } else {
        const hi = this.tool === "highlighter";
        stroke = { color: this.colors[hi ? "highlighter" : "pen"], width: hi ? 22 : 4, pts: [at(ev)], ...(hi ? { see: true } : {}) };
        const list = this.player.ink.get(this.slideIndex) ?? [];
        this.player.ink.set(this.slideIndex, [...list, stroke]);
        this.inkChanged();
      }
    });
    this.root.addEventListener("pointermove", (ev) => {
      if (stroke) {
        const p = at(ev);
        const last = stroke.pts[stroke.pts.length - 1];
        if (Math.hypot(p[0] - last[0], p[1] - last[1]) < 2) return;
        stroke.pts.push(p);
        this.inkChanged();
      } else if (drag && this.tool === "eraser") this.rub(at(ev));
      else if (drag && this.player.zoom.k > 1) {
        const dx = ev.clientX - drag.x, dy = ev.clientY - drag.y;
        if (Math.hypot(dx, dy) > 5) drag.moved = true;
        const k = this.player.scale * this.player.zoom.k;
        if (drag.moved) this.setZoom(this.player.zoom.k, drag.zx - dx / (this.pres.width * k), drag.zy - dy / (this.pres.height * k));
      }
    });
    const up = (ev: PointerEvent) => {
      if (drag && this.tool === "zoom" && !drag.moved && ev.type === "pointerup") {
        const p = this.player.toSlide(ev);
        if (this.player.zoom.k > 1) this.setZoom(1, 0.5, 0.5);
        else this.setZoom(2.5, p.x, p.y);
      }
      stroke = null;
      drag = null;
    };
    this.root.addEventListener("pointerup", up);
    this.root.addEventListener("pointercancel", up);
  }

  /** Rubs out the lines near a point. */
  private rub([x, y]: [number, number]) {
    const list = this.player.ink.get(this.slideIndex) ?? [];
    const near = (k: InkStroke) => k.pts.some((p, i) => {
      const q = k.pts[i + 1] ?? p;
      const dx = q[0] - p[0], dy = q[1] - p[1];
      const t = Math.max(0, Math.min(1, ((x - p[0]) * dx + (y - p[1]) * dy) / (dx * dx + dy * dy || 1)));
      return Math.hypot(p[0] + t * dx - x, p[1] + t * dy - y) < k.width / 2 + 10;
    });
    const left = list.filter((k) => !near(k));
    if (left.length === list.length) return;
    this.player.ink.set(this.slideIndex, left);
    this.inkChanged();
  }

  private undoInk(all = false) {
    const list = this.player.ink.get(this.slideIndex) ?? [];
    this.player.ink.set(this.slideIndex, all ? [] : list.slice(0, -1));
    this.inkChanged();
  }

  private inkQueued = false;
  private inkChanged() {
    if (this.inkQueued) return;
    this.inkQueued = true;
    requestAnimationFrame(() => {
      this.inkQueued = false;
      if (active !== this) return;
      this.player.drawInk();
      if (this.audience) window.api.sendShow({ type: "ink", slide: this.slideIndex, strokes: this.player.ink.get(this.slideIndex) ?? [] });
    });
  }

  private setZoom(k: number, x: number, y: number) {
    this.player.setZoom(k, x, y);
    if (this.audience) window.api.sendShow({ type: "zoom", ...this.player.zoom });
  }

  setTool(tool: Tool) {
    this.tool = this.tool === tool ? "none" : tool;
    if (this.player.zoom.k > 1 && (tool === "zoom" || this.tool === "none")) this.setZoom(1, 0.5, 0.5);
    this.root.classList.toggle("laser-on", this.tool === "laser");
    // The phone app leaves the pointer alone while one of these is in use.
    this.root.classList.toggle("tool-on", this.tool !== "none" && this.tool !== "laser");
    this.root.dataset.tool = this.tool;
    if (this.tool !== "laser") {
      this.player.pointer(0, 0, false);
      if (this.audience) window.api.sendShow({ type: "pointer", x: 0, y: 0, visible: false });
    }
    this.updateTools();
  }

  private updateTools() {
    for (const [t, b] of this.toolButtons) {
      b.classList.toggle("on", this.tool === t);
      b.setAttribute("aria-pressed", String(this.tool === t));
    }
    const kind = this.tool === "pen" || this.tool === "highlighter" ? this.tool : null;
    for (const row of this.colorRows) {
      row.replaceChildren(...(kind ? (kind === "pen" ? INK_COLORS : HIGHLIGHTS).map((c) =>
        h("button", { class: `ink-color${this.colors[kind] === c ? " on" : ""}`, style: `background:${c}`, title: "Colour", "aria-label": `Colour ${c}`, onclick: (e: Event) => { e.stopPropagation(); this.colors[kind] = c; this.updateTools(); } })) : []));
    }
  }

  /** Marks a button as the switch for a tool. */
  toolButton(tool: Tool, b: HTMLElement) {
    this.toolButtons.push([tool, b]);
    return b;
  }

  /** The colours to draw with, shown while the pen or highlighter is on. */
  colorRow() {
    const row = h("div", { class: "ink-colors" });
    this.colorRows.push(row);
    return row;
  }

  private buildToolbar() {
    const btn = (name: string, title: string, fn: () => void) => h("button", { class: "show-tb-btn", title, "aria-label": title, onclick: (e: Event) => { e.stopPropagation(); fn(); } }, icon(name, 18));
    const tool = (t: Tool, name: string, title: string) => this.toolButton(t, btn(name, title, () => this.setTool(t)));
    this.hint.append(
      btn("ChevronLeft", "Previous (Left arrow)", () => this.prev()),
      btn("ChevronRight", "Next (Right arrow or Space)", () => this.next()),
      tool("laser", "Pointer", "Laser pointer (L)"),
      tool("pen", "Pen", "Pen (Ctrl+P)"),
      tool("highlighter", "Highlighter", "Highlighter (Ctrl+I)"),
      tool("eraser", "Eraser", "Eraser (Ctrl+E)"),
      tool("zoom", "ZoomIn", "Zoom in (Z)"),
      btn("Square", "Black screen (B)", () => this.setScreen(this.screen === "black" ? "normal" : "black")),
      btn("LayoutGrid", "See all slides (G)", () => this.grid()),
      btn("X", "End show (Esc)", () => this.stop()),
      this.colorRow(),
    );
  }

  private key(ev: KeyboardEvent) {
    if (!active) return;
    if ((ev.target as HTMLElement).closest?.(".pv-notes textarea")) return;
    const k = ev.key;
    const stop = () => {
      ev.preventDefault();
      ev.stopPropagation();
    };
    if (ev.ctrlKey || ev.metaKey) {
      const does: Record<string, () => void> = {
        p: () => this.setTool("pen"), i: () => this.setTool("highlighter"), e: () => this.setTool("eraser"), l: () => this.setTool("laser"),
        a: () => this.tool !== "none" && this.setTool(this.tool), z: () => this.undoInk(),
      };
      const fn = does[k.toLowerCase()];
      if (fn) {
        stop();
        return fn();
      }
      if (k !== "Home" && k !== "End") return;
    }
    if (/^\d$/.test(k)) {
      this.typed += k;
      return stop();
    }
    if (k === "Enter" && this.typed) {
      const n = +this.typed - 1;
      this.typed = "";
      stop();
      return this.goto(n);
    }
    this.typed = "";
    if (this.screen !== "normal" && !["b", "B", ".", "w", "W", ",", "Escape"].includes(k)) {
      this.setScreen("normal");
      return stop();
    }
    switch (k) {
      case "ArrowRight": case "ArrowDown": case "PageDown": case " ": case "Enter": case "n": case "N":
        stop();
        if (this.ended) return this.stop();
        return void this.next();
      case "ArrowLeft": case "ArrowUp": case "PageUp": case "Backspace": case "p": case "P":
        stop();
        return void this.prev();
      case "Home": stop(); return void this.goto(this.order[0]);
      case "End": stop(); return void this.goto(this.order[this.order.length - 1]);
      case "Escape": case "-":
        stop();
        if (this.screen !== "normal") return this.setScreen("normal");
        if (this.tool !== "none") return this.setTool(this.tool);
        return this.stop();
      case "b": case "B": case ".": stop(); return this.setScreen(this.screen === "black" ? "normal" : "black");
      case "w": case "W": case ",": stop(); return this.setScreen(this.screen === "white" ? "normal" : "white");
      case "l": case "L": stop(); return this.setTool("laser");
      case "z": case "Z": stop(); return this.setTool("zoom");
      case "e": case "E": stop(); return this.undoInk(true);
      case "g": case "G": stop(); return this.grid();
      case "F5": stop(); return;
    }
  }

  setScreen(mode: ScreenMode) {
    this.screen = mode;
    this.player.setScreen(mode);
    if (this.audience) window.api.sendShow({ type: "screen", mode });
  }

  private async show(how: "transition" | "step" | "none") {
    this.ended = false;
    this.endEl.classList.remove("on");
    clearTimeout(this.timer);
    const step = how === "none" ? this.player.step : 0;
    if (this.audience) window.api.sendShow({ type: "goto", slide: this.slideIndex, step: how === "transition" ? -1 : this.player.step });
    const p = this.player.go(this.slideIndex, how === "transition" ? 0 : step, how);
    this.presenterUi?.update();
    await p;
    this.scheduleAdvance();
  }

  private recordTime() {
    if (!this.rehearse) return;
    this.rehearse[this.slideIndex] += (Date.now() - this.slideStarted) / 1000;
    this.slideStarted = Date.now();
  }

  /** Moves on automatically when the slide has a timing and every click has been used. */
  private scheduleAdvance() {
    clearTimeout(this.timer);
    if (this.rehearse) return;
    const t = this.slide.transition?.advanceAfter;
    if (!t || this.pres.show?.useTimings === false) return;
    if (this.player.step < clickSteps(this.slide)) return;
    this.timer = window.setTimeout(() => this.next(), t * 1000);
  }

  async next() {
    if (this.ended) return this.stop();
    const slide = this.slide;
    if (this.player.step < clickSteps(slide)) {
      const step = this.player.step + 1;
      if (this.audience) window.api.sendShow({ type: "goto", slide: this.slideIndex, step });
      const p = this.player.go(this.slideIndex, step, "step");
      this.presenterUi?.update();
      await p;
      this.scheduleAdvance();
      return;
    }
    if (this.pos < this.order.length - 1) {
      this.recordTime();
      this.pos++;
      return this.show("transition");
    }
    if (this.pres.show?.loop) {
      this.recordTime();
      this.pos = 0;
      return this.show("transition");
    }
    this.recordTime();
    this.ended = true;
    this.endEl.classList.add("on");
    this.presenterUi?.update();
    if (this.audience) window.api.sendShow({ type: "screen", mode: "black" });
  }

  async prev() {
    if (this.ended) {
      this.ended = false;
      this.endEl.classList.remove("on");
      if (this.audience) window.api.sendShow({ type: "screen", mode: this.screen });
      return;
    }
    if (this.player.step > 0) {
      const step = this.player.step - 1;
      this.player.step = step;
      if (this.audience) window.api.sendShow({ type: "goto", slide: this.slideIndex, step });
      await this.player.go(this.slideIndex, step, "none");
      this.presenterUi?.update();
      return;
    }
    if (this.pos > 0) {
      this.recordTime();
      this.pos--;
      const last = clickSteps(this.slide);
      this.player.step = last;
      if (this.audience) window.api.sendShow({ type: "goto", slide: this.slideIndex, step: last });
      await this.player.go(this.slideIndex, last, "none");
      this.presenterUi?.update();
    }
  }

  async goto(slideIndex: number) {
    let pos = this.order.indexOf(slideIndex);
    if (pos < 0) {
      // Going to a hidden slide by number shows it.
      if (slideIndex < 0 || slideIndex >= this.pres.slides.length) return;
      this.order.push(slideIndex);
      this.order.sort((a, b) => a - b);
      pos = this.order.indexOf(slideIndex);
    }
    this.recordTime();
    this.pos = pos;
    await this.show("transition");
  }

  private grid() {
    const overlay = h("div", { class: "show-grid" });
    const close = () => overlay.remove();
    this.order.forEach((si, pos) => {
      const cell = h("button", { class: "show-grid-cell" + (pos === this.pos ? " current" : ""), onclick: (e: Event) => { e.stopPropagation(); close(); this.goto(si); } },
        scaledSlide(this.pres.slides[si], this.pres, 220, { mode: "thumb", number: si + 1 }), h("span", {}, String(si + 1)));
      overlay.append(cell);
    });
    overlay.addEventListener("click", (e) => {
      e.stopPropagation();
      if (e.target === overlay) close();
    });
    overlay.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        e.stopPropagation();
        close();
      }
    });
    this.root.append(overlay);
  }

  private tick() {
    if (!active) return;
    this.presenterUi?.tick();
    if (this.rehearseEl) {
      const s = Math.floor((Date.now() - this.slideStarted) / 1000);
      const all = Math.floor((Date.now() - this.startedAt) / 1000);
      this.rehearseEl.textContent = `Slide ${fmt(s)}   ·   Total ${fmt(all)}`;
    }
    window.setTimeout(() => this.tick(), 500);
  }

  async stop() {
    if (active !== this) return;
    active = null;
    clearTimeout(this.timer);
    const ink = [...(this.player?.ink ?? [])].filter(([, k]) => k.length);
    this.player?.destroy();
    this.presenterUi?.destroy();
    for (const off of this.offs) off();
    this.root.remove();
    document.body.classList.remove("showing");
    window.api.setFullscreen(false);
    if (this.audience) {
      window.api.sendShow({ type: "end" });
      window.api.closeAudience();
    }
    // Back in the editor, on the slide the show ended on.
    if (!this.ended) ops.goToSlide(this.slideIndex);
    if (ink.length && (await confirmBox("Keep your drawings?", "You drew on the slides during the show. Keep the drawings on the slides?", "Keep"))) {
      ops.tx("Keep Drawings", () => {
        for (const [i, strokes] of ink) S.pres.slides[i]?.els.push(...inkShapes(strokes));
      }, { structure: true });
    }
    if (this.rehearse) {
      if (!this.ended) this.recordTime();
      const total = this.rehearse.reduce((a, b) => a + b, 0);
      const keep = await confirmBox("Rehearse Timings", `The slide show took ${fmt(Math.round(total))}. Keep the new slide timings so the slides move on by themselves next time?`, "Keep timings");
      if (keep) {
        const times = this.rehearse;
        ops.tx("Rehearse Timings", () => {
          S.pres.slides.forEach((s, i) => {
            if (times[i] > 0.5) s.transition = { type: "none", dur: 700, ...s.transition, advanceAfter: Math.round(times[i]) };
          });
          S.pres.show = { loop: S.pres.show?.loop ?? false, useTimings: true };
        });
        toast("Timings saved");
      }
    }
  }
}

/** Turns what was drawn on a slide into shapes, grouped so they move together. */
function inkShapes(strokes: InkStroke[]): ShapeEl[] {
  const group = strokes.length > 1 ? [newId("g")] : undefined;
  return strokes.map((k) => {
    const xs = k.pts.map((p) => p[0]), ys = k.pts.map((p) => p[1]);
    const x = Math.min(...xs), y = Math.min(...ys);
    const w = Math.max(1, Math.max(...xs) - x), hh = Math.max(1, Math.max(...ys) - y);
    const geom: Geometry = { w, h: hh, d: inkPath(k.pts, x, y) };
    return { id: newId(), type: "shape", shape: "rect", x, y, w, h: hh, geom, fill: null, line: { color: k.color, width: k.width / PT, ...(k.see ? { alpha: 0.5 } : {}) }, name: k.see ? "Highlight" : "Drawing", ...(group ? { group } : {}) };
  });
}

function fmt(sec: number) {
  const m = Math.floor(sec / 60), s = sec % 60;
  const hh = Math.floor(m / 60);
  return hh ? `${hh}:${String(m % 60).padStart(2, "0")}:${String(s).padStart(2, "0")}` : `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
}

// ---------- presenter view ----------

class Presenter {
  el: HTMLDivElement;
  holder: HTMLDivElement;
  private nextBox: HTMLDivElement;
  private notes: HTMLDivElement;
  private timerEl: HTMLSpanElement;
  private clockEl: HTMLSpanElement;
  private posEl: HTMLSpanElement;
  private nextLabel: HTMLDivElement;
  private paused = false;
  private pausedAt = 0;
  private notesSize = 22;

  constructor(public show: Show) {
    const btn = (name: string, label: string, fn: () => void) => h("button", { class: "pv-btn", title: label, onclick: (e: Event) => { e.stopPropagation(); fn(); } }, icon(name, 18), h("span", {}, label));
    this.timerEl = h("span", { class: "pv-timer" }, "00:00");
    this.clockEl = h("span", { class: "pv-clock" });
    this.posEl = h("span", { class: "pv-pos" });
    this.nextBox = h("div", { class: "pv-next-slide" });
    this.nextLabel = h("div", { class: "pv-label" }, "Next slide");
    this.notes = h("div", { class: "pv-notes" });
    const current = h("div", { class: "pv-current" });
    this.holder = h("div", { class: "pv-player" });
    current.append(this.holder);
    this.el = h("div", { class: "presenter" },
      h("div", { class: "pv-top" },
        h("span", { class: "pv-brand" }, "A.S.D PowerPoint · Presenter View"),
        h("span", { class: "pv-spacer" }),
        h("button", { class: "pv-icon", title: "Pause or resume the timer", onclick: (e: Event) => { e.stopPropagation(); this.togglePause(); } }, icon("Pause", 16)),
        this.timerEl,
        h("button", { class: "pv-icon", title: "Restart the timer", onclick: (e: Event) => { e.stopPropagation(); this.show.startedAt = Date.now(); this.pausedAt = 0; } }, icon("RotateCcw", 16)),
        this.clockEl),
      h("div", { class: "pv-main" },
        h("div", { class: "pv-left" }, h("div", { class: "pv-label" }, show.audience ? "Current slide (on the audience screen)" : "Current slide"), current),
        h("div", { class: "pv-right" }, this.nextLabel, this.nextBox,
          h("div", { class: "pv-notes-head" }, h("span", { class: "pv-label" }, "Notes"),
            h("button", { class: "pv-icon", title: "Smaller notes", onclick: (e: Event) => { e.stopPropagation(); this.zoomNotes(-2); } }, icon("AArrowDown", 16)),
            h("button", { class: "pv-icon", title: "Bigger notes", onclick: (e: Event) => { e.stopPropagation(); this.zoomNotes(2); } }, icon("AArrowUp", 16))),
          this.notes)),
      h("div", { class: "pv-bar" },
        btn("ChevronLeft", "Previous", () => show.prev()),
        this.posEl,
        btn("ChevronRight", "Next", () => show.next()),
        h("span", { class: "pv-spacer" }),
        show.colorRow(),
        show.toolButton("laser", btn("Pointer", "Laser", () => show.setTool("laser"))),
        show.toolButton("pen", btn("Pen", "Pen", () => show.setTool("pen"))),
        show.toolButton("highlighter", btn("Highlighter", "Highlighter", () => show.setTool("highlighter"))),
        show.toolButton("eraser", btn("Eraser", "Eraser", () => show.setTool("eraser"))),
        show.toolButton("zoom", btn("ZoomIn", "Zoom in", () => show.setTool("zoom"))),
        btn("Square", "Black screen", () => show.setScreen(show.screen === "black" ? "normal" : "black")),
        btn("X", "End show", () => show.stop())),
    );
    show.root.classList.add("with-presenter");
    show.root.append(this.el);
    this.notes.style.fontSize = `${this.notesSize}px`;
  }

  zoomNotes(d: number) {
    this.notesSize = Math.max(12, Math.min(48, this.notesSize + d));
    this.notes.style.fontSize = `${this.notesSize}px`;
  }

  togglePause() {
    if (this.paused) {
      this.show.startedAt += Date.now() - this.pausedAt;
      this.paused = false;
    } else {
      this.pausedAt = Date.now();
      this.paused = true;
    }
  }

  update() {
    const s = this.show;
    const slide = s.slide;
    this.posEl.textContent = s.ended ? "End of show" : `Slide ${s.slideIndex + 1} of ${s.pres.slides.length}`;
    this.notes.textContent = slide.notes || "No notes for this slide.";
    this.notes.classList.toggle("empty", !slide.notes);
    this.nextBox.innerHTML = "";
    const width = Math.max(160, this.nextBox.clientWidth || 360);
    if (!s.ended && s.player.step < clickSteps(slide)) {
      this.nextLabel.textContent = "Next: animation on this slide";
      this.nextBox.append(scaledSlide(slide, s.pres, width, { mode: "thumb", number: s.slideIndex + 1 }));
    } else if (s.pos < s.order.length - 1) {
      this.nextLabel.textContent = "Next slide";
      const ni = s.order[s.pos + 1];
      this.nextBox.append(scaledSlide(s.pres.slides[ni], s.pres, width, { mode: "thumb", number: ni + 1 }));
    } else {
      this.nextLabel.textContent = "Next";
      this.nextBox.append(h("div", { class: "pv-end" }, "End of slide show"));
    }
  }

  tick() {
    const ms = (this.paused ? this.pausedAt : Date.now()) - this.show.startedAt;
    this.timerEl.textContent = fmt(Math.floor(ms / 1000));
    this.clockEl.textContent = new Date().toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit" });
  }

  destroy() {
    this.el.remove();
  }
}

// ---------- entry points ----------

export async function startShow(start = 0, opts: ShowOpts = {}) {
  if (active || !S.pres.slides.length) return;
  ops.select([]);
  const presenter = opts.presenter ?? (S.settings.presenterView && !opts.rehearse);
  // Without a second screen, presenter view only shows when asked for directly (Alt+F5).
  let usePresenter = !!opts.presenter;
  if (!usePresenter && presenter) usePresenter = await hasSecondScreen();
  const pres = clone(S.pres);
  active = new Show(pres, Math.max(0, Math.min(start, pres.slides.length - 1)), { ...opts, presenter: usePresenter });
  await active.begin();
}

async function hasSecondScreen(): Promise<boolean> {
  try {
    const w = window as unknown as { getScreenDetails?: () => Promise<{ screens: unknown[] }> };
    if (w.getScreenDetails) return (await w.getScreenDetails()).screens.length > 1;
  } catch {
    /* not allowed */
  }
  return (window.screen as unknown as { isExtended?: boolean }).isExtended === true;
}

/** Plays the current slide's transition over the editing canvas. */
export async function previewTransition() {
  await preview(async (p) => {
    const prev = Math.max(0, S.cur - 1);
    if (S.cur > 0) await p.go(prev, clickSteps(S.pres.slides[prev]), "none");
    await p.go(S.cur, 0, "transition");
  });
}

/** Plays the current slide's animations over the editing canvas. */
export async function previewAnimations() {
  await preview(async (p) => {
    const slide = S.pres.slides[S.cur];
    // Start with everything hidden, then play every step.
    await p.go(S.cur, -1, "none");
    for (let i = 0; i <= clickSteps(slide); i++) {
      await p.go(S.cur, i, "step");
      await new Promise((r) => setTimeout(r, 250));
    }
  });
}

async function preview(fn: (p: Player) => Promise<void>) {
  const frame = document.querySelector<HTMLElement>(".slide-frame");
  if (!frame || active) return;
  const box = h("div", { class: "preview-overlay" });
  const r = frame.getBoundingClientRect();
  Object.assign(box.style, { left: `${r.left}px`, top: `${r.top}px`, width: `${r.width}px`, height: `${r.height}px` });
  document.body.append(box);
  const pres = clone(S.pres);
  const p = new Player(box, pres, "none");
  // Any click, key press or slide change ends the preview at once.
  const slideId = S.pres.slides[S.cur]?.id;
  let stop: () => void = () => {};
  const stopped = new Promise<void>((res) => { stop = res; });
  const watch = setInterval(() => { if (S.pres.slides[S.cur]?.id !== slideId) stop(); }, 100);
  document.addEventListener("mousedown", stop, true);
  document.addEventListener("keydown", stop, true);
  try {
    await Promise.race([fn(p).then(() => new Promise((res) => setTimeout(res, 300))), stopped]);
  } finally {
    clearInterval(watch);
    document.removeEventListener("mousedown", stop, true);
    document.removeEventListener("keydown", stop, true);
    p.destroy();
    box.remove();
  }
}

// ---------- audience window ----------

/** Runs in the second window during presenter view: shows the slides full screen and passes key presses back. */
export function runAudience() {
  document.body.classList.add("audience");
  const root = h("div", { id: "show-root", class: "audience-root", tabindex: "-1" });
  document.body.append(root);
  let player: Player | null = null;
  window.api.onShow(async (m: ShowMessage) => {
    switch (m.type) {
      case "load":
        player?.destroy();
        player = new Player(root, JSON.parse(m.deck));
        await player.go(m.slide, 0, "transition");
        break;
      case "goto":
        if (!player) return;
        if (m.step === -1) await player.go(m.slide, 0, "transition");
        else if (m.slide === player.slideIndex && m.step === player.step + 1) await player.go(m.slide, m.step, "step");
        else {
          player.step = m.step;
          await player.go(m.slide, m.step, "none");
        }
        break;
      case "screen":
        player?.setScreen(m.mode);
        break;
      case "pointer":
        player?.pointer(m.x, m.y, m.visible);
        break;
      case "ink":
        player?.ink.set(m.slide, m.strokes);
        if (player?.slideIndex === m.slide) player.drawInk();
        break;
      case "zoom":
        player?.setZoom(m.k, m.x, m.y);
        break;
      case "media":
        player?.playMedia(m.id, m.play, m.time);
        break;
      case "end":
        window.close();
        break;
    }
  });
  const nav = (dir: 1 | -1) => window.api.sendShow({ type: "nav", dir });
  window.addEventListener("keydown", (ev) => {
    if (["ArrowRight", "ArrowDown", "PageDown", " ", "Enter", "n"].includes(ev.key)) nav(1);
    else if (["ArrowLeft", "ArrowUp", "PageUp", "Backspace", "p"].includes(ev.key)) nav(-1);
    else if (ev.key === "Escape") window.api.sendShow({ type: "end" });
    else return;
    ev.preventDefault();
  });
  root.addEventListener("click", (e) => {
    const t = e.target as HTMLElement;
    const a = t.closest("a");
    if (a) e.preventDefault();
    const link = a?.getAttribute("href") ?? t.closest<HTMLElement>("[data-link]")?.dataset.link;
    if (link) return window.api.sendShow({ type: "link", to: link });
    const id = t.closest(".media-live")?.closest<HTMLElement>("[data-id]")?.dataset.id;
    const did = id ? player?.playMedia(id) : null;
    if (id && did) return window.api.sendShow({ type: "media", id, ...did });
    nav(1);
  });
  root.addEventListener("contextmenu", (e) => {
    e.preventDefault();
    nav(-1);
  });
  root.focus();
}
