// Slide shows: full-screen playback with transitions and animations, presenter view (on a second
// screen when there is one), black and white screens, a laser pointer and rehearsed timings.
import type { ShowMessage } from "../../shared/types";
import { animSteps, clickSteps, type El, type Presentation, type Slide, type Transition } from "../model";
import { renderSlide, scaledSlide } from "../render";
import { S } from "../state";
import * as ops from "../ops";
import { h, icon, confirmBox, onPhone, toast } from "../ui/dom";

const reduceMotion = () => window.matchMedia?.("(prefers-reduced-motion: reduce)").matches;

// ---------- player: draws one slide at a time into a box ----------

type ScreenMode = "normal" | "black" | "white";

export class Player {
  stage: HTMLDivElement;
  cur: HTMLDivElement | null = null;
  slideIndex = -1;
  step = 0;
  private screenEl: HTMLDivElement;
  private laserEl: HTMLDivElement;
  private ro: ResizeObserver;
  private running: Animation[] = [];

  constructor(public host: HTMLElement, public pres: Presentation) {
    this.stage = h("div", { class: "show-stage" });
    this.screenEl = h("div", { class: "show-screen" });
    this.laserEl = h("div", { class: "laser" });
    host.append(this.stage, this.screenEl, this.laserEl);
    this.ro = new ResizeObserver(() => this.fit());
    this.ro.observe(host);
  }

  destroy() {
    this.ro.disconnect();
    this.finishAll();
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
    this.stage.style.transform = `translate(${(r.width - this.pres.width * k) / 2}px, ${(r.height - this.pres.height * k) / 2}px) scale(${k})`;
  }

  private build(slideIndex: number, step: number): HTMLDivElement {
    const slide = this.pres.slides[slideIndex];
    const node = renderSlide(slide, this.pres, { mode: "show", number: slideIndex + 1 });
    node.classList.add("show-slide");
    // Elements that appear on later clicks start hidden.
    const steps = animSteps(slide);
    steps.forEach((group, i) => {
      if (i <= step) return;
      for (const e of group) {
        const n = node.querySelector<HTMLElement>(`[data-id="${e.id}"]`);
        if (n) n.style.visibility = "hidden";
      }
    });
    return node;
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
    const next = this.build(slideIndex, how === "transition" ? -1 : startStep);
    if (how === "transition") {
      // Step 0 (animations that start with the slide) plays after the transition.
      for (const e of animSteps(slide)[0]) {
        const n = next.querySelector<HTMLElement>(`[data-id="${e.id}"]`);
        if (n) n.style.visibility = "hidden";
      }
    }
    const old = this.cur;
    const prevSlide = this.pres.slides[this.slideIndex];
    this.stage.append(next);
    this.cur = next;
    this.slideIndex = slideIndex;
    this.step = startStep;
    this.fit();
    if (how === "transition" && old && slide.transition && slide.transition.type !== "none" && !reduceMotion()) {
      await this.transition(old, next, slide.transition, prevSlide);
    } else if (how === "transition" && !old && slide.transition && slide.transition.type !== "none" && !reduceMotion()) {
      await this.transition(null, next, slide.transition, prevSlide);
    }
    if (old && old !== next) old.remove();
    if (how === "transition") await this.playStep(next, slide, 0);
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
    if (!group.length) return;
    // "After previous" effects wait for the ones before them.
    let at = 0;
    let end = 0;
    const plays: Promise<unknown>[] = [];
    for (const e of group) {
      const an = e.anim!;
      if (an.trigger === "after") at = end;
      const n = node.querySelector<HTMLElement>(`[data-id="${e.id}"]`);
      if (!n) continue;
      const start = at + an.delay;
      end = Math.max(end, start + (an.effect === "appear" ? 0 : an.dur));
      plays.push(this.animateIn(n, e, start));
    }
    await Promise.all(plays);
  }

  private animateIn(n: HTMLElement, e: El, delay: number): Promise<void> {
    const an = e.anim!;
    const H = this.pres.height, W = this.pres.width;
    const base = n.style.transform || "";
    const dur = reduceMotion() || an.effect === "appear" ? 1 : an.dur;
    const frames: Keyframe[] = (() => {
      switch (an.effect) {
        case "fade": return [{ opacity: 0 }, { opacity: 1 }];
        case "fly-bottom": return [{ transform: `translateY(${H - e.y + 10}px) ${base}` }, { transform: base || "none" }];
        case "fly-top": return [{ transform: `translateY(${-(e.y + e.h + 10)}px) ${base}` }, { transform: base || "none" }];
        case "fly-left": return [{ transform: `translateX(${-(e.x + e.w + 10)}px) ${base}` }, { transform: base || "none" }];
        case "fly-right": return [{ transform: `translateX(${W - e.x + 10}px) ${base}` }, { transform: base || "none" }];
        case "zoom": return [{ transform: `${base} scale(.1)`, opacity: 0 }, { transform: base || "none", opacity: 1 }];
        case "wipe": return [{ clipPath: "inset(100% 0 0 0)" }, { clipPath: "inset(0 0 0 0)" }];
        case "float": return [{ transform: `translateY(40px) ${base}`, opacity: 0 }, { transform: base || "none", opacity: 1 }];
        case "split": return [{ clipPath: "inset(0 50% 0 50%)" }, { clipPath: "inset(0 0% 0 0%)" }];
        default: return [{ opacity: 1 }, { opacity: 1 }];
      }
    })();
    const ease = an.effect.startsWith("fly") ? "cubic-bezier(.2,.7,.3,1)" : "ease-out";
    const paras = an.byPara && e.type === "text" ? [...n.querySelectorAll<HTMLElement>(".para")] : [];
    if (paras.length > 1) {
      n.style.visibility = "visible";
      const ps = paras.map((p, i) => {
        p.style.visibility = "hidden";
        return new Promise<void>((res) => {
          const a = this.track(p.animate(an.effect.startsWith("fly") || an.effect === "float" ? [{ opacity: 0, transform: "translateY(30px)" }, { opacity: 1, transform: "none" }] : frames, { duration: dur, delay: delay + i * dur * 0.8, easing: ease, fill: "backwards" }));
          setTimeout(() => (p.style.visibility = ""), delay + i * dur * 0.8);
          a.finished.then(() => res(), () => res());
        });
      });
      return Promise.all(ps).then(() => {});
    }
    return new Promise((res) => {
      const reveal = () => (n.style.visibility = "");
      if (delay > 0) setTimeout(reveal, delay);
      else reveal();
      const a = this.track(n.animate(frames, { duration: dur, delay, easing: ease, fill: "backwards" }));
      a.finished.then(() => res(), () => res());
    });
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
  laser = false;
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
      this.player = new Player(this.presenterUi.holder, this.pres);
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
      const a = (ev.target as HTMLElement).closest("a");
      if (a) {
        ev.preventDefault();
        window.api.openExternal((a as HTMLAnchorElement).href);
        return;
      }
      if ((ev.target as HTMLElement).closest(".show-toolbar, .presenter button, .pv-notes")) return;
      if (this.presenterUi && !(ev.target as HTMLElement).closest(".pv-current")) return;
      if (this.ended) return this.stop();
      this.next();
    });
    this.root.addEventListener("contextmenu", (ev) => {
      ev.preventDefault();
      this.prev();
    });
    this.root.addEventListener("mousemove", (ev) => {
      this.root.classList.add("pointer-active");
      clearTimeout(this.idle);
      this.idle = window.setTimeout(() => this.root.classList.remove("pointer-active"), 2500);
      if (!this.laser) return;
      const p = this.player.toSlide(ev);
      this.player.pointer(p.x, p.y, true);
      if (this.audience) window.api.sendShow({ type: "pointer", x: p.x, y: p.y, visible: true });
    });
    this.root.addEventListener("wheel", (ev) => (ev.deltaY > 0 ? this.next() : this.prev()), { passive: true });
    this.offs.push(window.api.onShow((m) => {
      if (m.type === "nav") void (m.dir > 0 ? this.next() : this.prev());
      else if (m.type === "end") this.stop();
    }));
    this.offs.push(window.api.onAudienceClosed(() => {
      if (this.audience) this.stop();
    }));
  }
  private idle: number | undefined;

  private buildToolbar() {
    const btn = (name: string, title: string, fn: () => void) => h("button", { class: "show-tb-btn", title, "aria-label": title, onclick: (e: Event) => { e.stopPropagation(); fn(); } }, icon(name, 18));
    this.hint.append(
      btn("ChevronLeft", "Previous (Left arrow)", () => this.prev()),
      btn("ChevronRight", "Next (Right arrow or Space)", () => this.next()),
      btn("Pointer", "Laser pointer (L)", () => this.toggleLaser()),
      btn("Square", "Black screen (B)", () => this.setScreen(this.screen === "black" ? "normal" : "black")),
      btn("LayoutGrid", "See all slides (G)", () => this.grid()),
      btn("X", "End show (Esc)", () => this.stop()),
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
        return this.stop();
      case "b": case "B": case ".": stop(); return this.setScreen(this.screen === "black" ? "normal" : "black");
      case "w": case "W": case ",": stop(); return this.setScreen(this.screen === "white" ? "normal" : "white");
      case "l": case "L": stop(); return this.toggleLaser();
      case "g": case "G": stop(); return this.grid();
      case "F5": stop(); return;
    }
  }

  setScreen(mode: ScreenMode) {
    this.screen = mode;
    this.player.setScreen(mode);
    if (this.audience) window.api.sendShow({ type: "screen", mode });
  }

  toggleLaser() {
    this.laser = !this.laser;
    this.root.classList.toggle("laser-on", this.laser);
    if (!this.laser) {
      this.player.pointer(0, 0, false);
      if (this.audience) window.api.sendShow({ type: "pointer", x: 0, y: 0, visible: false });
    }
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
        btn("Pointer", "Laser", () => show.toggleLaser()),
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
  const pres = JSON.parse(JSON.stringify(S.pres)) as Presentation;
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
  const pres = JSON.parse(JSON.stringify(S.pres)) as Presentation;
  const p = new Player(box, pres);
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
  root.addEventListener("click", () => nav(1));
  root.addEventListener("contextmenu", (e) => {
    e.preventDefault();
    nav(-1);
  });
  root.focus();
}
