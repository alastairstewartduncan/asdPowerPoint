// Web page exports: a self-contained slide viewer, and single-slide pages for saving pictures.
import slideCss from "../slide.css?raw";
import { renderSlide } from "../render";
import type { Presentation, Slide } from "../model";

function esc(s: string) {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
}

function slideHtml(slide: Slide, pres: Presentation, number: number, mode: "show" | "print" = "show"): string {
  return renderSlide(slide, pres, { mode, number }).outerHTML;
}

/** One slide as a page exactly the size of the picture to capture. */
export function slidePage(slide: Slide, pres: Presentation, number: number, width: number): string {
  const scale = width / pres.width;
  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>${slideCss}
html,body{margin:0;padding:0;overflow:hidden;background:#fff}
.wrap{transform:scale(${scale});transform-origin:0 0}</style></head>
<body><div class="wrap">${slideHtml(slide, pres, number, "print")}</div></body></html>`;
}

/** The whole presentation as one web page that plays like a slide show (arrow keys, clicks, F for full screen). */
export function presentationHtml(pres: Presentation, title: string): string {
  const shown = pres.slides.filter((s) => !s.hidden);
  const slides = shown.map((s, i) => `<section class="pg" data-n="${i}" aria-label="Slide ${i + 1}">${slideHtml(s, pres, pres.slides.indexOf(s) + 1)}</section>`).join("\n");
  // Links to other slides count every slide; the page leaves hidden ones out.
  const places = JSON.stringify(pres.slides.map((s) => shown.indexOf(s)));
  return `<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="generator" content="A.S.D PowerPoint"><title>${esc(title)}</title>
<style>${slideCss}
html,body{margin:0;height:100%;background:#1f1f1f;font-family:"Segoe UI",system-ui,sans-serif;overflow:hidden}
.stage{position:fixed;inset:0 0 44px 0;display:grid;place-items:center}
.pg{display:none;position:absolute}
.pg.on{display:block}
.pg .slide{transform-origin:0 0;box-shadow:0 6px 30px rgba(0,0,0,.5)}
.bar{position:fixed;left:0;right:0;bottom:0;height:44px;display:flex;align-items:center;justify-content:center;gap:12px;color:#ddd;font-size:14px;background:#141414}
.bar button{background:#333;color:#eee;border:0;border-radius:4px;padding:6px 14px;font:inherit;cursor:pointer}
.bar button:hover{background:#c43e1c}
body.full .bar{display:none}
body.full .stage{inset:0}
@media print{.bar{display:none}html,body{overflow:visible;background:#fff}.stage{position:static;display:block}.pg{display:block;position:relative;page-break-after:always}.pg .slide{transform:none!important;box-shadow:none}}
</style></head>
<body>
<div class="stage">${slides}</div>
<div class="bar"><button id="prev" aria-label="Previous slide">&#9664;</button><span id="pos"></span><button id="next" aria-label="Next slide">&#9654;</button><button id="full">Full screen</button></div>
<script>
(function(){
  var pages=[].slice.call(document.querySelectorAll('.pg')),i=0,W=${pres.width},H=${pres.height},places=${places};
  function fit(){var st=document.querySelector('.stage'),r=st.getBoundingClientRect(),k=Math.min(r.width/W,r.height/H)*0.98;
    pages.forEach(function(p){p.style.width=W*k+'px';p.style.height=H*k+'px';p.style.left=(r.width-W*k)/2+'px';p.style.top=(r.height-H*k)/2+'px';p.firstElementChild.style.transform='scale('+k+')';});}
  function show(n){pages[i].querySelectorAll('.media-live').forEach(function(m){m.pause()});i=Math.max(0,Math.min(pages.length-1,n));pages.forEach(function(p,j){p.classList.toggle('on',j===i);});
    document.getElementById('pos').textContent='Slide '+(i+1)+' of '+pages.length;
    pages[i].querySelectorAll('.media-live[data-autoplay]').forEach(function(m){var p=m.play();p&&p.catch(function(){})});}
  document.querySelectorAll('.media-live').forEach(function(m){m.controls=true});
  function follow(to){var m=/^#slide=(\\d+)$/.exec(to);if(!m)window.open(to,'_blank','noopener');else if(places[m[1]-1]>=0)show(places[m[1]-1]);}
  document.getElementById('prev').onclick=function(){show(i-1)};
  document.getElementById('next').onclick=function(){show(i+1)};
  document.getElementById('full').onclick=function(){document.documentElement.requestFullscreen&&document.documentElement.requestFullscreen()};
  document.addEventListener('fullscreenchange',function(){document.body.classList.toggle('full',!!document.fullscreenElement);setTimeout(fit,50)});
  document.querySelector('.stage').onclick=function(e){if(e.target.closest('.media-live'))return;var a=e.target.closest('a'),l=e.target.closest('[data-link]'),to=a?a.getAttribute('href'):l&&l.getAttribute('data-link');
    if(to){e.preventDefault();follow(to);}else show(i+1)};
  document.addEventListener('keydown',function(e){
    if(['ArrowRight','ArrowDown','PageDown',' ','Enter','n'].indexOf(e.key)>=0){show(i+1);e.preventDefault();}
    else if(['ArrowLeft','ArrowUp','PageUp','Backspace','p'].indexOf(e.key)>=0){show(i-1);e.preventDefault();}
    else if(e.key==='Home')show(0);else if(e.key==='End')show(pages.length-1);
    else if(e.key==='f'||e.key==='F5'){document.documentElement.requestFullscreen&&document.documentElement.requestFullscreen();e.preventDefault();}
  });
  window.addEventListener('resize',fit);fit();show(0);
})();
</script>
</body></html>`;
}
