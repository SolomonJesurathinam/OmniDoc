/*
 * A PDF. PDF.js draws the pages, and this puts them on the screen: a box for each, drawn as it comes near
 * and let go of as it goes far, sharp again after a zoom, with its words over it to be selected, its links,
 * and its contents. How the pages are set out is view.js's, search is find.js's and highlights are
 * marks.js's, as for a Word document; pdf-text.mjs has the words for them.
 */
import "./pdf-old.mjs";
import * as pdfjsLib from "./lib/pdf.min.mjs";
import { pdfTexts } from "./pdf-text.mjs";

pdfjsLib.GlobalWorkerOptions.workerSrc = "./pdf-worker.mjs";

const root = document.documentElement, pages = document.getElementById("pages");

/* The width a page is laid out at, in CSS px, whatever its paper's is */
const PAGE_WIDTH = pages.clientWidth || window.innerWidth;

/* ---- How sharp ---- */

/* A page is drawn with this many times the px it takes on screen, so that a small zoom needs no more. Past that see sharpen(). */
const HEADROOM = 1.15;

/* The longest side of a canvas and the most px of one: past these a phone draws nothing, or runs out of memory */
const MAX_SIDE = 8192, PAGE_PX = 8e6, TILE_PX = 6e6;

const DPR = Math.min(window.devicePixelRatio || 1, 2);

/* How wide the page is in the phone's own px, or nought where the numbers for it make no sense */
function physicalWidth() {
  const vv = window.visualViewport, dpr = window.devicePixelRatio || 1;
  if (!vv || !(vv.width > 0)) return 0;
  const seen = vv.width * dpr * (vv.scale > 0 ? vv.scale : 1), screen = window.screen && window.screen.width > 0 ? window.screen.width * dpr : 0;
  return !screen || seen > screen * 1.05 || seen < screen * 0.25 ? 0 : seen;
}

/* The phone's px to a CSS px: with the whole width on screen, times the headroom, and as it now is */
function baseScale() {
  const w = physicalWidth();
  return w ? Math.min(w / PAGE_WIDTH * HEADROOM, DPR) : DPR;
}

function liveScale() {
  const vv = window.visualViewport, w = physicalWidth();
  if (!vv || !(vv.width > 0)) return DPR;
  return w ? w / vv.width : DPR * PAGE_WIDTH / vv.width;
}

/* By how much a canvas has to be less than [w] by [h] to be allowed */
function within(w, h, most) {
  return Math.min(1, MAX_SIDE / w, MAX_SIDE / h, Math.sqrt(most / (w * h)));
}

/* ---- The pages ---- */

/* Pages drawn at once of those on screen, and of those near it, and how far from it, in pages, that is */
const AT_ONCE = 3, NEAR_AT_ONCE = 2, DRAW = 3;

/* The px of all the pages that stay drawn, four bytes each, and of the small pictures that stand for the rest */
const FEW = navigator.deviceMemory <= 3, MOST_PX = FEW ? 24e6 : 40e6, ROUGH_PX = FEW ? 6e6 : 14e6;

/* The width of a small picture, and how many pages on and back they are made for while there is nothing else to do */
const ROUGH_WIDE = 400, ROUGH_ON = 12, ROUGH_BACK = 12;

let doc = null, texts = null, night = !!window.vwNight, ready = false, locked = false;
let slots = [], sizes = [], queue = [], tiles = [], busy = 0, held = false;

/* The height of the first page, by which the rest are measured until they are known */
let pitch = PAGE_WIDTH * 1.414;

function makeSlot(n) {
  const box = document.createElement("div"), canvas = document.createElement("canvas"), text = document.createElement("div"), gap = document.createElement("div");
  box.className = "pg vw-page";
  text.className = "textLayer";
  gap.className = "vw-gap";
  box.append(canvas, text, gap);
  // blank, queued, drawing or drawn. again: drawn before, and that picture stays until the new one is there
  const slot = {
    n, box, canvas, text, state: "blank", again: false, gone: false, mode: null, shrink: 1, page: null, size: null, layer: null,
    // near: within reach of the screen. worded: its words are laid over it, or being. done: they are there. rough: its small picture.
    near: false, worded: false, done: false, rough: null, task: null, fresh: null, tile: null, coming: null, pictures: null, links: null, waits: []
  };
  box.vwSlot = slot;
  return slot;
}

/* Page [slot] has the size of [viewport] */
function shape(slot, viewport) {
  if (slot.size) return;
  slot.size = viewport;
  const h = PAGE_WIDTH * viewport.height / viewport.width, size = sizes[slot.n - 1];
  slot.box.style.aspectRatio = String(viewport.width / viewport.height);
  if (Math.abs(size.h - h) < 0.5) return;
  size.h = h;
  if (held) later();
}

let resizing = 0;
function later() {
  if (!resizing) resizing = requestAnimationFrame(() => { resizing = 0; vwView.resized(); });
}

/* Nothing where page [n] and the one before it have their sizes, or else a promise that they have */
function shapes(n) {
  const without = [n - 1, n].filter((k) => k >= 1 && !slots[k - 1].size);
  return without.length ? Promise.all(without.map((k) => doc.getPage(k).then((page) => shape(slots[k - 1], page.getViewport({ scale: 1 })), () => {}))) : null;
}

function onScreen(slot) {
  const vv = window.visualViewport, r = slot.box.getBoundingClientRect(), top = vv ? vv.offsetTop : 0, left = vv ? vv.offsetLeft : 0;
  return r.bottom > top && r.top < top + (vv ? vv.height : innerHeight) && r.right > left && r.left < left + (vv ? vv.width : innerWidth);
}

function want(slot) {
  slot.near = true;
  slot.gone = false;
  if (slot.state !== "blank") return;
  slot.state = "queued";
  queue.push(slot);
}

function unwant(slot) {
  slot.near = false;
  if (slot.waits.length) return;
  if (slot.state === "queued") {
    queue = queue.filter((s) => s !== slot);
    if (slot.again) blank(slot); else slot.state = "blank";
  } else if (slot.state === "drawing") {
    slot.gone = true;
    if (slot.task) slot.task.cancel();
  }
}

function empty(canvas) {
  if (canvas) canvas.width = canvas.height = 0;
}

/* The small picture that is seen in place of a page until it is drawn */
function rough(slot, from, mode) {
  if (slot.rough && slot.rough.mode === mode) return;
  dropRough(slot);
  const canvas = document.createElement("canvas"), by = Math.min(1, ROUGH_WIDE / from.width);
  canvas.className = "rough";
  canvas.width = Math.max(1, Math.round(from.width * by));
  canvas.height = Math.max(1, Math.round(from.height * by));
  canvas.getContext("2d", { alpha: false }).drawImage(from, 0, 0, canvas.width, canvas.height);
  slot.rough = { canvas, mode };
  slot.box.prepend(canvas);
  trim(ROUGH_PX, (one) => one.rough && one.rough.canvas, dropRough, slot);
}

function dropRough(slot) {
  if (!slot.rough) return;
  slot.rough.canvas.remove();
  empty(slot.rough.canvas);
  slot.rough = null;
}

/* How far the middle of a page is from the middle of the screen */
function far(slot) {
  const r = slot.box.getBoundingClientRect();
  return Math.abs(r.top + r.height / 2 - innerHeight / 2) + Math.abs(r.left + r.width / 2 - innerWidth / 2);
}

/* Lets go of the canvases furthest away until those left have no more than [most] px, but not of the one of [last] */
function trim(most, canvasOf, drop, last) {
  let sum = 0;
  const all = slots.filter((slot) => canvasOf(slot)).map((slot) => { const c = canvasOf(slot), px = c.width * c.height; sum += px; return { slot, px }; });
  if (sum <= most) return;
  all.forEach((one) => { one.far = far(one.slot); });
  all.sort((a, b) => b.far - a.far).forEach((one) => {
    if (sum <= most || one.slot === last) return;
    drop(one.slot);
    if (!canvasOf(one.slot)) sum -= one.px;
  });
}

const drawnCanvas = (slot) => slot.state === "drawn" ? slot.canvas : null;
const trimPages = () => trim(MOST_PX, drawnCanvas, (slot) => { if (!slot.near && !slot.waits.length) blank(slot); });

function blank(slot) {
  if (slot.state === "drawn" && slot.mode === night && slot.canvas.width) rough(slot, slot.canvas, slot.mode);
  // Another in its place: an opaque one with no px is black, over the small picture too
  put(slot, document.createElement("canvas"));
  empty(slot.fresh);
  dropTile(slot);
  if (slot.layer) slot.layer.cancel();
  texts.drawn(slot.n - 1, null);
  slot.text.replaceChildren();
  if (slot.page) slot.page.cleanup();
  Object.assign(slot, { again: false, state: "blank", mode: null, fresh: null, layer: null, worded: false, done: false, pictures: null, dark: false, page: null });
}

/* What is on screen first, sharp again after that, and then the nearest, those the reader is on the way to before those left behind */
function pump() {
  if (!queue.length && !tiles.length) { soonRest(); return; }
  const lie = new Map(queue.map((slot) => [slot, onScreen(slot)]));
  const behind = (slot) => { const r = slot.box.getBoundingClientRect(); return (r.top + r.height / 2 - innerHeight / 2 + r.left + r.width / 2 - innerWidth / 2) * way < 0; };
  const nearest = (among) => among.reduce((best, slot) => { const d = far(slot) * (behind(slot) ? 2 : 1); return !best || d < best.d ? { slot, d } : best; }, null);
  while (busy < AT_ONCE) {
    const here = nearest(queue.filter((slot) => lie.get(slot)));
    if (!here && tiles.length) { drawTile(tiles.shift()); continue; }
    const next = here || (busy < NEAR_AT_ONCE ? nearest(queue) : null);
    if (!next) return;
    queue.splice(queue.indexOf(next.slot), 1);
    draw(next.slot);
  }
}

/* Draws a page that is drawn again, for the night or another size. One out of sight is let go of, and drawn if it is near. */
function redraw(slot, near) {
  if (slot.state !== "drawn") return;
  if (!onScreen(slot)) {
    blank(slot);
    if (near) want(slot);
    return;
  }
  dropTile(slot);
  slot.again = true;
  slot.state = "queued";
  queue.push(slot);
}

async function draw(slot) {
  slot.state = "drawing";
  busy++;
  const mode = night, at = shrink;
  try {
    const page = slot.page = await doc.getPage(slot.n);
    if (slot.gone) throw new Error("gone by");
    const size = page.getViewport({ scale: 1 }), css = PAGE_WIDTH / size.width;
    shape(slot, size);
    let scale = css * at * baseScale();
    scale *= within(size.width * scale, size.height * scale, PAGE_PX);
    const viewport = size.clone({ scale }), canvas = document.createElement("canvas");
    canvas.width = Math.max(1, viewport.width);
    canvas.height = Math.max(1, viewport.height);
    slot.fresh = canvas;
    const ctx = canvas.getContext("2d", { alpha: false });
    ctx.fillStyle = "#fff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    slot.task = page.render({ canvasContext: ctx, viewport, recordImages: mode });
    // One that takes long is seen as it comes, where there is nothing else to see. At night it would be white till the end.
    const early = mode || slot.again || slot.rough ? 0 : setTimeout(() => { if (slot.fresh === canvas) put(slot, canvas); }, SLOW);
    try { await slot.task.promise; } finally { clearTimeout(early); }
    if (mode) {
      const quads = imageQuads(page, canvas.width, 0, canvas.height, 0), sample = sampleOf(ctx);
      slot.pictures = quads.map((q) => !looksLikePaper(sample, q));
      const keep = quads.filter((q, i) => slot.pictures[i]);
      slot.dark = isDark(sample, keep);
      if (!slot.dark) turnOver(ctx, keep);
    }
    put(slot, canvas);
    Object.assign(slot, { mode, shrink: at, fresh: null, again: false, state: "drawn" });
    if (slot.gone) blank(slot);
    else if (slot.mode !== night || !sizedForNow(slot)) redraw(slot, true);
    else {
      // A picture for a list of files needs no words
      if (vwThumb || slot.layer) finish(slot);
      else if (slot.waits.length || sought && sought.part === slot.n - 1) word(slot);
      soonRest();
      soonSharp();
      trimPages();
    }
  } catch (e) {
    const failed = !slot.gone && slot.page && !(e instanceof pdfjsLib.RenderingCancelledException);
    if (failed) console.warn("Page " + slot.n + " could not be drawn", e);
    blank(slot);
    if (failed || !slot.gone) slot.waits.splice(0).forEach((go) => go());
  }
  slot.task = null;
  busy--;
  pump();
}

function put(slot, canvas) {
  const old = slot.canvas;
  if (old === canvas) return;
  slot.box.replaceChild(canvas, old);
  slot.canvas = canvas;
  empty(old);
}

/* ---- While the reader rests ---- */

/* How long a page may take before what there is of it is shown, and how long without scrolling is a rest, in ms */
const SLOW = 250, REST = 120;

/* Which way the reader last went, one or minus one, and when */
let way = 1, went = 0, wasAt = 0, resting = 0, making = false;

addEventListener("scroll", () => {
  const now = held ? pages.scrollTop + pages.scrollLeft : scrollY;
  if (now !== wasAt) way = now > wasAt ? 1 : -1;
  wasAt = now;
  went = performance.now();
  soonRest();
}, { passive: true, capture: true });

function soonRest() {
  if (vwThumb || resting) return;
  resting = setTimeout(rest, REST);
}

const scrolling = () => performance.now() - went < REST;

/* What slows scrolling down waits for its end: the words over the pages, one page at a time, and then small pictures of the pages to come */
async function rest() {
  resting = 0;
  if (!ready || making) return;
  if (scrolling()) { soonRest(); return; }
  const next = slots.filter((slot) => slot.state === "drawn" && !slot.worded).map((slot) => ({ slot, d: far(slot) })).sort((a, b) => a.d - b.d)[0];
  making = true;
  if (next) await word(next.slot);
  const more = !!next || !busy && !queue.length && await roughOne();
  making = false;
  if (more) soonRest();
}

/* Lays the words over a page that is drawn, and tells those who wait for it */
async function word(slot) {
  if (slot.worded) return;
  slot.worded = true;
  const page = slot.page;
  linksOf(slot);
  await words(slot, page, slot.size.clone({ scale: PAGE_WIDTH / slot.size.width }));
  if (slot.state !== "blank" && slot.page === page) finish(slot);
}

function finish(slot) {
  slot.done = true;
  slot.waits.splice(0).forEach((go) => go());
  seen(slot);
}

/* Makes the small picture of the next page that has none, or says there is none to make */
async function roughOne() {
  const here = (vwView.page() || 1) - 1, order = [];
  for (let k = 1; k <= ROUGH_ON; k++) order.push(here + way * k);
  for (let k = 1; k <= ROUGH_BACK; k++) order.push(here - way * k);
  const slot = order.map((i) => slots[i]).find((one) => one && one.state === "blank" && !one.rough && !one.unmade);
  if (!slot) return false;
  const mode = night, canvas = document.createElement("canvas");
  try {
    const page = await doc.getPage(slot.n), size = page.getViewport({ scale: 1 }), viewport = size.clone({ scale: ROUGH_WIDE / size.width * within(ROUGH_WIDE, ROUGH_WIDE * size.height / size.width, 1e6) });
    shape(slot, size);
    canvas.width = Math.max(1, viewport.width);
    canvas.height = Math.max(1, viewport.height);
    const ctx = canvas.getContext("2d", { alpha: false });
    await page.render({ canvasContext: ctx, viewport, recordImages: mode }).promise;
    if (mode) {
      const sample = sampleOf(ctx), keep = imageQuads(page, canvas.width, 0, canvas.height, 0).filter((q) => !looksLikePaper(sample, q));
      if (!isDark(sample, keep)) turnOver(ctx, keep);
    }
    if (mode === night && slot.state !== "drawn") rough(slot, canvas, mode);
    if (slot.state === "blank") page.cleanup();
  } catch (e) {
    slot.unmade = true;
  }
  empty(canvas);
  return true;
}

let nearby = null;

/* Draws the pages near the screen, by where they are now set out. Those that go far are let go of by trimPages(). */
function observe() {
  if (nearby) nearby.disconnect();
  const around = (many) => {
    const px = Math.round(many * pitch * (held ? 0.5 : shrink)) + "px";
    return { root: held ? pages : null, rootMargin: held ? px : px + " 0px" };
  };
  nearby = new IntersectionObserver((seen) => {
    seen.forEach((one) => (one.isIntersecting ? want : unwant)(one.target.vwSlot));
    pump();
  }, around(DRAW));
  slots.forEach((slot) => nearby.observe(slot.box));
}

/* A promise that page [n] is drawn, words and all, or cannot be */
function drawnSoon(n) {
  const slot = slots[n - 1];
  if (!slot || slot.done) return Promise.resolve();
  return new Promise((go) => {
    const near = slot.near;
    slot.waits.push(go);
    want(slot);
    slot.near = near;
    if (slot.state === "drawn") word(slot); else pump();
  });
}

/* An app that draws the WebView into a picture of its own gets none of its canvases, so for as long as it does an image of page [n] lies over it */
let stood = null;

async function standIn(n) {
  const slot = slots[n - 1], shaped = slot && shapes(n);
  if (shaped) await shaped;
  await drawnSoon(n);
  standDown();
  if (!slot || slot.state !== "drawn") return;
  const img = stood = new Image();
  img.className = "tile";
  // At once, where toBlob waits for a moment with nothing else to do, which was four seconds
  img.src = slot.canvas.toDataURL();
  await img.decode().catch(() => {});
  if (stood === img) slot.box.insertBefore(img, slot.text);
}

function standDown() {
  if (stood) stood.remove();
  stood = null;
}

/* ---- Night ---- */

/* Where the page's pictures are, each as four corners on a canvas whose place and size are given */
function imageQuads(page, sx, ox, sy, oy) {
  const raw = page.imageCoordinates || [], out = [];
  for (let i = 0; i + 5 < raw.length; i += 6) {
    const [ax, ay, bx, by, cx, cy] = [0, 1, 2, 3, 4, 5].map((k) => k % 2 ? Math.round(raw[i + k] * sy + oy) : Math.round(raw[i + k] * sx + ox));
    if ((bx - ax) * (cy - ay) !== (by - ay) * (cx - ax)) out.push([ax, ay, bx, by, bx + cx - ax, by + cy - ay, cx, cy]);
  }
  return out;
}

let small = null;

/* The canvas made small, to be looked at px by px */
function sampleOf(ctx) {
  const { width, height } = ctx.canvas, w = Math.max(1, Math.min(256, width)), h = Math.max(1, Math.round(w * height / width));
  small = small || document.createElement("canvas");
  small.width = w;
  small.height = h;
  const to = small.getContext("2d", { willReadFrequently: true });
  to.drawImage(ctx.canvas, 0, 0, w, h);
  return { w, h, data: to.getImageData(0, 0, w, h).data, sx: w / width, sy: h / height };
}

/* The px of [sample] from the first to the last that [q] reaches, across and down */
function reach(sample, q) {
  const xs = [q[0], q[2], q[4], q[6]].map((x) => x * sample.sx), ys = [q[1], q[3], q[5], q[7]].map((y) => y * sample.sy);
  return [Math.max(0, Math.floor(Math.min(...xs))), Math.min(sample.w, Math.ceil(Math.max(...xs))), Math.max(0, Math.floor(Math.min(...ys))), Math.min(sample.h, Math.ceil(Math.max(...ys)))];
}

/*
 * Whether a page is dark by itself, and so is left as it is at night: most of what is round its [pictures], or of all
 * where they leave little. Where cards on it make that a near thing, its edge tells the paper from the cards.
 */
function isDark(sample, pictures) {
  const { w, h, data } = sample, under = new Uint8Array(w * h);
  pictures.forEach((q) => {
    const [x0, x1, y0, y1] = reach(sample, q);
    for (let y = y0; y < y1; y++) if (x1 > x0) under.fill(1, y * w + x0, y * w + x1);
  });
  let n = 0, dark = 0, allDark = 0, edge = 0, darkEdge = 0;
  for (let i = 0, o = 0; i < under.length; i++, o += 4) {
    const is = data[o] * 0.3 + data[o + 1] * 0.59 + data[o + 2] * 0.11 < 90 ? 1 : 0;
    allDark += is;
    if (!under[i]) { n++; dark += is; }
    const x = i % w;
    if (x < 3 || x >= w - 3 || i < 3 * w || i >= (h - 3) * w) { edge++; darkEdge += is; }
  }
  const part = n > under.length * 0.1 ? dark / n : allDark / under.length;
  return part > 0.5 || part > 0.35 && darkEdge > edge / 2;
}

/* Whether a picture is of paper, a scanned page, which is to be turned over with the rest: pale and with little colour */
function looksLikePaper(sample, q) {
  const [x0, x1, y0, y1] = reach(sample, q);
  let pale = 0, colour = 0, n = 0;
  for (let y = y0; y < y1; y++) {
    for (let x = x0; x < x1; x++) {
      const o = (y * sample.w + x) * 4, d = sample.data, most = Math.max(d[o], d[o + 1], d[o + 2]), least = Math.min(d[o], d[o + 1], d[o + 2]);
      if (least > 204) pale++;
      if (most) colour += (most - least) / most;
      n++;
    }
  }
  return n >= 4 && colour / n < 0.15 && pale / n > 0.25;
}

/* Dark for light over the canvas, but for the pictures in [keep] */
function turnOver(ctx, keep) {
  const { width, height } = ctx.canvas;
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.globalAlpha = 1;
  ctx.globalCompositeOperation = "source-over";
  keep.forEach((q) => {
    ctx.beginPath();
    ctx.rect(0, 0, width, height);
    ctx.moveTo(q[0], q[1]);
    ctx.lineTo(q[2], q[3]);
    ctx.lineTo(q[4], q[5]);
    ctx.lineTo(q[6], q[7]);
    ctx.closePath();
    ctx.clip("evenodd");
  });
  ctx.filter = "url(#vw-invert)";
  ctx.drawImage(ctx.canvas, 0, 0);
  ctx.restore();
}

function setNight(on) {
  if (on === night) return;
  night = on;
  root.classList.toggle("vw-night", on);
  slots.forEach(dropRough);
  slots.forEach((slot) => { if (slot.mode !== night) redraw(slot, true); });
  pump();
}

/* ---- Sharp after a zoom ---- */

function shed(tile) {
  if (!tile) return;
  if (tile.task) tile.task.cancel();
  tile.task = null;
  tile.canvas.remove();
  empty(tile.canvas);
}

function dropTile(slot) {
  shed(slot.coming);
  shed(slot.tile);
  slot.coming = slot.tile = null;
}

/* Draws the piece of a page [at] says, and lays it over the page's own picture */
async function drawTile(at) {
  const slot = at.slot;
  if (slot.state !== "drawn" || !slot.page) return;
  shed(slot.coming);
  const canvas = document.createElement("canvas"), mode = night, k = at.k, tile = slot.coming = Object.assign({ canvas, task: null }, at);
  canvas.className = "tile";
  canvas.setAttribute("aria-hidden", "true");
  canvas.width = at.wide;
  canvas.height = at.high;
  const ctx = canvas.getContext("2d", { alpha: false });
  busy++;
  try {
    tile.task = slot.page.render({
      canvasContext: ctx, recordImages: mode, viewport: slot.size.clone({ scale: at.boxW / slot.size.width * k }), transform: [1, 0, 0, 1, -at.x * k, -at.y * k]
    });
    await tile.task.promise;
    tile.task = null;
    if (slot.coming !== tile || mode !== night) throw new Error("gone by");
    slot.coming = null;
    if (mode && !slot.dark) turnOver(ctx, imageQuads(slot.page, at.boxW * k, -at.x * k, at.boxH * k, -at.y * k).filter((q, i) => !slot.pictures || slot.pictures[i]));
    // In parts of the box, whose own size is no whole number
    canvas.style.cssText = "left:" + at.x / at.boxW * 100 + "%;top:" + at.y / at.boxH * 100 + "%;width:" + at.w / at.boxW * 100 + "%;height:" + at.h / at.boxH * 100 + "%";
    slot.box.insertBefore(canvas, slot.text);
    shed(slot.tile);
    slot.tile = tile;
  } catch (e) {
    tile.task = null;
    if (slot.coming === tile) slot.coming = null;
    shed(tile);
  }
  busy--;
  pump();
}

/* Draws again what is on screen of the pages whose own picture is not sharp enough for the zoom */
function sharpen() {
  const vv = window.visualViewport;
  if (!ready || !vv || !(vv.width > 0)) return;
  tiles = [];
  const k = liveScale(), top = vv.offsetTop, left = vv.offsetLeft, bottom = top + vv.height, right = left + vv.width;
  slots.forEach((slot) => {
    if (slot.state !== "drawn") return;
    const box = slot.box.getBoundingClientRect();
    const x0 = Math.max(box.left, left) - box.left, y0 = Math.max(box.top, top) - box.top;
    const w0 = Math.min(box.right, right) - box.left - x0, h0 = Math.min(box.bottom, bottom) - box.top - y0;
    if (!(w0 > 0 && h0 > 0) || k <= slot.canvas.width / box.width * 0.9) { dropTile(slot); return; }
    // And a little more all round, to be scrolled into
    const room = Math.max(0, Math.min(0.2, (Math.sqrt(TILE_PX / (w0 * k * h0 * k)) - 1) / 2));
    const x1 = Math.max(0, x0 - w0 * room), y1 = Math.max(0, y0 - h0 * room);
    const w1 = Math.min(box.width, x0 + w0 * (1 + room)) - x1, h1 = Math.min(box.height, y0 + h0 * (1 + room)) - y1;
    const by = k * within(w1 * k, h1 * k, TILE_PX), px = Math.floor(x1 * by), py = Math.floor(y1 * by);
    const wide = Math.min(Math.ceil((x1 + w1) * by), Math.floor(box.width * by)) - px, high = Math.min(Math.ceil((y1 + h1) * by), Math.floor(box.height * by)) - py;
    if (!(wide > 0 && high > 0)) { dropTile(slot); return; }
    const covers = (t) => t && Math.abs(t.k - by) <= t.k * 0.15 && t.x <= x0 + 0.5 && t.y <= y0 + 0.5 && t.x + t.w >= x0 + w0 - 0.5 && t.y + t.h >= y0 + h0 - 0.5;
    if (covers(slot.tile) || covers(slot.coming)) return;
    tiles.push({ slot, x: px / by, y: py / by, w: wide / by, h: high / by, wide, high, k: by, boxW: box.width, boxH: box.height, off: Math.abs(box.top + box.height / 2 - (top + bottom) / 2) });
  });
  tiles.sort((a, b) => a.off - b.off);
  tiles.splice(4);
  pump();
}

let sharpening = 0;
function soonSharp() {
  clearTimeout(sharpening);
  sharpening = setTimeout(sharpen, 150);
}

addEventListener("scroll", soonSharp, { passive: true, capture: true });
if (window.visualViewport) {
  visualViewport.addEventListener("scroll", soonSharp, { passive: true });
  visualViewport.addEventListener("resize", soonSharp, { passive: true });
}

/* ---- Smaller than the screen's width ---- */

/* The least, how much of the width the pages take, and the most of it they may, which is less than all where a whole page is to show */
const LEAST = 0.25;
let shrink = 1, full = 1;

function sizedForNow(slot) {
  const by = slot.shrink / shrink;
  return by < 1.25 && by > 0.8;
}

const columnTop = () => slots[0].box.getBoundingClientRect().top;
const limited = (to) => Math.min(full, Math.max(Math.min(LEAST, full), to));

/* The pages at [to] of the width, with what is [at] px down them still at [y] on the screen */
function settle(to, at, y) {
  pages.style.transform = pages.style.transformOrigin = "";
  pages.classList.remove("vw-moving");
  const was = shrink;
  shrink = limited(to);
  root.style.setProperty("--vw-shrink", String(shrink));
  if (y !== undefined) window.scrollBy(0, columnTop() + at * shrink - y);
  if (shrink === was) return;
  if (ready) observe();
  slots.forEach((slot) => { if (!sizedForNow(slot)) redraw(slot, false); });
  pump();
  vwView.soon();
  soonSharp();
}

const under = (y) => (y - columnTop()) / shrink;

/* To [percent] of the size at which they are as wide as they may be */
function shrinkTo(percent) {
  if (held) return;
  const y = innerHeight / 2;
  settle(full * percent / 100, under(y), y);
}

let pinch = null;
const apart = (e) => Math.max(1, Math.hypot(e.touches[0].clientX - e.touches[1].clientX, e.touches[0].clientY - e.touches[1].clientY));
const between = (e) => (e.touches[0].clientY + e.touches[1].clientY) / 2;

/* Whether all of the width is on screen, below which the WebView itself does not zoom */
const zoomedOut = () => !window.visualViewport || visualViewport.width >= innerWidth - 0.5;

document.addEventListener("touchstart", (e) => {
  if (ready && !held && e.touches.length === 2) pinch = { apart: apart(e), from: shrink, to: shrink, on: false, at: 0, y0: between(e), y: between(e), scrolled: scrollY };
}, { passive: true });

/* While the fingers move the pages are scaled as a picture, and are set out at their new size once they lift */
document.addEventListener("touchmove", (e) => {
  if (!pinch || e.touches.length !== 2) return;
  const d = apart(e), y = between(e);
  if (!pinch.on) {
    if (!zoomedOut() || shrink >= full && d >= pinch.apart) {
      Object.assign(pinch, { apart: d, y0: y, scrolled: scrollY });
      return;
    }
    pinch.on = true;
    pinch.at = under(y);
    pages.style.transformOrigin = "50% " + (y - pages.getBoundingClientRect().top) + "px";
    pages.classList.add("vw-moving");
  }
  pinch.y = y;
  pinch.to = limited(pinch.from * d / pinch.apart);
  pages.style.transform = "translate(0px," + (y - pinch.y0 + scrollY - pinch.scrolled) + "px) scale(" + pinch.to / pinch.from + ")";
}, { passive: true });

function lifted(e) {
  if (!pinch || e.touches.length > 1) return;
  const was = pinch;
  pinch = null;
  if (was.on) settle(was.to, was.at, was.y);
}
document.addEventListener("touchend", lifted, { passive: true });
document.addEventListener("touchcancel", lifted, { passive: true });

/* Smaller than that, two taps bring them back to it. From there on they are the app's. */
document.addEventListener("dblclick", (e) => {
  if (ready && !held && shrink < full - 0.001) settle(full, under(e.clientY), e.clientY);
});

/* ---- The words over a page ---- */

/* The phone's own text size, by which the WebView multiplies every font size, is measured and taken out again */
(function () {
  const probe = document.createElement("div");
  probe.style.cssText = "position:absolute;visibility:hidden;font-size:100px";
  document.body.append(probe);
  const zoom = parseFloat(getComputedStyle(probe).fontSize) / 100;
  probe.remove();
  if (zoom > 0 && zoom !== 1) root.style.setProperty("--vw-text-zoom", String(zoom));
})();

async function words(slot, page, viewport) {
  slot.text.style.setProperty("--total-scale-factor", String(viewport.scale * (viewport.userUnit || 1)));
  const layer = slot.layer = new pdfjsLib.TextLayer({ textContentSource: withFonts(page.streamTextContent()), container: slot.text, viewport });
  try {
    await Promise.all([layer.render(), texts.read(slot.n - 1)]);
    if (slot.layer !== layer) return;
    fillRows(slot.text, layer.textDivs);
    texts.drawn(slot.n - 1, layer.textDivs);
  } catch (e) {
    if (slot.layer === layer) slot.layer = null;
    slot.text.replaceChildren();
  }
}

/* The words set in the page's own fonts, which PDF.js has loaded, and so measured closer than in the phone's */
function withFonts(stream) {
  let loaded = null;
  return stream.pipeThrough(new TransformStream({
    transform(chunk, to) {
      Object.entries(chunk.styles || {}).forEach(([key, style]) => {
        if (!loaded) loaded = new Set([...document.fonts].filter((face) => face.status === "loaded").map((face) => String(face.family).replace(/^(["'])(.*)\1$/, "$2")));
        if (style.fontFamily && loaded.has(key)) style.fontFamily = '"' + key + '", ' + style.fontFamily;
      });
      to.enqueue(chunk);
    }
  }));
}

/*
 * Pads each word out to those round it, so that there is no place on a page between words. A finger that
 * drags a selection over such a place is over the whole page, and all of it would be selected at once.
 */
function fillRows(container, divs) {
  const layer = container.getBoundingClientRect(), least = parseFloat(container.style.getPropertyValue("--min-font-size")) || 1, by = layer.width / (PAGE_WIDTH * shrink) || 1, all = by * shrink;
  const css = (px) => "calc(" + px.toFixed(2) + "px * var(--vw-shrink))", boxes = [], rows = [];
  divs.forEach((el) => {
    if (parseFloat(el.style.getPropertyValue("--rotate"))) return;
    const r = el.getBoundingClientRect();
    if (r.height) boxes.push({ el, top: r.top, bottom: r.bottom, left: r.left, right: r.right, sx: (parseFloat(el.style.getPropertyValue("--scale-x")) || 1) / least });
  });
  if (boxes.length < 2) return;
  boxes.sort((a, b) => a.top - b.top || a.left - b.left).forEach((b) => {
    const row = rows[rows.length - 1];
    if (!row || b.top - row.top > 2 * all) rows.push({ top: b.top, bottom: b.bottom, items: [b] });
    else { row.bottom = Math.max(row.bottom, b.bottom); row.items.push(b); }
  });
  rows.forEach((row, i) => {
    const up = (i ? (row.top - rows[i - 1].bottom) / 2 : row.top - layer.top) / all;
    const floor = i + 1 < rows.length ? row.bottom + (rows[i + 1].top - row.bottom) / 2 : layer.bottom;
    row.items.sort((a, b) => a.left - b.left).forEach((it, k) => {
      const style = it.el.style, down = (floor - it.bottom) / all, on = ((k + 1 < row.items.length ? row.items[k + 1].left : layer.right) - it.right) / all;
      if (down > 0.5) style.paddingBottom = css(down * least);
      if (up > 0.5) { style.paddingTop = css(up * least); style.marginTop = css(-up); }
      if (on > 1) style.paddingRight = css(on / it.sx);
    });
    const first = row.items[0], before = (first.left - layer.left) / all;
    if (before > 1) { first.el.style.paddingLeft = css(before / first.sx); first.el.style.marginLeft = css(-before); }
  });
}

/* A selection dragged to the edge of the screen scrolls on, which the WebView does not do by itself here */
const EDGE_DP = 50, STEP = 10;
let dragged = null;
document.addEventListener("selectionchange", () => {
  const chosen = window.getSelection(), vv = window.visualViewport;
  if (!chosen || !chosen.rangeCount || chosen.isCollapsed || !vv || !vv.height) { dragged = null; return; }
  let rect = null;
  try {
    const end = document.createRange();
    end.setStart(chosen.focusNode, chosen.focusOffset);
    rect = end.getClientRects()[0] || (chosen.focusNode.nodeType === 1 ? chosen.focusNode.getBoundingClientRect() : null);
  } catch (e) { /* it has gone with its page */ }
  if (!rect) { dragged = null; return; }
  const by = held ? pages : window, y = rect.bottom + (held ? pages.scrollTop : scrollY), was = dragged;
  dragged = { y, t: performance.now() };
  if (!was || dragged.t - was.t > 700) return;
  const band = EDGE_DP / vv.scale, low = vv.offsetTop + vv.height - band, high = vv.offsetTop + band;
  if (y - was.y >= -2 && rect.bottom > low) by.scrollBy(0, Math.min(Math.max(rect.bottom - low, STEP), band));
  else if (y - was.y <= 2 && rect.top < high) by.scrollBy(0, -Math.min(Math.max(high - rect.top, STEP), band));
});

/* ---- Going to words ---- */

/* The words gone to on a page that is yet to be drawn, and where the reader then was */
let sought = null;

/* Scrolls so that [rect] on [slot] is at the [block] of what the bars leave of the screen, at any zoom */
function bringToView(slot, rect, block) {
  const box = slot.box.getBoundingClientRect(), by = box.width / slot.box.offsetWidth || 1, vv = window.visualViewport, side = vv.width / 12;
  const mark = document.createElement("div"), across = Math.min(1, vv.width / innerWidth);
  mark.style.cssText = "position:absolute;left:" + (rect.left - box.left) / by + "px;top:" + (rect.top - box.top) / by + "px;width:" + rect.width / by + "px;height:" + rect.height / by + "px;scroll-margin:0 " + side + "px";
  slot.box.append(mark);
  // Zoomed in, the bars cover as much of the screen and so less of the page
  if (across < 0.999) { root.style.scrollPaddingTop = vwTopPx * across + "px"; root.style.scrollPaddingBottom = vwFootPx * across + "px"; }
  mark.scrollIntoView({ block, inline: rect.width + 2 * side > vv.width ? "start" : "nearest" });
  vwView.onto(mark.getBoundingClientRect());
  root.style.scrollPaddingTop = root.style.scrollPaddingBottom = "";
  mark.remove();
}

/* Goes to the words from [from] to [to] of page [part], counted from nought: near them now, and to them once their page is drawn */
function goTo(part, from, to, quiet) {
  const slot = slots[part], range = slot && slot.state === "drawn" && slot.layer ? vwFind.rangeAt(texts.flat(part), from, to) : null, vv = window.visualViewport;
  const rect = range && range.getClientRects()[0];
  if (!slot) return;
  if (rect && (rect.height || rect.width)) {
    sought = null;
    if (quiet && vwMarks.onScreen(range)) return;
    bringToView(slot, new DOMRect(rect.left, rect.top, rect.width, rect.height), "center");
  } else {
    const shaped = shapes(part + 1), near = () => {
      const down = slot.size ? texts.downOf(part, from, slot.size) : null, box = slot.box.getBoundingClientRect();
      if (held) vwView.go(part + 1, false, true);
      if (down !== null || !onScreen(slot)) bringToView(slot, new DOMRect(box.left + box.width / 2, box.top + box.height * (down || 0), 1, 1), "center");
      sought = { part, from, to, quiet, top: vv.pageTop, left: vv.pageLeft };
    };
    near();
    if (shaped) shaped.then(() => { if (sought && sought.part === part) near(); });
    want(slot);
    if (slot.state === "drawn") word(slot); else pump();
  }
  vwView.soon();
}

/* A page has been drawn, words and all */
function seen(slot) {
  const vv = window.visualViewport;
  if (vwThumb) return;
  vwFind.paint();
  vwMarks.repaint();
  if (lit) light();
  if (sought && sought.part === slot.n - 1) {
    const to = sought;
    sought = null;
    if (Math.abs(vv.pageTop - to.top) < 1 && Math.abs(vv.pageLeft - to.left) < 1 || onScreen(slot)) goTo(to.part, to.from, to.to, to.quiet);
  }
}

/* ---- Reading aloud ---- */

/* The sentences read so far in their order, the number the first has, and the pages they are of. More are added at either end. */
const FIRST = 1e6;
let said = [], base = FIRST, from = 0, upTo = 0, lit = null, line = Promise.resolve();

async function sentence(n) {
  // Asked for before any was read
  if (said.length && base - n > FIRST / 2) base = n;
  while (n >= base + said.length && upTo < slots.length) said.push(...await texts.sentences(upTo++, vwMarks.cut));
  while (n < base) {
    if (from <= 0) { base = n; break; }
    const more = await texts.sentences(--from, vwMarks.cut);
    said.unshift(...more);
    base -= more.length;
  }
  return said[n - base];
}

async function firstHere() {
  const page = vwView.page() || 1;
  await drawnSoon(page);
  said = [];
  base = FIRST;
  from = upTo = page - 1;
  await sentence(base);
  // From the first words of the page the reader can see
  for (let k = 0; k < said.length && said[k].page === page; k++) {
    const range = rangesOf(said[k])[0], box = range && range.getBoundingClientRect();
    if (box && box.height && box.top >= vwTopPx) return base + k;
  }
  return base;
}

const rangesOf = (unit) => unit.runs.map((run) => vwFind.rangeAt(texts.flat(run[0]), run[1], run[2])).filter(Boolean);

function light() {
  vwMarks.light(rangesOf(lit));
}

function say(which) {
  line = line.then(async () => {
    const n = which === "@" ? await firstHere() : Math.floor(Number(which)), unit = await sentence(n);
    vwTellApp("say " + n + " " + (unit ? n + 1 : n) + " " + (unit ? unit.page : 0) + "\n" + (unit ? unit.text : ""));
  });
}

function reading(n) {
  line = line.then(async () => {
    lit = await sentence(n) || null;
    if (!lit) return;
    light();
    goTo(lit.runs[0][0], lit.runs[0][1], lit.runs[0][2], true);
  });
}

/* ---- Links and contents ---- */

/* What a tap may miss a link by, in dp */
const SLOP_DP = 6;

/* Reads the links of a page as it is drawn, so that a tap finds them there */
function linksOf(slot) {
  if (slot.links) return;
  slot.links = [];
  slot.page.getAnnotations({ intent: "display" }).then((all) => {
    slot.links = all.filter((a) => a.subtype === "Link" && !(a.annotationFlags & 0x22) && (a.url || a.dest || /^(Next|Prev|First|Last)Page$/.test(a.action || "")))
      .map((link) => ({ link, boxes: boxesOf(link) }));
  }).catch(() => {});
}

function boxesOf(link) {
  const q = link.quadPoints, r = link.rect, out = [];
  for (let i = 0; q && i + 8 <= q.length; i += 8) {
    const xs = [q[i], q[i + 2], q[i + 4], q[i + 6]], ys = [q[i + 1], q[i + 3], q[i + 5], q[i + 7]];
    out.push([Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)]);
  }
  return out.length ? out : [[Math.min(r[0], r[2]), Math.min(r[1], r[3]), Math.max(r[0], r[2]), Math.max(r[1], r[3])]];
}

/* What a tap does where there is a link, or null */
function linkAt(e) {
  const box = e.target.closest && e.target.closest(".pg"), slot = box && box.vwSlot;
  if (!slot || !slot.size || !slot.links || !slot.links.length) return null;
  const r = box.getBoundingClientRect(), vv = window.visualViewport, unit = slot.size.width / r.width;
  const [x, y] = slot.size.convertToPdfPoint((e.clientX - r.left) * unit, (e.clientY - r.top) * unit);
  let best = null, least = SLOP_DP * vwView.perDp() / (vv && vv.scale > 0 ? vv.scale : 1) * unit;
  slot.links.forEach((one) => one.boxes.forEach((b) => {
    const off = Math.max(b[0] - x, 0, x - b[2]) + Math.max(b[1] - y, 0, y - b[3]);
    if (off <= least) { best = one.link; least = off - 1e-6; }
  }));
  return best && (() => follow(best, slot.n));
}

function follow(link, n) {
  if (link.url) {
    // The app shows the address and opens it only if the reader says so
    const a = document.createElement("a");
    a.href = link.url;
    a.click();
  } else if (link.dest) {
    goToPlace(link.dest);
  } else {
    vwView.go({ NextPage: n + 1, PrevPage: n - 1, FirstPage: 1, LastPage: slots.length }[link.action]);
  }
}

/* The page, counted from one, that [dest] of a link or an entry is on, and the place itself, or null */
async function placeOf(dest) {
  try {
    const place = typeof dest === "string" ? await doc.getDestination(dest) : dest, to = Array.isArray(place) ? place[0] : null;
    const n = Number.isInteger(to) ? to + 1 : to && Number.isInteger(to.num) ? await doc.getPageIndex(to) + 1 : 0;
    return n >= 1 && n <= slots.length ? { n, place } : null;
  } catch (e) {
    return null;
  }
}

async function goToPlace(dest) {
  const to = await placeOf(dest);
  if (!to) return;
  const slot = slots[to.n - 1], shaped = shapes(to.n);
  if (shaped) await shaped;
  vwView.go(to.n, false, true);
  const how = to.place[1] && to.place[1].name, at = to.place.slice(2), top = { XYZ: at[1], FitH: at[0], FitBH: at[0], FitR: at[3] }[how];
  if (typeof top !== "number" || !slot.size) return;
  const down = slot.size.convertToViewportPoint(0, top)[1] / slot.size.height, vv = window.visualViewport, r = slot.box.getBoundingClientRect();
  if (down > 0.02 && down <= 1 && !(held && root.classList.contains("vw-single"))) bringToView(slot, new DOMRect(vv.offsetLeft + vv.width / 2, r.top + r.height * down, 1, 1), "start");
  vwView.soon();
}

let entries = [];

async function readContents() {
  const flat = [];
  (function walk(items, depth) {
    (items || []).forEach((item) => {
      if (flat.length >= VW_CONTENTS_MOST) return;
      flat.push({ depth, item });
      if (depth < 32) walk(item.items, depth + 1);
    });
  })(await doc.getOutline(), 0);
  const at = await Promise.all(flat.map((one) => one.item.dest ? placeOf(one.item.dest) : null));
  const made = vwContents(flat.map((one, i) => ({ depth: one.depth, place: at[i] ? at[i].n : 0, title: one.item.title, dest: one.item.dest })));
  entries = made.kept;
  if (made.message) vwTellApp(made.message);
}

/* ---- Small pages at the foot ---- */

let smalls = [], drawingSmall = false;

function smallPage(i, button, near) {
  smalls = smalls.filter((one) => one.button !== button);
  if (!near) {
    const old = button.querySelector("canvas");
    if (old) { empty(old); old.remove(); }
  } else if (!button.firstChild) {
    smalls.push({ i, button });
    drawSmalls();
  }
}

async function drawSmalls() {
  if (drawingSmall) return;
  drawingSmall = true;
  while (smalls.length) {
    // The one last come to first, and none while a page itself is to be drawn
    if (busy || queue.length) { await new Promise((go) => setTimeout(go, 60)); continue; }
    const { i, button } = smalls.pop();
    try {
      const page = await doc.getPage(i + 1), size = page.getViewport({ scale: 1 }), canvas = document.createElement("canvas");
      shape(slots[i], size);
      const viewport = size.clone({ scale: (button.clientHeight || 160) * baseScale() / HEADROOM * 1.2 / size.height });
      canvas.width = Math.max(1, viewport.width);
      canvas.height = Math.max(1, viewport.height);
      await page.render({ canvasContext: canvas.getContext("2d"), viewport }).promise;
      button.replaceChildren(canvas);
      if (slots[i].state === "blank") page.cleanup();
    } catch (e) { /* one that cannot be drawn is left white */ }
  }
  drawingSmall = false;
}

/* ---- What the rest of the page asks ---- */

window.vwFindParts = {
  count: () => slots.length,
  root: (i) => slots[i].text,
  show: (i) => slots[i].text,
  shown: () => vwView.page() - 1,
  drawn: (i) => slots[i].state === "drawn" && !!slots[i].layer,
  where: (i) => ({ place: i + 1, label: "" }),
  top: () => vwTopPx,
  bring: goTo,
  flat: (i) => texts.flat(i),
  busy: () => {
    // Asked while there is a search: the words are read then, and not before
    if (vwFind.seeking() && ready) texts.readAll(vwView.page() - 1);
    return !texts || texts.busy();
  }
};

window.vwPdfHost = {
  say,
  reading,
  quiet: () => { lit = null; },
  goTo,
  ready: standIn,
  framed: standDown
};

window.vwPageCommand = (msg) => {
  const verb = msg.charAt(0);
  if (verb === "i") setNight(msg.charAt(1) === "1");
  else if (verb === "z") shrinkTo(Number(msg.slice(1)) || 100);
  else if (verb === "e") {
    const entry = vwContentsEntry(entries, msg);
    if (entry && entry.place) goToPlace(entry.dest);
  }
};

/* ---- Opening ---- */

function askPassword(answer, reason) {
  if (!locked) vwTellApp("locked");
  locked = true;
  vwAskPassword("This PDF is password protected", reason === pdfjsLib.PasswordResponses.INCORRECT_PASSWORD, answer);
}

/* The file a piece at a time. The app hands out a piece by its address: see OmniDocInterceptor. */
class Pieces extends pdfjsLib.PDFDataRangeTransport {
  constructor(length) { super(length, null); }

  async requestDataRange(from, to) {
    try {
      const answer = await fetch(vwDocUrl() + "?from=" + from + "&to=" + to), piece = answer.ok ? await answer.bytes() : [];
      if (piece.length !== Math.min(to, this.length) - from) throw new Error("A piece of the file is missing");
      this.onDataRange(from, piece);
    } catch (e) {
      console.warn("The file could not be read at " + from, e);
      vwOpenFailed("This PDF could not be read to the end", "The file could no longer be read. Opening it again usually settles this.");
    }
  }
}

async function open() {
  const at = (path) => new URL(path, document.baseURI).href;
  // enableHWA: shadows and see-through layers are drawn where the page is, by the graphics chip, and not copied to it one by one
  const how = { enableHWA: true, cMapUrl: at("./lib/cmaps/"), cMapPacked: true, wasmUrl: at("./lib/wasm/"), iccUrl: at("./lib/iccs/"), standardFontDataUrl: at("./fonts/") };
  // A large file is read a piece at a time, as its pages are come to
  const length = Number(vwParams.get("ranged"));
  if (length > 0) Object.assign(how, { range: new Pieces(length), rangeChunkSize: 262144, disableAutoFetch: true, disableStream: true });
  else how.data = await vwFetchDoc("buffer");
  const task = pdfjsLib.getDocument(how);
  task.onPassword = askPassword;
  return task.promise;
}

function whyNot(e) {
  if (/encryption|crypto/i.test(String(e && e.message))) {
    return ["This PDF is protected in a way that cannot be opened", "It is locked, but not with a password that could be typed in here."];
  }
  switch (e && e.name) {
    case "PasswordException": return ["This PDF could not be unlocked", "The password was not accepted."];
    case "InvalidPDFException": return ["This PDF could not be opened", "This file is damaged, or is not a PDF."];
    default: return ["This PDF could not be opened", String(e && e.message || e)];
  }
}

async function start() {
  doc = await open();
  const count = vwThumb ? 1 : doc.numPages, page = await doc.getPage(1), size = page.getViewport({ scale: 1 });
  texts = pdfTexts(doc, vwFind.fold, () => vwFind.reread(), (i, page) => { if (slots[i].state === "blank") page.cleanup(); });
  pitch = PAGE_WIDTH * size.height / size.width;
  pages.style.setProperty("--pg-ratio", String(size.width / size.height));
  pages.style.setProperty("--pg-width", PAGE_WIDTH + "px");
  const all = document.createDocumentFragment();
  for (let n = 1; n <= count; n++) {
    slots.push(makeSlot(n));
    sizes.push({ w: PAGE_WIDTH, h: pitch });
    all.append(slots[n - 1].box);
  }
  shape(slots[0], size);
  pages.append(all);
  vwView.start({
    wrap: pages, items: slots.map((slot) => slot.box), sizes, own: true,
    shape: shapes, small: smallPage, link: linkAt,
    zoom100: () => held ? 1 : shrink / full,
    whole: (part) => { const was = shrink / full; full = part; settle(full * was); },
    laid: (now) => {
      const was = held;
      held = now;
      if (held && shrink !== 1) { full = 1; settle(1); }
      if (ready && was !== held) observe();
    }
  });
  const resume = Math.floor(Number(vwParams.get("resume")));
  let first = slots[0];
  if (resume > 1 && resume <= count) {
    first = slots[resume - 1];
    await shapes(resume);
    vwView.go(resume, false, true);
  }
  await new Promise((go) => { first.waits.push(go); first.state = "queued"; draw(first); });
  ready = true;
  // The picture for a list of files is drawn by the app itself
  if (vwThumb) await standIn(1);
  vwStatusDone();
  if (vwThumb) return;
  observe();
  vwView.soon();
  readContents().catch(() => { /* one that cannot be read is no list, and the pages are still fine */ });
}

if (!vwPdfBlocked) {
  start().catch((e) => {
    const said = whyNot(e);
    vwOpenFailed(said[0], said[1]);
  });
}
