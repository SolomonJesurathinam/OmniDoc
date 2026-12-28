"use strict";

/*
 * Drawing a slide: its background, then the shapes of its master, its layout and its own, each where
 * the file puts it, with the drawing code Word's drawings use (drawml.js and those beside it).
 *
 * ctx, what the shapes of one part are drawn with: deck, part, theme (with its map of colours),
 * styles (the master's text styles), number (the slide's), above(ph) (the places a shape fills,
 * nearest first), waits (what is still to come), zoom. A sheet's shapes are drawn here too, with a
 * ctx that says it is a [sheet]: see xlsx-draw.js.
 */

/* What cannot be drawn is marked where it would be, by a box that says what is missing: left blank,
   a slide reads as though the deck had nothing there */
var VW_MISSING = {
  chart: "A chart that cannot be shown here", table: "A table that cannot be shown here", diagram: "A diagram that cannot be shown here",
  object: "An object that cannot be shown here", picture: "A picture that cannot be shown here", format: "A picture in a format that cannot be shown here",
  shape: "A shape that cannot be shown here", slide: "A slide that cannot be shown here"
};

function vwPart(css, parent) {
  var el = document.createElement("div");
  el.style.cssText = css;
  if (parent) parent.appendChild(el);
  return el;
}

/* The box is lettered to the slide, so that it reads the same whatever the deck's size, and in one too small for its words is left empty */
function vwMarkMissing(box, kind) {
  var mark = vwPart("", box), slide = box.closest(".slide"), wide = slide ? slide.offsetWidth : 480;
  mark.className = "vw-missing";
  mark.textContent = VW_MISSING[kind] || VW_MISSING.shape;
  for (var size = wide / 40; size > wide / 100; size *= 0.8) {
    mark.style.fontSize = size + "px";
    if (mark.scrollHeight <= mark.clientHeight && mark.scrollWidth <= mark.clientWidth) return;
  }
  mark.textContent = "";
}

/* ---- Pictures ---- */

var VW_PICTURE_TYPES = { jpg: "jpeg", jpe: "jpeg", jfif: "jpeg", svg: "svg+xml", tif: "tiff" };

/* An address for the picture at [path], read once however many slides show it, or null where there is none */
function vwPicture(deck, path) {
  if (deck.pictures[path]) return deck.pictures[path];
  var file = deck.file(path), end = path.split(".").pop().toLowerCase();
  return deck.pictures[path] = !file ? Promise.resolve(null) : file.async("uint8array").then(function (bytes) {
    /* A metafile may be kept squeezed */
    if (bytes[0] === 0x1f && bytes[1] === 0x8b && /^(emz|wmz)$/.test(end) && typeof DecompressionStream === "function") {
      return new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream("gzip"))).arrayBuffer().then(function (b) { return new Uint8Array(b); });
    }
    return bytes;
  }).then(function (bytes) {
    if (vwIsMetafile(bytes)) return vwDrawMetafile(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
    return URL.createObjectURL(new Blob([bytes], { type: "image/" + (VW_PICTURE_TYPES[end] || end) }));
  });
}

/* A picture with one colour of it made clear, as a logo is cut from its ground */
function vwClearColor(url, from) {
  return new Promise(function (resolve) {
    var img = new Image();
    img.onerror = function () { resolve(url); };
    img.onload = function () {
      var w = img.naturalWidth, h = img.naturalHeight, canvas = document.createElement("canvas"), pen = canvas.getContext("2d");
      if (!w || !h || w * h > 16e6) { resolve(url); return; }
      canvas.width = w;
      canvas.height = h;
      pen.drawImage(img, 0, 0);
      var got = pen.getImageData(0, 0, w, h), d = got.data;
      for (var i = 0; i < d.length; i += 4) if (Math.abs(d[i] - from[0]) < 3 && Math.abs(d[i + 1] - from[1]) < 3 && Math.abs(d[i + 2] - from[2]) < 3) d[i + 3] = 0;
      pen.putImageData(got, 0, 0);
      canvas.toBlob(function (blob) { resolve(blob ? URL.createObjectURL(blob) : url); });
    };
    img.src = url;
  });
}

/* Colours changed as the file says, by a filter: greys, black and white, brightness, two tones */
function vwRecolor(blip, theme, ph) {
  var steps = [], el, grey = ".299 .587 .114 0 0 .299 .587 .114 0 0 .299 .587 .114 0 0 0 0 0 1 0";
  function matrix(values) { steps.push(["feColorMatrix", { type: "matrix", values: values }]); }
  function each(kind, of) { steps.push(["feComponentTransfer", null, ["R", "G", "B"].map(function (c, i) { return ["feFunc" + c, Object.assign({ type: kind }, of(i))]; })]); }
  if (vwAt(blip, "grayscl")) matrix(grey);
  if ((el = vwAt(blip, "biLevel"))) {
    var cut = vwNum(el, "thresh", 5e4) / 1e5;
    matrix(grey);
    each("linear", function () { return { slope: 255, intercept: vwR(-255 * cut) }; });
  }
  if ((el = vwAt(blip, "lum"))) {
    var bright = vwNum(el, "bright", 0) / 1e5, hard = vwNum(el, "contrast", 0) / 1e5, k = hard > 0 ? 1 / (1 - Math.min(hard, 0.99)) : 1 + hard;
    each("linear", function () { return { slope: vwR(k), intercept: vwR(0.5 - 0.5 * k + bright) }; });
  }
  if ((el = vwAt(blip, "duotone"))) {
    var dark = vwColor(el.children[0], theme, ph), light = vwColor(el.children[1], theme, ph);
    if (dark && light) { matrix(grey); each("table", function (i) { return { tableValues: vwR(dark.rgb[i] / 255) + " " + vwR(light.rgb[i] / 255) }; }); }
  }
  if (!steps.length) return null;
  var filter = vwSvg("filter", { id: "vw-paint-" + ++vwPaintId, "color-interpolation-filters": "sRGB", x: 0, y: 0, width: 1, height: 1 });
  steps.forEach(function (s) {
    var step = vwSvg(s[0], s[1] || {}, filter);
    (s[2] || []).forEach(function (f) { vwSvg(f[0], f[1], step); });
  });
  return filter;
}

/* Loads the picture [blip] names into an SVG image or an img. Resolves to whether there is one */
function vwLoadPicture(ctx, blip, image, tiled, ph) {
  var from = blip.getAttribute(VW_FROM), id = vwRelId(blip, "embed"), change = vwAt(blip, "clrChange");
  var part = !from || from === ctx.part.path ? Promise.resolve(ctx.part) : ctx.deck.part(from, true);
  var got = part.then(function (p) {
    var rel = p.rels[id];
    return rel && !rel.out ? vwPicture(ctx.deck, rel.path) : null;
  }).then(function (url) {
    var clear = change && vwAt(change, "clrTo"), was = clear && vwColor(clear, ctx.theme, null), old = change && vwColor(vwAt(change, "clrFrom"), ctx.theme, null);
    return url && was && old && was.alpha < 0.5 ? vwClearColor(url, old.rgb) : url;
  }).then(function (url) {
    if (!url) return false;
    var plain = image.localName === "img", filter = !plain && vwRecolor(blip, ctx.theme, ph);
    if (filter) {
      image.parentNode.parentNode.appendChild(filter);
      image.setAttribute("filter", "url(#" + filter.id + ")");
    }
    return new Promise(function (resolve) {
      /* A pattern's own image never says that it failed */
      var probe = new Image();
      probe.onload = function () {
        if (tiled) tiled(probe.naturalWidth, probe.naturalHeight);
        if (plain) image.src = url; else image.setAttribute("href", url);
        resolve(true);
      };
      probe.onerror = function () { resolve(false); };
      probe.src = url;
    });
  }).catch(function () { return false; });
  ctx.waits.push(got);
  return got;
}

/* ---- Shapes ---- */

/* What the drawing code asks for, for shapes of [ctx] in a group filled with [group] */
function vwHow(ctx, group) {
  return {
    theme: ctx.theme, group: group, line: 1.2, thin: 0.75,
    picture: function (blip, image, tiled, ph) { return vwLoadPicture(ctx, blip, image, tiled, ph); },
    link: function (el) { return vwSlideLink(ctx, el); },
    math: function (el, look) { return vwSlideMath(ctx, el, look); },
    fit: function (set) { return /Android/.test(navigator.userAgent) && !!(vwAt(set, "normAutofit") || vwAt(set, "spAutoFit")); }
  };
}

/* Where a hlinkClick leads: an address, or another slide */
function vwSlideLink(ctx, el) {
  var rel = ctx.part.rels[vwRelId(el)], action = el.getAttribute("action") || "", jump = /jump=(\w+)/.exec(action), n = ctx.number, to;
  if (jump) to = { nextslide: n + 1, previousslide: n - 1, firstslide: 1, lastslide: ctx.deck.count }[jump[1]];
  else if (rel && !rel.out && rel.type === "slide") to = ctx.deck.slides[rel.path];
  if (to >= 1 && to <= ctx.deck.count) return "#vw-slide-" + to;
  return rel && rel.out ? rel.path : null;
}

/* An equation, by KaTeX, which a deck without one never loads */
function vwSlideMath(ctx, el, look) {
  var holder = document.createElement("span");
  holder.className = "vw-math";
  holder.style.fontSize = vwR(look.size) + "pt";
  holder.style.color = vwRgba(look.color);
  ctx.waits.push(vwLoadMath().then(function () {
    if (window.katex) holder.appendChild(vwDrawMath(vwReadMath(el)));
  }).catch(function () { holder.textContent = el.textContent; }));
  return holder;
}

/* Where a shape is: its place and size in points, its turn in degrees, and which ways it is mirrored */
function vwFrame(xfrm) {
  if (!xfrm) return null;
  var off = vwAt(xfrm, "off"), ext = vwAt(xfrm, "ext");
  return {
    x: vwNum(off, "x", 0) / VW_EMU, y: vwNum(off, "y", 0) / VW_EMU, w: vwNum(ext, "cx", 0) / VW_EMU, h: vwNum(ext, "cy", 0) / VW_EMU,
    turn: vwNum(xfrm, "rot", 0) / 60000, across: vwYes(xfrm.getAttribute("flipH")), over: vwYes(xfrm.getAttribute("flipV"))
  };
}

/* A box for a shape in a group's: [map] has the group's own corner, its scale, and how it is mirrored */
var VW_FLAT = { x: 0, y: 0, kx: 1, ky: 1, across: false, over: false };

function vwPlaceShape(at, box, map) {
  /* In a group a shape on its side is stretched along its own sides, not the group's */
  var side = Math.abs(((at.turn % 180) + 180) % 180 - 90) < 45, w = at.w * (side ? map.ky : map.kx), h = at.h * (side ? map.kx : map.ky);
  var x = (at.x + at.w / 2 - map.x) * map.kx, y = (at.y + at.h / 2 - map.y) * map.ky;
  return {
    el: vwPart("position:absolute;left:" + vwR(x - w / 2) + "pt;top:" + vwR(y - h / 2) + "pt;width:" + vwR(w) + "pt;height:" + vwR(h) + "pt" + (at.turn ? ";transform:rotate(" + vwR(at.turn) + "deg)" : ""), box),
    w: w, h: h
  };
}

function vwFlip(across, over) { return "scale(" + (across ? -1 : 1) + "," + (over ? -1 : 1) + ")"; }

/* What this can draw of a choice the file offers between newer and older drawings of one thing */
function vwChoose(el) {
  var choices = vwAll(el, "Choice"), other = vwAt(el, "Fallback");
  for (var i = 0; i < choices.length; i++) if (/^(a14|p14|wps|a16|p15)$/.test(choices[i].getAttribute("Requires") || "")) return choices[i];
  return other && other.firstElementChild ? other : choices[0] || null;
}

/* Draws what is in [tree], in its order. [layer] leaves out the places a master or a layout has for slides to fill */
function vwDrawTree(tree, box, ctx, map, group, layer) {
  for (var el = tree && tree.firstElementChild; el; el = el.nextElementSibling) {
    if (el.localName === "AlternateContent") { vwDrawTree(vwChoose(el), box, ctx, map, group, layer); continue; }
    if (!/^(sp|cxnSp|pic|grpSp|graphicFrame|contentPart)$/.test(el.localName) || (layer && vwPlaceOf(el))) continue;
    var known = vwAt(el.firstElementChild, "cNvPr");
    if (known && vwYes(known.getAttribute("hidden"))) continue;
    try {
      if (el.localName === "grpSp") vwDrawGroup(el, box, ctx, map, group);
      else if (el.localName === "graphicFrame") vwDrawFrame(el, box, ctx, map);
      else if (el.localName !== "contentPart") vwDrawSlideShape(el, box, ctx, map, group);
    } catch (e) {
      /* One shape that cannot be drawn is marked, and the rest of the slide goes on */
      console.warn("pptx: " + el.localName, e);
      vwMarkFrame(el, box, map, el.localName === "graphicFrame" ? "object" : "shape");
    }
  }
}

function vwMarkFrame(el, box, map, kind) {
  var at = vwFrame(vwAt(el, "spPr/xfrm") || vwAt(el, "xfrm"));
  if (at && at.w && at.h) vwMarkMissing(vwPlaceShape(at, box, map).el, kind);
}

function vwDrawGroup(el, box, ctx, map, group) {
  var props = vwAt(el, "grpSpPr"), xfrm = vwAt(props, "xfrm"), at = vwFrame(xfrm), fill = vwFillOf(props);
  if (!at) { vwDrawTree(el, box, ctx, map, group); return; }
  var from = vwAt(xfrm, "chOff"), size = vwAt(xfrm, "chExt"), w = vwNum(size, "cx", 0) / VW_EMU || at.w, h = vwNum(size, "cy", 0) / VW_EMU || at.h, holder = vwPlaceShape(at, box, map);
  if (at.across || at.over) holder.el.style.transform += " " + vwFlip(at.across, at.over);
  vwDrawTree(el, holder.el, ctx, {
    x: vwNum(from, "x", 0) / VW_EMU, y: vwNum(from, "y", 0) / VW_EMU, kx: w ? holder.w / w : 1, ky: h ? holder.h / h : 1,
    across: map.across !== at.across, over: map.over !== at.over
  }, fill && fill.localName !== "grpFill" ? fill : group);
}

/* A picture's shape filled with it, cropped by drawing it that much larger than the shape */
function vwPictureProps(el, props) {
  var from = vwAt(el, "blipFill"), out = props.cloneNode(true), old = vwFillOf(out);
  if (!from || !vwAt(from, "blip")) return props;
  if (old) old.remove();
  var fill = from.cloneNode(true), src = vwAt(fill, "srcRect"), crop = ["l", "t", "r", "b"].map(function (k) { return vwNum(src, k, 0) / 1e5; });
  var w = 1 - crop[0] - crop[2], h = 1 - crop[1] - crop[3];
  if (src && w > 0 && h > 0) {
    var stretch = vwAt(fill, "stretch") || fill.appendChild(fill.ownerDocument.createElementNS(VW_DRAWING, "a:stretch")), rect;
    stretch.textContent = "";
    rect = stretch.appendChild(fill.ownerDocument.createElementNS(VW_DRAWING, "a:fillRect"));
    [["l", -crop[0] / w], ["r", -crop[2] / w], ["t", -crop[1] / h], ["b", -crop[3] / h]].forEach(function (p) { rect.setAttribute(p[0], Math.round(p[1] * 1e5)); });
  }
  out.appendChild(fill);
  return out;
}

function vwDrawSlideShape(el, box, ctx, map, group) {
  var ph = vwPlaceOf(el), places = ph ? ctx.above(ph) : [], props = vwShapeProps(vwAt(el, "spPr"), places), at = vwFrame(vwAt(props, "xfrm"));
  if (!at) return;
  var holder = vwPlaceShape(at, box, map), style = vwShapeStyle(el, places), how = vwHow(ctx, group), pictured = el.localName === "pic";
  if (pictured) {
    props = vwPictureProps(el, props);
    var load = how.picture;
    how.picture = function (blip, image, tiled) {
      load(blip, image, tiled).then(function (there) {
        if (there) return;
        var rel = ctx.part.rels[vwRelId(blip, "embed")];
        vwMarkMissing(holder.el, rel && /\.(png|jpe?g|gif|bmp|webp|svg)$/i.test(rel.path) ? "picture" : "format");
      });
    };
  }
  var drawn = vwDrawShape(props, style, holder.w, holder.h, how), mirror = vwAt(props, "effectLst/reflection");
  if (at.across || at.over) drawn.svg.style.transform = vwFlip(at.across, at.over);
  if (mirror) drawn.svg.style.webkitBoxReflect = vwMirror(mirror, 0);
  holder.el.appendChild(drawn.svg);

  var known = vwAt(el.firstElementChild, "cNvPr"), click = vwAt(known, "hlinkClick"), to = click && vwSlideLink(ctx, click), media = pictured && vwMedia(el, ctx);
  if (to) {
    var a = document.createElement("a");
    a.href = to;
    a.className = "vw-over";
    holder.el.appendChild(a);
  }
  if (media) vwPlayable(holder.el, media, ctx);
  if (!vwAt(el, "txBody")) return;

  /* The words, in the room the shape leaves for them, and the right way round however the shape is turned */
  var body = vwShapeText(el, ctx, places), r = drawn.text || [0, 0, holder.w, holder.h], turn = "";
  [].forEach.call(body.getElementsByTagNameNS("*", "fld"), function (f) {
    if (f.getAttribute("type") === "slidenum" && vwAt(f, "t")) vwAt(f, "t").textContent = ctx.shown;
  });
  var words = vwDrawText(body, style, r[2] - r[0], r[3] - r[1], how);
  if (!words) return;
  if (map.across || map.over) turn = vwFlip(map.across, map.over) + (at.over !== map.over ? " rotate(180deg)" : "");
  else if (at.over) turn = "rotate(180deg)";
  /* Text told to stay upright does, whatever its shape's turn */
  if (at.turn && vwYes(vwAt(body, "bodyPr").getAttribute("upright"))) turn = "rotate(" + vwR(-at.turn) + "deg) " + turn;
  vwPart("position:absolute;left:" + vwR(r[0]) + "pt;top:" + vwR(r[1]) + "pt;width:" + vwR(r[2] - r[0]) + "pt;height:" + vwR(r[3] - r[1]) + "pt" +
    (turn ? ";transform:" + turn : "") + (to ? ";pointer-events:none" : ""), holder.el).appendChild(words);
}

/* ---- Sound and film ---- */

/* What a picture plays when it is tapped: { path, film }, or null. A picture stands for it until then */
function vwMedia(el, ctx) {
  var nv = vwAt(el, "nvPicPr/nvPr"), film = vwAt(nv, "videoFile"), sound = vwAt(nv, "audioFile") || vwAt(nv, "wavAudioFile");
  if (!film && !sound) return null;
  var newer = nv.getElementsByTagNameNS("*", "media")[0], rel = ctx.part.rels[vwRelId(newer, "embed") || vwRelId(film || sound, "link") || vwRelId(sound, "embed")];
  return rel && !rel.out && ctx.deck.file(rel.path) ? { path: rel.path, film: !!film } : null;
}

var VW_MEDIA_TYPES = { m4v: "mp4", mov: "mp4", m4a: "mp4", mp3: "mpeg", wav: "wav", ogv: "ogg", oga: "ogg" };

function vwPlayable(box, media, ctx) {
  var button = document.createElement("button");
  button.type = "button";
  button.className = "vw-play";
  button.setAttribute("aria-label", "Play");
  button.addEventListener("click", function () {
    button.remove();
    ctx.deck.file(media.path).async("blob").then(function (blob) {
      var end = media.path.split(".").pop().toLowerCase(), player = document.createElement(media.film ? "video" : "audio");
      player.src = URL.createObjectURL(new Blob([blob], { type: (media.film ? "video/" : "audio/") + (VW_MEDIA_TYPES[end] || end) }));
      player.controls = true;
      player.className = "vw-player";
      player.onerror = function () { player.remove(); box.appendChild(button); button.disabled = true; };
      box.appendChild(player);
      var going = player.play();
      if (going) going.catch(function () { /* the reader has its own button */ });
    });
  });
  box.appendChild(button);
}

/* ---- Tables, charts, diagrams and objects ---- */

function vwDrawFrame(el, box, ctx, map) {
  var ph = vwPlaceOf(el), at = vwFrame(vwAt(el, "xfrm"));
  if ((!at || !at.w) && ph) ctx.above(ph).some(function (p) { return (at = vwFrame(vwAt(p.el, "spPr/xfrm"))); });
  var data = vwAt(el, "graphic/graphicData"), one = data && data.firstElementChild;
  if (!at || !one) return;
  var holder = vwPlaceShape(at, box, map), wait;
  function failed(kind) {
    return function (e) {
      console.warn("pptx: " + kind, e);
      holder.el.textContent = "";
      vwMarkMissing(holder.el, kind);
    };
  }
  if (one.localName === "tbl") {
    try { vwDrawTable(one, holder.el, ctx); } catch (e) { failed("table")(e); }
    return;
  }
  if (one.localName === "chart" && /\/chart$/.test(one.namespaceURI)) {
    wait = ctx.deck.part((ctx.part.rels[vwRelId(one)] || {}).path).then(function (chart) {
      return ctx.deck.theme(chart, ctx.theme).then(function (theme) {
        var map = vwAt(chart.xml, "clrMapOvr"), svg;
        if (map) theme = Object.assign({}, theme, { map: vwColorMap(map) });
        svg = vwDrawChart(chart.xml.ownerDocument, holder.w, holder.h, theme, ctx.sheet ? { sheet: true } : { bare: true });
        if (!svg) throw new Error("nothing to draw");
        holder.el.appendChild(svg);
      });
    }).catch(failed("chart"));
  } else if (one.localName === "relIds") {
    wait = ctx.deck.part((ctx.part.rels[vwRelId(one, "dm")] || {}).path).then(function (data) {
      var saved = data.xml.getElementsByTagNameNS("*", "dataModelExt")[0], rel = saved && ctx.part.rels[saved.getAttribute("relId")], layout = ctx.part.rels[vwRelId(one, "lo")];
      return Promise.all([rel ? ctx.deck.part(rel.path) : null, layout ? ctx.deck.xml(layout.path) : null]).then(function (got) {
        var drawing = got[0] && got[0].xml && got[0].xml.getElementsByTagNameNS("*", "sp").length ? got[0] : null;
        var laid = drawing ? drawing.xml.ownerDocument : vwLaySmart(data.xml, got[1] && got[1].documentElement, holder.w, holder.h, ctx.theme);
        if (!laid) return;
        vwDrawSmart(laid, holder.el, vwHow(drawing ? Object.assign({}, ctx, { part: drawing }) : ctx, null));
      });
    }).catch(failed("diagram"));
  } else {
    /* Something of another program's, which leaves a picture of itself */
    var pic = data.getElementsByTagNameNS("*", "pic")[0];
    holder.el.remove();
    if (pic) vwDrawSlideShape(pic, box, ctx, map, null);
    else vwMarkFrame(el, box, map, "object");
  }
  if (wait) ctx.waits.push(wait);
}

/* ---- The slide ---- */

/* The first background of the slide, its layout and its master, whose ctxs are given in that order */
function vwDrawBackground(layers, box, w, h) {
  for (var i = 0; i < layers.length; i++) {
    var ctx = layers[i], bg = vwAt(ctx.part.xml, "cSld/bg");
    if (!bg) continue;
    var own = vwAt(bg, "bgPr"), ref = vwAt(bg, "bgRef"), idx = vwNum(ref, "idx", 0), fill = own ? vwFillOf(own) : idx > 1000 ? ctx.theme.backs[idx - 1001] : ctx.theme.fills[idx - 1];
    if (!fill) return;
    /* A theme's pictures are named in the theme */
    if (!own) {
      fill = fill.cloneNode(true);
      [].forEach.call(fill.getElementsByTagNameNS("*", "blip"), function (b) { b.setAttribute(VW_FROM, ctx.theme.from); });
    }
    var svg = vwSvg("svg", { viewBox: "0 0 " + vwR(w) + " " + vwR(h) }, box);
    svg.style.cssText = "position:absolute;left:0;top:0;width:100%;height:100%";
    var paint = vwPaint(fill, vwSvg("defs", {}, svg), Object.assign(vwHow(ctx, null), { w: w, h: h, ph: ref && vwColor(ref, ctx.theme, null) }));
    if (paint) vwSvg("rect", { width: vwR(w), height: vwR(h), fill: paint.paint, "fill-opacity": paint.alpha < 1 ? paint.alpha : null }, svg);
    return;
  }
}

/* Draws slide [n] of the deck, whose part is at [path], into [box]. Resolves once all of it is there */
function vwDrawSlide(deck, path, n, box) {
  var slide, layout, master;
  return deck.part(path).then(function (p) {
    slide = p;
    if (!slide.xml) throw new Error("slide " + n + " is not in the file");
    box.vwTitle = vwSlideTitle(slide.xml);
    return deck.part(vwLinked(slide, "slideLayout"), true);
  }).then(function (p) {
    layout = p;
    return deck.part(vwLinked(layout, "slideMaster"), true);
  }).then(function (p) {
    master = p;
    return deck.theme(master, null);
  }).then(function (base) {
    return deck.theme(layout, base).then(function (mine) {
      return deck.theme(slide, mine).then(function (own) { return [own, mine, base]; });
    });
  }).then(function (themes) {
    var parts = [slide, layout, master], waits = [], maps = [slide, layout].map(function (p) { return vwAt(p.xml, "clrMapOvr/overrideClrMapping"); });
    var plain = vwAt(master.xml, "clrMap"), zoom = box.getBoundingClientRect().width / box.offsetWidth || 1;
    maps = [maps[0] || maps[1] || plain, maps[1] || plain, plain];
    function shapes(p) { return vwAt(p.xml, "cSld/spTree"); }
    var layers = parts.map(function (part, i) {
      return {
        deck: deck, part: part, theme: Object.assign({}, themes[i], { map: vwColorMap(maps[i]) }), styles: vwAt(master.xml, "txStyles"), number: n, shown: n - 1 + deck.first, waits: waits, zoom: zoom,
        above: function (ph) {
          var on = i < 1 ? vwFindPlace(shapes(layout), ph, true) : null, under = i < 2 ? vwFindPlace(shapes(master), on ? vwPlaceOf(on) : ph, false) : null;
          return [on && { el: on, part: layout }, under && { el: under, part: master }].filter(Boolean);
        }
      };
    });
    vwDrawBackground(layers, box, deck.w, deck.h);
    function shows(p) { return !!p.xml && p.xml.getAttribute("showMasterSp") !== "0"; }
    if (shows(slide)) {
      if (shows(layout)) vwDrawTree(shapes(master), box, layers[2], VW_FLAT, null, true);
      vwDrawTree(shapes(layout), box, layers[1], VW_FLAT, null, true);
    }
    vwDrawTree(shapes(slide), box, layers[0], VW_FLAT, null, false);
    vwSetTabs(box);
    return Promise.all(waits);
  }).then(function () { if (/Android/.test(navigator.userAgent)) vwFitWords(box); });
}

/* What a slide is called: the words in the place its title has, or else its first words */
function vwSlideTitle(xml) {
  var first = "";
  var titled = [].filter.call(xml.getElementsByTagNameNS("*", "sp"), function (sp) {
    var ph = vwAt(sp, "nvSpPr/nvPr/ph"), words = vwAt(sp, "txBody") && vwWordsOf(vwAt(sp, "txBody"));
    if (words && !first && !(ph && /^(dt|ftr|sldNum)$/.test(ph.getAttribute("type")))) first = words.split("\n")[0];
    return words && ph && /^(title|ctrTitle)$/.test(ph.getAttribute("type"));
  })[0];
  return titled ? vwWordsOf(vwAt(titled, "txBody")) : first;
}
