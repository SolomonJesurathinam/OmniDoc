"use strict";

/*
 * Night mode for Word, issue #47, and for the prose page's .doc, .odt and .rtf.
 *
 * The page's own colours are turned over with the matrix pdf.html uses for a PDF, so ink goes
 * light and a blue heading stays blue. Not with a CSS filter on the page: that would dull every
 * photograph on it, since a picture inside a filtered page cannot be left out of the filter.
 * The night colours go in a stylesheet for the screen alone, so printing keeps the document's
 * own, and switching off is taking a class away.
 */
var vwNightOn = vwParams.get("night") === "1";
var vwNightReady = false;
/* The style elements holding the document's own colours, set by the page once it has drawn
   the document for the last time: a recolour of an earlier drawing would be thrown away */
var vwNightSheets = null;
if (vwNightOn) document.documentElement.classList.add("vw-night");

var vwColourProbe = null;

/* A colour as night has it, or null for anything that is not a colour of its own */
function vwNightColour(value) {
  if (!value || /var\(|currentcolor|inherit|initial|unset|revert/i.test(value)) return null;
  if (!vwColourProbe) vwColourProbe = document.createElement("canvas").getContext("2d");
  /* A canvas reads any CSS colour and says it back as #rrggbb or rgba(); two sentinels tell
     a colour it took from one it refused */
  vwColourProbe.fillStyle = "#000001";
  vwColourProbe.fillStyle = value;
  var said = vwColourProbe.fillStyle;
  vwColourProbe.fillStyle = "#000002";
  vwColourProbe.fillStyle = value;
  if (said !== vwColourProbe.fillStyle) return null;

  var rgba;
  if (said.charAt(0) === "#") {
    rgba = [parseInt(said.slice(1, 3), 16), parseInt(said.slice(3, 5), 16), parseInt(said.slice(5, 7), 16), 1];
  } else {
    rgba = said.replace(/[^\d.,]/g, "").split(",").map(Number);
  }
  var out = VW_NIGHT_MATRIX.map(function (row) {
    var v = row[0] * rgba[0] / 255 + row[1] * rgba[1] / 255 + row[2] * rgba[2] / 255 + row[3];
    return Math.round(Math.min(1, Math.max(0, v)) * 255);
  });
  return "rgba(" + out.join(", ") + ", " + (rgba.length > 3 ? rgba[3] : 1) + ")";
}

/* Each colour docx-preview can set, and the short name its inline night value goes under */
var VW_NIGHT_PROPS = {
  "color": "c",
  "background-color": "b",
  "border-top-color": "bt",
  "border-right-color": "br",
  "border-bottom-color": "bb",
  "border-left-color": "bl",
  "text-decoration-color": "d",
  "column-rule-color": "r",
  "fill": "f",
  "stroke": "s",
  "stop-color": "g"
};
var VW_NIGHT_STYLED = /color|border|column-rule|fill|stroke|decoration|background/i;

/* Top-level commas only, so a selector with a comma inside :not() stays whole */
function vwSplitSelectors(text) {
  var out = [], depth = 0, from = 0;
  for (var i = 0; i < text.length; i++) {
    var c = text.charAt(i);
    if (c === "(" || c === "[") depth++;
    else if (c === ")" || c === "]") depth--;
    else if (c === "," && !depth) { out.push(text.slice(from, i)); from = i + 1; }
  }
  out.push(text.slice(from));
  return out.map(function (s) { return s.trim(); }).filter(Boolean);
}

/*
 * The document's stylesheets, as rules that win under html.vw-night. docx-preview's theme
 * colours are custom properties on .docx, turned over here too, so a colour given only by the
 * theme follows along.
 */
function vwNightRules(sheets) {
  var out = [];
  Array.prototype.forEach.call(sheets, function (el) {
    var rules;
    try { rules = el.sheet && el.sheet.cssRules; } catch (e) { return; }
    for (var i = 0; rules && i < rules.length; i++) {
      var rule = rules[i];
      if (!rule.style || !rule.selectorText) continue;
      var decls = [];
      for (var k = 0; k < rule.style.length; k++) {
        var name = rule.style[k];
        var custom = /^--docx-.*-color$/.test(name);
        if (!custom && !VW_NIGHT_PROPS[name]) continue;
        var night = vwNightColour(rule.style.getPropertyValue(name).trim());
        if (night) decls.push(name + ": " + night + (custom ? "" : " !important"));
      }
      if (!decls.length) continue;
      var selectors = vwSplitSelectors(rule.selectorText).map(function (s) { return "html.vw-night " + s; });
      out.push(selectors.join(", ") + " { " + decls.join("; ") + " }");
    }
  });
  return out;
}

/*
 * A colour written on an element goes in a custom property beside it, which a rule in
 * night.css uses at night. Custom properties do nothing on their own, so by day and on paper
 * the element is as it was.
 */
function vwNightInline(container) {
  container.querySelectorAll("[style]").forEach(function (el) {
    if (!VW_NIGHT_STYLED.test(el.getAttribute("style"))) return;
    var marks = [];
    for (var name in VW_NIGHT_PROPS) {
      var value = el.style.getPropertyValue(name).trim();
      /* A theme colour is already turned over at night through its variable; it is marked
         anyway, so it still wins over a style's colour as it does by day */
      var night = /^var\(--docx-[\w-]+-color\)$/.test(value) ? value : vwNightColour(value);
      if (!night) continue;
      el.style.setProperty("--vw-n-" + VW_NIGHT_PROPS[name], night);
      marks.push(VW_NIGHT_PROPS[name]);
    }
    if (marks.length) el.setAttribute("data-vw-n", marks.join(" "));
  });
  /* Shapes drawn as SVG carry their colours as attributes */
  container.querySelectorAll("svg [fill], svg [stroke], svg [stop-color]").forEach(function (el) {
    var marks = (el.getAttribute("data-vw-n") || "").split(" ").filter(Boolean);
    ["fill", "stroke", "stop-color"].forEach(function (name) {
      var night = vwNightColour(el.getAttribute(name));
      if (!night) return;
      el.style.setProperty("--vw-n-" + VW_NIGHT_PROPS[name], night);
      marks.push(VW_NIGHT_PROPS[name]);
    });
    if (marks.length) el.setAttribute("data-vw-n", marks.join(" "));
  });
}

/*
 * Whether a picture is paper, which turns over with the page, or a photograph, which stays as
 * it was: pdf.mjs's looksLikePaper, with its thresholds, measured over white because that is
 * what shows through a picture's transparent parts.
 */
var VW_PROBE_WIDTH = 64;
var VW_PROBE_SATURATION = 0.15;
var VW_PROBE_PAPER = 0.25;

function vwLooksLikePaper(img) {
  var w = Math.max(1, Math.min(VW_PROBE_WIDTH, img.naturalWidth));
  var h = Math.max(1, Math.round(w * img.naturalHeight / img.naturalWidth));
  var canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  var ctx = canvas.getContext("2d", { willReadFrequently: true });
  ctx.fillStyle = "#fff";
  ctx.fillRect(0, 0, w, h);
  ctx.drawImage(img, 0, 0, w, h);
  var d = ctx.getImageData(0, 0, w, h).data, pale = 0, sat = 0, n = d.length / 4;
  for (var o = 0; o < d.length; o += 4) {
    var mx = Math.max(d[o], d[o + 1], d[o + 2]), mn = Math.min(d[o], d[o + 1], d[o + 2]);
    if (mn > 204) pale++;
    if (mx > 0) sat += (mx - mn) / mx;
  }
  return sat / n < VW_PROBE_SATURATION && pale / n > VW_PROBE_PAPER;
}

function vwNightPictures(container) {
  container.querySelectorAll("img").forEach(vwNightPicture);
}

function vwNightPicture(img) {
  // One still to be drawn is looked at then
  if (typeof VW_LATE !== "undefined" && (img.getAttribute("src") || "").indexOf(VW_LATE) === 0) return;
  function judge() {
    if (!img.naturalWidth) return;
    try {
      if (vwLooksLikePaper(img)) img.setAttribute("data-vw-paper", "");
    } catch (e) {
      /* A picture that cannot be read back is left as it is */
    }
  }
  if (img.complete) judge(); else img.addEventListener("load", judge, { once: true });
}

/*
 * Text on a colour of middling brightness. Turned over, such a colour comes out light where its
 * text turns white, as black on Word's own blue does, and the text is faint. Where it can hardly be
 * read it takes black or white, whichever stands out more. Text that nobody was meant to see, in
 * the very colour it is on, stays unseen.
 */
var VW_NIGHT_FAINT = 3.5;

function vwNightContrast(container) {
  var root = document.documentElement, on = root.classList.contains("vw-night"), grounds = new Map(), found = [];
  function rgb(value) {
    var n = (value || "").match(/[\d.]+/g);
    return n && n.length > 2 && !(n.length > 3 && Number(n[3]) < 0.5) && /^rgb/.test(value) ? n.slice(0, 3).map(Number) : null;
  }
  function light(c) {
    var f = c.map(function (v) { v /= 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); });
    return 0.2126 * f[0] + 0.7152 * f[1] + 0.0722 * f[2];
  }
  function ratio(a, b) { return (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05); }
  /* A shape one can see through lets the black page dim it */
  function fill(shape) {
    var c = colour(shape), see = Number(getComputedStyle(shape).fillOpacity) * Number(getComputedStyle(shape).opacity);
    return c && see < 1 ? c.map(function (v) { return v * see; }) : c;
  }
  /* A shape's colour; one that runs from colour to colour counts as the middle of them */
  function colour(shape) {
    var value = getComputedStyle(shape).fill, id = /^url\("?#([^")]+)/.exec(value), run = id && document.getElementById(id[1]);
    if (!run) return rgb(value);
    var stops = [].map.call(run.querySelectorAll("stop"), function (s) { return rgb(getComputedStyle(s).stopColor); }).filter(Boolean);
    return stops.length ? [0, 1, 2].map(function (i) { return stops.reduce(function (sum, s) { return sum + s[i]; }, 0) / stops.length; }) : null;
  }
  /* The shape a box of SmartArt's text lies over, which is drawn before it and beside it, where its middle is on the shape's own colour */
  function under(el) {
    var r = el.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + r.height / 2;
    for (var at = el.previousElementSibling; at; at = at.previousElementSibling) {
      var svg = at.querySelector(":scope > svg"), path = svg && svg.querySelector(":scope > path"), box = svg && svg.viewBox.baseVal, b = svg && svg.getBoundingClientRect();
      if (!path || !b.width || !b.height || x < b.left || x > b.right || y < b.top || y > b.bottom) continue;
      var p = svg.createSVGPoint();
      p.x = (x - b.left) / b.width * box.width;
      p.y = (y - b.top) / b.height * box.height;
      if (getComputedStyle(path).fill !== "none" && path.isPointInFill(p)) return path;
    }
    return null;
  }
  /* What [el] is written on, as bright as it is: its own ground, its shape's, or that of what holds it; null for the page */
  function ground(el) {
    if (!el || el === container || el.tagName === "SECTION") return null;
    if (grounds.has(el)) return grounds.get(el);
    var c = rgb(getComputedStyle(el).backgroundColor), shape = !c && el.tagName === "DIV" && el.querySelector(":scope > svg > path");
    if (!shape && !c && el.tagName === "DIV" && !el.style.zIndex && el.closest(".vw-draw")) shape = under(el);
    if (shape) c = fill(shape);
    var out = c ? light(c) : ground(el.parentElement);
    grounds.set(el, out);
    return out;
  }
  root.classList.add("vw-night");
  var walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT), node, last = null;
  while ((node = walker.nextNode())) {
    var el = node.parentElement;
    if (el === last || !node.nodeValue.trim() || el.closest("svg, style")) continue;
    last = el;
    var on1 = ground(el);
    if (on1 === null) continue;
    var ink = rgb(getComputedStyle(el).color), now = ink ? ratio(light(ink), on1) : 0;
    if (now > 1.2 && now < VW_NIGHT_FAINT) found.push([el, ratio(1, on1) > ratio(0, on1) ? "#fff" : "#000"]);
  }
  if (!on) root.classList.remove("vw-night");
  found.forEach(function (one) {
    var marks = (one[0].getAttribute("data-vw-n") || "").split(" ").filter(function (m) { return m && m !== "c"; });
    one[0].style.setProperty("--vw-n-c", one[1]);
    one[0].setAttribute("data-vw-n", marks.concat("c").join(" "));
  });
}

/* Once, the first time night is wanted after the document's last drawing */
function vwPrepareNight() {
  var container = document.getElementById("container");
  if (vwNightReady || !vwNightSheets || !container) return;
  vwNightReady = true;
  var style = document.createElement("style");
  style.id = "vw-night-rules";
  style.textContent = "@media screen { " + vwNightRules(vwNightSheets).join("\n") + " }";
  document.head.appendChild(style);
  vwNightInline(container);
  if (container.querySelector(".docx-wrapper")) vwNightContrast(container);
  vwNightPictures(container);
  document.documentElement.classList.add("vw-night-ready");
}

function vwSetNight(on) {
  vwNightOn = on;
  if (on) vwPrepareNight();
  document.documentElement.classList.toggle("vw-night", on);
}
