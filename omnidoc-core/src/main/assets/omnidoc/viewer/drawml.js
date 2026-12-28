"use strict";

/*
 * DrawingML, the drawing language Word, Excel and PowerPoint share: its colours, fills, lines
 * and shadows, as SVG and CSS. Lengths are points throughout. Nothing here knows which program
 * the drawing came from; drawml-shapes.js has the shapes and drawml-chart.js the charts.
 */
var VW_SVG = "http://www.w3.org/2000/svg";
var VW_EMU = 12700;

function vwSvg(name, attrs, parent) {
  var el = document.createElementNS(VW_SVG, name);
  for (var k in attrs) if (attrs[k] !== undefined && attrs[k] !== null) el.setAttribute(k, attrs[k]);
  if (parent) parent.appendChild(el);
  return el;
}

/* The child of [el] a path such as "spPr/ln/solidFill" leads to, by local names, or null */
function vwAt(el, path) {
  var names = path.split("/");
  for (var i = 0; el && i < names.length; i++) {
    var c = el.firstElementChild;
    while (c && c.localName !== names[i]) c = c.nextElementSibling;
    el = c;
  }
  return el || null;
}

function vwAll(el, name) {
  var out = [];
  for (var c = el && el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) out.push(c);
  return out;
}

function vwNum(el, name, otherwise) {
  var n = el ? parseFloat(el.getAttribute(name)) : NaN;
  return isFinite(n) ? n : otherwise;
}

/* A setting written as an element: its val, or [otherwise] where it is not there */
function vwSet(el, path, otherwise) {
  var at = vwAt(el, path);
  var v = at && at.getAttribute("val");
  return v === null || v === undefined ? (at && otherwise === undefined ? "1" : otherwise) : v;
}

function vwYes(v) { return v === "1" || v === "true" || v === true; }

/* ---- Theme ---- */

var VW_THEME_COLORS = {
  dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31",
  accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72"
};
/* What a drawing calls a colour by, to the theme's name for it; a theme with a map of its own, as a slide's has, goes by that */
var VW_THEME_MAP = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };

/* A theme part's colours, fonts and the fills, lines and effects its shapes are styled from */
function vwTheme(xml) {
  var theme = { colors: Object.assign({}, VW_THEME_COLORS), fills: [], lines: [], effects: [], backs: [], major: "", minor: "" };
  var parts = xml && vwAt(xml.documentElement, "themeElements");
  if (!parts) return theme;
  var scheme = vwAt(parts, "clrScheme");
  for (var c = scheme && scheme.firstElementChild; c; c = c.nextElementSibling) {
    var color = c.firstElementChild;
    var hex = color && (color.getAttribute("lastClr") || color.getAttribute("val"));
    if (/^[0-9a-f]{6}$/i.test(hex || "")) theme.colors[c.localName] = hex;
  }
  function list(name) {
    var at = vwAt(parts, "fmtScheme/" + name);
    return at ? [].slice.call(at.children) : [];
  }
  theme.fills = list("fillStyleLst");
  theme.lines = list("lnStyleLst");
  theme.effects = list("effectStyleLst");
  theme.backs = list("bgFillStyleLst");
  var major = vwAt(parts, "fontScheme/majorFont/latin"), minor = vwAt(parts, "fontScheme/minorFont/latin");
  theme.major = major ? major.getAttribute("typeface") : "";
  theme.minor = minor ? minor.getAttribute("typeface") : "";
  return theme;
}

/* ---- Colours ---- */

var VW_PRESET_COLORS = { ltGray: "D3D3D3", dkGray: "A9A9A9", medGray: "808080" };

function vwHexRgb(hex) {
  var n = parseInt(hex, 16);
  return [n >> 16 & 255, n >> 8 & 255, n & 255];
}

function vwRgbHsl(c) {
  var r = c[0] / 255, g = c[1] / 255, b = c[2] / 255;
  var mx = Math.max(r, g, b), mn = Math.min(r, g, b), d = mx - mn, l = (mx + mn) / 2, h = 0;
  if (!d) return [0, 0, l];
  if (mx === r) h = ((g - b) / d + 6) % 6; else if (mx === g) h = (b - r) / d + 2; else h = (r - g) / d + 4;
  return [h / 6, d / (1 - Math.abs(2 * l - 1)), l];
}

function vwHslRgb(c) {
  var h = (c[0] % 1 + 1) % 1, s = Math.min(1, Math.max(0, c[1])), l = Math.min(1, Math.max(0, c[2]));
  var a = s * Math.min(l, 1 - l);
  function f(n) {
    var k = (n + h * 12) % 12;
    return 255 * (l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)));
  }
  return [f(0), f(8), f(4)];
}

function vwLinear(v) { v /= 255; return v <= 0.04045 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); }
function vwGamma(v) { return 255 * (v <= 0.0031308 ? v * 12.92 : 1.055 * Math.pow(v, 1 / 2.4) - 0.055); }

var VW_COLOR_KINDS = /^(srgbClr|schemeClr|sysClr|prstClr|hslClr|scrgbClr)$/;

/*
 * The colour [holder] holds, as {rgb, alpha}, or null. [ph] is the colour a theme's style is
 * being used with, which it calls phClr.
 */
function vwColor(holder, theme, ph) {
  var el = holder && (VW_COLOR_KINDS.test(holder.localName) ? holder : holder.firstElementChild);
  while (el && !VW_COLOR_KINDS.test(el.localName)) el = el.nextElementSibling;
  if (!el) return null;
  var val = el.getAttribute("val") || "", rgb, alpha = 1;
  switch (el.localName) {
    case "srgbClr": rgb = vwHexRgb(val); break;
    case "sysClr": rgb = vwHexRgb(el.getAttribute("lastClr") || (val === "window" ? "FFFFFF" : "000000")); break;
    case "schemeClr":
      if (val === "phClr") {
        if (!ph) return null;
        rgb = ph.rgb.slice();
        alpha = ph.alpha;
      } else {
        rgb = vwHexRgb(theme.colors[(theme.map || VW_THEME_MAP)[val] || val] || "000000");
      }
      break;
    case "prstClr": rgb = vwNamedColor(val); break;
    case "hslClr":
      rgb = vwHslRgb([vwNum(el, "hue", 0) / 21600000, vwNum(el, "sat", 0) / 1e5, vwNum(el, "lum", 0) / 1e5]);
      break;
    default:
      rgb = ["r", "g", "b"].map(function (k) { return vwGamma(vwNum(el, k, 0) / 1e5); });
  }
  for (var m = el.firstElementChild; m; m = m.nextElementSibling) {
    var v = vwNum(m, "val", 0) / 1e5, hsl;
    switch (m.localName) {
      case "alpha": alpha = v; break;
      case "alphaMod": alpha *= v; break;
      case "alphaOff": alpha += v; break;
      case "wordShade": case "wordTint":
        /* Word's own, in 255ths: how much of the colour stays, over black or white */
        v = vwNum(m, "val", 0) / 255;
        rgb = rgb.map(function (c) { return m.localName === "wordTint" ? c * v + 255 * (1 - v) : c * v; });
        break;
      case "shade": rgb = rgb.map(function (c) { return vwGamma(vwLinear(c) * v); }); break;
      case "tint": rgb = rgb.map(function (c) { return vwGamma(vwLinear(c) * v + 1 - v); }); break;
      case "lumMod": case "lumOff": case "lum": case "satMod": case "satOff": case "sat": case "hueMod": case "hueOff":
        hsl = vwRgbHsl(rgb);
        if (m.localName === "lumMod") hsl[2] *= v;
        else if (m.localName === "lumOff") hsl[2] += v;
        else if (m.localName === "lum") hsl[2] = v;
        else if (m.localName === "satMod") hsl[1] *= v;
        else if (m.localName === "satOff") hsl[1] += v;
        else if (m.localName === "sat") hsl[1] = v;
        else if (m.localName === "hueMod") hsl[0] *= v;
        else hsl[0] += vwNum(m, "val", 0) / 21600000;
        rgb = vwHslRgb(hsl);
        break;
      case "inv": rgb = rgb.map(function (c) { return 255 - c; }); break;
      case "gray": rgb = [0, 0, 0].fill(0.3 * rgb[0] + 0.59 * rgb[1] + 0.11 * rgb[2]); break;
      case "comp": hsl = vwRgbHsl(rgb); hsl[0] += 0.5; rgb = vwHslRgb(hsl); break;
    }
  }
  return { rgb: rgb, alpha: Math.min(1, Math.max(0, alpha)) };
}

function vwNamedColor(name) {
  if (VW_PRESET_COLORS[name]) return vwHexRgb(VW_PRESET_COLORS[name]);
  /* CSS has the rest under the same names, but for dk, lt and med, which it writes out */
  var ctx = document.createElement("canvas").getContext("2d");
  ctx.fillStyle = "#000";
  ctx.fillStyle = name.replace(/^dk/, "dark").replace(/^lt/, "light").replace(/^med/, "medium").toLowerCase();
  return vwHexRgb(ctx.fillStyle.slice(1));
}

function vwHex(color) {
  return "#" + color.rgb.map(function (c) {
    return ("0" + Math.round(Math.min(255, Math.max(0, c))).toString(16)).slice(-2);
  }).join("");
}

function vwRgba(color) {
  return "rgba(" + color.rgb.map(function (c) { return Math.round(Math.min(255, Math.max(0, c))); }).join(",") +
    "," + +color.alpha.toFixed(3) + ")";
}

/* ---- Fills ---- */

var VW_FILLS = /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/;
var vwPaintId = 0;

function vwFillOf(props) {
  for (var c = props && props.firstElementChild; c; c = c.nextElementSibling) if (VW_FILLS.test(c.localName)) return c;
  return null;
}

/* A gradient that closes in box by box, from the whole of a shape to the box from [near] to [ends] */
function vwNested(id, stops, near, ends, defs, how) {
  var steps = 64, pattern = vwSvg("pattern", { id: id, patternUnits: "userSpaceOnUse", width: how.w, height: how.h }, defs);
  for (var i = 0; i <= steps; i++) {
    var at = 1 - i / steps, k = 0;
    while (k < stops.length - 2 && stops[k + 1].at < at) k++;
    var a = stops[k], b = stops[Math.min(k + 1, stops.length - 1)], part = b.at > a.at ? Math.min(1, Math.max(0, (at - a.at) / (b.at - a.at))) : 0;
    var l = near[0] * (1 - at), t = near[1] * (1 - at), r = 1 - (1 - ends[0]) * (1 - at), f = 1 - (1 - ends[1]) * (1 - at);
    vwSvg("rect", { x: vwR(l * how.w), y: vwR(t * how.h), width: vwR((r - l) * how.w), height: vwR((f - t) * how.h),
      fill: vwHex({ rgb: a.color.rgb.map(function (v, n) { return v + (b.color.rgb[n] - v) * part; }) }) }, pattern);
  }
  return { paint: "url(#" + id + ")", alpha: 1 };
}

/*
 * Paint for a fill: {paint, alpha}, with any gradient or pattern it needs put in [defs]. [how]
 * has the theme, the least width of a line as thin where that is not a quarter point, the style's colour as ph, the shape's w and h, the group's fill as group, and
 * picture(blip, image, tiled, ph), which loads a picture into an SVG image.
 */
function vwPaint(fill, defs, how) {
  if (!fill || fill.localName === "noFill") return null;
  var color, id;
  switch (fill.localName) {
    case "solidFill":
      color = vwColor(fill, how.theme, how.ph);
      return color && { paint: vwHex(color), alpha: color.alpha };
    case "grpFill":
      return how.group ? vwPaint(how.group, defs, Object.assign({}, how, { group: null })) : null;
    case "pattFill":
      return vwPattern(fill, defs, how);
    case "gradFill":
      id = "vw-paint-" + ++vwPaintId;
      var stops = vwAll(vwAt(fill, "gsLst"), "gs").map(function (gs) {
        return { at: vwNum(gs, "pos", 0) / 1e5, color: vwColor(gs, how.theme, how.ph) };
      }).filter(function (s) { return s.color; }).sort(function (a, b) { return a.at - b.at; });
      if (!stops.length) return null;
      var path = vwAt(fill, "path"), grad;
      if (path) {
        var to = vwAt(path, "fillToRect");
        /* The gradient's heart, whose far edges give way where they pass the near ones */
        var near = [vwNum(to, "l", 0) / 1e5, vwNum(to, "t", 0) / 1e5];
        var ends = [Math.max(near[0], 1 - vwNum(to, "r", 0) / 1e5), Math.max(near[1], 1 - vwNum(to, "b", 0) / 1e5)];
        if (path.getAttribute("path") !== "circle" && stops.every(function (s) { return s.color.alpha === 1; })) return vwNested(id, stops, near, ends, defs, how);
        var cx = (near[0] + ends[0]) / 2, cy = (near[1] + ends[1]) / 2;
        var reach = Math.max(cx, 1 - cx, cy, 1 - cy) * (path.getAttribute("path") === "circle" ? Math.SQRT2 : 1);
        grad = vwSvg("radialGradient", { id: id, cx: cx, cy: cy, r: reach }, defs);
      } else {
        var lin = vwAt(fill, "lin"), a = vwNum(lin, "ang", 0) / 60000 * Math.PI / 180;
        if (lin && vwYes(lin.getAttribute("scaled"))) a = Math.atan2(Math.sin(a) * how.h, Math.cos(a) * how.w);
        var half = (Math.abs(how.w * Math.cos(a)) + Math.abs(how.h * Math.sin(a))) / 2;
        grad = vwSvg("linearGradient", {
          id: id, gradientUnits: "userSpaceOnUse",
          x1: how.w / 2 - half * Math.cos(a), y1: how.h / 2 - half * Math.sin(a),
          x2: how.w / 2 + half * Math.cos(a), y2: how.h / 2 + half * Math.sin(a)
        }, defs);
      }
      stops.forEach(function (s) {
        vwSvg("stop", { offset: s.at, "stop-color": vwHex(s.color), "stop-opacity": s.color.alpha }, grad);
      });
      return { paint: "url(#" + id + ")", alpha: 1 };
    case "blipFill":
      var blip = vwAt(fill, "blip");
      if (!blip || !how.picture) return null;
      id = "vw-paint-" + ++vwPaintId;
      var tile = vwAt(fill, "tile"), pattern = vwSvg("pattern", {
        id: id, patternUnits: "userSpaceOnUse", width: how.w, height: how.h
      }, defs);
      var rect = vwAt(fill, "stretch/fillRect");
      var l = vwNum(rect, "l", 0) / 1e5, t = vwNum(rect, "t", 0) / 1e5;
      var w = 1 - l - vwNum(rect, "r", 0) / 1e5, h = 1 - t - vwNum(rect, "b", 0) / 1e5;
      var image = vwSvg("image", {
        x: l * how.w, y: t * how.h, width: w * how.w, height: h * how.h, preserveAspectRatio: "none"
      }, pattern);
      how.picture(blip, image, tile && function (iw, ih) {
        var tw = iw * 0.75 * vwNum(tile, "sx", 1e5) / 1e5, th = ih * 0.75 * vwNum(tile, "sy", 1e5) / 1e5;
        [pattern, image].forEach(function (el) { el.setAttribute("width", tw); el.setAttribute("height", th); });
      }, how.ph);
      var fade = vwAt(blip, "alphaModFix");
      return { paint: "url(#" + id + ")", alpha: vwNum(fade, "amt", 1e5) / 1e5 };
  }
  return null;
}

/* Hatches as lines of about the weight and spacing Office gives them */
function vwPattern(fill, defs, how) {
  var kind = fill.getAttribute("prst") || "", id = "vw-paint-" + ++vwPaintId;
  var fg = vwColor(vwAt(fill, "fgClr"), how.theme, how.ph) || { rgb: [0, 0, 0], alpha: 1 };
  var bg = vwColor(vwAt(fill, "bgClr"), how.theme, how.ph) || { rgb: [255, 255, 255], alpha: 1 };
  var size = /^(wd|lg|trellis|weave|shingle|plaid|sphere|zigZag|wave)/.test(kind) ? 6 : 4;
  var pattern = vwSvg("pattern", { id: id, patternUnits: "userSpaceOnUse", width: size, height: size }, defs);
  vwSvg("rect", { width: size, height: size, fill: vwHex(bg), "fill-opacity": bg.alpha }, pattern);
  var ink = vwHex(fg), pct = /^pct(\d+)$/.exec(kind);
  if (pct) {
    vwSvg("rect", { width: size, height: size, fill: ink, "fill-opacity": pct[1] / 100 }, pattern);
  } else {
    var s = size, d = "", weight = /^dk/.test(kind) ? 1.6 : 0.75;
    if (/horz|grid|cross$|plaid|brick/i.test(kind)) d += "M0 " + s / 2 + "H" + s;
    if (/vert|grid|cross$|plaid|brick/i.test(kind)) d += "M" + s / 2 + " 0V" + s;
    if (/dnDiag|diagCross|trellis|diagBrick|check|diamnd|diamond/i.test(kind)) d += "M-1 -1L" + (s + 1) + " " + (s + 1);
    if (/upDiag|diagCross|trellis|diagBrick|check|diamnd|diamond/i.test(kind)) d += "M-1 " + (s + 1) + "L" + (s + 1) + " -1";
    if (!d) d = "M0 " + s + "L" + s + " 0";
    vwSvg("path", { d: d, stroke: ink, "stroke-width": weight, fill: "none" }, pattern);
  }
  return { paint: "url(#" + id + ")", alpha: 1 };
}

/* ---- Lines ---- */

var VW_DASHES = {
  dot: [1, 3], sysDot: [1, 1], dash: [4, 3], sysDash: [3, 1], lgDash: [8, 3], dashDot: [4, 3, 1, 3],
  sysDashDot: [3, 1, 1, 1], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDotDot: [3, 1, 1, 1, 1, 1]
};

/* The attributes of a stroke, from an a:ln over the theme line it is styled from, or null */
function vwStroke(ln, base, defs, how) {
  var fill = vwFillOf(ln) || vwFillOf(base);
  if (!fill || fill.localName === "noFill") return null;
  var paint = vwPaint(fill, defs, how);
  if (!paint) return null;
  var width = vwNum(ln, "w", vwNum(base, "w", 9525)) / VW_EMU;
  var out = { stroke: paint.paint, "stroke-width": Math.max(width, how.thin || 0.25), "stroke-opacity": paint.alpha < 1 ? paint.alpha : null };
  var dash = vwSet(ln, "prstDash", vwSet(base, "prstDash", "solid"));
  var cap = (ln && ln.getAttribute("cap")) || (base && base.getAttribute("cap")), longer = cap === "rnd" || cap === "sq" ? 0.99 : 0;
  /* What a cap adds to a dash is part of its length */
  if (VW_DASHES[dash]) {
    out["stroke-dasharray"] = VW_DASHES[dash].map(function (n, i) { return vwR((i % 2 ? n + longer : n - longer) * out["stroke-width"]); }).join(" ");
  }
  if (cap === "rnd") out["stroke-linecap"] = "round"; else if (cap === "sq") out["stroke-linecap"] = "square";
  out["stroke-linejoin"] = vwAt(ln, "round") ? "round" : vwAt(ln, "bevel") ? "bevel" : "miter";
  var ends = { headEnd: "marker-start", tailEnd: "marker-end" };
  for (var name in ends) {
    var end = vwAt(ln, name) || vwAt(base, name);
    var ref = end && vwLineEnd(end, name === "headEnd", paint.paint, defs);
    if (ref) out[ends[name]] = ref;
  }
  return out;
}

var VW_END_SIZES = { sm: 2, med: 3, lg: 5 };

function vwLineEnd(end, head, paint, defs) {
  var type = end.getAttribute("type") || "none";
  if (type === "none") return null;
  var id = "vw-paint-" + ++vwPaintId;
  var w = VW_END_SIZES[end.getAttribute("w")] || 3, len = VW_END_SIZES[end.getAttribute("len")] || 3;
  var middle = type === "oval" || type === "diamond";
  var marker = vwSvg("marker", {
    id: id, markerWidth: len, markerHeight: w, viewBox: "0 0 10 10", refX: middle ? 5 : type === "arrow" ? 9 : 10, refY: 5,
    orient: head ? "auto-start-reverse" : "auto", preserveAspectRatio: "none", overflow: "visible"
  }, defs);
  var d = {
    triangle: "M0 0L10 5L0 10Z", stealth: "M0 0L10 5L0 10L3.5 5Z", diamond: "M5 0L10 5L5 10L0 5Z",
    oval: "M0 5A5 5 0 1 1 10 5A5 5 0 1 1 0 5Z", arrow: "M1 0.5L9.5 5L1 9.5"
  }[type] || "M0 0L10 5L0 10Z";
  vwSvg("path", type === "arrow" ? { d: d, fill: "none", stroke: paint, "stroke-width": 2.6 } : { d: d, fill: paint, stroke: "none" }, marker);
  return "url(#" + id + ")";
}

/*
 * The shadow an a:effectLst gives [paths], as a group to lie under them, or null. Its soft edge is
 * a few faint outlines, each wider than the last: a CSS filter would do it in one word, but costs a
 * phone a picture of its own for every shape that has one.
 */
var VW_SHADOW_STEPS = 6;

function vwShadow(effects, how, paths, solid, line) {
  var s = vwAt(effects, "outerShdw"), color = s && vwColor(s, how.theme, how.ph);
  if (!color || !(color.alpha > 0) || !(solid || line)) return null;
  var dist = vwNum(s, "dist", 0) / VW_EMU, dir = vwNum(s, "dir", 0) / 60000 * Math.PI / 180;
  var soft = vwNum(s, "blurRad", 0) / VW_EMU * 0.42, steps = soft > 0.3 ? VW_SHADOW_STEPS : 0;
  var sx = vwNum(s, "sx", 1e5) / 1e5, sy = vwNum(s, "sy", 1e5) / 1e5;
  var g = vwSvg("g", { transform: "translate(" + vwR(dist * Math.cos(dir) + how.w * (1 - sx) / 2) + " " + vwR(dist * Math.sin(dir) + how.h * (1 - sy) / 2) + ") scale(" + vwR(sx) + " " + vwR(sy) + ")" });
  /* One over another they come to the colour's own strength */
  /* A blurred edge is at half strength, and that edge is all that shows of a shadow hardly moved from under its shape */
  var blur = vwNum(s, "blurRad", 0) / VW_EMU, strong = color.alpha * (steps ? 0.4 + 0.6 * Math.min(1, dist / blur) : 1);
  var each = vwR(1 - Math.pow(1 - Math.min(0.98, strong), 1 / (steps + 1))), rgb = vwHex(color);
  paths.forEach(function (path) {
    var filled = solid && path.fill !== "none";
    if (!filled && !(line && path.stroke)) return;
    for (var k = steps; k >= 0; k--) {
      var wide = 2 * soft * k / (steps || 1) + (path.stroke ? line : 0);
      vwSvg("path", { d: path.d, fill: filled ? rgb : "none", stroke: wide ? rgb : "none", "stroke-width": wide ? vwR(wide) : null, "stroke-linejoin": "round", opacity: each }, g);
    }
  });
  return g;
}
