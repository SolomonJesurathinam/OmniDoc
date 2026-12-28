"use strict";

/*
 * WordArt whose letters take a shape, for the Word and the slide viewer.
 */

/*
 * The shapes WordArt text can be bent to, as where a point of the text goes: [u] along it and
 * [v] down it, each from 0 to 1, to the same of the box. Those left out are drawn as a rectangle.
 */
function vwWarpMap(kind, a) {
  /* Between two edges, each a height at u */
  function edges(top, foot) { return function (u, v) { var t = top(u); return [u, t + (foot(u) - t) * v]; }; }
  function flat(at) { return function () { return at; }; }
  function peak(from, to) { return function (u) { return from + (to - from) * (1 - Math.abs(2 * u - 1)); }; }
  function slope(from, to) { return function (u) { return from + (to - from) * u; }; }
  function bow(from, to) { return function (u) { return from + (to - from) * 4 * u * (1 - u); }; }
  function round(from, to) { return function (u) { return from + (to - from) * Math.sqrt(Math.max(0, 1 - (2 * u - 1) * (2 * u - 1))); }; }
  function wave(at, high, turns) { return function (u) { var t = u * turns % 1; return at - high * 10 * t * (1 - t) * (1 - 2 * t); }; }
  function pour(from, by, hole) {
    return function (u, v) { var g = (from + by * u) * Math.PI / 180, r = (1 - (1 - hole) * v) / 2; return [0.5 + r * Math.cos(g), 0.5 + r * Math.sin(g)]; };
  }
  var k;
  switch (kind.replace(/^text/, "")) {
    case "Stop": k = a("adj", 0.25); return edges(function (u) { return k * Math.max(0, 1 - 3 * Math.min(u, 1 - u)); }, function (u) { return 1 - k * Math.max(0, 1 - 3 * Math.min(u, 1 - u)); });
    case "Triangle": return edges(peak(a("adj", 0.5), 0), flat(1));
    case "TriangleInverted": return edges(flat(0), peak(a("adj", 0.5), 1));
    case "Chevron": k = a("adj", 0.25); return edges(peak(k, 0), peak(1, 1 - k));
    case "ChevronInverted": k = a("adj", 0.75); return edges(peak(0, 1 - k), peak(k, 1));
    case "SlantUp": k = a("adj", 0.55556); return edges(slope(k, 0), slope(1, 1 - k));
    case "SlantDown": k = a("adj", 0.44444); return edges(slope(0, 1 - k), slope(k, 1));
    case "CascadeUp": k = a("adj", 0.44444); return edges(slope(1 - k, 0), slope(1, 0.7));
    case "CascadeDown": k = a("adj", 0.44444); return edges(slope(0, 0.3), slope(k, 1));
    case "Wave1": k = a("adj1", 0.125); return edges(wave(k, k, 1), wave(1 - k, k, 1));
    case "Wave2": k = a("adj1", 0.125); return edges(wave(k, -k, 1), wave(1 - k, -k, 1));
    case "DoubleWave1": k = a("adj1", 0.065); return edges(wave(k, k, 2), wave(1 - k, k, 2));
    case "Wave4": k = a("adj1", 0.065); return edges(wave(k, -k, 2), wave(1 - k, -k, 2));
    case "Inflate": k = a("adj", 0.1875); return edges(bow(k, 0), bow(1 - k, 1));
    case "Deflate": k = a("adj", 0.1875); return edges(bow(0, k), bow(1, 1 - k));
    case "InflateBottom": return edges(flat(0), bow(a("adj", 0.8125), 1));
    case "DeflateBottom": return edges(flat(0), bow(1, a("adj", 0.5)));
    case "InflateTop": return edges(bow(a("adj", 0.1875), 0), flat(1));
    case "DeflateTop": return edges(bow(0, a("adj", 0.5)), flat(1));
    case "CanUp": k = a("adj", 0.85714); return edges(round(1 - k, 0), round(1, k));
    case "CanDown": k = a("adj", 0.14286); return edges(round(0, k), round(1 - k, 1));
    case "CurveUp": return edges(function (u) { return 0.46 * (1 - u * u); }, function (u) { return 0.9 + 0.55 * u - 0.81 * u * u; });
    case "CurveDown": return edges(function (u) { return 0.46 * u * (2 - u); }, function (u) { return 0.64 + 1.07 * u - 0.81 * u * u; });
    case "FadeUp": k = a("adj", 0.33333); return function (u, v) { return [k * (1 - v) + u * (1 - 2 * k * (1 - v)), v]; };
    case "FadeDown": k = a("adj", 0.33333); return function (u, v) { return [k * v + u * (1 - 2 * k * v), v]; };
    case "FadeRight": k = a("adj", 0.33333); return edges(slope(0, k), slope(1, 1 - k));
    case "FadeLeft": k = a("adj", 0.33333); return edges(slope(k, 0), slope(1 - k, 1));
    case "ArchUpPour": case "ButtonPour": return pour(180, 180, a("adj2", 0.5));
    case "ArchDownPour": return function (u, v) { return pour(180, -180, a("adj2", 0.5))(u, 1 - v); };
    case "CirclePour": return pour(180, 359, a("adj2", 0.5));
  }
  return function (u, v) { return [u, v]; };
}

/* The letters of a text one by one; those that join or stack on each other stay together, by the word */
function vwPieces(text) {
  if (text.length > 400) return [text];
  if (/[\u0300-\u036f\u0590-\u08ff\u0900-\u0eff\u1000-\u109f\u200d\ufb1d-\ufdff\ufe70-\ufeff]/.test(text)) return text.split(/(\s+)/).filter(Boolean);
  return Array.from(text);
}

/* The colour [at] a place from 0 to 1 along a run of stops. Word mixes them as light, which a browser does not */
function vwInkAt(stops, at) {
  for (var i = 0; i < stops.length - 1 && stops[i + 1].at < at; i++);
  var a = stops[i], b = stops[Math.min(i + 1, stops.length - 1)], t = b.at > a.at ? Math.min(1, Math.max(0, (at - a.at) / (b.at - a.at))) : 0;
  return vwHex({ rgb: a.color.rgb.map(function (c, n) { return vwGamma(vwLinear(c) * (1 - t) + vwLinear(b.color.rgb[n]) * t); }), alpha: 1 });
}

/*
 * WordArt whose text takes a shape. Text on a curve follows it, made smaller where it is longer
 * than the curve. For the rest each paragraph is a line, the lines together fill [r], and each
 * letter is stretched and leant as the shape has it where the letter stands. A line is a list of
 * runs of one look: { text, stops, color, size, face, bold, italic, gap, stroke }, and its align.
 */
function vwWarpWords(lines, box, kind, warp, color, r) {
  var w = r.r - r.l, h = r.b - r.t, adj = {};
  if (!lines.length || !(w > 1 && h > 1)) return false;
  vwAll(vwAt(warp, "avLst"), "gd").forEach(function (gd) { adj[gd.getAttribute("name")] = parseFloat(String(gd.getAttribute("fmla")).replace(/^val\s+/, "")); });
  function a(name, otherwise) { return isFinite(adj[name]) ? adj[name] / 1e5 : otherwise; }
  var svg = vwSvg("svg", { viewBox: "0 0 " + vwR(w) + " " + vwR(h) }), defs = vwSvg("defs", {}, svg), pen = document.createElement("canvas").getContext("2d");
  svg.style.cssText = "position:absolute;overflow:visible;left:" + vwR(r.l) + "pt;top:" + vwR(r.t) + "pt;width:" + vwR(w) + "pt;height:" + vwR(h) + "pt";
  function measure(run, text) {
    pen.font = (run.italic ? "italic " : "") + (run.bold ? "bold " : "") + "100px " + (/^var/.test(run.face) ? "sans-serif" : run.face);
    return pen.measureText(text);
  }
  function wide(line) {
    return line.reduce(function (sum, run) { return sum + measure(run, run.text).width * run.size / 100 + run.gap * run.text.length; }, 0);
  }
  /* Colours that run through letters run across the whole of the art, with steps between for vwInkAt's mixing */
  function ink(run, wide, top, foot) {
    if (!run.stops) return run.color || color || "#000";
    var down = Math.abs(run.stops.turn % 180 - 90) < 45, id = "vw-paint-" + ++vwPaintId;
    var grad = vwSvg("linearGradient", { id: id, gradientUnits: "userSpaceOnUse", x1: 0, y1: down ? top : 0, x2: down ? 0 : wide, y2: down ? foot : 0 }, defs);
    run.stops.stops.forEach(function (s, i, all) {
      var next = all[i + 1];
      for (var k = 0; k < (next ? 5 : 1); k++) {
        var at = next ? s.at + (next.at - s.at) * k / 5 : s.at;
        vwSvg("stop", { offset: vwR(at), "stop-color": vwInkAt(all, at), "stop-opacity": s.color.alpha }, grad);
      }
    });
    return "url(#" + id + ")";
  }
  function look(el, run, scale) {
    var stroke = /^([\d.]+)pt (.*)$/.exec(run.stroke || ""), set = {
      "font-size": vwR(run.size * scale), "font-weight": run.bold ? "bold" : null, "font-style": run.italic ? "italic" : null,
      stroke: stroke ? stroke[2] : null, "stroke-width": stroke ? stroke[1] : null
    };
    for (var k in set) if (set[k] !== null) el.setAttribute(k, set[k]);
    el.style.fontFamily = run.face;
    el.style.whiteSpace = "pre";
    return el;
  }
  if (/^text(ArchUp|ArchDown|Circle|Button)$/.test(kind)) {
    var said = isFinite(adj.adj) ? adj.adj / 60000 : NaN, under = /Down/.test(kind), whole = /Circle/.test(kind), start, turn;
    if (whole) { start = isFinite(said) ? said : 180; turn = 359.9; }
    else if (under) { start = 180 - (isFinite(said) ? said : 0); turn = -(((2 * start - 180) % 360 + 360) % 360 || 180); }
    else { start = isFinite(said) ? said : 180; turn = ((540 - 2 * start) % 360 + 360) % 360 || 180; }
    var one = [].concat.apply([], lines), id = "vw-paint-" + ++vwPaintId, path = vwNewPath(), at = vwOn(w / 2, h / 2, w / 2, h / 2, start);
    path.M(at[0], at[1]).A(w / 2, h / 2, start, turn);
    var line = vwSvg("path", { id: id, d: path.d, fill: "none" }, defs), scale = Math.min(1, line.getTotalLength() / wide(one));
    /* Then all of it is drawn smaller, by as much as letters of the size asked for would stand outside the box */
    var tall = 0.905 * Math.max.apply(0, one.map(function (run) { return run.size; })), kx = w / (w + 2 * tall), ky = under ? h / (h + 0.7 * tall) : h / (h + 2 * tall);
    var g = vwSvg("g", { transform: "translate(" + vwR(w / 2 * (1 - kx)) + " " + vwR(h / 2 * (1 - ky)) + ") scale(" + vwR(kx) + " " + vwR(ky) + ")" }, svg);
    var long = line.getTotalLength(), x = long - wide(one) * scale;
    x = lines[0].align === "center" ? x / 2 : /^(right|end)$/.test(lines[0].align || "") ? x : 0;
    /* Each letter is set on the curve by itself. Text on an SVG path would do the same, but on some
       Android graphics it is what a whole page fails to appear for. */
    one.forEach(function (run) {
      var done = "";
      vwPieces(run.text).forEach(function (piece) {
        var from = measure(run, done).width * run.size / 100 + run.gap * done.length, own = measure(run, piece).width * run.size / 100;
        done += piece;
        var mid = x + (from + own / 2) * scale;
        if (!piece.trim() || mid < 0 || mid > long) return;
        var p = line.getPointAtLength(mid), a = line.getPointAtLength(Math.max(0, mid - 0.5)), b = line.getPointAtLength(Math.min(long, mid + 0.5));
        var fill = run.stops ? vwInkAt(run.stops.stops, Math.abs(run.stops.turn % 180 - 90) < 45 ? p.y / h : p.x / w) : run.color || color || "#000";
        look(vwSvg("text", { x: vwR(-own * scale / 2), y: 0, fill: fill,
          transform: "translate(" + vwR(p.x) + " " + vwR(p.y) + ") rotate(" + vwR(Math.atan2(b.y - a.y, b.x - a.x) * 180 / Math.PI) + ")" }, g), run, scale).textContent = piece;
      });
      x += (measure(run, run.text).width * run.size / 100 + run.gap * run.text.length) * scale;
    });
    box.appendChild(svg);
    return true;
  }
  /* The lines as they would be set, from the top of the first line's letters to the foot of the last's */
  var most = Math.max.apply(0, lines.map(wide)), base = 0, top = 0, foot = 0, map = vwWarpMap(kind, a), set = [];
  lines.forEach(function (line, i) {
    var size = Math.max.apply(0, line.map(function (run) { return run.size; }));
    if (i) base += size * 1.1;
    line.forEach(function (run) {
      var m = measure(run, run.text), k = run.size / 100;
      if (!i) top = Math.min(top, -(m.actualBoundingBoxAscent || 72) * k);
      if (i === lines.length - 1) foot = Math.max(foot, base + (m.actualBoundingBoxDescent || 0) * k);
    });
    set.push(base);
  });
  if (!(most > 0 && foot > top)) return false;
  lines.forEach(function (line, i) {
    var x = (most - wide(line)) / 2;
    line.forEach(function (run) {
      var fill = ink(run, most, top, foot), done = "";
      vwPieces(run.text).forEach(function (piece) {
        var x0 = x + measure(run, done).width * run.size / 100 + run.gap * done.length, x1 = (done += piece, x + measure(run, done).width * run.size / 100 + run.gap * done.length);
        if (!piece.trim() || x1 <= x0) return;
        var l = map(x0 / most, 0.5), e = map(x1 / most, 0.5), t = map((x0 + x1) / 2 / most, 0), f = map((x0 + x1) / 2 / most, 1);
        var ax = (e[0] - l[0]) * w / (x1 - x0), ay = (e[1] - l[1]) * h / (x1 - x0), cx = (f[0] - t[0]) * w / (foot - top), cy = (f[1] - t[1]) * h / (foot - top);
        var mx = (x0 + x1) / 2, el = vwSvg("text", {
          x: vwR(x0), y: vwR(set[i]), fill: fill,
          transform: "matrix(" + [ax, ay, cx, cy, t[0] * w - ax * mx - cx * top, t[1] * h - ay * mx - cy * top].map(function (n) { return +n.toFixed(4); }).join(" ") + ")"
        }, svg);
        look(el, run, 1).textContent = piece;
      });
      x += measure(run, run.text).width * run.size / 100 + run.gap * run.text.length;
    });
  });
  box.appendChild(svg);
  return true;
}
