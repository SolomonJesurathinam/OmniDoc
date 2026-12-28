"use strict";

/*
 * DrawingML's shapes as SVG paths: the preset ones by name, and freeforms from their own
 * formulas. vwGeometry gives {paths: [{d, fill, stroke}], text: [left, top, right, bottom]}
 * for a shape w by h points.
 */

/* A path under way. Angles are degrees, clockwise from the right, as DrawingML has them */
function VwPath() { this.d = ""; this.x = 0; this.y = 0; this.sx = 0; this.sy = 0; }

function vwR(n) { return +(+n).toFixed(3) || 0; }

VwPath.prototype = {
  M: function (x, y) { this.d += "M" + vwR(x) + " " + vwR(y); this.x = this.sx = x; this.y = this.sy = y; return this; },
  L: function (x, y) { this.d += "L" + vwR(x) + " " + vwR(y); this.x = x; this.y = y; return this; },
  C: function (a, b, c, d, x, y) {
    this.d += "C" + [a, b, c, d, x, y].map(vwR).join(" ");
    this.x = x; this.y = y;
    return this;
  },
  Q: function (a, b, x, y) { this.d += "Q" + [a, b, x, y].map(vwR).join(" "); this.x = x; this.y = y; return this; },
  Z: function () { this.d += "Z"; this.x = this.sx; this.y = this.sy; return this; },
  /* An arc of the ellipse of these radii that starts here, at angle [from], and turns [by] */
  A: function (rx, ry, from, by) {
    if (!(rx > 0 && ry > 0)) return this;
    var self = this, steps = Math.max(1, Math.ceil(Math.abs(by) / 120));
    function param(deg) {
      /* The angle is the one seen; the ellipse's own parameter differs where it is not round */
      var a = deg * Math.PI / 180, turns = Math.floor((deg + 180) / 360) * 2 * Math.PI;
      return Math.atan2(rx * Math.sin(a), ry * Math.cos(a)) + turns;
    }
    var p0 = param(from), cx = this.x - rx * Math.cos(p0), cy = this.y - ry * Math.sin(p0);
    for (var i = 1; i <= steps; i++) {
      var p = param(from + by * i / steps);
      self.x = cx + rx * Math.cos(p);
      self.y = cy + ry * Math.sin(p);
      self.d += "A" + vwR(rx) + " " + vwR(ry) + " 0 0 " + (by > 0 ? 1 : 0) + " " + vwR(self.x) + " " + vwR(self.y);
    }
    return this;
  },
  poly: function (points) {
    this.M(points[0], points[1]);
    for (var i = 2; i < points.length; i += 2) this.L(points[i], points[i + 1]);
    return this.Z();
  },
  oval: function (l, t, w, h) { return this.M(l, t + h / 2).A(w / 2, h / 2, 180, 360).Z(); },
  /* A rectangle with its corners, from the top left clockwise, rounded, or cut where [cut] */
  box: function (l, t, r, b, tl, tr, br, bl, cut) {
    var p = this.M(l, t + tl);
    function corner(size, x, y, from) { if (size) { if (cut) p.L(x, y); else p.A(size, size, from, 90); } }
    corner(tl, l + tl, t, 180); p.L(r - tr, t);
    corner(tr, r, t + tr, 270); p.L(r, b - br);
    corner(br, r - br, b, 0); p.L(l + bl, b);
    corner(bl, l, b - bl, 90);
    return p.Z();
  }
};

function vwNewPath() { return new VwPath(); }

/* ---- Freeforms ---- */

function vwGuides(w, h) {
  var ss = Math.min(w, h), ls = Math.max(w, h);
  var g = { l: 0, t: 0, r: w, b: h, w: w, h: h, hc: w / 2, vc: h / 2, ss: ss, ls: ls,
    cd2: 10800000, cd4: 5400000, cd8: 2700000, "3cd4": 16200000, "3cd8": 8100000, "5cd8": 13500000, "7cd8": 18900000 };
  [2, 3, 4, 5, 6, 8, 10, 12, 16, 32].forEach(function (n) {
    g["wd" + n] = w / n; g["hd" + n] = h / n; g["ssd" + n] = ss / n;
  });
  return g;
}

function vwFormula(text, g) {
  var part = String(text).trim().split(/\s+/), op = part.shift();
  var v = part.map(function (s) { return vwGuide(s, g); }), x = v[0] || 0, y = v[1] || 0, z = v[2] || 0;
  function rad(a) { return a / 60000 * Math.PI / 180; }
  switch (op) {
    case "val": return x;
    case "*/": return z ? x * y / z : 0;
    case "+-": return x + y - z;
    case "+/": return z ? (x + y) / z : 0;
    case "?:": return x > 0 ? y : z;
    case "abs": return Math.abs(x);
    case "at2": return Math.atan2(y, x) * 180 / Math.PI * 60000;
    case "cat2": return x * Math.cos(Math.atan2(z, y));
    case "sat2": return x * Math.sin(Math.atan2(z, y));
    case "cos": return x * Math.cos(rad(y));
    case "sin": return x * Math.sin(rad(y));
    case "tan": return x * Math.tan(rad(y));
    case "max": return Math.max(x, y);
    case "min": return Math.min(x, y);
    case "mod": return Math.sqrt(x * x + y * y + z * z);
    case "pin": return y < x ? x : y > z ? z : y;
    case "sqrt": return Math.sqrt(Math.max(0, x));
  }
  return 0;
}

function vwGuide(name, g) {
  if (Object.prototype.hasOwnProperty.call(g, name)) return g[name];
  var n = parseFloat(name);
  return isFinite(n) ? n : 0;
}

function vwFreeform(geom, w, h) {
  /* Guides are worked in EMU, as files write their constants */
  var W = w * VW_EMU, H = h * VW_EMU, g = vwGuides(W, H);
  ["avLst", "gdLst"].forEach(function (list) {
    vwAll(vwAt(geom, list), "gd").forEach(function (gd) { g[gd.getAttribute("name")] = vwFormula(gd.getAttribute("fmla"), g); });
  });
  var paths = vwAll(vwAt(geom, "pathLst"), "path").map(function (path) {
    var pw = vwNum(path, "w", 0), ph = vwNum(path, "h", 0);
    var kx = (pw ? w / pw : 1 / VW_EMU), ky = (ph ? h / ph : 1 / VW_EMU), p = vwNewPath();
    for (var c = path.firstElementChild; c; c = c.nextElementSibling) {
      var at = vwAll(c, "pt").reduce(function (list, pt) {
        return list.concat(vwGuide(pt.getAttribute("x"), g) * kx, vwGuide(pt.getAttribute("y"), g) * ky);
      }, []);
      switch (c.localName) {
        case "moveTo": p.M(at[0], at[1]); break;
        case "lnTo": p.L(at[0], at[1]); break;
        case "cubicBezTo": if (at.length >= 6) p.C(at[0], at[1], at[2], at[3], at[4], at[5]); break;
        case "quadBezTo": if (at.length >= 4) p.Q(at[0], at[1], at[2], at[3]); break;
        case "arcTo":
          p.A(vwGuide(c.getAttribute("wR"), g) * kx, vwGuide(c.getAttribute("hR"), g) * ky,
            vwGuide(c.getAttribute("stAng"), g) / 60000, vwGuide(c.getAttribute("swAng"), g) / 60000);
          break;
        case "close": p.Z(); break;
      }
    }
    return { d: p.d, fill: path.getAttribute("fill") || "norm", stroke: !/^(0|false)$/.test(path.getAttribute("stroke") || "") };
  });
  var rect = vwAt(geom, "rect"), text = [0, 0, w, h];
  if (rect) {
    text = ["l", "t", "r", "b"].map(function (k) { return vwGuide(rect.getAttribute(k), g) / VW_EMU; });
    if (!(text[2] > text[0] && text[3] > text[1])) text = [0, 0, w, h];
  }
  return { paths: paths, text: text };
}

/* ---- Presets ---- */

/* The point at [deg] on the ellipse that fills a box, as the angle is seen */
function vwOn(cx, cy, rx, ry, deg) {
  var a = deg * Math.PI / 180, p = Math.atan2(rx * Math.sin(a), ry * Math.cos(a));
  return [cx + rx * Math.cos(p), cy + ry * Math.sin(p)];
}

function vwStar(w, h, points, inner, turn) {
  var out = [];
  for (var i = 0; i < points * 2; i++) {
    var a = ((turn === undefined ? -90 : turn) + i * 180 / points) * Math.PI / 180, k = i % 2 ? inner * 2 : 1;
    out.push(w / 2 + w / 2 * k * Math.cos(a), h / 2 + h / 2 * k * Math.sin(a));
  }
  return vwNewPath().poly(out);
}

function vwPolygon(w, h, sides, turn) {
  var pts = [], xs = [], ys = [];
  for (var i = 0; i < sides; i++) {
    var a = (turn + i * 360 / sides) * Math.PI / 180;
    xs.push(Math.cos(a)); ys.push(Math.sin(a));
  }
  var l = Math.min.apply(0, xs), r = Math.max.apply(0, xs), t = Math.min.apply(0, ys), b = Math.max.apply(0, ys);
  xs.forEach(function (x, i) { pts.push((x - l) / (r - l) * w, (ys[i] - t) / (b - t) * h); });
  return vwNewPath().poly(pts);
}

/* A wheel of [n] teeth, each [tall] and at its foot as wide, narrowing by [lean] on either side */
function vwGear(w, h, n, tall, lean) {
  var p = vwNewPath(), rx = w / 2 - tall, ry = h / 2 - tall, half = (tall + lean) / 2, last = 0;
  var by = Math.atan2(half, Math.min(rx, ry)) * 180 / Math.PI;
  for (var i = 0; i < n; i++) {
    var at = -90 + (n === 6 ? 60 : 0) + i * 360 / n, a = vwOn(w / 2, h / 2, rx, ry, at - by), b = vwOn(w / 2, h / 2, rx, ry, at + by);
    var len = Math.hypot(b[0] - a[0], b[1] - a[1]) || 1, ux = (b[0] - a[0]) / len, uy = (b[1] - a[1]) / len;
    if (i) p.A(rx, ry, last, at - by - last); else p.M(a[0], a[1]);
    p.L(a[0] + ux * lean + uy * tall, a[1] + uy * lean - ux * tall).L(b[0] - ux * lean + uy * tall, b[1] - uy * lean - ux * tall).L(b[0], b[1]);
    last = at + by;
  }
  return p.A(rx, ry, last, 360 / n - 2 * by).Z();
}

/* A shape drawn pointing right, turned to point another way */
function vwTurned(way, w, h, draw) {
  if (way === "right") return draw(w, h);
  var side = way === "up" || way === "down";
  return draw(side ? h : w, side ? w : h).map(function (x, i, all) {
    if (i % 2) return null;
    var y = all[i + 1];
    return way === "left" ? [w - x, y] : way === "down" ? [w - y, x] : [y, h - x];
  }).filter(Boolean).reduce(function (a, b) { return a.concat(b); }, []);
}


/* The outline of a cloud, bump by bump, from where each meets the next */
function vwCloud(w, h) {
  var bumps = [[0.09, 0.35, 0.2, 0.14], [0.31, 0.12, 0.17, 0.12], [0.52, 0.07, 0.13, 0.1], [0.69, 0.08, 0.14, 0.12],
    [0.89, 0.18, 0.13, 0.15], [0.96, 0.42, 0.16, 0.18], [0.86, 0.7, 0.14, 0.16], [0.66, 0.85, 0.15, 0.14],
    [0.38, 0.9, 0.17, 0.13], [0.14, 0.8, 0.14, 0.14], [0.04, 0.58, 0.11, 0.13]];
  var d = "M" + vwR(bumps[0][0] * w) + " " + vwR(bumps[0][1] * h);
  for (var i = 1; i <= bumps.length; i++) {
    var b = bumps[i % bumps.length];
    d += "A" + vwR(b[2] * w) + " " + vwR(b[3] * h) + " 0 0 1 " + vwR(b[0] * w) + " " + vwR(b[1] * h);
  }
  var p = vwNewPath();
  p.d = d + "Z";
  return p;
}

/* A callout's pointer: where it leaves the side of the box nearest its tip */
function vwWedge(p, w, h, tx, ty, r) {
  var dx = tx - w / 2, dy = ty - h / 2, across = Math.abs(dx) * h > Math.abs(dy) * w;
  function gap(size, d) { return d > 0 ? [size * 7 / 12, size * 10 / 12] : [size * 2 / 12, size * 5 / 12]; }
  var gx = gap(w, dx), gy = gap(h, dy);
  p.M(r, 0);
  if (!across && dy < 0) p.L(gx[0], 0).L(tx, ty).L(gx[1], 0);
  p.L(w - r, 0).A(r, r, 270, 90);
  if (across && dx > 0) p.L(w, gy[0]).L(tx, ty).L(w, gy[1]);
  p.L(w, h - r).A(r, r, 0, 90);
  if (!across && dy >= 0) p.L(gx[1], h).L(tx, ty).L(gx[0], h);
  p.L(r, h).A(r, r, 90, 90);
  if (across && dx <= 0) p.L(0, gy[1]).L(tx, ty).L(0, gy[0]);
  return p.L(0, r).A(r, r, 180, 90).Z();
}

/* The sign on an action button, in a square [s] wide about x and y: its pieces, each with its shade and whether it has a line */
function vwButtonSign(name, s, x, y) {
  x -= s / 2; y -= s / 2;
  function pt(list) { return list.map(function (n, i) { return (i % 2 ? y : x) + n * s; }); }
  function poly() { return vwNewPath().poly(pt([].slice.call(arguments))); }
  function M(a, b) { return vwNewPath().M(x + a * s, y + b * s); }
  function L(path, list) {
    list = pt(list);
    for (var i = 0; i < list.length; i += 2) path.L(list[i], list[i + 1]);
    return path;
  }
  function oval(a, b, c, d) { return vwNewPath().oval(x + a * s, y + b * s, (c - a) * s, (d - b) * s); }
  function dark(path) { return [path, "darken", true]; }
  var r = s / 8;
  switch (name.substr(12)) {
    case "Home":
      return [[poly(0.6875, 0.0625, 0.8125, 0.0625, 0.8125, 0.3125, 0.6875, 0.1875), "darkenLess", true], [poly(0.125, 0.5, 0.875, 0.5, 0.875, 1, 0.125, 1), "darkenLess", true],
        dark(poly(0.5, 0, 0, 0.5, 1, 0.5)), dark(poly(0.4375, 0.75, 0.5625, 0.75, 0.5625, 1, 0.4375, 1))];
    case "Help":
      return [dark(L(L(M(0.2143, 0.2857).A(s * 0.2857, s * 0.2857, 180, 240), [0.5714, 0.6, 0.5714, 0.75, 0.4286, 0.75, 0.4286, 0.55]), [0.5714, 0.4094]).A(s / 7, s / 7, 60, -240).Z()),
        dark(oval(0.393, 0.786, 0.607, 1))];
    case "Information":
      return [dark(oval(0, 0, 1, 1)), [oval(0.4063, 0.0313, 0.5938, 0.2188), "lighten", true],
        [poly(0.3125, 0.3125, 0.5938, 0.3125, 0.5938, 0.8125, 0.6875, 0.8125, 0.6875, 0.875, 0.3125, 0.875, 0.3125, 0.8125, 0.4063, 0.8125, 0.4063, 0.375, 0.3125, 0.375), "lighten", true]];
    case "BackPrevious": return [dark(poly(0, 0.5, 1, 0, 1, 1))];
    case "ForwardNext": return [dark(poly(1, 0.5, 0, 0, 0, 1))];
    case "Beginning": return [dark(poly(0.25, 0.5, 1, 0, 1, 1)), dark(poly(0, 0, 0.125, 0, 0.125, 1, 0, 1))];
    case "End": return [dark(poly(0.75, 0.5, 0, 0, 0, 1)), dark(poly(0.875, 0, 1, 0, 1, 1, 0.875, 1))];
    case "Return":
      return [dark(L(L(L(L(M(1, 0.25), [0.75, 0, 0.5, 0.25, 0.625, 0.25, 0.625, 0.625]).A(r, r, 0, 90), [0.375, 0.75]).A(r, r, 90, 90), [0.25, 0.25, 0, 0.25, 0, 0.625])
        .A(3 * r, 3 * r, 180, -90), [0.5, 1]).A(3 * r, 3 * r, 90, -90).L(x + 7 * r, y + 2 * r).Z())];
    case "Document": return [[poly(0.125, 0, 0.625, 0, 0.625, 0.25, 0.875, 0.25, 0.875, 1, 0.125, 1), "darkenLess", true], dark(poly(0.625, 0, 0.875, 0.25, 0.625, 0.25))];
    case "Sound":
      return [dark(poly(0, 0.3125, 0.3125, 0.3125, 0.625, 0, 0.625, 1, 0.3125, 0.6875, 0, 0.6875)),
        [L(M(0.75, 0.3125), [1, 0.125]), "none", true], [L(M(0.75, 0.5), [1, 0.5]), "none", true], [L(M(0.75, 0.6875), [1, 0.875]), "none", true]];
    case "Movie":
      return [dark(poly(0, 0.2444, 0, 0.4424, 0.0674, 0.4424, 0.0882, 0.4198, 0.1076, 0.4198, 0.1076, 0.7219, 0.7875, 0.7219, 0.7875, 0.6177, 0.8951, 0.6177,
        0.9132, 0.675, 1, 0.675, 1, 0.3069, 0.9132, 0.3069, 0.8951, 0.3469, 0.7875, 0.3469, 0.7875, 0.3069, 0.7479, 0.2653, 0.1076, 0.2653, 0.0882, 0.2444))];
  }
  return [];
}

/*
 * The path or paths of preset [name], w by h, with a(name, otherwise) for its adjustments as
 * fractions and deg(name, otherwise) for those that are angles. Returns null for one not here.
 */
function vwPreset(name, w, h, a, deg) {
  var ss = Math.min(w, h), P = vwNewPath, hc = w / 2, vc = h / 2;
  var full = [0, 0, w, h], round = [w * 0.1464, h * 0.1464, w * 0.8536, h * 0.8536];
  var r, x, y, t, u, p, q;
  function one(path, text) { return { paths: [{ d: path.d, fill: "norm", stroke: true }], text: text || full }; }
  function open(path) { return { paths: [{ d: path.d, fill: "none", stroke: true }], text: full }; }
  /* Shapes whose fill is one outline and whose lines are others besides */
  function parts(list, text) {
    return { paths: list.map(function (it) { return { d: it[0].d, fill: it[1], stroke: it[2] }; }), text: text || full };
  }
  function star(n, inner, turn) {
    var k = 0.5 - inner * 0.7071;
    return one(vwStar(w, h, n, inner, turn), [w * k, h * k, w * (1 - k), h * (1 - k)]);
  }
  if (/^actionButton/.test(name) && name !== "actionButtonBlank") {
    return parts([[P().box(0, 0, w, h, 0, 0, 0, 0), "norm", true]].concat(vwButtonSign(name, ss * 0.75, hc, vc)));
  }
  switch (name) {
    case "rect": case "flowChartProcess": case "actionButtonBlank": return one(P().box(0, 0, w, h, 0, 0, 0, 0));
    case "roundRect": case "flowChartAlternateProcess":
      r = ss * Math.min(0.5, a("adj", 0.16667)); t = r * 0.29289;
      return one(P().box(0, 0, w, h, r, r, r, r), [t, t, w - t, h - t]);
    case "round1Rect": r = ss * a("adj", 0.16667); return one(P().box(0, 0, w, h, 0, r, 0, 0));
    case "round2SameRect": r = ss * a("adj1", 0.16667); t = ss * a("adj2", 0); return one(P().box(0, 0, w, h, r, r, t, t));
    case "round2DiagRect": r = ss * a("adj1", 0.16667); t = ss * a("adj2", 0); return one(P().box(0, 0, w, h, r, t, r, t));
    case "snip1Rect": r = ss * a("adj", 0.16667); return one(P().box(0, 0, w, h, 0, r, 0, 0, true));
    case "snip2SameRect": r = ss * a("adj1", 0.16667); t = ss * a("adj2", 0); return one(P().box(0, 0, w, h, r, r, t, t, true));
    case "snip2DiagRect": r = ss * a("adj1", 0); t = ss * a("adj2", 0.16667); return one(P().box(0, 0, w, h, r, t, r, t, true));
    case "snipRoundRect":
      r = ss * a("adj1", 0.16667); t = ss * a("adj2", 0.16667);
      return one(P().M(0, r).A(r, r, 180, 90).L(w - t, 0).L(w, t).L(w, h).L(0, h).Z());
    case "ellipse": case "flowChartConnector": return one(P().oval(0, 0, w, h), round);
    case "triangle": case "flowChartExtract":
      x = w * a("adj", 0.5);
      return one(P().poly([0, h, x, 0, w, h]), [x / 2, vc, x / 2 + hc, h]);
    case "flowChartOfflineStorage":
      return { paths: [{ d: P().poly([0, 0, w, 0, hc, h]).d, fill: "norm", stroke: true }, { d: P().M(w * 0.4, h * 0.8).L(w * 0.6, h * 0.8).d, fill: "none", stroke: true }], text: [w / 4, 0, w * 0.75, vc] };
    case "flowChartMerge": return one(P().poly([0, 0, w, 0, hc, h]), [w / 4, 0, w * 0.75, vc]);
    case "rtTriangle": return one(P().poly([0, h, 0, 0, w, h]), [w / 12, h * 7 / 12, w * 7 / 12, h * 11 / 12]);
    case "parallelogram": x = ss * a("adj", 0.25); return one(P().poly([0, h, x, 0, w, 0, w - x, h]), [x / 2, h * 0.1, w - x / 2, h * 0.9]);
    case "flowChartInputOutput": return one(P().poly([0, h, w / 5, 0, w, 0, w * 0.8, h]), [w / 5, 0, w * 0.8, h]);
    case "trapezoid": x = ss * a("adj", 0.25); return one(P().poly([0, h, x, 0, w - x, 0, w, h]), [x * 0.66, h * 0.2, w - x * 0.66, h]);
    case "nonIsoscelesTrapezoid": return one(P().poly([0, h, ss * a("adj1", 0.25), 0, w - ss * a("adj2", 0.25), 0, w, h]));
    case "flowChartManualOperation": return one(P().poly([0, 0, w, 0, w * 0.8, h, w * 0.2, h]), [w * 0.2, 0, w * 0.8, h]);
    case "flowChartManualInput": return one(P().poly([0, h * 0.2, w, 0, w, h, 0, h]), [0, h * 0.2, w, h]);
    case "diamond": case "flowChartDecision": return one(P().poly([0, vc, hc, 0, w, vc, hc, h]), [w / 4, h / 4, w * 0.75, h * 0.75]);
    case "pentagon": return one(vwPolygon(w, h, 5, -90), [w * 0.19, h * 0.22, w * 0.81, h]);
    case "hexagon": x = ss * a("adj", 0.25); return one(P().poly([0, vc, x, 0, w - x, 0, w, vc, w - x, h, x, h]), [x * 0.6, h * 0.12, w - x * 0.6, h * 0.88]);
    case "heptagon": return one(vwPolygon(w, h, 7, -90), [w * 0.1, h * 0.2, w * 0.9, h * 0.9]);
    case "octagon": r = ss * a("adj", 0.29289); return one(P().box(0, 0, w, h, r, r, r, r, true), [r / 2, r / 2, w - r / 2, h - r / 2]);
    case "decagon": return one(vwPolygon(w, h, 10, 0), round);
    case "dodecagon": return one(vwPolygon(w, h, 12, 15), round);
    case "flowChartPreparation": return one(P().poly([0, vc, w / 5, 0, w * 0.8, 0, w, vc, w * 0.8, h, w / 5, h]), [w / 5, 0, w * 0.8, h]);
    case "flowChartTerminator":
      p = P().M(w * 0.1609, 0).L(w * 0.8391, 0).A(w * 0.1609, vc, 270, 180).L(w * 0.1609, h).A(w * 0.1609, vc, 90, 180).Z();
      return one(p, [w * 0.047, h * 0.1464, w * 0.953, h * 0.8536]);
    case "flowChartPredefinedProcess":
      return parts([[P().box(0, 0, w, h, 0, 0, 0, 0), "norm", true],
        [P().M(w / 8, 0).L(w / 8, h).M(w * 7 / 8, 0).L(w * 7 / 8, h), "none", true]], [w / 8, 0, w * 7 / 8, h]);
    case "flowChartInternalStorage":
      return parts([[P().box(0, 0, w, h, 0, 0, 0, 0), "norm", true],
        [P().M(w / 8, 0).L(w / 8, h).M(0, h / 8).L(w, h / 8), "none", true]], [w / 8, h / 8, w, h]);
    case "flowChartDocument":
      y = h * 0.8; return one(P().M(0, 0).L(w, 0).L(w, y).C(hc, y, hc, h * 1.107, 0, h * 0.93).Z(), [0, 0, w, y]);
    case "flowChartMultidocument":
      p = function (l, t2, r2, b) { return P().M(l, t2).L(r2, t2).L(r2, b - h * 0.13).C((l + r2) / 2, b - h * 0.13, (l + r2) / 2, b + h * 0.08, l, b - h * 0.03).Z(); };
      return parts([[p(w * 0.14, 0, w, h * 0.84), "norm", true], [p(w * 0.07, h * 0.08, w * 0.93, h * 0.92), "norm", true],
        [p(0, h * 0.17, w * 0.86, h), "norm", true]], [0, h * 0.17, w * 0.86, h * 0.83]);
    case "flowChartOffpageConnector": return one(P().poly([0, 0, w, 0, w, h * 0.8, hc, h, 0, h * 0.8]), [0, 0, w, h * 0.8]);
    case "flowChartPunchedCard": return one(P().poly([0, h / 5, w / 5, 0, w, 0, w, h, 0, h]), [0, h / 5, w, h]);
    case "flowChartPunchedTape":
      return one(P().M(0, h / 10).A(w / 4, h / 10, 180, -180).A(w / 4, h / 10, 180, 180).L(w, h * 0.9).A(w / 4, h / 10, 0, -180).A(w / 4, h / 10, 0, 180).Z(), [0, h / 5, w, h * 0.8]);
    case "flowChartSummingJunction":
      q = vwOn(hc, vc, hc, vc, 45); x = q[0] - hc; y = q[1] - vc;
      return parts([[P().oval(0, 0, w, h), "norm", true], [P().M(hc - hc * 0.7071, vc - vc * 0.7071).L(hc + hc * 0.7071, vc + vc * 0.7071)
        .M(hc + hc * 0.7071, vc - vc * 0.7071).L(hc - hc * 0.7071, vc + vc * 0.7071), "none", true]], round);
    case "flowChartOr":
      return parts([[P().oval(0, 0, w, h), "norm", true], [P().M(hc, 0).L(hc, h).M(0, vc).L(w, vc), "none", true]], round);
    case "flowChartCollate": return one(P().poly([0, 0, w, 0, hc, vc, w, h, 0, h, hc, vc]), [w / 4, h / 4, w * 0.75, h * 0.75]);
    case "flowChartSort":
      return parts([[P().poly([0, vc, hc, 0, w, vc, hc, h]), "norm", true], [P().M(0, vc).L(w, vc), "none", true]], [w / 4, h / 4, w * 0.75, h * 0.75]);
    case "flowChartDelay": return one(P().M(0, 0).L(hc, 0).A(hc, vc, 270, 180).L(0, h).Z(), [0, h * 0.1464, w * 0.8536, h * 0.8536]);
    case "flowChartDisplay":
      return one(P().M(0, vc).L(w / 6, 0).L(w * 5 / 6, 0).A(w / 6, vc, 270, 180).L(w / 6, h).Z(), [w / 6, 0, w * 5 / 6, h]);
    case "flowChartOnlineStorage":
      return one(P().M(w / 6, 0).L(w, 0).A(w / 6, vc, 270, -180).L(w / 6, h).A(w / 6, vc, 90, 180).Z(), [w / 6, 0, w * 5 / 6, h]);
    case "flowChartMagneticTape":
      q = vwOn(hc, vc, hc, vc, 45);
      return one(P().M(hc, h).A(hc, vc, 90, 315).L(w, q[1]).L(w, h).Z(), round);
    case "can": case "flowChartMagneticDisk":
      y = name === "can" ? ss * a("adj", 0.25) / 2 : h / 6;
      return parts([[P().M(0, y).A(hc, y, 180, 180).L(w, h - y).A(hc, y, 0, 180).Z(), "norm", true],
        [P().M(0, y).A(hc, y, 180, 360).Z(), name === "can" ? "lighten" : "none", true]], [0, y * 2, w, h - y]);
    case "flowChartMagneticDrum":
      x = w / 6;
      return parts([[P().M(x, 0).L(w - x, 0).A(x, vc, 270, 180).L(x, h).A(x, vc, 90, 180).Z(), "norm", true],
        [P().M(w - x, 0).A(x, vc, 270, 360).Z(), "none", true]], [x, 0, w * 2 / 3, h]);
    case "cube":
      y = ss * a("adj", 0.25);
      return parts([[P().poly([0, y, w - y, y, w - y, h, 0, h]), "norm", true], [P().poly([w - y, y, w, 0, w, h - y, w - y, h]), "darkenLess", true],
        [P().poly([0, y, y, 0, w, 0, w - y, y]), "lightenLess", true]], [0, y, w - y, h]);
    case "bevel":
      x = ss * a("adj", 0.125);
      return parts([[P().box(x, x, w - x, h - x, 0, 0, 0, 0), "norm", true], [P().poly([0, 0, w, 0, w - x, x, x, x]), "lightenLess", true],
        [P().poly([0, h, x, h - x, w - x, h - x, w, h]), "darkenLess", true], [P().poly([0, 0, x, x, x, h - x, 0, h]), "lighten", true],
        [P().poly([w, 0, w, h, w - x, h - x, w - x, x]), "darken", true]], [x, x, w - x, h - x]);
    case "foldedCorner":
      r = ss * a("adj", 0.16667);
      return parts([[P().poly([0, 0, w, 0, w, h - r, w - r, h, 0, h]), "norm", true],
        [P().poly([w - r, h, w - r * 0.8, h - r * 0.8, w, h - r]), "darkenLess", true]], [0, 0, w, h - r]);
    case "plus": case "mathPlus":
      if (name === "plus") { x = y = ss * a("adj", 0.25); } else {
        t = ss * a("adj1", 0.2352) / 2; q = w * 0.7349 / 2; u = h * 0.7349 / 2;
        return one(P().poly([hc - q, vc - t, hc - t, vc - t, hc - t, vc - u, hc + t, vc - u, hc + t, vc - t, hc + q, vc - t, hc + q, vc + t,
          hc + t, vc + t, hc + t, vc + u, hc - t, vc + u, hc - t, vc + t, hc - q, vc + t]));
      }
      return one(P().poly([0, y, x, y, x, 0, w - x, 0, w - x, y, w, y, w, h - y, w - x, h - y, w - x, h, x, h, x, h - y, 0, h - y]),
        w > h ? [0, y, w, h - y] : [x, 0, w - x, h]);
    case "mathMinus": t = h * a("adj1", 0.2352) / 2; q = w * 0.7349 / 2; return one(P().box(hc - q, vc - t, hc + q, vc + t, 0, 0, 0, 0));
    case "mathMultiply":
      t = ss * a("adj1", 0.2352) / 2; u = Math.atan2(h, w); q = Math.sqrt(w * w + h * h) * 0.5195 / 2;
      p = function (sx, sy) { return function (al, ac) { return [hc + sx * (al * Math.cos(u) - ac * Math.sin(u)), vc + sy * (al * Math.sin(u) + ac * Math.cos(u))]; }; };
      x = p(1, 1);
      return one(P().poly([].concat(x(-q, t), x(-q, -t), [hc, vc - t / Math.cos(u)], p(-1, 1)(-q, -t), p(-1, 1)(-q, t), [hc + t / Math.sin(u), vc],
        x(q, -t), x(q, t), [hc, vc + t / Math.cos(u)], p(-1, 1)(q, t), p(-1, 1)(q, -t), [hc - t / Math.sin(u), vc])));
    case "mathDivide":
      t = h * a("adj1", 0.2352) / 2; r = h * a("adj3", 0.1176); u = h * a("adj2", 0.0588); q = w * 0.7349 / 2;
      return parts([[P().box(hc - q, vc - t, hc + q, vc + t, 0, 0, 0, 0), "norm", true], [P().oval(hc - r, vc - t - u - 2 * r, 2 * r, 2 * r), "norm", true],
        [P().oval(hc - r, vc + t + u, 2 * r, 2 * r), "norm", true]]);
    case "mathEqual": case "mathNotEqual":
      t = h * a("adj1", 0.2352); u = h * a(name === "mathEqual" ? "adj2" : "adj3", 0.1176) / 2; q = w * 0.7349 / 2;
      p = [[P().box(hc - q, vc - u - t, hc + q, vc - u, 0, 0, 0, 0), "norm", true], [P().box(hc - q, vc + u, hc + q, vc + u + t, 0, 0, 0, 0), "norm", true]];
      if (name !== "mathEqual") p.push([P().poly([hc + h * 0.1, 0, hc + h * 0.1 + t, 0, hc - h * 0.1, h, hc - h * 0.1 - t, h]), "norm", true]);
      return parts(p);
    case "plaque":
      r = ss * a("adj", 0.16667);
      return one(P().M(0, r).A(r, r, 90, -90).L(w - r, 0).A(r, r, 180, -90).L(w, h - r).A(r, r, 270, -90).L(r, h).A(r, r, 0, -90).Z(), [r * 0.7, r * 0.7, w - r * 0.7, h - r * 0.7]);
    case "frame": x = ss * a("adj1", 0.125); return one(P().box(0, 0, w, h, 0, 0, 0, 0).M(x, x).L(x, h - x).L(w - x, h - x).L(w - x, x).Z(), [x, x, w - x, h - x]);
    case "halfFrame": y = ss * a("adj1", 0.33333); x = ss * a("adj2", 0.33333); return one(P().poly([0, 0, w, 0, w - y * w / h, y, x, y, x, h - x * h / w, 0, h]));
    case "corner": y = ss * a("adj1", 0.5); x = ss * a("adj2", 0.5); return one(P().poly([0, 0, x, 0, x, h - y, w, h - y, w, h, 0, h]), [0, h - y, w, h]);
    case "diagStripe": t = a("adj", 0.5); return one(P().poly([0, h * t, w * t, 0, w, 0, 0, h]), [0, 0, w * (1 + t) / 2, h * (1 + t) / 2]);
    case "donut": r = ss * a("adj", 0.25); return one(P().oval(0, 0, w, h).M(r, vc).A(hc - r, vc - r, 180, -360).Z(), round);
    case "noSmoking":
      r = ss * a("adj", 0.1875); u = Math.atan2(h, w) * 180 / Math.PI; x = hc - r; y = vc - r;
      t = Math.acos(Math.min(1, r / 2 / Math.min(x, y))) * 180 / Math.PI;
      p = P().oval(0, 0, w, h);
      q = vwOn(hc, vc, x, y, u + 90 - (90 - t) + 0); q = vwOn(hc, vc, x, y, u - 90 - t); p.M(q[0], q[1]).A(x, y, u - 90 - t, 2 * t).Z();
      q = vwOn(hc, vc, x, y, u + 90 - t); p.M(q[0], q[1]).A(x, y, u + 90 - t, 2 * t).Z();
      return one(p, round);
    case "arc": case "pie": case "chord":
      t = deg("adj1", name === "arc" ? 270 : name === "pie" ? 0 : 45); u = deg("adj2", name === "arc" ? 0 : 270);
      r = ((u - t) % 360 + 360) % 360 || 360; q = vwOn(hc, vc, hc, vc, t);
      p = P().M(q[0], q[1]).A(hc, vc, t, r);
      if (name === "pie") return one(p.L(hc, vc).Z(), round);
      if (name === "chord") return one(p.Z(), round);
      return parts([[P().M(q[0], q[1]).A(hc, vc, t, r).L(hc, vc).Z(), "norm", false], [p, "none", true]]);
    case "blockArc":
      t = deg("adj1", 180); u = deg("adj2", 0); r = ss * Math.min(0.5, a("adj3", 0.25));
      x = ((u - t) % 360 + 360) % 360 || 360; q = vwOn(hc, vc, hc, vc, t);
      p = P().M(q[0], q[1]).A(hc, vc, t, x); q = vwOn(hc, vc, hc - r, vc - r, u);
      return one(p.L(q[0], q[1]).A(hc - r, vc - r, u, -x).Z());
    case "teardrop": t = a("adj", 1); x = hc + hc * t; y = vc - vc * t; return one(P().M(0, vc).A(hc, vc, 180, 90).Q((hc + x) / 2, 0, x, y).Q(w, (vc + y) / 2, w, vc).A(hc, vc, 0, 180).Z(), round);
    case "smileyFace":
      t = h * a("adj", 0.04653);
      return parts([[P().oval(0, 0, w, h), "norm", true], [P().oval(w * 0.28, h * 0.3, w * 0.104, h * 0.104).oval(w * 0.62, h * 0.3, w * 0.104, h * 0.104), "darkenLess", true],
        [P().M(w * 0.23, h * 0.765 - t).Q(hc, h * 0.765 + 3 * t, w * 0.77, h * 0.765 - t), "none", true]], round);
    case "pieWedge": return one(P().M(0, h).A(w, h, 180, 90).L(w, h).Z(), [w * 0.2929, h * 0.2929, w, h]);
    case "gear6": case "gear9": return one(vwGear(w, h, +name.slice(4), ss * a("adj1", name === "gear6" ? 0.15 : 0.1), ss * a("adj2", name === "gear6" ? 0.03526 : 0.01763)), round);
    case "funnel":
      /* A cone hung from an ellipse, with the ellipse's inside cut out of it */
      t = ss / 20; q = 8 * Math.PI / 180;
      p = P().M(hc - hc * Math.cos(q), h / 4 + h / 4 * Math.sin(q));
      u = Math.atan2(h / 4 * Math.sin(q), hc * Math.cos(q)) * 180 / Math.PI;
      p.A(hc, h / 4, 180 - u, 180 + 2 * u).L(hc + w / 8 * Math.cos(q), h * 7 / 8 + h / 16 * Math.sin(q));
      u = Math.atan2(h / 16 * Math.sin(q), w / 8 * Math.cos(q)) * 180 / Math.PI;
      return one(p.A(w / 8, h / 16, u, 180 - 2 * u).Z().M(t, h / 4).A(hc - t, h / 4 - t, 180, -360).Z());
    case "swooshArrow":
      t = h * Math.min(0.75, a("adj1", 0.25)); x = w - ss * a("adj2", 0.16667); y = ss / 8; u = Math.tan(Math.PI / 28);
      q = [x + t * u, y + t];
      return one(P().M(0, h).Q(w / 6, h / 3, x, y).L(x - y * u, 0).L(w, (q[1] + y) / 2 - h / 20).L(q[0] + y * u, q[1] + y).L(q[0], q[1]).Q(w / 4, q[1] + h / 12, 0, h).Z());
    case "leftRightRibbon":
      r = Math.min(0.33333, a("adj3", 0.16667)); x = Math.min(hc - w / 32, ss * a("adj2", 0.5)); u = w / 32; q = r * ss / 4;
      t = h * Math.min(1 - r, a("adj1", 0.5)) / 2; y = vc - h * r / 2 - t; p = y + t;
      /* y: the band's top at the left; p: the left head's point; the right half is the left turned round */
      return parts([
        [P().M(0, p).L(x, 0).L(x, y).L(hc, y).A(u, q, 270, 180).A(u, q, 270, -180).L(w - x, h - 2 * p + y).L(w - x, h - 2 * p).L(w, h - p).L(w - x, h).L(w - x, h - y).L(hc, h - y)
          .A(u, q, 90, 90).L(hc - u, 2 * p - y).L(x, 2 * p - y).L(x, 2 * p).Z(), "norm", true],
        [P().M(hc + u, y + q).A(u, q, 0, 90).A(u, q, 270, -90).L(hc + u, h - 2 * p + y).Z(), "darkenLess", true]
      ], [x, y, w - x, h - y]);
    case "lineInv": return open(P().M(0, h).L(w, 0));
    case "heart":
      return one(P().M(hc, h / 4).C(w * 0.7083, -h / 3, w * 1.5208, h / 4, hc, h).C(-w * 0.5208, h / 4, w * 0.2917, -h / 3, hc, h / 4).Z(), [w / 6, h / 4, w * 5 / 6, h * 2 / 3]);
    case "sun":
      r = w * a("adj", 0.25); p = P();
      for (t = 0; t < 8; t++) {
        q = t * Math.PI / 4; u = 0.24;
        x = 1 - 2 * a("adj", 0.25) + 0.08;
        p.poly([hc + hc * Math.cos(q), vc + vc * Math.sin(q), hc + hc * x * Math.cos(q - u), vc + vc * x * Math.sin(q - u), hc + hc * x * Math.cos(q + u), vc + vc * x * Math.sin(q + u)]);
      }
      return one(p.oval(r, h * a("adj", 0.25), w - 2 * r, h - 2 * h * a("adj", 0.25)), round);
    case "moon": x = w * a("adj", 0.5); r = (w * w + 0) / w; return one(P().M(w, h).A(w, vc, 90, 180).C(x, h * 0.2, x, h * 0.8, w, h).Z(), [w * 0.1, h * 0.2, x, h * 0.8]);
    case "lightningBolt":
      return one(P().poly([8472, 0, 12860, 6080, 11050, 6797, 16577, 12007, 14767, 12877, 21600, 21600, 10012, 14915, 12222, 13987, 5022, 9705, 7602, 8382, 0, 3890]
        .map(function (n, i) { return n / 21600 * (i % 2 ? h : w); })));
    case "cloud": return one(vwCloud(w, h), [w * 0.14, h * 0.15, w * 0.79, h * 0.8]);
    case "leftBracket": r = ss * a("adj", 0.08333); return open(P().M(w, h).A(w, r, 90, 90).L(0, r).A(w, r, 180, 90));
    case "rightBracket": r = ss * a("adj", 0.08333); return open(P().M(0, 0).A(w, r, 270, 90).L(w, h - r).A(w, r, 0, 90));
    case "leftBrace":
      r = ss * a("adj1", 0.08333); y = h * a("adj2", 0.5);
      return open(P().M(w, h).A(hc, r, 90, 90).L(hc, y + r).A(hc, r, 0, -90).A(hc, r, 90, -90).L(hc, r).A(hc, r, 180, 90));
    case "rightBrace":
      r = ss * a("adj1", 0.08333); y = h * a("adj2", 0.5);
      return open(P().M(0, 0).A(hc, r, 270, 90).L(hc, y - r).A(hc, r, 180, -90).A(hc, r, 270, -90).L(hc, h - r).A(hc, r, 0, 90));
    case "bracketPair":
      r = ss * a("adj", 0.16667);
      return parts([[P().box(0, 0, w, h, r, r, r, r), "norm", false], [P().M(r, h).A(r, r, 90, 90).L(0, r).A(r, r, 180, 90).M(w - r, 0).A(r, r, 270, 90).L(w, h - r).A(r, r, 0, 90), "none", true]]);
    case "bracePair":
      r = ss * a("adj", 0.08333);
      return open(P().M(2 * r, h).A(r, r, 90, 90).L(r, vc + r).A(r, r, 0, -90).A(r, r, 90, -90).L(r, r).A(r, r, 180, 90)
        .M(w - 2 * r, 0).A(r, r, 270, 90).L(w - r, vc - r).A(r, r, 180, -90).A(r, r, 270, -90).L(w - r, h - r).A(r, r, 0, 90));
    case "line": case "straightConnector1": return open(P().M(0, 0).L(w, h));
    case "bentConnector2": return open(P().M(0, 0).L(w, 0).L(w, h));
    case "bentConnector3": x = w * a("adj1", 0.5); return open(P().M(0, 0).L(x, 0).L(x, h).L(w, h));
    case "bentConnector4": x = w * a("adj1", 0.5); y = h * a("adj2", 0.5); return open(P().M(0, 0).L(x, 0).L(x, y).L(w, y).L(w, h));
    case "bentConnector5": x = w * a("adj1", 0.5); y = h * a("adj2", 0.5); u = w * a("adj3", 0.5); return open(P().M(0, 0).L(x, 0).L(x, y).L(u, y).L(u, h).L(w, h));
    case "curvedConnector2": return open(P().M(0, 0).C(hc, 0, w, vc, w, h));
    case "curvedConnector3": x = w * a("adj1", 0.5); return open(P().M(0, 0).C(x / 2, 0, x, h / 4, x, vc).C(x, h * 0.75, (x + w) / 2, h, w, h));
    case "curvedConnector4": case "curvedConnector5":
      x = w * a("adj1", 0.5); y = h * a("adj2", 0.5);
      return open(P().M(0, 0).C(x / 2, 0, x, y / 4, x, y / 2).C(x, y, (x + w) / 2, y, (x + w) / 2, y).C(w, y, w, (y + h) / 2, w, h));
    case "rightArrow": case "leftArrow": case "upArrow": case "downArrow": case "notchedRightArrow": case "stripedRightArrow":
      p = /^(notched|striped)/.test(name) ? "right" : name.replace("Arrow", "");
      t = a("adj1", 0.5); u = ss * a("adj2", 0.5);
      q = vwTurned(p, w, h, function (l, k) {
        var body = k * t / 2, from = name === "stripedRightArrow" ? ss * 5 / 32 : 0;
        var out = [from, k / 2 - body, l - u, k / 2 - body, l - u, 0, l, k / 2, l - u, k, l - u, k / 2 + body, from, k / 2 + body];
        if (name === "notchedRightArrow") out.push(k ? body * u / (k / 2) : 0, k / 2);
        return out;
      });
      q = P().poly(q);
      if (name === "stripedRightArrow") {
        y = h * t / 2;
        q.box(0, vc - y, ss / 32, vc + y, 0, 0, 0, 0).box(ss / 16, vc - y, ss / 8, vc + y, 0, 0, 0, 0);
      }
      if (p === "up" || p === "down") return one(q, p === "up" ? [hc - w * t / 2, u * (1 - t), hc + w * t / 2, h] : [hc - w * t / 2, 0, hc + w * t / 2, h - u * (1 - t)]);
      return one(q, p === "left" ? [u * (1 - t), vc - h * t / 2, w, vc + h * t / 2] : [0, vc - h * t / 2, w - u * (1 - t), vc + h * t / 2]);
    case "leftRightArrow": y = h * a("adj1", 0.5) / 2; x = ss * a("adj2", 0.5);
      return one(P().poly([0, vc, x, 0, x, vc - y, w - x, vc - y, w - x, 0, w, vc, w - x, h, w - x, vc + y, x, vc + y, x, h]), [x / 2, vc - y, w - x / 2, vc + y]);
    case "upDownArrow": x = w * a("adj1", 0.5) / 2; y = ss * a("adj2", 0.5);
      return one(P().poly([hc, 0, w, y, hc + x, y, hc + x, h - y, w, h - y, hc, h, 0, h - y, hc - x, h - y, hc - x, y, 0, y]), [hc - x, y / 2, hc + x, h - y / 2]);
    case "quadArrow":
      t = ss * a("adj1", 0.225) / 2; u = ss * a("adj2", 0.225); r = ss * a("adj3", 0.225);
      return one(P().poly([0, vc, r, vc - u, r, vc - t, hc - t, vc - t, hc - t, r, hc - u, r, hc, 0, hc + u, r, hc + t, r, hc + t, vc - t, w - r, vc - t, w - r, vc - u,
        w, vc, w - r, vc + u, w - r, vc + t, hc + t, vc + t, hc + t, h - r, hc + u, h - r, hc, h, hc - u, h - r, hc - t, h - r, hc - t, vc + t, r, vc + t, r, vc + u]));
    case "leftRightUpArrow":
      t = ss * a("adj1", 0.25) / 2; u = ss * a("adj2", 0.25); r = ss * a("adj3", 0.25); y = h - u;
      return one(P().poly([0, y, r, y - u, r, y - t, hc - t, y - t, hc - t, r, hc - u, r, hc, 0, hc + u, r, hc + t, r, hc + t, y - t, w - r, y - t, w - r, y - u, w, y, w - r, h, w - r, y + t, r, y + t, r, h]));
    case "leftUpArrow":
      t = ss * a("adj1", 0.25) / 2; u = ss * a("adj2", 0.25); r = ss * a("adj3", 0.25); x = w - u; y = h - u;
      return one(P().poly([0, y, r, y - u, r, y - t, x - t, y - t, x - t, r, x - u, r, x, 0, w, r, x + t, r, x + t, y + t, r, y + t, r, h]));
    case "bentUpArrow":
      t = ss * a("adj1", 0.25); u = ss * a("adj2", 0.25); r = ss * a("adj3", 0.25); x = w - u;
      return one(P().poly([0, h - t, x - t / 2, h - t, x - t / 2, r, x - u, r, x, 0, w, r, x + t / 2, r, x + t / 2, h, 0, h]), [0, h - t, x + t / 2, h]);
    case "bentArrow":
      t = ss * a("adj1", 0.25); u = ss * a("adj2", 0.25); r = ss * a("adj3", 0.25); q = Math.min(ss * a("adj4", 0.4375), w - r); y = u;
      x = Math.max(0, q - t);
      return one(P().M(0, h).L(0, y - t / 2 + q).A(q, q, 180, 90).L(w - r, y - t / 2).L(w - r, 0).L(w, y).L(w - r, 2 * u).L(w - r, y + t / 2).L(t + x, y + t / 2).A(x, x, 270, -90).L(t, h).Z());
    case "uturnArrow":
      t = ss * a("adj1", 0.25); u = ss * a("adj2", 0.25); r = ss * a("adj3", 0.25); q = ss * a("adj4", 0.4375); y = h * a("adj5", 0.75); x = w - u;
      q = Math.min(q, (x + t / 2) / 2); p = Math.max(0, q - t);
      return one(P().M(0, h).L(0, q).A(q, q, 180, 90).L(x + t / 2 - q, 0).A(q, q, 270, 90).L(x + t / 2, y - r).L(w, y - r).L(x, y).L(x - u, y - r).L(x - t / 2, y - r)
        .L(x - t / 2, t + p).A(p, p, 0, -90).L(t + p, t).A(p, p, 270, -90).L(t, h).Z());
    case "homePlate": x = ss * a("adj", 0.5); return one(P().poly([0, 0, w - x, 0, w, vc, w - x, h, 0, h]), [0, 0, w - x / 2, h]);
    case "chevron": x = ss * a("adj", 0.5); return one(P().poly([0, 0, w - x, 0, w, vc, w - x, h, 0, h, x, vc]), w > 2 * x ? [x, 0, w - x, h] : full);
    case "curvedRightArrow": case "curvedLeftArrow": case "curvedUpArrow": case "curvedDownArrow":
      p = { Right: "right", Left: "left", Up: "up", Down: "down" }[/^curved(\w+)Arrow$/.exec(name)[1]];
      t = Math.min(w, h);
      /* A ribbon round half an ellipse: the far half of it, in shade, and the near half with the head */
      q = [0, 1].map(function (near) {
        return P().poly(vwTurned(p, w, h, function (l, k) {
          var th = t * a("adj1", 0.25), aw = t * a("adj2", 0.5), head = Math.min(l, t * a("adj3", 0.25)), ry = k / 2 - (th + aw) / 4, out = [];
          var last = Math.asin(Math.sqrt(Math.max(0, 1 - head * head / (l * l))));
          function arc(from, to, down) {
            for (var i = 0; i <= 20; i++) { var g = from + (to - from) * i / 20; out.push(l - l * Math.cos(g), ry + down + ry * Math.sin(g)); }
          }
          if (!near) { arc(-Math.PI / 2, 0, 0); arc(0, -Math.PI / 2, th); return out; }
          arc(0, last, 0);
          out.push(l - head, k - aw, l, k - aw / 2, l - head, k);
          arc(last, 0, th);
          return out;
        }));
      });
      return parts([[q[0], "darkenLess", true], [q[1], "norm", true]]);
    case "rightArrowCallout": case "leftArrowCallout": case "upArrowCallout": case "downArrowCallout":
    case "leftRightArrowCallout": case "upDownArrowCallout":
      p = name.replace("ArrowCallout", ""); q = /^(leftRight|upDown)$/.test(p);
      t = ss * a("adj1", 0.25) / 2; u = ss * a("adj2", 0.25); r = ss * a("adj3", 0.25); x = a("adj4", q ? 0.48123 : 0.64977);
      y = vwTurned(p === "leftRight" ? "right" : p === "upDown" ? "down" : p, w, h, function (l, k) {
        var m = k / 2, from = q ? l * (1 - x) / 2 : 0, to = q ? l - from : l * x;
        var out = [from, 0, to, 0, to, m - t, l - r, m - t, l - r, m - u, l, m, l - r, m + u, l - r, m + t, to, m + t, to, k, from, k];
        return q ? out.concat([from, m + t, r, m + t, r, m + u, 0, m, r, m - u, r, m - t, from, m - t]) : out;
      });
      return one(P().poly(y), p === "leftRight" ? [w * (1 - x) / 2, 0, w * (1 + x) / 2, h] : p === "upDown" ? [0, h * (1 - x) / 2, w, h * (1 + x) / 2] :
        p === "right" ? [0, 0, w * x, h] : p === "left" ? [w * (1 - x), 0, w, h] : p === "down" ? [0, 0, w, h * x] : [0, h * (1 - x), w, h]);
    case "quadArrowCallout":
      t = ss * a("adj1", 0.18515) / 2; u = ss * a("adj2", 0.18515); r = ss * a("adj3", 0.18515);
      x = w * a("adj4", 0.48123) / 2; y = h * a("adj4", 0.48123) / 2;
      return one(P().poly([0, vc, r, vc - u, r, vc - t, hc - x, vc - t, hc - x, vc - y, hc - t, vc - y, hc - t, r, hc - u, r, hc, 0, hc + u, r, hc + t, r, hc + t, vc - y, hc + x, vc - y,
        hc + x, vc - t, w - r, vc - t, w - r, vc - u, w, vc, w - r, vc + u, w - r, vc + t, hc + x, vc + t, hc + x, vc + y, hc + t, vc + y, hc + t, h - r, hc + u, h - r, hc, h,
        hc - u, h - r, hc - t, h - r, hc - t, vc + y, hc - x, vc + y, hc - x, vc + t, r, vc + t, r, vc + u]), [hc - x, vc - y, hc + x, vc + y]);
    case "cornerTabs": case "squareTabs": case "plaqueTabs":
      t = Math.sqrt(w * w + h * h) / 20; p = P();
      [[0, 0, 1, 1, 0], [w, 0, -1, 1, 90], [w, h, -1, -1, 180], [0, h, 1, -1, 270]].forEach(function (k) {
        var x1 = k[0] + k[2] * t, y1 = k[1] + k[3] * t;
        if (name === "squareTabs") p.poly([k[0], k[1], x1, k[1], x1, y1, k[0], y1]);
        else if (name === "cornerTabs") p.poly([k[0], k[1], x1, k[1], k[0], y1]);
        else { var on = vwOn(k[0], k[1], t, t, k[4]); p.M(k[0], k[1]).L(on[0], on[1]).A(t, t, k[4], 90).Z(); }
      });
      return one(p, [t, t, w - t, h - t]);
    case "chartX": case "chartStar": case "chartPlus":
      p = P();
      if (name !== "chartPlus") p.M(0, 0).L(w, h).M(w, 0).L(0, h);
      if (name !== "chartX") p.M(hc, 0).L(hc, h);
      if (name === "chartPlus") p.M(0, vc).L(w, vc);
      return parts([[P().box(0, 0, w, h, 0, 0, 0, 0), "norm", false], [p, "none", true]]);
    case "circularArrow": case "leftCircularArrow": case "leftRightCircularArrow":
      t = ss * a("adj1", 0.125); u = ss * a("adj5", 0.125); q = name === "leftCircularArrow" ? -1 : 1; var both = name === "leftRightCircularArrow";
      x = deg("adj3", q > 0 ? 340.96 : 19.04); y = deg("adj4", both ? 199.04 : 180); r = q * (((x - y) * q % 360 + 360) % 360);
      p = vwOn(hc, vc, hc - u + t / 2, vc - u + t / 2, y);
      q = Math.abs(deg("adj2", 19.04)) * q;
      p = P().M(p[0], p[1]).A(hc - u + t / 2, vc - u + t / 2, y, r);
      [[u, x], [0, x + q], [-u, x], [-t / 2, x]].forEach(function (at) {
        var on = vwOn(hc, vc, hc - u + at[0], vc - u + at[0], at[1]);
        p.L(on[0], on[1]);
      });
      p.A(hc - u - t / 2, vc - u - t / 2, x, -r);
      if (both) [[-u, y], [0, y - q], [u, y]].forEach(function (at) {
        var on = vwOn(hc, vc, hc - u + at[0], vc - u + at[0], at[1]);
        p.L(on[0], on[1]);
      });
      return one(p.Z());
    case "star4": return star(4, a("adj", 0.125));
    case "star5": case "star6": case "star7": case "star8": case "star10": case "star12": case "star16": case "star24": case "star32":
      r = +name.slice(4);
      if (r === 5) {
        /* Its points reach the sides and foot, past the circle the others stand in */
        p = [];
        for (t = 0; t < 10; t++) {
          q = (-90 + t * 36) * Math.PI / 180; u = t % 2 ? a("adj", 0.19098) * 2 : 1;
          p.push(hc + hc * 1.05146 * u * Math.cos(q), h * 0.55279 + h * 0.55279 * u * Math.sin(q));
        }
        return one(P().poly(p), [w * 0.31, h * 0.38, w * 0.69, h * 0.76]);
      }
      return star(r, a("adj", { 6: 0.28868, 7: 0.34601, 10: 0.42533 }[r] || 0.375));
    case "irregularSeal1": case "irregularSeal2":
      p = name === "irregularSeal1" ?
        [10800, 5800, 14522, 0, 14155, 5325, 18380, 4457, 16702, 7315, 21097, 8137, 17607, 10475, 21600, 13290, 16837, 12942, 18145, 18095, 14020, 14457, 13247, 19737,
          10532, 14935, 8485, 21600, 7715, 15627, 4762, 17617, 5667, 13937, 135, 14587, 3722, 11775, 0, 8615, 4627, 7617, 370, 2295, 7312, 6320, 8352, 2295] :
        [11462, 4342, 14790, 0, 14525, 5777, 18007, 3172, 16380, 6532, 21600, 6645, 16985, 9402, 18270, 11290, 16380, 12310, 18877, 15632, 14640, 14350, 14942, 17370,
          12180, 15935, 11612, 18842, 9872, 17370, 8700, 19712, 7527, 18125, 4917, 21600, 4805, 18240, 1285, 17825, 3330, 15370, 0, 12877, 3935, 11592, 1172, 8270, 5372, 7817, 4502, 3625, 8550, 6382, 9722, 1887];
      return one(P().poly(p.map(function (n, i) { return n / 21600 * (i % 2 ? h : w); })), [w * 0.23, h * 0.3, w * 0.76, h * 0.64]);
    case "wave": case "doubleWave":
      y = h * a("adj1", name === "wave" ? 0.125 : 0.0625); x = w * a("adj2", 0); r = 10 / 3 * y; q = name === "wave" ? 1 : 2;
      p = P(); t = Math.max(0, -x) * 2; u = Math.max(0, x) * 2; x = (w - Math.abs(x) * 2) / q;
      p.M(t, y);
      for (var i = 0; i < q; i++) p.C(t + x * (i + 1 / 3), y - r, t + x * (i + 2 / 3), y + r, t + x * (i + 1), y);
      p.L(w - t, h - y);
      for (i = q - 1; i >= 0; i--) p.C(u + x * (i + 2 / 3), h - y + r, u + x * (i + 1 / 3), h - y - r, u + x * i, h - y);
      return one(p.Z(), [0, y * 2, w, h - y * 2]);
    case "wedgeRectCallout": return one(vwWedge(P(), w, h, hc + w * a("adj1", -0.20833), vc + h * a("adj2", 0.625), 0));
    case "wedgeRoundRectCallout": return one(vwWedge(P(), w, h, hc + w * a("adj1", -0.20833), vc + h * a("adj2", 0.625), ss * a("adj3", 0.16667)));
    case "wedgeEllipseCallout":
      x = w * a("adj1", -0.20833); y = h * a("adj2", 0.625); t = Math.atan2(y * w, x * h) * 180 / Math.PI;
      u = vwOnParam(hc, vc, t + 11); q = vwOnParam(hc, vc, t - 11);
      p = P().M(u[0], u[1]);
      for (r = 1; r <= 3; r++) { var e = vwOnParam(hc, vc, t + 11 + 338 * r / 3); p.d += "A" + vwR(hc) + " " + vwR(vc) + " 0 0 1 " + vwR(e[0]) + " " + vwR(e[1]); }
      return one(p.L(hc + x, vc + y).Z(), round);
    case "cloudCallout":
      x = hc + w * a("adj1", -0.20833); y = vc + h * a("adj2", 0.625); p = [[vwCloud(w, h), "norm", true]];
      [[0.35, ss / 9], [0.65, ss / 14], [0.95, ss / 21]].forEach(function (b) {
        var g = Math.atan2(y - vc, x - hc), ex = hc + hc * Math.cos(g), ey = vc + vc * Math.sin(g);
        p.push([P().oval(ex + (x - ex) * b[0] - b[1], ey + (y - ey) * b[0] - b[1], 2 * b[1], 2 * b[1]), "norm", true]);
      });
      return parts(p, [w * 0.14, h * 0.15, w * 0.79, h * 0.8]);
    case "borderCallout1": case "callout1": case "accentCallout1": case "accentBorderCallout1":
    case "borderCallout2": case "callout2": case "accentCallout2": case "accentBorderCallout2":
      p = P().M(w * a("adj2", -0.08333), h * a("adj1", 0.1875)); r = /2$/.test(name);
      p.L(w * a("adj4", r ? -0.16667 : -0.38333), h * a("adj3", r ? 0.1875 : 1.125));
      if (r) p.L(w * a("adj6", -0.46667), h * a("adj5", 1.125));
      if (/^accent/.test(name)) p.M(w * a("adj2", -0.08333), 0).L(w * a("adj2", -0.08333), h);
      return parts([[P().box(0, 0, w, h, 0, 0, 0, 0), "norm", /order/.test(name)], [p, "none", true]]);
    case "ribbon": case "ribbon2": case "ellipseRibbon": case "ellipseRibbon2":
      /* The bent ones are the straight ones, less high, with every edge sagging towards the middle */
      r = /^ellipse/.test(name) ? h * a("adj3", 0.125) : 0; h -= r;
      y = h * a("adj1", r ? 0.25 : 0.16667); x = w * a("adj2", 0.5) / 2; t = w / 8; u = !/2$/.test(name);
      q = function (list) {
        var out = [], steps = r ? 12 : 1;
        for (var k = 0; k < list.length; k += 2) {
          for (var i = 0; i < steps; i++) {
            var px = list[k] + (list[(k + 2) % list.length] - list[k]) * i / steps, py = h - list[k + 1] - (list[(k + 3) % list.length] - list[k + 1]) * i / steps;
            py += 4 * r * px / w * (1 - px / w);
            out.push(px, u ? py : h + r - py);
          }
        }
        return P().poly(out);
      };
      return parts([[q([0, y, hc - x + t, y, hc - x + t, h, 0, h, t, (y + h) / 2]), "norm", true], [q([w, y, hc + x - t, y, hc + x - t, h, w, h, w - t, (y + h) / 2]), "norm", true],
        [q([hc - x, h - y, hc - x + t, h - y, hc - x + t, h]), "darkenLess", true], [q([hc + x, h - y, hc + x - t, h - y, hc + x - t, h]), "darkenLess", true],
        [q([hc - x, 0, hc + x, 0, hc + x, h - y, hc - x, h - y]), "norm", true]], u ? [hc - x, y, hc + x, h] : [hc - x, 0, hc + x, h - y]);
    case "horizontalScroll": case "verticalScroll":
      r = ss * a("adj", 0.125) / 2;
      if (name === "horizontalScroll") {
        return parts([[P().M(0, 3 * r).A(r, r, 180, 90).L(w - 2 * r, 2 * r).L(w - 2 * r, r).A(r, r, 180, 180).L(w, h - 3 * r).A(r, r, 0, 90).L(2 * r, h - 2 * r).L(2 * r, h - r).A(r, r, 0, 180).Z(), "norm", true],
          [P().M(w - 2 * r, 2 * r).L(w - r, 2 * r).A(r, r, 90, -90).M(2 * r, h - 2 * r).L(2 * r, 3 * r).A(r, r, 0, -90), "none", true]], [2 * r, 2 * r, w, h - 2 * r]);
      }
      return parts([[P().M(3 * r, 0).L(w - r, 0).A(r, r, 270, 180).L(w - 2 * r, 2 * r).L(w - 2 * r, h - r).A(r, r, 0, 90).L(r, h).A(r, r, 90, 180).L(2 * r, h - 2 * r).L(2 * r, r).A(r, r, 180, 90).Z(), "norm", true],
        [P().M(3 * r, 0).A(r, r, 270, 180).L(w - 2 * r, 2 * r).M(r, h).A(r, r, 90, -90).L(2 * r, h - 2 * r), "none", true]], [2 * r, 2 * r, w - 2 * r, h]);
  }
  return null;
}

function vwOnParam(rx, ry, deg) {
  var a = deg * Math.PI / 180;
  return [rx + rx * Math.cos(a), ry + ry * Math.sin(a)];
}

/* A shape's paths from its a:prstGeom or a:custGeom; one of neither, or not known, is a rectangle */
function vwGeometry(props, w, h) {
  var custom = vwAt(props, "custGeom");
  if (custom) return vwFreeform(custom, w, h);
  var preset = vwAt(props, "prstGeom"), adj = {};
  vwAll(vwAt(preset, "avLst"), "gd").forEach(function (gd) {
    adj[gd.getAttribute("name")] = parseFloat(String(gd.getAttribute("fmla")).replace(/^val\s+/, ""));
  });
  function a(name, otherwise) {
    var v = isFinite(adj[name]) ? adj[name] : name === "adj" ? adj.adj1 : name === "adj1" ? adj.adj : NaN;
    return isFinite(v) ? v / 1e5 : otherwise;
  }
  function deg(name, otherwise) { return isFinite(adj[name]) ? adj[name] / 60000 : otherwise; }
  var name = preset ? preset.getAttribute("prst") : "rect";
  return vwPreset(name, w, h, a, deg) || vwPreset("rect", w, h, a, deg);
}

/* What a path of a shape does to its fill: the sides of a cube are darker and lighter than its face */
var VW_FILL_SHADES = { darken: ["#000", 0.4], darkenLess: ["#000", 0.2], lighten: ["#fff", 0.4], lightenLess: ["#fff", 0.2] };

/*
 * Draws a shape as an SVG w by h points: [props] its spPr, [style] its style, and [how] as
 * vwPaint takes it. Returns {svg, text}, with the box its text is set in.
 */
function vwClearness(fill, how, ph) {
  var stops = fill && fill.localName === "gradFill" ? vwAll(vwAt(fill, "gsLst"), "gs") : fill && fill.localName === "solidFill" ? [fill] : [];
  var seen = stops.map(function (s) { return vwColor(s, how.theme, ph); }).filter(Boolean);
  return seen.length ? seen.reduce(function (sum, c) { return sum + c.alpha; }, 0) / seen.length : 1;
}

function vwDrawShape(props, style, w, h, how) {
  /* A level or upright line has no height or no width, and Chrome leaves out a picture that comes to no pixels */
  var wide1 = vwR(Math.max(w, 1)), tall1 = vwR(Math.max(h, 1)), svg = vwSvg("svg", { viewBox: "0 0 " + wide1 + " " + tall1, preserveAspectRatio: "none" });
  svg.style.cssText = "position:absolute;left:0;top:0;overflow:visible;width:" + wide1 + "pt;height:" + tall1 + "pt;transform-origin:" + vwR(w / 2) + "pt " + vwR(h / 2) + "pt";
  var defs = vwSvg("defs", {}, svg), geo = vwGeometry(props, w, h);
  function ref(name, list) {
    var r = vwAt(style, name), idx = vwNum(r, "idx", 0);
    if (!r || !idx) return null;
    return { el: idx > 1000 ? how.theme.backs[idx - 1001] : list[idx - 1], ph: vwColor(r, how.theme, null) };
  }
  how = Object.assign({}, how, { w: w, h: h });
  var fill = vwFillOf(props), fillRef = !fill && ref("fillRef", how.theme.fills);
  var paint = fill ? vwPaint(fill, defs, how) :
    fillRef ? (fillRef.el ? vwPaint(fillRef.el, defs, Object.assign({}, how, { ph: fillRef.ph })) : fillRef.ph && { paint: vwHex(fillRef.ph), alpha: 1 }) : null;
  var ln = vwAt(props, "ln"), lnRef = ref("lnRef", how.theme.lines);
  var stroke = ln || lnRef ? vwStroke(ln, lnRef && lnRef.el, defs, Object.assign({}, how, { ph: lnRef && lnRef.ph })) : null;
  geo.paths.forEach(function (path) {
    var filled = paint && path.fill !== "none";
    var attrs = { d: path.d, fill: filled ? paint.paint : "none", "fill-rule": "evenodd", "fill-opacity": filled && paint.alpha < 1 ? paint.alpha : null };
    var shade = filled && VW_FILL_SHADES[path.fill];
    if (shade) {
      vwSvg("path", attrs, svg);
      attrs = { d: path.d, fill: shade[0], "fill-opacity": shade[1] };
    }
    if (stroke && path.stroke) {
      for (var k in stroke) if (stroke[k] !== null) attrs[k] = stroke[k];
    }
    vwSvg("path", attrs, svg);
  });
  var effects = vwAt(props, "effectLst"), effRef = !effects && ref("effectRef", how.theme.effects);
  var wide = stroke && stroke.stroke !== "none" ? stroke["stroke-width"] || 0 : 0, solid = how.solid || paint && paint.paint !== "none";
  var shadow = effects ? vwShadow(effects, how, geo.paths, solid, wide) :
    effRef && effRef.el ? vwShadow(vwAt(effRef.el, "effectLst"), Object.assign({}, how, { ph: effRef.ph }), geo.paths, solid, wide) : null;
  if (shadow) {
    /* What light a fill lets through its shadow lets through as well */
    var clear = vwClearness(fill || (fillRef && fillRef.el), how, fillRef ? fillRef.ph : null);
    if (clear < 1 && !(how.solid)) shadow.setAttribute("opacity", vwR(clear));
    svg.insertBefore(shadow, defs.nextSibling);
  }
  /* Of the solid looks one leaves a mark on a flat page: the dark edge of its bevel */
  var solidLook = vwAt(props, "sp3d"), bevel = vwAt(solidLook, "bevelT");
  if (bevel && solidLook.getAttribute("prstMaterial") === "dkEdge" && !wide && paint) geo.paths.forEach(function (path) {
    if (path.fill !== "none") vwSvg("path", { d: path.d, fill: "none", stroke: "#000", "stroke-opacity": 0.3, "stroke-width": vwR(Math.min(1.5, vwNum(bevel, "w", 0) / VW_EMU)) }, svg);
  });
  return { svg: svg, text: geo.text, stroke: stroke, shadow: shadow };
}
