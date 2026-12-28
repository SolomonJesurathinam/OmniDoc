"use strict";

/*
 * Charts as SVG, from the chart part Word, Excel and PowerPoint all write: columns, bars, lines,
 * areas, pies, rings, scatter, bubble, radar and stock, and mixtures of them on two axes. The
 * values are the ones saved in the chart, so its workbook is not opened. A 3D chart is drawn flat.
 */
var VW_CHART_KINDS = {
  barChart: "bar", bar3DChart: "bar", lineChart: "line", line3DChart: "line", areaChart: "area", area3DChart: "area",
  pieChart: "pie", pie3DChart: "pie", ofPieChart: "pie", doughnutChart: "ring", scatterChart: "scatter",
  bubbleChart: "bubble", radarChart: "radar", stockChart: "line", surfaceChart: "area", surface3DChart: "area"
};
/* As many points as a chart draws of one series; past it they are thinned evenly */
var VW_CHART_POINTS = 4000;

/* [how].bare: a chart the file gives no ground or edge has none, as on a slide. [how].sheet: it has Excel's own */
function vwDrawChart(xml, w, h, theme, how) {
  var space = xml.documentElement, chart = vwAt(space, "chart"), plot = vwAt(chart, "plotArea");
  if (!plot || !(w > 0 && h > 0)) return null;
  var svg = vwSvg("svg", { viewBox: "0 0 " + vwR(w) + " " + vwR(h) });
  svg.style.cssText = "position:absolute;left:0;top:0;width:" + vwR(w) + "pt;height:" + vwR(h) + "pt;overflow:hidden";
  var c = { svg: svg, defs: vwSvg("defs", {}, svg), theme: theme, w: w, h: h, xml: space, bare: !!(how && how.bare), sheet: !!(how && how.sheet) };
  /* What the file gives no colour is in the page's own for text, but in newer charts every part has one */
  c.ink = "#" + (theme.colors[(theme.map || VW_THEME_MAP).tx1] || "000000");
  c.styled = !!vwSet(space, "style", vwSet(space, "AlternateContent/Fallback/style", ""));
  /* Lines are the ink itself where no style is named, and lighter where one is */
  c.faint = c.styled || c.sheet ? vwChartTint(c.ink, 0.75) : c.ink;
  c.style = parseInt(vwSet(space, "style", vwSet(space, "AlternateContent/Fallback/style", "2")), 10) || 2;
  c.how = { theme: theme, w: w, h: h };
  c.font = vwChartFont(vwAt(space, "txPr"), { size: 10, color: null, bold: false, italic: false, face: theme.minor || "Calibri" }, theme);

  var back = vwAt(space, "spPr");
  vwChartBox(c, back, 0, 0, w, h, back && vwFillOf(back) || how && how.bare ? null : "#fff", back && vwAt(back, "ln") || how && how.bare ? null : c.sheet ? c.faint : "#d9d9d9");

  var groups = vwChartGroups(plot, c);
  if (!groups.length) return null;
  c.many = groups[0].vary ? groups[0].series[0].vals.list.length : groups.reduce(function (sum, g) { return sum + g.series.length; }, 0);
  var area = { l: 6, t: 6, r: w - 6, b: h - 6 };
  vwChartTitle(c, chart, groups, area);
  vwChartLegend(c, chart, groups, area);
  var round = /^(pie|ring)$/.test(groups[0].kind);
  if (round) vwChartPie(c, plot, groups, area);
  else if (groups[0].kind === "radar") vwChartRadar(c, plot, groups, area);
  else vwChartPlot(c, plot, groups, area);
  return svg;
}

/* ---- Reading ---- */

function vwChartFont(holder, from, theme) {
  var out = Object.assign({}, from);
  if (!holder) return out;
  var list = [vwAt(holder, "p/pPr/defRPr"), vwAt(holder, "p/r/rPr")];
  list.forEach(function (p) {
    if (!p) return;
    out.size = vwNum(p, "sz", out.size * 100) / 100;
    if (p.hasAttribute("b")) out.bold = vwYes(p.getAttribute("b"));
    if (p.hasAttribute("i")) out.italic = vwYes(p.getAttribute("i"));
    var fill = vwAt(p, "solidFill"), color = fill && vwColor(fill, theme, null);
    if (color) out.color = vwHex(color);
    var face = vwAt(p, "latin");
    if (face) {
      face = face.getAttribute("typeface") || "";
      out.face = face === "+mn-lt" ? theme.minor : face === "+mj-lt" ? theme.major : face || out.face;
    }
  });
  var body = vwAt(holder, "bodyPr");
  if (body && body.hasAttribute("rot")) out.rot = vwNum(body, "rot", 0) / 60000;
  if (body && /^vert/.test(body.getAttribute("vert") || "")) out.vert = body.getAttribute("vert");
  return out;
}

/* The saved values under c:cat, c:val and the like, by their place, and the format they are in */
function vwChartValues(holder, numbers) {
  var out = { list: [], format: "General", text: false };
  if (!holder) return out;
  var cache = holder.querySelector("*|numCache, *|numLit, *|strCache, *|strLit") || null;
  var multi = vwAt(holder, "multiLvlStrRef/multiLvlStrCache");
  if (multi) cache = vwAt(multi, "lvl");
  if (!cache) return out;
  out.text = /^(str|lvl)/.test(cache.localName);
  out.format = (vwAt(cache, "formatCode") || {}).textContent || "General";
  var count = vwNum(vwAt(multi || cache, "ptCount"), "val", 0);
  vwAll(cache, "pt").forEach(function (pt) {
    var v = (vwAt(pt, "v") || {}).textContent, i = vwNum(pt, "idx", 0);
    if (numbers) v = parseFloat(v);
    if (i < 1e5 && (!numbers || isFinite(v))) out.list[i] = v;
  });
  if (count > out.list.length && count < 1e5) out.list.length = count;
  /* The names of groups of these, from the nearest out, each as the place its group begins and its name */
  if (multi) out.outer = vwAll(multi, "lvl").slice(1).map(function (lvl) {
    return vwAll(lvl, "pt").map(function (pt) { return [vwNum(pt, "idx", 0), (vwAt(pt, "v") || {}).textContent || ""]; }).sort(function (a, b) { return a[0] - b[0]; });
  }).filter(function (lvl) { return lvl.length; });
  return out;
}

function vwChartGroups(plot, c) {
  var groups = [], order = 0;
  for (var el = plot.firstElementChild; el; el = el.nextElementSibling) {
    var kind = VW_CHART_KINDS[el.localName];
    if (!kind) continue;
    var g = {
      el: el, kind: kind, sideways: vwSet(el, "barDir") === "bar", grouping: vwSet(el, "grouping", "standard"),
      stock: el.localName === "stockChart", axes: vwAll(el, "axId").map(function (a) { return a.getAttribute("val"); }),
      gap: parseFloat(vwSet(el, "gapWidth", "150")) / 100, overlap: parseFloat(vwSet(el, "overlap", "0")) / 100,
      labels: vwAt(el, "dLbls"), scatter: vwSet(el, "scatterStyle", ""), radar: vwSet(el, "radarStyle", ""), series: []
    };
    var vary = vwYes(vwSet(el, "varyColors", "0"));
    vwAll(el, "ser").forEach(function (s) {
      var at = vwAt(s, "tx"), name = at && at.querySelector("*|v");
      var ser = {
        el: s, idx: +vwSet(s, "idx", order), name: name ? name.textContent : "Series" + (order + 1), named: !!name,
        cats: vwChartValues(vwAt(s, "cat") || vwAt(s, "xVal"), false), vals: vwChartValues(vwAt(s, "val") || vwAt(s, "yVal"), true),
        sizes: vwChartValues(vwAt(s, "bubbleSize"), true), props: vwAt(s, "spPr"), points: {}, group: g,
        trends: /^(bar|line|area|scatter|bubble)$/.test(kind) ? vwAll(s, "trendline") : [], labels: vwAt(s, "dLbls") || g.labels, marker: vwAt(s, "marker"), smooth: vwYes(vwSet(s, "smooth", "0"))
      };
      vwAll(s, "dPt").forEach(function (p) { ser.points[vwSet(p, "idx", 0)] = p; });
      order++;
      g.series.push(ser);
    });
    g.vary = vary && (g.series.length === 1 || /^(pie|ring)$/.test(kind));
    if (g.series.length) groups.push(g);
  }
  return groups;
}

/* The colour Office gives series or point [i] where the file gives none */
function vwChartColor(c, i) {
  /* The first style is greys, the third to the eighth the shades of one accent each, and so on by eights */
  var way = (c.style - 1) % 8;
  if (c.style < 41 && way === 0) return vwChartTint(c.ink, [0.885, 0.55, 0.78, 0.925, 0.7, 0.3][i % 6]);
  if (c.style < 41 && way > 1) {
    var many = Math.max(i + 1, c.many || 1), part = -0.7 + 1.4 * (i + 1) / (many + 1);
    return vwHex({ rgb: vwHexRgb(c.theme.colors["accent" + (way - 1)]).map(function (v) { return vwGamma(part < 0 ? vwLinear(v) * (1 + part) : vwLinear(v) * (1 - part) + part); }) });
  }
  /* Excel's own charts go through the six in as many shades as there are rounds of them, from dark to light */
  if (c.sheet && c.many > 6 && !c.styled) {
    var shade = -0.7 + 1.4 * (Math.floor(i / 6) + 1) / (Math.ceil(c.many / 6) + 1);
    return vwHex({ rgb: vwHexRgb(c.theme.colors["accent" + (i % 6 + 1)]).map(function (v) { return vwGamma(shade < 0 ? vwLinear(v) * (1 + shade) : vwLinear(v) * (1 - shade) + shade); }) });
  }
  var color = { rgb: vwHexRgb(c.theme.colors["accent" + (i % 6 + 1)]), alpha: 1 }, turn = Math.floor(i / 6) % 4;
  if (turn) {
    var hsl = vwRgbHsl(color.rgb);
    hsl[2] = turn === 1 ? hsl[2] * 0.6 : turn === 2 ? hsl[2] * 0.8 + 0.2 : hsl[2] * 0.8;
    color.rgb = vwHslRgb(hsl);
  }
  return vwHex(color);
}

/* How series [s], or its point [i], is painted: a line's colour where [line], else a fill */
/* A colour mixed with white, [part] of it the colour */
function vwChartTint(hex, part) {
  return vwHex({ rgb: vwHexRgb(hex.slice(1)).map(function (v) { return vwGamma(vwLinear(v) * part + 1 - part); }) });
}

function vwChartPaint(c, s, i, line) {
  var point = i !== null && s.points[i], own = point && vwAt(point, "spPr"), props = own || s.props;
  var fallback = vwChartColor(c, s.group.vary && i !== null ? i : s.idx);
  var out = { fill: fallback, alpha: null, stroke: null };
  if (line) {
    var ln = vwAt(props, "ln") || vwAt(s.props, "ln");
    out.stroke = ln ? vwStroke(ln, null, c.defs, c.how) : null;
    if (!out.stroke && !(ln && vwAt(ln, "noFill"))) {
      out.stroke = { stroke: fallback, "stroke-width": ln ? vwNum(ln, "w", 28575) / VW_EMU : c.style < 9 ? 2.25 : c.style > 24 && c.style < 33 ? 5.25 : 3.75, "stroke-linejoin": "round" };
    }
    if (out.stroke) out.fill = out.stroke.stroke;
    return out;
  }
  var fill = vwFillOf(props) || (own && vwFillOf(s.props)), paint = fill && vwPaint(fill, c.defs, c.how);
  if (fill) { out.fill = paint ? paint.paint : "none"; out.alpha = paint && paint.alpha < 1 ? paint.alpha : null; }
  if (vwAt(props, "ln")) out.stroke = vwStroke(vwAt(props, "ln"), null, c.defs, c.how);
  return out;
}

function vwChartShape(c, name, attrs, paint, parent) {
  attrs.fill = paint.fill;
  if (paint.alpha !== null) attrs["fill-opacity"] = paint.alpha;
  for (var k in paint.stroke) if (paint.stroke[k] !== null) attrs[k] = paint.stroke[k];
  return vwSvg(name, attrs, parent || c.svg);
}

function vwChartBox(c, props, x, y, w, h, fill, line) {
  var f = vwFillOf(props), paint = f && vwPaint(f, c.defs, c.how);
  var ln = vwAt(props, "ln"), stroke = ln && vwStroke(ln, null, c.defs, c.how);
  if (!paint && !fill && !stroke && !line) return;
  var attrs = { x: x, y: y, width: w, height: h, fill: paint ? paint.paint : f ? "none" : fill || "none" };
  if (paint && paint.alpha < 1) attrs["fill-opacity"] = paint.alpha;
  if (stroke) Object.assign(attrs, stroke); else if (line) { attrs.stroke = line; attrs["stroke-width"] = 0.75; }
  vwSvg("rect", attrs, c.svg);
}

/* ---- Text ---- */

var vwChartPen = null;

function vwChartWidth(text, font) {
  vwChartPen = vwChartPen || document.createElement("canvas").getContext("2d");
  vwChartPen.font = (font.italic ? "italic " : "") + (font.bold ? "bold " : "") + "100px \"" + font.face + "\", sans-serif";
  return vwChartPen.measureText(text).width * font.size / 100;
}

/* Text at a point, [anchor] start, middle or end, centred on y, and turned by [turn] degrees */
function vwChartText(c, text, x, y, font, anchor, turn) {
  var el = vwSvg("text", {
    x: vwR(x), y: vwR(y), "text-anchor": anchor || "middle", "font-size": font.size, fill: font.color || c.ink, stroke: "none",
    "font-weight": font.bold ? "bold" : null, "font-style": font.italic ? "italic" : null, dy: "0.35em",
    transform: turn ? "rotate(" + vwR(turn) + " " + vwR(x) + " " + vwR(y) + ")" : null
  }, c.svg);
  el.style.fontFamily = "\"" + font.face + "\", sans-serif";
  el.textContent = text;
  return el;
}

function vwChartWrap(text, font, room) {
  var lines = [], line = "";
  String(text).split(/\s+/).forEach(function (word) {
    var longer = line ? line + " " + word : word;
    if (line && vwChartWidth(longer, font) > room) { lines.push(line); line = word; } else line = longer;
  });
  lines.push(line);
  return lines;
}

/* A number as its format shows it: the formats charts use, not all of Excel's */
function vwChartNumber(v, format) {
  if (typeof v !== "number" || !isFinite(v)) return "";
  var parts = String(format || "General").split(";"), f = v < 0 && parts[1] ? parts[1] : v === 0 && parts[2] ? parts[2] : parts[0];
  var signed = v < 0 && !parts[1];
  if (/^general$/i.test(f) || !f) return String(+v.toPrecision(10));
  f = f.replace(/\[\$([^\]-]*)[^\]]*\]/g, "$1").replace(/\[[^\]]*\]/g, "").replace(/_.|\*./g, "");
  var bare = f.replace(/"[^"]*"/g, "");
  if (/[ymdhs]/i.test(bare) && !/[0#]/.test(bare)) return vwChartDate(v, f);
  var core = /[#0?][#0?,.]*(?:E\+?0+)?/i.exec(f);
  if (!core) return f.replace(/["\\]/g, "") || String(v);
  if (/E/i.test(core[0])) return v.toExponential((/\.(0+)/.exec(core[0]) || ["", ""])[1].length).replace("e", "E");
  var n = Math.abs(v) * (/%/.test(bare) ? 100 : 1), scale = /,+$/.exec(core[0]);
  if (scale) n /= Math.pow(1000, scale[0].length);
  var decimals = (/\.([0#?]+)/.exec(core[0]) || ["", ""])[1], text = n.toFixed(Math.min(20, decimals.length));
  var least = decimals.replace(/#+$/, "").length;
  while (/\./.test(text) && text.split(".")[1].length > least && /0$/.test(text)) text = text.slice(0, -1);
  text = text.replace(/\.$/, "");
  if (/,[#0?]/.test(core[0])) text = text.replace(/^\d+/, function (d) { return d.replace(/\B(?=(\d{3})+$)/g, ","); });
  return (signed && +text.replace(/,/g, "") ? "-" : "") + f.slice(0, core.index).replace(/["\\]/g, "") + text + f.slice(core.index + core[0].length).replace(/["\\]/g, "");
}

var VW_MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

function vwChartDate(v, f) {
  var d = new Date(Math.round((v - 25569) * 864e5)), days = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
  function two(n) { return ("0" + n).slice(-2); }
  return f.replace(/"([^"]*)"|\\(.)|yyyy|yy|m{1,5}|d{1,4}|h{1,2}|s{1,2}|AM\/PM/gi, function (m, quoted, escaped, at) {
    if (quoted !== undefined || escaped !== undefined) return quoted || escaped || "";
    var hour = d.getUTCHours();
    switch (m.toLowerCase()) {
      case "yyyy": return d.getUTCFullYear();
      case "yy": return two(d.getUTCFullYear() % 100);
      case "m": case "mm":
        if (/h{1,2}\W*$/i.test(f.slice(0, at)) || /^\W*s/i.test(f.slice(at + m.length))) return two(d.getUTCMinutes());
        return m.length === 2 ? two(d.getUTCMonth() + 1) : d.getUTCMonth() + 1;
      case "mmm": return VW_MONTHS[d.getUTCMonth()].slice(0, 3);
      case "mmmm": return VW_MONTHS[d.getUTCMonth()];
      case "mmmmm": return VW_MONTHS[d.getUTCMonth()].charAt(0);
      case "d": return d.getUTCDate();
      case "dd": return two(d.getUTCDate());
      case "ddd": return days[d.getUTCDay()].slice(0, 3);
      case "dddd": return days[d.getUTCDay()];
      case "h": case "hh": if (/AM\/PM/i.test(f)) hour = hour % 12 || 12; return m.length === 2 ? two(hour) : hour;
      case "s": case "ss": return two(d.getUTCSeconds());
      case "am/pm": return d.getUTCHours() < 12 ? "AM" : "PM";
    }
    return m;
  });
}

function vwChartPlace(el, c) {
  var m = vwAt(el, "layout/manualLayout");
  if (!m) return null;
  function get(k) { var v = parseFloat(vwSet(m, k, "x")); return isFinite(v) ? v : null; }
  return { x: get("x") === null ? null : get("x") * c.w, y: get("y") === null ? null : get("y") * c.h,
    w: get("w") === null ? null : get("w") * c.w, h: get("h") === null ? null : get("h") * c.h,
    inner: vwSet(m, "layoutTarget", "outer") === "inner", edge: vwSet(m, "xMode", "factor") === "edge" };
}

/* A title's lines, from what was typed in it, or a cell it shows */
function vwChartWords(title) {
  var rich = vwAt(title, "tx/rich");
  if (rich) {
    return vwAll(rich, "p").map(function (p) {
      return [].map.call(p.querySelectorAll("*|t"), function (t) { return t.textContent; }).join("");
    });
  }
  var v = vwAt(title, "tx") && vwAt(title, "tx").querySelector("*|v");
  return v ? [v.textContent] : null;
}

function vwChartTitle(c, chart, groups, area) {
  var title = vwAt(chart, "title"), words = title && vwChartWords(title);
  if (!title || (vwYes(vwSet(chart, "autoTitleDeleted", "0")) && !words)) return;
  if (!words) words = groups.length === 1 && groups[0].series.length === 1 && groups[0].series[0].named ? [groups[0].series[0].name] : ["Chart Title"];
  var font = vwChartFont(vwAt(title, "tx/rich") || vwAt(title, "txPr"), Object.assign({}, c.font, c.sheet ? { size: c.font.size * 1.8, bold: true } : { size: c.font.size * 1.4 }), c.theme);
  /* Typed without any look, as other programs leave it, it has Office's oldest one */
  if (c.bare && !title.querySelector("*|defRPr, *|rPr")) { font.size = 18; font.face = "Arial"; }
  var at = vwChartPlace(title, c), room = at && at.x !== null ? c.w - at.x : c.w * 0.86, lines = [];
  words.forEach(function (line) { lines = lines.concat(vwChartWrap(line, font, room)); });
  var step = font.size * 1.2, wide = Math.max.apply(0, lines.map(function (l) { return vwChartWidth(l, font); }));
  var x = at && at.x !== null ? at.x + wide / 2 + 3 : c.w / 2, y = at && at.y !== null ? at.y + 3 : area.t + 3;
  var algn = (vwAt(title, "tx/rich/p/pPr") || title).getAttribute("algn");
  lines.forEach(function (line, i) {
    if (algn === "r") vwChartText(c, line, x + wide / 2, y + step * (i + 0.5), font, "end");
    else if (algn === "l") vwChartText(c, line, x - wide / 2, y + step * (i + 0.5), font, "start");
    else vwChartText(c, line, x, y + step * (i + 0.5), font);
  });
  if (!vwYes(vwSet(title, "overlay", "0")) && !(at && at.y > c.h / 2)) area.t = Math.max(area.t, y + step * lines.length + 6);
}

/* ---- Legend ---- */

function vwChartLegend(c, chart, groups, area) {
  var legend = vwAt(chart, "legend");
  if (!legend) return;
  var pos = vwSet(legend, "legendPos", "r"), font = vwChartFont(vwAt(legend, "txPr"), c.font, c.theme), items = [], gone = {};
  vwAll(legend, "legendEntry").forEach(function (e) {
    if (vwYes(vwSet(e, "delete", "0"))) gone[vwSet(e, "idx", "")] = true;
    else font = vwChartFont(vwAt(e, "txPr"), font, c.theme);
  });
  groups.forEach(function (g) {
    if (g.vary) {
      var s = g.series[0], n = Math.max(s.cats.list.length, s.vals.list.length);
      for (var i = 0; i < Math.min(n, 60); i++) items.push({ name: vwChartCat(s, i), s: s, i: i });
    } else {
      g.series.forEach(function (s) { items.push({ name: s.name, s: s, i: null }); });
    }
  });
  groups.forEach(function (g) {
    g.series.forEach(function (s) { s.trends.forEach(function (t) { items.push({ name: vwTrendName(t, s), s: s, i: null, trend: t }); }); });
  });
  items = items.filter(function (it, i) { return !gone[i]; });
  if (!items.length) return;
  var line = font.size * 1.35, key = font.size * 0.55, side = /^(l|r|tr)$/.test(pos);
  /* Office lists them as they are stacked, or as sideways bars rise, and spreads a list at the side out */
  var first = groups[0], stacked = /tacked$/.test(first.grouping);
  if ((first.kind === "bar" && first.sideways ? !stacked : stacked && side) && !first.vary) items.reverse();
  if (side) line = font.size * 1.22 + 5.6;
  function long(it) { return /^(line|scatter|radar)$/.test(it.s.group.kind) && it.s.group.radar !== "filled"; }
  items.forEach(function (it) {
    it.key = long(it) || it.trend ? font.size * 2 : key;
    it.w = it.key + 4 + vwChartWidth(it.name, font);
  });
  var at = vwChartPlace(legend, c), widest = Math.max.apply(0, items.map(function (it) { return it.w; })), rows = [], x, y;
  if (side || (at && at.w && at.h && at.h > at.w)) {
    rows = items.map(function (it) { return [it]; });
  } else {
    var room = at && at.w ? at.w : c.w * 0.92, row = [], used = 0;
    items.forEach(function (it) {
      if (row.length && used + it.w > room) { rows.push(row); row = []; used = 0; }
      row.push(it);
      used += it.w + 10;
    });
    rows.push(row);
  }
  var high = rows.length * line, wide = side ? widest : Math.max.apply(0, rows.map(vwChartRow));
  if (at && at.x !== null) {
    x = at.x + (at.w ? Math.max(4, (at.w - wide) / 2) : 4); y = at.y + (at.h ? Math.max(0, (at.h - high) / 2) : 0);
    if (at.h && rows.length > 1 && at.h > high) { line = at.h / rows.length; y = at.y; }
  } else {
    x = pos === "l" ? area.l + 4 : side ? area.r - wide - 6 : (c.w - wide) / 2;
    y = pos === "t" ? area.t : pos === "b" ? area.b - high - 2 : pos === "tr" ? area.t : area.t + Math.max(0, (area.b - area.t - high) / 2);
  }
  if (!vwYes(vwSet(legend, "overlay", "0"))) {
    if (pos === "l") area.l = Math.max(area.l, x + wide + 8);
    else if (side) area.r = Math.min(area.r, x - 8);
    else if (pos === "t") area.t = Math.max(area.t, y + high + 6);
    else area.b = Math.min(area.b, y - 8);
  }
  vwChartBox(c, vwAt(legend, "spPr"), x - 4, y - 2, wide + 8, line * rows.length + 4, null, null);
  rows.forEach(function (row, r) {
    var left = side || rows[0].length < 2 && rows.length > 1 ? x : x + (wide - vwChartRow(row)) / 2, mid = y + line * (r + 0.5);
    row.forEach(function (it) {
      var lined = long(it), paint = vwChartPaint(c, it.s, it.i, lined);
      if (it.trend) {
        vwChartLine(c, vwAt(it.trend, "spPr"), "M" + vwR(left) + " " + vwR(mid) + "h" + vwR(it.key), c.ink);
      } else if (lined) {
        if (paint.stroke) vwSvg("path", Object.assign({ d: "M" + vwR(left) + " " + vwR(mid) + "h" + vwR(it.key), fill: "none" }, paint.stroke), c.svg);
        vwChartMarker(c, it.s, null, left + it.key / 2, mid);
      } else {
        vwChartShape(c, "rect", { x: left, y: mid - key / 2, width: key, height: key }, paint);
      }
      vwChartText(c, it.name, left + it.key + 4, mid, font, "start");
      left += it.w + 10;
    });
  });
}

function vwChartRow(row) { return row.reduce(function (sum, it) { return sum + it.w + 10; }, -10); }

function vwChartCat(s, i) {
  var v = s.cats.list[i];
  if (v === undefined || v === null) return String(i + 1);
  return s.cats.text ? String(v) : vwChartNumber(parseFloat(v), s.cats.format);
}

/* ---- Labels and markers ---- */

/* The label of point [i], or "" for none, with its font and place */
function vwChartLabel(c, s, i, value, share) {
  var all = s.labels, own = null;
  vwAll(all, "dLbl").forEach(function (l) { if (+vwSet(l, "idx", -1) === i) own = l; });
  var from = own || all;
  if (!from || vwYes(vwSet(from, "delete", "0"))) return null;
  function shows(name) { return vwYes(vwSet(from, name, vwSet(all, name, "0"))); }
  var words = own && vwChartWords(own), bits = [];
  if (!words) {
    var format = vwAt(own, "numFmt") || vwAt(all, "numFmt"), code = format && format.getAttribute("formatCode");
    if (format && vwYes(format.getAttribute("sourceLinked"))) code = null;
    if (shows("showSerName")) bits.push(s.name);
    if (shows("showCatName")) bits.push(vwChartCat(s, i));
    if (shows("showVal")) bits.push(vwChartNumber(value, code || s.vals.format));
    if (shows("showPercent") && share !== null) bits.push(vwChartNumber(share, code && /%/.test(code) ? code : "0%"));
    if (!bits.length) return null;
  }
  var sep = vwAt(from, "separator") || vwAt(all, "separator");
  /* Words typed in a label look as typed, whatever the other labels do */
  var font = words ? c.font : vwChartFont(vwAt(all, "txPr"), c.font, c.theme);
  if (own) font = vwChartFont(words ? vwAt(own, "tx/rich") : vwAt(own, "txPr"), font, c.theme);
  return { lines: words || bits.join(sep ? sep.textContent : ", ").split("\n"), font: font, pos: vwSet(from, "dLblPos", vwSet(all, "dLblPos", "")) };
}

function vwChartSay(c, label, x, y, anchor) {
  var step = label.font.size * 1.2;
  label.lines.forEach(function (line, i) {
    vwChartText(c, line, x, y + (i - (label.lines.length - 1) / 2) * step, label.font, anchor);
  });
}

var VW_MARKERS = ["diamond", "square", "triangle", "x", "star", "circle"];

function vwChartMarker(c, s, i, x, y) {
  var own = i !== null && s.points[i] && vwAt(s.points[i], "marker"), mark = own || s.marker, g = s.group;
  var kind = vwSet(mark, "symbol", null), auto = kind === null || kind === undefined || kind === "auto";
  if (auto) {
    /* A chart of lines says on the group whether its series have markers */
    var wants = g.kind === "scatter" ? !/^(line|smooth)$/.test(g.scatter) : g.kind === "radar" ? g.radar === "marker" : vwYes(vwSet(g.el, "marker", "0"));
    if (g.stock || !wants) return;
    kind = VW_MARKERS[s.idx % 6];
  }
  if (kind === "none") return;
  var size = parseFloat(vwSet(mark, "size", vwSet(s.marker, "size", s.marker ? "5" : "7"))) / 2, props = vwAt(own, "spPr") || vwAt(s.marker, "spPr");
  var base = vwChartColor(c, g.vary && i !== null ? i : s.idx), fill = vwFillOf(props), paint = fill && vwPaint(fill, c.defs, c.how);
  var ln = vwAt(props, "ln"), stroke = ln ? vwStroke(ln, null, c.defs, c.how) : null;
  var line = /^(x|star|plus|dash)$/.test(kind), r = size, p = vwNewPath();
  if (kind === "square") p.box(x - r, y - r, x + r, y + r, 0, 0, 0, 0);
  else if (kind === "diamond") p.poly([x, y - r, x + r, y, x, y + r, x - r, y]);
  else if (kind === "triangle") p.poly([x, y - r, x + r, y + r, x - r, y + r]);
  else if (kind === "x") p.M(x - r, y - r).L(x + r, y + r).M(x + r, y - r).L(x - r, y + r);
  else if (kind === "star") p.M(x - r, y - r).L(x + r, y + r).M(x + r, y - r).L(x - r, y + r).M(x, y - r).L(x, y + r);
  else if (kind === "plus") p.M(x - r, y).L(x + r, y).M(x, y - r).L(x, y + r);
  else if (kind === "dash" || kind === "dot") p.M(x - (kind === "dot" ? 0 : r), y).L(x + r, y);
  else p.oval(x - r, y - r, 2 * r, 2 * r);
  vwSvg("path", Object.assign({ d: p.d, fill: line ? "none" : fill ? (paint ? paint.paint : "none") : base },
    stroke || (ln ? {} : { stroke: base, "stroke-width": 0.75 })), c.svg);
}

/* ---- Axes ---- */

function vwChartNice(span, most) {
  var raw = span / Math.max(1, most), ten = Math.pow(10, Math.floor(Math.log(raw) / Math.LN10)), n = raw / ten;
  return (n <= 1.0001 ? 1 : n <= 2.0001 ? 2 : n <= 5.0001 ? 5 : 10) * ten;
}

/* Where an axis of values starts, ends and is marked, as Office picks them where the file does not say */
function vwChartScale(axis, lo, hi, length, font, percent) {
  var scaling = vwAt(axis, "scaling"), log = parseFloat(vwSet(scaling, "logBase", "0"));
  var min = parseFloat(vwSet(scaling, "min", "x")), max = parseFloat(vwSet(scaling, "max", "x")), step = parseFloat(vwSet(axis, "majorUnit", "x"));
  if (!(hi >= lo)) { lo = 0; hi = 1; }
  if (log > 1 && hi > 0) {
    var small = isFinite(min) && min > 0 ? min : Math.pow(log, Math.floor(Math.log(Math.max(lo, 1e-9)) / Math.log(log)));
    var large = isFinite(max) ? max : Math.pow(log, Math.ceil(Math.log(hi) / Math.log(log))), at = [];
    for (var v = small; v <= large * 1.0001 && at.length < 40; v *= log) at.push(v);
    return { min: small, max: Math.max(large, small * log), ticks: at, log: true };
  }
  if (percent) { lo = lo < 0 ? -1 : 0; hi = 1; }
  if (lo === hi) { if (lo > 0) lo = 0; else if (lo < 0) hi = 0; else hi = 1; }
  var bottom = lo, top = hi, most = Math.max(2, length / (font.size * 1.45));
  if (lo >= 0 && (hi - lo) / hi > 1 / 6 || lo >= 0 && lo === 0) bottom = 0; else if (lo > 0) bottom = lo - (hi - lo) / 2;
  if (hi <= 0 && ((hi - lo) / -lo > 1 / 6 || hi === 0)) top = 0; else if (hi < 0) top = hi + (hi - lo) / 2;
  if (!percent) {
    if (top > 0) top += (top - bottom) * 0.05;
    if (bottom < 0) bottom -= (top - bottom) * 0.05;
  }
  if (isFinite(min)) bottom = min;
  if (isFinite(max)) top = max;
  if (!(top > bottom)) top = bottom + 1;
  if (!(step > 0)) {
    /* The finest round step whose labels have room, once the ends are rounded to it too */
    step = vwChartNice(top - bottom, Math.min(10, most));
    for (var tries = 0; tries < 3; tries++) {
      var count = (isFinite(max) ? top / step : Math.ceil(top / step - 1e-9)) - (isFinite(min) ? bottom / step : Math.floor(bottom / step + 1e-9));
      if (count <= most) break;
      step = vwChartNice(step * 1.5, 1);
    }
  }
  if ((top - bottom) / step > 200) step = vwChartNice(top - bottom, 10);
  if (!isFinite(min)) bottom = Math.floor(bottom / step + 1e-9) * step;
  if (!isFinite(max)) top = Math.ceil(top / step - 1e-9) * step;
  var ticks = [];
  for (var i = 0; bottom + i * step <= top + step * 1e-6; i++) ticks.push(+(bottom + i * step).toPrecision(12));
  return { min: bottom, max: top, ticks: ticks, step: step };
}

function vwChartLine(c, props, d, otherwise) {
  var ln = vwAt(props, "ln"), stroke = ln ? vwStroke(ln, null, c.defs, c.how) : otherwise && { stroke: otherwise, "stroke-width": 0.75 };
  if (stroke && d) vwSvg("path", Object.assign({ d: d, fill: "none" }, stroke), c.svg);
}

function vwChartPlot(c, plot, groups, area) {
  var axes = {};
  ["catAx", "dateAx", "valAx", "serAx"].forEach(function (name) {
    vwAll(plot, name).forEach(function (el) { axes[vwSet(el, "axId")] = { el: el, type: name, id: vwSet(el, "axId") }; });
  });
  var sideways = groups.some(function (g) { return g.kind === "bar" && g.sideways; });
  /* Each pair of axes with the groups drawn on it: the first is the main one */
  var pairs = [];
  groups.forEach(function (g) {
    var mine = g.axes.map(function (id) { return axes[id]; }).filter(Boolean);
    var xy = /^(scatter|bubble)$/.test(g.kind);
    var cat = xy ? mine[0] : mine.filter(function (a) { return a.type !== "valAx"; })[0];
    var val = xy ? mine[1] : mine.filter(function (a) { return a.type === "valAx"; })[0];
    var key = g.axes.join(), pair = pairs.filter(function (p) { return p.key === key; })[0];
    if (!pair) pairs.push(pair = { key: key, cat: cat || { el: null }, val: val || { el: null }, groups: [], xy: xy });
    pair.groups.push(g);
  });

  var place = vwChartPlace(plot, c), fixed = place && place.w && place.h;
  pairs.forEach(function (p) {
    var lo = Infinity, hi = -Infinity, xlo = Infinity, xhi = -Infinity, n = 0;
    p.percent = p.groups.every(function (g) { return g.grouping === "percentStacked"; });
    p.groups.forEach(function (g) {
      var stacked = /tacked$/.test(g.grouping) && !p.xy, count = 0;
      g.series.forEach(function (s) { count = Math.max(count, s.vals.list.length, p.xy ? 0 : s.cats.list.length); });
      g.count = count;
      n = Math.max(n, count);
      for (var i = 0; i < count; i++) {
        var up = 0, down = 0, total = 0;
        g.series.forEach(function (s) { total += Math.abs(s.vals.list[i] || 0); });
        g.series.forEach(function (s) {
          var v = s.vals.list[i];
          if (v === undefined) return;
          if (!s.span) s.span = [];
          if (stacked) {
            var part = g.grouping === "percentStacked" ? (total ? v / total : 0) : v;
            /* Lines and areas pile up signed; columns pile those below zero downwards */
            if (v < 0 && g.kind === "bar") { s.span[i] = [down, down += part]; } else { s.span[i] = [up, up += part]; }
          } else {
            s.span[i] = [0, v];
          }
          lo = Math.min(lo, s.span[i][1]); hi = Math.max(hi, s.span[i][1]);
          if (stacked || g.kind !== "line" && !p.xy) { lo = Math.min(lo, 0); hi = Math.max(hi, 0); }
          if (p.xy) {
            var x = s.cats.text ? i + 1 : parseFloat(s.cats.list[i]);
            if (!isFinite(x)) x = i + 1;
            (s.xs = s.xs || [])[i] = x;
            xlo = Math.min(xlo, x); xhi = Math.max(xhi, x);
          }
        });
      }
    });
    p.count = n; p.lo = lo; p.hi = hi; p.xlo = xlo; p.xhi = xhi;
    p.first = p.groups[0].series.filter(function (s) { return s.cats.list.length; })[0] || p.groups[0].series[0];
    ["cat", "val"].forEach(function (k) {
      var a = p[k];
      a.hidden = !a.el || vwYes(vwSet(a.el, "delete", "0"));
      a.font = vwChartFont(vwAt(a.el, "txPr"), c.font, c.theme);
      a.flip = vwSet(vwAt(a.el, "scaling"), "orientation", "minMax") === "maxMin";
      a.labels = !a.hidden && vwSet(a.el, "tickLblPos", "nextTo") !== "none";
      a.pos = vwSet(a.el, "axPos", (k === "cat") !== sideways ? "b" : "l");
      /* A valued format on the axis wins over the values' own unless the two are linked */
      var format = vwAt(a.el, "numFmt"), linked = !format || vwYes(format.getAttribute("sourceLinked"));
      a.format = format && (!linked || k === "cat") ? format.getAttribute("formatCode") : p.percent ? "0%" : p.first.vals.format;
      a.title = !a.hidden && vwAt(a.el, "title");
      a.across = (k === "cat") !== sideways;
    });
  });

  /* The room axis labels and titles take around the plot, measured before it is sized */
  var box = fixed ? { l: place.x, t: place.y, r: place.x + place.w, b: place.y + place.h } : { l: area.l, t: area.t, r: area.r, b: area.b };
  function scales() {
    pairs.forEach(function (p) {
      var up = sideways ? box.r - box.l : box.b - box.t, along = sideways ? box.b - box.t : box.r - box.l;
      /* A bubble needs room past its middle */
      var more = p.groups[0].kind === "bubble" ? 1.15 : 1;
      p.val.scale = vwChartScale(p.val.el, p.lo, p.hi * more, sideways ? up / 2.2 : up, p.val.font, p.percent);
      if (p.xy) p.cat.scale = vwChartScale(p.cat.el, p.xlo, p.xhi * more, along / 2, p.cat.font, false);
    });
  }
  function names(a, p) {
    if (a.scale) return a.scale.ticks.map(function (v) { return vwChartNumber(v, a.format); });
    var out = [];
    for (var i = 0; i < p.count; i++) out.push(vwChartCat(p.first, i));
    return out;
  }
  function side(a) {
    /* An axis at the far end of the one it crosses is drawn on the other side */
    var other = a.other;
    if (a.pos === "t" || a.pos === "r") return "far";
    if (other && other.flip && !vwAt(a.el, "crosses[val]") && vwSet(a.el, "crosses", "autoZero") === "autoZero") return "far";
    return vwSet(a.el, "crosses", "") === "max" ? "far" : "near";
  }
  pairs.forEach(function (p) { p.cat.other = p.val; p.val.other = p.cat; });
  scales();
  if (!fixed || !place.inner) {
    pairs.forEach(function (p) {
      [p.val, p.cat].forEach(function (a) {
        var far = side(a) === "far", take = 0, list = names(a, p);
        if (a.labels) {
          if (a.across) {
            var each = (box.r - box.l) * 0.9 / Math.max(1, list.length);
            a.plan = vwChartAcross(list, a.font, each, !!a.scale, (box.b - box.t) * 0.4);
            take = a.plan.high + 6.5 + vwChartOuter(a, p).length * a.font.size * 1.5;
          } else {
            take = Math.min((box.r - box.l) * 0.45, Math.max.apply(0, list.map(function (t) { return vwChartWidth(t, a.font); }))) + 9;
          }
        }
        if (a.title) take += vwChartAxisFont(c, a).size * 1.2 + 6;
        if (a.across) { if (far) box.t += take; else box.b -= take; } else if (far) box.r -= take; else box.l += take;
      });
    });
    if (pairs[0].val.labels && !sideways) box.t += pairs[0].val.font.size * 0.5;
    box.r -= sideways || pairs[0].xy ? 10 : 5;
    /* Where the ends of the plot are points themselves, half of the names under them stand outside */
    var foot = pairs[0].cat;
    if (foot.across && foot.labels && !foot.scale && vwSet(pairs[0].val.el, "crossBetween", "between") === "midCat" && !(foot.plan && foot.plan.turn)) {
      var ends = names(foot, pairs[0]).map(function (t) { return vwChartWidth(t, foot.font) / 2 + 4; });
      if (ends.length) { box.l = Math.max(box.l, area.l + ends[0]); box.r = Math.min(box.r, area.r - ends[ends.length - 1]); }
    }
  }
  if (box.r - box.l < 10 || box.b - box.t < 10) return;
  scales();

  vwChartBox(c, vwAt(plot, "spPr"), box.l, box.t, box.r - box.l, box.b - box.t,
    /* The styles with a tinted ground: greys, then a colour each */
    c.style > 32 && c.style < 41 ? vwChartTint(c.style < 35 ? c.ink : "#" + c.theme.colors["accent" + (c.style - 34)], 0.2) : null, null);
  function along(a, share) {
    if (a.flip) share = 1 - share;
    return a.across ? box.l + share * (box.r - box.l) : box.b - share * (box.b - box.t);
  }
  function level(a, v) {
    var s = a.scale, share = s.log ? Math.log(Math.max(v, 1e-12) / s.min) / Math.log(s.max / s.min) : (v - s.min) / (s.max - s.min);
    return along(a, share);
  }
  pairs.forEach(function (p) {
    var between = p.val.el ? vwSet(p.val.el, "crossBetween", "between") !== "midCat" : true;
    p.groups.forEach(function (g) { if (g.kind === "bar") between = true; });
    p.slot = 1 / Math.max(1, between ? p.count : p.count - 1);
    p.cat.at = function (i) { return along(p.cat, between ? (i + 0.5) * p.slot : i * p.slot); };
    p.val.at = function (v) { return level(p.val, v); };
    if (p.xy) p.cat.at = function (v) { return level(p.cat, v); };
    p.between = between;
  });

  /* Gridlines lie under everything */
  pairs.forEach(function (p) {
    [p.cat, p.val].forEach(function (a) {
      var grid = !a.hidden || a.el ? vwAt(a.el, "majorGridlines") : null, d = "";
      if (!grid) return;
      var spots = a.scale ? a.scale.ticks.map(a.at) : [];
      if (!a.scale) for (var i = 0; i <= p.count; i++) spots.push(along(a, i / Math.max(1, p.count)));
      spots.forEach(function (at) { d += a.across ? "M" + vwR(at) + " " + vwR(box.t) + "V" + vwR(box.b) : "M" + vwR(box.l) + " " + vwR(at) + "H" + vwR(box.r); });
      vwChartLine(c, vwAt(grid, "spPr"), d, c.faint);
    });
  });

  var id = "vw-paint-" + ++vwPaintId, clip = vwSvg("clipPath", { id: id }, c.defs), says = [];
  vwSvg("rect", { x: box.l - 1, y: box.t - 1, width: box.r - box.l + 2, height: box.b - box.t + 2 }, clip);
  var page = c.svg;
  pairs.forEach(function (p) {
    p.groups.slice().sort(function (a, b) { return VW_CHART_DEPTH[a.kind] - VW_CHART_DEPTH[b.kind]; }).forEach(function (g) {
      c.svg = vwSvg("g", { "clip-path": "url(#" + id + ")" }, page);
      vwChartGroup(c, p, g, box, says);
      vwChartTrends(c, p, g);
      c.svg = page;
    });
  });
  pairs.forEach(function (p) {
    [p.cat, p.val].forEach(function (a) { if (!a.hidden) vwChartAxis(c, p, a, names(a, p), box, side(a) === "far", along); });
  });
  says.forEach(function (say) { vwChartSay(c, say[0], say[1], say[2], say[3]); });
}

var VW_CHART_DEPTH = { area: 0, bar: 1, line: 2, bubble: 2, scatter: 3 };

/* The names of the groups an axis's own are in, a row under them for each level */
function vwChartOuter(a, p) {
  return !a.scale && a.across && p.first.cats.outer || [];
}

/* How the names along the foot of a chart fit: in lines, turned, or some left out */
function vwChartAcross(list, font, each, numbers, most) {
  var widest = Math.max.apply(0, list.map(function (t) { return vwChartWidth(t, font); }).concat(0)), step = font.size * 1.15;
  var turn = font.rot && Math.abs(font.rot) <= 90 ? font.rot : font.vert === "vert270" ? -90 : 0;
  if (!turn && (widest <= each || numbers)) return { turn: 0, high: step, every: numbers ? Math.max(1, Math.ceil((widest + 4) / (each / 0.9))) : 1 };
  if (!turn) {
    var lines = list.map(function (t) { return vwChartWrap(t, font, each); });
    var tall = Math.max.apply(0, lines.map(function (l) { return l.length; }));
    var fits = lines.every(function (l) { return l.every(function (t) { return vwChartWidth(t, font) <= each * 1.05; }); });
    if (fits && tall <= 4) return { turn: 0, high: step * tall, every: 1, lines: lines };
    turn = -45;
  }
  var every = Math.max(1, Math.ceil(step / (each / 0.9))), sin = Math.abs(Math.sin(turn * Math.PI / 180));
  return { turn: turn, high: Math.min(most, widest * sin + step * 0.6), every: every, room: most / Math.max(0.2, sin) };
}

function vwChartAxisFont(c, a) {
  return vwChartFont(vwAt(a.title, "tx/rich") || vwAt(a.title, "txPr"), c.sheet ? Object.assign({}, c.font, { bold: true }) : c.font, c.theme);
}

function vwChartAxis(c, p, a, list, box, far, along) {
  var other = a.other, at, edge, cross = 0;
  if (other.scale && !other.scale.log) cross = Math.min(other.scale.max, Math.max(other.scale.min, 0));
  var said = parseFloat(vwSet(a.el, "crossesAt", "x")), where = vwSet(a.el, "crosses", "autoZero");
  if (a.across) edge = far ? box.t : box.b; else edge = far ? box.r : box.l;
  at = edge;
  if (other.scale && !/^(max|min)$/.test(where)) at = other.at(isFinite(said) ? said : other.scale.log ? other.scale.min : cross);
  var line = a.across ? "M" + vwR(box.l) + " " + vwR(at) + "H" + vwR(box.r) : "M" + vwR(at) + " " + vwR(box.t) + "V" + vwR(box.b);
  var props = vwAt(a.el, "spPr"), marks = vwSet(a.el, "majorTickMark", "cross"), out = (a.across ? !far : far) ? 3 : -3;
  if (marks !== "none") {
    var spots = a.scale ? a.scale.ticks.map(a.at) : [], from = /^(in|cross)$/.test(marks) ? -out : 0, to = /^(out|cross)$/.test(marks) ? out : 0;
    if (!a.scale && p.count <= 200) for (var i = 0; i <= p.count; i++) spots.push(along(a, i / Math.max(1, p.count)));
    spots.forEach(function (s) {
      line += a.across ? "M" + vwR(s) + " " + vwR(at + from) + "V" + vwR(at + to) : "M" + vwR(at + from) + " " + vwR(s) + "H" + vwR(at + to);
    });
  }
  vwChartLine(c, props, line, c.faint);

  var label = vwSet(a.el, "tickLblPos", "nextTo"), base = label === "nextTo" ? at : edge, high = 0;
  if (label === "high" || label === "low") {
    var up = (label === "high") !== other.flip;
    base = a.across ? (up ? box.t : box.b) : (up ? box.r : box.l);
    far = up;
  }
  if (a.labels) {
    var room = (box.r - box.l) / Math.max(1, a.scale ? list.length - 1 : list.length);
    var plan = a.across ? vwChartAcross(list, a.font, room * 0.95, !!a.scale, (box.b - box.t) * 0.6) : null;
    var skip = parseInt(vwSet(a.el, "tickLblSkip", "0"), 10) || (plan ? plan.every : a.scale ? 1 : Math.ceil(a.font.size * 1.15 * list.length / (box.b - box.t)));
    list.forEach(function (text, i) {
      if (i % skip) return;
      var s = a.scale ? a.at(a.scale.ticks[i]) : a.at(i);
      if (!a.across) {
        vwChartText(c, text, base + (far ? 6 : -6), s, a.font, far ? "start" : "end");
        high = Math.max(high, vwChartWidth(text, a.font));
        return;
      }
      if (plan.turn) {
        var cut = text;
        while (cut.length > 3 && vwChartWidth(cut, a.font) > plan.room) cut = cut.slice(0, -2);
        if (cut !== text) cut += "\u2026";
        vwChartText(c, cut, s, base + (far ? -7 : 7), a.font, (plan.turn < 0) !== far ? "end" : "start", plan.turn);
      } else {
        (plan.lines ? plan.lines[i] : [text]).forEach(function (one, k) {
          vwChartText(c, one, s, base + (far ? -1 : 1) * (6.5 + a.font.size * (0.55 + 1.15 * k)), a.font);
        });
      }
    });
    if (a.across) high = plan.high;
    var outer = vwChartOuter(a, p), step = a.font.size * 1.5, away = far ? -1 : 1, foot = base + away * (high + 4), walls = "";
    outer.forEach(function (lvl, k) {
      lvl.forEach(function (one, i) {
        var from = along(a, one[0] / Math.max(1, p.count)), to = along(a, (i + 1 < lvl.length ? lvl[i + 1][0] : p.count) / Math.max(1, p.count));
        var wide = Math.abs(to - from), says = one[1];
        while (says.length > 1 && vwChartWidth(says, a.font) > wide) says = says.slice(0, -1);
        if (wide > a.font.size) vwChartText(c, says, (from + to) / 2, foot + away * step * (k + 0.5), a.font);
        walls += "M" + vwR(from) + " " + vwR(base) + "V" + vwR(foot + away * step * (k + 1)) + (i + 1 === lvl.length ? "M" + vwR(to) + " " + vwR(base) + "V" + vwR(foot + away * step * (k + 1)) : "");
      });
    });
    if (walls) vwChartLine(c, props, walls, c.faint);
    high += outer.length * step;
  }
  if (a.title) {
    var words = (vwChartWords(a.title) || ["Axis Title"]).join(" "), font = vwChartAxisFont(c, a), spot = vwChartPlace(a.title, c);
    var gap = (a.labels ? high + 7 : 4) + font.size * 0.75, wide = vwChartWidth(words, font);
    if (a.across) {
      vwChartText(c, words, spot && spot.x !== null ? spot.x + wide / 2 : (box.l + box.r) / 2, spot && spot.y !== null ? spot.y + font.size * 0.6 : edge + (far ? -gap : gap), font);
    } else {
      vwChartText(c, words, spot && spot.x !== null ? spot.x + font.size * 0.6 : edge + (far ? gap : -gap), spot && spot.y !== null ? spot.y + wide / 2 : (box.t + box.b) / 2, font, "middle",
        font.rot === 0 || font.vert === "horz" ? 0 : far && font.rot > 0 ? 90 : -90);
    }
  }
}

/* ---- Trend lines ---- */

var VW_TRENDS = { linear: "Linear", exp: "Expon.", log: "Log.", power: "Power", poly: "Poly.", movingAvg: "Per. Mov. Avg." };

function vwTrendName(t, s) {
  var own = vwAt(t, "name"), kind = vwSet(t, "trendlineType", "linear");
  return own ? own.textContent : (kind === "movingAvg" ? vwSet(t, "period", "2") + " " : "") + (VW_TRENDS[kind] || VW_TRENDS.linear) + " (" + s.name + ")";
}

/* The curve of [t] that lies nearest to [points], each an x and a y: its y for an x, or null for none */
function vwTrendOf(t, points) {
  var kind = vwSet(t, "trendlineType", "linear"), logX = /^(log|power)$/.test(kind), logY = /^(exp|power)$/.test(kind);
  var order = kind === "poly" ? Math.min(6, Math.max(2, parseInt(vwSet(t, "order", "2"), 10) || 2)) : 1, fixed = parseFloat(vwSet(t, "intercept", ""));
  points = points.filter(function (p) { return (!logX || p[0] > 0) && (!logY || p[1] > 0); }).map(function (p) { return [logX ? Math.log(p[0]) : p[0], logY ? Math.log(p[1]) : p[1]]; });
  if (points.length < 2) return null;
  /* Counted from the middle of the points, so that a year to the sixth power still tells one point from the next */
  var held = isFinite(fixed) && !logX, mid = held ? 0 : points.reduce(function (n, p) { return n + p[0]; }, 0) / points.length, rows = [], n = order + 1, i, j, k;
  var wide = Math.max.apply(0, points.map(function (p) { return Math.abs(p[0] - mid); })) || 1;
  function to(x) { return ((logX ? Math.log(x) : x) - mid) / wide; }
  for (i = 0; i < n; i++) {
    rows.push([]);
    for (j = 0; j <= n; j++) rows[i][j] = points.reduce(function (sum, p) { var x = (p[0] - mid) / wide; return sum + Math.pow(x, i) * (j < n ? Math.pow(x, j) : p[1]); }, 0);
  }
  if (held) { rows[0] = rows[0].map(function (v, at) { return at === 0 ? 1 : at === n ? (logY ? Math.log(fixed) : fixed) : 0; }); }
  for (i = 0; i < n; i++) {
    for (k = i, j = i + 1; j < n; j++) if (Math.abs(rows[j][i]) > Math.abs(rows[k][i])) k = j;
    var pivot = rows[k];
    rows[k] = rows[i];
    rows[i] = pivot;
    if (Math.abs(pivot[i]) < 1e-12) return null;
    for (j = 0; j < n; j++) {
      if (j === i) continue;
      var share = rows[j][i] / pivot[i];
      for (k = i; k <= n; k++) rows[j][k] -= share * pivot[k];
    }
  }
  return function (x) {
    var y = 0;
    for (var e = 0; e < n; e++) y += rows[e][n] / rows[e][e] * Math.pow(to(x), e);
    return logY ? Math.exp(y) : y;
  };
}

function vwChartTrends(c, p, g) {
  g.series.forEach(function (s) {
    s.trends.forEach(function (t) {
      var points = [], d = "";
      s.vals.list.forEach(function (v, i) { if (isFinite(v)) points.push([p.xy ? s.xs[i] : i + 1, v]); });
      points.sort(function (a, b) { return a[0] - b[0]; });
      if (points.length < 2) return;
      function to(x, y) {
        /* Names have no place between them but what lies in the middle of two */
        var at = p.xy ? p.cat.at(x) : p.cat.at(0) + (x - 1) * (p.cat.at(1) - p.cat.at(0)), up = p.val.at(y);
        d += (d ? "L" : "M") + (p.cat.across ? vwR(at) + " " + vwR(up) : vwR(up) + " " + vwR(at));
      }
      if (vwSet(t, "trendlineType", "linear") === "movingAvg") {
        var over = Math.max(2, parseInt(vwSet(t, "period", "2"), 10) || 2);
        for (var i = over - 1; i < points.length; i++) {
          to(points[i][0], points.slice(i - over + 1, i + 1).reduce(function (sum, q) { return sum + q[1]; }, 0) / over);
        }
      } else {
        var curve = vwTrendOf(t, points), from = points[0][0] - parseFloat(vwSet(t, "backward", "0")), end = points[points.length - 1][0] + parseFloat(vwSet(t, "forward", "0"));
        for (var k = 0; curve && k <= 60; k++) {
          var x = from + (end - from) * k / 60, y = curve(x);
          if (isFinite(y)) to(x, y);
        }
      }
      if (d) vwChartLine(c, vwAt(t, "spPr"), d, c.ink);
    });
  });
}

/* ---- What is plotted ---- */

function vwChartGroup(c, p, g, box, says) {
  var cat = p.cat, val = p.val, stacked = /tacked$/.test(g.grouping), swap = !cat.across;
  function pt(x, y) { return swap ? [y, x] : [x, y]; }
  var zero = val.scale.log ? val.scale.min : Math.min(val.scale.max, Math.max(val.scale.min, 0));

  if (g.kind === "bar") {
    var n = stacked ? 1 : g.series.length, over = stacked ? 0 : g.overlap;
    var whole = Math.abs(cat.at(1) - cat.at(0)) || (swap ? box.b - box.t : box.r - box.l);
    if (g.count < 2) whole = swap ? box.b - box.t : box.r - box.l;
    var bar = whole / (n - (n - 1) * over + g.gap), dir = (cat.at(1) >= cat.at(0)) ? 1 : -1;
    g.series.forEach(function (s, k) {
      for (var i = 0; s.span && i < s.span.length; i++) {
        if (!s.span[i]) continue;
        var mid = cat.at(i) + dir * (stacked ? 0 : (k - (n - 1) / 2) * bar * (1 - over));
        var a = val.at(stacked ? s.span[i][0] : zero), b = val.at(s.span[i][1]);
        var rect = swap ? { x: Math.min(a, b), y: mid - bar / 2, width: Math.abs(b - a), height: bar } :
          { x: mid - bar / 2, y: Math.min(a, b), width: bar, height: Math.abs(b - a) };
        c.how.w = c.w; c.how.h = c.h;
        vwChartShape(c, "rect", rect, vwChartPaint(c, s, i, false));
        var label = vwChartLabel(c, s, i, s.vals.list[i], null);
        if (!label) continue;
        var pos = label.pos || (stacked ? "ctr" : "outEnd"), away = Math.sign(b - a) || (swap ? 1 : -1), size = swap ? vwChartWidth(label.lines[0], label.font) / 2 + 3 : label.font.size * 0.75;
        var spot = pos === "ctr" ? (a + b) / 2 : pos === "inEnd" ? b - away * size : pos === "inBase" ? a + away * size : b + away * size;
        var xy = pt(mid, spot);
        says.push([label, xy[0], xy[1]]);
      }
    });
    return;
  }

  g.series.forEach(function (s) {
    var points = [], i, every = Math.max(1, Math.ceil((s.span || []).length / VW_CHART_POINTS));
    for (i = 0; s.span && i < s.span.length; i += every) {
      if (!s.span[i]) { points.push(null); continue; }
      var xy = pt(cat.at(p.xy ? s.xs[i] : i), val.at(s.span[i][1])), low = pt(cat.at(p.xy ? s.xs[i] : i), val.at(stacked ? s.span[i][0] : zero));
      points.push({ x: xy[0], y: xy[1], bx: low[0], by: low[1], i: i });
    }
    if (g.kind === "area") {
      var there = points.filter(Boolean);
      if (there.length) {
        var d = "M" + there.map(function (q) { return vwR(q.x) + " " + vwR(q.y); }).join("L") +
          "L" + there.slice().reverse().map(function (q) { return vwR(q.bx) + " " + vwR(q.by); }).join("L") + "Z";
        vwChartShape(c, "path", { d: d }, vwChartPaint(c, s, null, false));
      }
    } else if (g.kind === "bubble") {
      var most = 0, scale = parseFloat(vwSet(g.el, "bubbleScale", "100")) / 100;
      g.series.forEach(function (o) { o.sizes.list.forEach(function (v) { most = Math.max(most, Math.abs(v)); }); });
      points.forEach(function (q) {
        if (!q) return;
        var r = Math.sqrt(Math.abs(s.sizes.list[q.i] === undefined ? most : s.sizes.list[q.i]) / (most || 1)) * Math.min(box.r - box.l, box.b - box.t) / 7 * scale;
        q.wide = r;
        vwChartShape(c, "circle", { cx: q.x, cy: q.y, r: r }, vwChartPaint(c, s, q.i, false));
      });
    } else {
      var paint = vwChartPaint(c, s, null, true);
      if (paint.stroke && !(g.kind === "scatter" && g.scatter === "marker" && !vwAt(s.props, "ln"))) {
        vwSvg("path", Object.assign({ d: vwChartCurve(points, s.smooth, vwSet(c.xml, "chart/dispBlanksAs", "gap") === "span"), fill: "none", "stroke-linecap": "round" }, paint.stroke), c.svg);
      }
      points.forEach(function (q) { if (q) vwChartMarker(c, s, q.i, q.x, q.y); });
    }
    points.forEach(function (q) {
      var label = q && vwChartLabel(c, s, q.i, s.vals.list[q.i], null);
      if (!label) return;
      var wide = vwChartWidth(label.lines[0], label.font) / 2 + 6, tall = label.font.size * 0.6 + 6;
      var way = { t: [0, -tall], b: [0, tall], l: [-wide, 0], r: [wide, 0], ctr: [0, 0] }[label.pos] || (g.kind === "area" ? [0, 0] : [wide + (q.wide || 0), 0]);
      says.push([label, q.x + way[0], g.kind === "area" ? (q.y + q.by) / 2 : q.y + way[1]]);
    });
  });

  /* High and low lines, and the bars between a stock's opening and closing */
  if (g.stock || vwAt(g.el, "hiLowLines") || vwAt(g.el, "upDownBars")) vwChartStock(c, p, g);
}

function vwChartStock(c, p, g) {
  var lines = vwAt(g.el, "hiLowLines"), bars = vwAt(g.el, "upDownBars"), last = g.series.length - 1;
  for (var i = 0; i < g.count; i++) {
    var vals = g.series.map(function (s) { return s.vals.list[i]; }).filter(function (v) { return v !== undefined; });
    if (!vals.length) continue;
    var x = p.cat.at(i);
    if (lines) vwChartLine(c, vwAt(lines, "spPr"), "M" + vwR(x) + " " + vwR(p.val.at(Math.max.apply(0, vals))) + "V" + vwR(p.val.at(Math.min.apply(0, vals))), "#404040");
    var open = g.series[0].vals.list[i], shut = g.series[last].vals.list[i];
    if (!bars || open === undefined || shut === undefined) continue;
    var wide = Math.abs(p.cat.at(1) - p.cat.at(0)) / (1 + parseFloat(vwSet(bars, "gapWidth", "150")) / 100), up = shut >= open;
    vwChartBox(c, vwAt(bars, up ? "upBars/spPr" : "downBars/spPr"), x - wide / 2, p.val.at(Math.max(open, shut)), wide,
      Math.max(0.5, Math.abs(p.val.at(open) - p.val.at(shut))), up ? "#fff" : "#404040", "#404040");
  }
}

function vwChartCurve(points, smooth, span) {
  var d = "", run = [];
  function flush() {
    if (!run.length) return;
    d += "M" + vwR(run[0].x) + " " + vwR(run[0].y);
    for (var i = 1; i < run.length; i++) {
      if (!smooth) { d += "L" + vwR(run[i].x) + " " + vwR(run[i].y); continue; }
      var a = run[i - 2] || run[i - 1], b = run[i - 1], e = run[i], f = run[i + 1] || e;
      d += "C" + [b.x + (e.x - a.x) / 6, b.y + (e.y - a.y) / 6, e.x - (f.x - b.x) / 6, e.y - (f.y - b.y) / 6, e.x, e.y].map(vwR).join(" ");
    }
    run = [];
  }
  points.forEach(function (q) { if (q) run.push(q); else if (!span) flush(); });
  flush();
  return d;
}

/* ---- Round charts ---- */

function vwChartPie(c, plot, groups, area) {
  var place = vwChartPlace(plot, c), box = place && place.w && place.h ? { l: place.x, t: place.y, r: place.x + place.w, b: place.y + place.h } : area;
  var g = groups[0], ring = g.kind === "ring", start = parseFloat(vwSet(g.el, "firstSliceAng", "0")) || 0;
  var cx = (box.l + box.r) / 2, cy = (box.t + box.b) / 2, radius = Math.min(box.r - box.l, box.b - box.t) / 2;
  /* Slices pulled out keep within the room */
  var pulled = Math.max.apply(0, [].map.call(g.el.querySelectorAll("*|explosion"), function (e) { return vwNum(e, "val", 0) / 100; }).concat(0));
  if (!(place && place.w)) radius *= c.bare ? (ring ? 0.99 : 0.87 / (1 + pulled)) : ring ? 0.8 : 0.94;
  var hole = ring ? parseFloat(vwSet(g.el, "holeSize", "50")) / 100 : 0, says = [], list = ring ? g.series : g.series.slice(0, 1);
  var outside = list.some(function (s) { return s.labels && vwSet(s.labels, "dLblPos", "") === "outEnd"; });
  if (outside && !(place && place.w)) radius *= 0.86;
  list.forEach(function (s, k) {
    var total = 0, at = start, thick = radius * (1 - hole) / list.length;
    var inner = ring ? radius * hole + thick * k : 0, outer = ring ? inner + thick : radius;
    s.vals.list.forEach(function (v) { total += Math.abs(v || 0); });
    if (!total) return;
    for (var i = 0; i < s.vals.list.length; i++) {
      var v = Math.abs(s.vals.list[i] || 0), turn = v / total * 360;
      if (!turn) continue;
      var mid = (at + turn / 2 - 90) * Math.PI / 180, a0 = at - 90;
      var burst = parseFloat(vwSet(s.points[i], "explosion", vwSet(s.el, "explosion", "0"))) / 100 * radius * (c.bare ? 1 : 0.6);
      var x = cx + burst * Math.cos(mid), y = cy + burst * Math.sin(mid), path = vwNewPath();
      var first = vwOn(x, y, outer, outer, a0);
      if (turn > 359.99) path.oval(x - outer, y - outer, 2 * outer, 2 * outer);
      else path.M(first[0], first[1]).A(outer, outer, a0, turn);
      if (inner) {
        var back = vwOn(x, y, inner, inner, a0 + turn);
        if (turn > 359.99) path.M(x - inner, y).A(inner, inner, 180, -360).Z();
        else path.L(back[0], back[1]).A(inner, inner, a0 + turn, -turn).Z();
      } else if (turn <= 359.99) path.L(x, y).Z();
      vwChartShape(c, "path", { d: path.d, "fill-rule": "evenodd" }, vwChartPaint(c, s, i, false));
      var label = vwChartLabel(c, s, i, s.vals.list[i], v / total);
      if (label) {
        var wide = Math.max.apply(0, label.lines.map(function (t) { return vwChartWidth(t, label.font); }));
        var out = !ring && (label.pos === "outEnd" || (!label.pos || label.pos === "bestFit") && wide > outer * 0.9 * Math.min(1, turn / 57));
        var far = ring ? (inner + outer) / 2 : out ? outer + label.font.size * 0.8 : label.pos === "inEnd" || (c.bare && label.pos !== "ctr") ? outer - label.font.size : outer * (label.pos === "ctr" ? 0.5 : 0.66);
        says.push([label, x + far * Math.cos(mid) + (out ? Math.cos(mid) * wide / 2 : 0), y + far * Math.sin(mid)]);
      }
      at += turn;
    }
  });
  says.forEach(function (say) { vwChartSay(c, say[0], say[1], say[2]); });
}

function vwChartRadar(c, plot, groups, area) {
  var place = vwChartPlace(plot, c), box = place && place.w && place.h ? { l: place.x, t: place.y, r: place.x + place.w, b: place.y + place.h } : area;
  var axis = vwAt(plot, "valAx"), cat = vwAt(plot, "catAx"), font = vwChartFont(vwAt(cat, "txPr"), c.font, c.theme), small = vwChartFont(vwAt(axis, "txPr"), c.font, c.theme);
  var all = [], n = 0, hi = -Infinity, lo = Infinity;
  groups.forEach(function (g) { all = all.concat(g.series); });
  all.forEach(function (s) {
    n = Math.max(n, s.vals.list.length);
    s.vals.list.forEach(function (v) { hi = Math.max(hi, v); lo = Math.min(lo, v); });
  });
  if (n < 1) return;
  var cx = (box.l + box.r) / 2, cy = (box.t + box.b) / 2, r = Math.max(5, Math.min(box.r - box.l, box.b - box.t) / 2 - font.size * 1.8);
  var scale = vwChartScale(axis, Math.min(0, lo), hi, r, small, false);
  function on(i, v) {
    var a = (i / n * 360 - 90) * Math.PI / 180, k = r * (v - scale.min) / (scale.max - scale.min);
    return [cx + k * Math.cos(a), cy + k * Math.sin(a)];
  }
  var grid = "", i;
  if (vwAt(axis, "majorGridlines")) scale.ticks.slice(1).forEach(function (v) { for (i = 0; i < n; i++) grid += (i ? "L" : "M") + on(i, v).map(vwR).join(" "); grid += "Z"; });
  vwChartLine(c, vwAt(axis, "majorGridlines/spPr"), grid, "#868686");
  if (!vwYes(vwSet(axis, "delete", "0"))) {
    for (grid = "", i = 0; i < n; i++) grid += "M" + vwR(cx) + " " + vwR(cy) + "L" + on(i, scale.max).map(vwR).join(" ");
    vwChartLine(c, vwAt(axis, "spPr"), grid, "#868686");
  }
  all.forEach(function (s) {
    var filled = s.group.radar === "filled", paint = vwChartPaint(c, s, null, !filled), d = "", spots = [];
    for (i = 0; i < n; i++) { spots[i] = on(i, s.vals.list[i] === undefined ? scale.min : s.vals.list[i]); d += (i ? "L" : "M") + spots[i].map(vwR).join(" "); }
    if (filled) vwChartShape(c, "path", { d: d + "Z" }, paint);
    else {
      if (paint.stroke) vwSvg("path", Object.assign({ d: d + "Z", fill: "none" }, paint.stroke), c.svg);
      spots.forEach(function (q, k) { vwChartMarker(c, s, k, q[0], q[1]); });
    }
    spots.forEach(function (q, k) {
      var label = vwChartLabel(c, s, k, s.vals.list[k], null), turn = (k / n * 360 - 90) * Math.PI / 180;
      if (label) vwChartSay(c, label, q[0] + Math.cos(turn) * 9, q[1] + Math.sin(turn) * 7);
    });
  });
  if (!vwYes(vwSet(axis, "delete", "0")) && vwSet(axis, "tickLblPos", "nextTo") !== "none") {
    scale.ticks.forEach(function (v) { vwChartText(c, vwChartNumber(v, all[0].vals.format), cx - 4, on(0, v)[1], small, "end"); });
  }
  for (i = 0; i < n; i++) {
    var a = (i / n * 360 - 90) * Math.PI / 180, x = Math.cos(a);
    vwChartText(c, vwChartCat(all[0], i), cx + (r + 5) * x, cy + (r + font.size * 0.8) * Math.sin(a), font, Math.abs(x) < 0.1 ? "middle" : x > 0 ? "start" : "end");
  }
}
