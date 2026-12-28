"use strict";

/*
 * A chart of an OpenDocument file as the chart part an .xlsx or a .docx has. The file has it as a
 * document of its own, with a plot area, its axes and its series, whose cells are of a sheet or of
 * a table the chart holds itself.
 */

/* What each class of chart is called there */
var VW_ODF_CHARTS = { "chart:bar": "bar", "chart:line": "line", "chart:area": "area", "chart:circle": "pie", "chart:ring": "doughnut", "chart:scatter": "scatter", "chart:bubble": "bubble",
  "chart:radar": "radar", "chart:filled-radar": "radar", "chart:stock": "stock", "chart:surface": "surface" };
var VW_ODF_MARKS = { square: "square", diamond: "diamond", "arrow-down": "triangle", "arrow-up": "triangle", "arrow-right": "triangle", "arrow-left": "triangle", "bow-tie": "x", hourglass: "x", circle: "circle", star: "star", x: "x", plus: "plus", asterisk: "star",
  "horizontal-bar": "dash", "vertical-bar": "dash" };

/* A range as a formula has one: "data.$A$1:.$A$8" is data!$A$1:$A$8. Several are written with spaces between. */
function vwOdfRange(text) {
  var out = [], words = String(text || "").match(/(?:'(?:[^']|'')*'|[^\s'])+/g) || [];
  words.forEach(function (one) {
    var m = /^\$?('(?:[^']|'')*'|[^.:]*)\.(\$?[A-Z]{1,3}\$?\d+)(?::(?:\$?(?:'(?:[^']|'')*'|[^.:]*)\.)?(\$?[A-Z]{1,3}\$?\d+))?$/.exec(one);
    if (!m) return;
    var sheet = m[1], cells = m[2] + (m[3] ? ":" + m[3] : "");
    if (sheet && sheet.charAt(0) !== "'" && !/^[A-Za-z_][\w]*$/.test(sheet)) sheet = "'" + sheet + "'";
    out.push((sheet ? sheet + "!" : "") + cells);
  });
  return out.length > 1 ? "(" + out.join(",") + ")" : out[0] || "";
}

/*
 * The chart in [content], whose named looks are in [looks], as xml. [data] gives a number format's code
 * by its style, and [office] is whether Office wrote it, which counts a pie's angle from its top. */
function vwOdfChart(content, looks, data, office) {
  var styles = new VwOdfStyles(content, looks), chart = vwOdfAll(content, "chart:chart")[0], plot = vwOdfKid(chart, "chart:plot-area");
  if (!plot) return null;
  function style(el) { return styles.get("content", "chart", vwOdfAttr(el, "chart:style-name")); }
  function says(set, name) { return (set.chart || {})["chart:" + name]; }
  function yes(set, name) { return says(set, name) === "true"; }
  function val(tag, v) { return "<c:" + tag + ' val="' + v + '"/>'; }

  /* The table the chart holds, for ranges of a sheet called local-table or for files with no sheets */
  var table = vwOdfKids(chart, "table:table")[0], rows = [];
  vwOdfAll(table, "table:table-row").slice(0, 5000).forEach(function (r) {
    for (var again = Math.min(vwOdfCount(r, "table:number-rows-repeated", 1), 5000 - rows.length); again > 0; again--) {
      var row = [];
      vwOdfKids(r, "table:table-cell").forEach(function (c) {
        var v = vwOdfAttr(c, "office:value"), words = vwOdfKids(c, "text:p").map(function (p) { return p.textContent; }).join(" ");
        for (var n = Math.min(vwOdfCount(c, "table:number-columns-repeated", 1), 1000); n > 0; n--) row.push(v !== null && !isNaN(v) ? +v : words);
      });
      rows.push(row);
    }
  });
  function kept(text) {
    var m = /^\$?'?([^.']*)'?\.\$?([A-Z]+)\$?(\d+)(?::[^.]*\.\$?([A-Z]+)\$?(\d+))?$/.exec(text || ""), out = [];
    if (!m || m[1] !== "local-table" || !rows.length) return null;
    function col(s) { return s.split("").reduce(function (n, c) { return n * 26 + c.charCodeAt(0) - 64; }, 0) - 1; }
    for (var r = +m[3] - 1; r <= Math.min(+(m[5] || m[3]) - 1, rows.length - 1); r++) for (var c = col(m[2]); c <= col(m[4] || m[2]); c++) out.push(rows[r][c]);
    return out;
  }
  /* The values of a range: those the chart has, or its formula, for the sheet to give them */
  function cells(tag, text, words, code) {
    var own = kept(text), f = vwOdfRange(text);
    if (!f && !own) return "";
    var word = own ? words && own.some(function (v) { return typeof v === "string" && v; }) : words;
    var out = own ? "<c:" + (word ? "str" : "num") + "Cache>" + (word ? "" : "<c:formatCode>" + vwXmlEscape(code || "General") + "</c:formatCode>") + val("ptCount", own.length) + own.map(function (v, i) {
      return v === undefined || v === "" || !word && typeof v !== "number" ? "" : '<c:pt idx="' + i + '"><c:v>' + vwXmlEscape(v) + "</c:v></c:pt>";
    }).join("") + "</c:" + (word ? "str" : "num") + "Cache>" : "";
    return "<c:" + tag + "><c:" + (word ? "str" : "num") + "Ref><c:f>" + vwXmlEscape(own ? "" : f) + "</c:f>" + out + "</c:" + (word ? "str" : "num") + "Ref></c:" + tag + ">";
  }

  function runs(t) {
    t = t || {};
    var hex = vwOdfHex(t["fo:color"]), size = vwOdfPt(t["fo:font-size"]), font = styles.font(t);
    return (size ? ' sz="' + Math.round(size * 100) + '"' : "") + ' b="' + (/bold|[6-9]00/.test(t["fo:font-weight"] || "") ? 1 : 0) + '" i="' + (/italic|oblique/.test(t["fo:font-style"] || "") ? 1 : 0) + '">' + (hex ? vwOdfInk(hex) : "") + (font ? '<a:latin typeface="' + vwXmlEscape(font) + '"/>' : "");
  }
  function turned(set) {
    var angle = vwOdfAngle((set.chart || {})["style:rotation-angle"]);
    return angle === null ? "<a:bodyPr/>" : '<a:bodyPr rot="' + Math.round(-(angle > 180 ? angle - 360 : angle) * 60000) + '" vert="horz"/>';
  }
  function text(set) {
    return "<c:txPr>" + turned(set) + "<a:p><a:pPr><a:defRPr" + runs(set.text) + "</a:defRPr></a:pPr></a:p></c:txPr>";
  }
  function look(set) {
    var g = set.graphic || {};
    return "<c:spPr>" + (g["draw:fill"] ? styles.fill(g) : "") + (g["draw:stroke"] ? styles.line(g) : "") + "</c:spPr>";
  }
  function title(el) {
    if (!el) return "";
    var set = style(el), words = vwOdfKids(el, "text:p").map(vwOdfWords).map(function (w) { return w.replace(/\s+$/, ""); });
    if (!words.join("")) return "";
    return "<c:title><c:tx><c:rich>" + turned(set) + words.map(function (w) { return "<a:p><a:r><a:rPr" + runs(set.text) + "</a:rPr><a:t>" + vwXmlEscape(w) + "</a:t></a:r></a:p>"; }).join("") + "</c:rich></c:tx>" + val("overlay", 0) + look(set) + "</c:title>";
  }

  var main = vwOdfAttr(chart, "chart:class"), base = style(plot), whole = style(chart), all = vwOdfKids(plot, "chart:series"), axes = vwOdfKids(plot, "chart:axis"), groups = [];
  // What a plot is stacked by is said of it, of the chart, or, by Excel, of each series
  function option(set, name) {
    return says(set, name) !== undefined ? says(set, name) : says(base, name) !== undefined ? says(base, name) : says(whole, name);
  }
  var x = axes.filter(function (a) { return vwOdfAttr(a, "chart:dimension") === "x"; })[0], categories = vwOdfAttr(vwOdfKid(x, "chart:categories"), "table:cell-range-address");
  all.forEach(function (s, i) {
    var cls = vwOdfAttr(s, "chart:class") || main, set = style(s), kind = VW_ODF_CHARTS[main === "chart:stock" ? main : cls] || "bar", second = /secondary/.test(vwOdfAttr(s, "chart:attached-axis") || "");
    var last = groups[groups.length - 1], key = kind + (second ? 2 : 1) + (cls === "chart:filled-radar") + (kind === "bar" ? option(set, "vertical") : "");
    var group = groups.filter(function (g) { return g.key === key; })[0];
    if (!group) groups.push(group = { key: key, kind: kind, second: second, cls: cls, set: set, series: [] });
    group.series.push({ el: s, set: set, i: i });
  });

  function percent(set) { return option(set, "percentage") === "true"; }
  function stacked(set) { return option(set, "stacked") === "true"; }
  var deep = says(base, "three-dimensional") === "true" || says(whole, "three-dimensional") === "true";

  function labels(set, el) {
    var number = says(set, "data-label-number"), word = yes(set, "data-label-text"), name = yes(set, "data-label-series"), place = says(set, "label-position");
    if ((!number || number === "none") && !word && !name) return "";
    // Excel says "value" of a series with none, and says there are some by an element of their own
    if (el && vwOdfName(el) === "chart:series" && !vwOdfKid(el, "chart:data-label") && set.separator !== undefined && !/percentage/.test(number)) return "";
    var where = { center: "ctr", inside: "inEnd", outside: "outEnd", "near-origin": "inBase", top: "t", bottom: "b", left: "l", right: "r" }[place];
    var code = data(styles, set.data);
    return "<c:dLbls>" + (code && code !== "General" ? '<c:numFmt formatCode="' + vwXmlEscape(code) + '" sourceLinked="0"/>' : "") + text(set) + (where ? val("dLblPos", where) : "") + val("showLegendKey", yes(set, "data-label-symbol") ? 1 : 0) +
      val("showVal", /value/.test(number) ? 1 : 0) + val("showCatName", word ? 1 : 0) + val("showSerName", name ? 1 : 0) + val("showPercent", /percentage/.test(number) ? 1 : 0) + val("showBubbleSize", 0) + (set.separator ? "<c:separator>" + vwXmlEscape(set.separator) + "</c:separator>" : "") + "</c:dLbls>";
  }

  function paint(set, group) {
    var g = {}, own = set.graphic || {}, k;
    for (k in own) g[k] = own[k];
    var lined = /line|scatter|radar|stock/.test(group.kind) && group.cls !== "chart:filled-radar";
    if (!g["draw:fill"] && g["draw:fill-color"]) g["draw:fill"] = "solid";
    if (!lined) return "<c:spPr>" + styles.fill(g) + styles.line(g) + "</c:spPr>";
    // A line's colour is its stroke's
    if (!g["svg:stroke-color"] && g["draw:fill-color"]) g["svg:stroke-color"] = g["draw:fill-color"];
    if (option(set, "lines") === "false" && !/stock/.test(group.kind)) g["draw:stroke"] = "none";
    return "<c:spPr>" + styles.line(g) + "</c:spPr>";
  }
  function marker(set, group) {
    if (!/line|scatter|radar/.test(group.kind)) return "";
    var type = option(set, "symbol-type"), name = option(set, "symbol-name"), g = set.graphic || {}, wide = vwOdfPt(says(set, "symbol-width")), hex = vwOdfHex(g["draw:fill-color"]) || vwOdfHex(g["svg:stroke-color"]);
    if (!type || type === "none") return "<c:marker>" + val("symbol", "none") + "</c:marker>";
    if (type === "automatic") return "";
    return "<c:marker>" + val("symbol", VW_ODF_MARKS[name] || "square") + (wide ? val("size", Math.max(2, Math.min(72, Math.round(wide)))) : "") + (hex ? "<c:spPr>" + vwOdfInk(hex) + "<a:ln>" + vwOdfInk(hex) + "</a:ln></c:spPr>" : "") + "</c:marker>";
  }

  function series(one, group) {
    var el = one.el, set = one.set, name = vwOdfAttr(el, "chart:label-cell-address"), domains = vwOdfKids(el, "chart:domain").map(function (d) { return vwOdfAttr(d, "table:cell-range-address"); }), values = vwOdfAttr(el, "chart:values-cell-range-address");
    var tx = name ? cells("tx", name, true) : "", points = "", n = 0, code = data(styles, set.data);
    vwOdfKids(el, "chart:data-point").forEach(function (p) {
      var many = vwOdfCount(p, "chart:repeated", 1), own = vwOdfAttr(p, "chart:style-name");
      if (own) {
        var look = style(p), out = says(look, "pie-offset"), full = vwOdfOver(set, look);
        for (var i = 0; i < Math.min(many, 1000); i++) points += "<c:dPt>" + val("idx", n + i) + val("bubble3D", 0) + marker(full, group) + (out ? val("explosion", parseInt(out, 10) || 0) : "") + paint(full, group) + "</c:dPt>";
      }
      n += many;
    });
    var xy = group.kind === "scatter" || group.kind === "bubble";
    // The first series' places along are the others' too, where they give none
    var along = xy ? (group.kind === "bubble" ? domains[1] || group.along : domains[0] || group.along || categories) : null, up = group.kind === "bubble" ? domains[0] : null;
    if (xy && along) group.along = group.along || along;
    var fits = "";
    vwOdfKids(el, "chart:regression-curve").forEach(function (r) {
      var s = style(r), type = { linear: "linear", logarithmic: "log", exponential: "exp", power: "power", polynomial: "poly", "moving-average": "movingAvg" }[says(s, "regression-type")];
      if (type) fits += "<c:trendline>" + look(s) + val("trendlineType", type) + (type === "poly" ? val("order", says(s, "regression-max-degree") || 2) : type === "movingAvg" ? val("period", says(s, "regression-period") || 2) : "") +
        (says(s, "regression-extrapolate-forward") ? val("forward", says(s, "regression-extrapolate-forward")) : "") + (says(s, "regression-extrapolate-backward") ? val("backward", says(s, "regression-extrapolate-backward")) : "") + val("dispRSqr", 0) + val("dispEq", 0) + "</c:trendline>";
    });
    return "<c:ser>" + val("idx", one.i) + val("order", one.i) + tx + paint(set, group) + marker(set, group) + (says(set, "pie-offset") ? val("explosion", parseInt(says(set, "pie-offset"), 10) || 0) : "") + points + labels(set, el) + fits +
      (xy ? cells("xVal", along, false) + cells("yVal", up || values, false, code) + (group.kind === "bubble" ? cells("bubbleSize", values, false) : "") : cells("cat", categories, true) + cells("val", values, false, code)) +
      (/line|scatter/.test(group.kind) ? val("smooth", /spline/.test(option(set, "interpolation") || "") ? 1 : 0) : "") + "</c:ser>";
  }

  var level = null, body = "";
  if (!groups.length) return null;
  groups.forEach(function (g) {
    var set = g.set, tag = g.kind + (deep && /^(bar|line|area|pie)$/.test(g.kind) ? "3D" : "") + "Chart", id = g.second ? [3, 4] : [1, 2], grouping = percent(set) ? "percentStacked" : stacked(set) ? "stacked" : g.kind === "bar" ? "clustered" : "standard", out = "";
    if (g.kind === "bar") {
      var flat = option(set, "vertical") === "true";
      if (level === null) level = flat;
      out += val("barDir", flat ? "bar" : "col");
    }
    if (/^(bar|line|area)$/.test(g.kind)) out += val("grouping", grouping);
    if (g.kind === "radar") out += val("radarStyle", g.cls === "chart:filled-radar" ? "filled" : "marker");
    if (g.kind === "scatter") out += val("scatterStyle", "lineMarker");
    out += val("varyColors", /pie|doughnut/.test(g.kind) ? 1 : 0) + g.series.map(function (s) { return series(s, g); }).join("");
    var y = axes.filter(function (a) { return vwOdfAttr(a, "chart:dimension") === "y" && /secondary/.test(vwOdfAttr(a, "chart:name") || "") === g.second; })[0], ys = y ? style(y) : {}, gap = says(ys, "gap-width") || option(set, "gap-width"), over = says(ys, "overlap") || option(set, "overlap");
    if (g.kind === "bar") out += val("gapWidth", gap !== undefined ? parseInt(gap, 10) : 100) + (over !== undefined ? val("overlap", parseInt(over, 10)) : grouping !== "clustered" ? val("overlap", 100) : "");
    if (g.kind === "stock") {
      out += "<c:hiLowLines/>";
      if (yes(base, "japanese-candle-stick") || vwOdfKid(plot, "chart:stock-gain-marker")) {
        var bars = function (el, tag) { return "<c:" + tag + ">" + (el ? look(style(el)) : "") + "</c:" + tag + ">"; };
        if (g.series.length > 3) out += "<c:upDownBars>" + val("gapWidth", 150) + bars(vwOdfKid(plot, "chart:stock-gain-marker"), "upBars") + bars(vwOdfKid(plot, "chart:stock-loss-marker"), "downBars") + "</c:upDownBars>";
      }
    }
    if (/pie|doughnut/.test(g.kind)) {
      var from = vwOdfAngle(option(set, "angle-offset"));
      if (g.kind === "pie" && deep) from = null;
      if (from !== null || !deep) out += val("firstSliceAng", Math.round(((office && from !== null ? from : 90 - (from === null ? 90 : from)) % 360 + 360) % 360));
      if (g.kind === "doughnut") out += val("holeSize", parseInt(option(set, "hole-size"), 10) || 50);
    } else out += val("axId", id[0]) + val("axId", id[1]);
    body += "<c:" + tag + ">" + out + "</c:" + tag + ">";
  });

  function axis(el, id, cross, kind, second) {
    var set = el ? style(el) : {}, up = kind === "val" && !/^x/.test(vwOdfAttr(el, "chart:dimension") || "y"), low = says(set, "minimum"), high = says(set, "maximum"), step = says(set, "interval-major"), code = data(styles, set.data);
    var grids = vwOdfKids(el, "chart:grid"), out = val("axId", id) + "<c:scaling>" + (yes(set, "logarithmic") ? val("logBase", 10) : "") + val("orientation", yes(set, "reverse-direction") ? "maxMin" : "minMax") + (high !== undefined ? val("max", high) : "") + (low !== undefined ? val("min", low) : "") + "</c:scaling>";
    out += val("delete", !el || says(set, "visible") === "false" ? 1 : 0) + val("axPos", up !== !!level ? second ? "r" : "l" : second ? "t" : "b");
    grids.forEach(function (g) {
      var tag = vwOdfAttr(g, "chart:class") === "minor" ? "minorGridlines" : "majorGridlines";
      out += "<c:" + tag + ">" + look(style(g)) + "</c:" + tag + ">";
    });
    out += title(vwOdfKid(el, "chart:title"));
    if (code) out += '<c:numFmt formatCode="' + vwXmlEscape(code) + '" sourceLinked="' + (says(set, "link-data-style-to-source") === "true" ? 1 : 0) + '"/>';
    var inner = yes(set, "tick-marks-major-inner"), outer = yes(set, "tick-marks-major-outer"), place = says(set, "axis-label-position");
    out += val("majorTickMark", inner ? outer ? "cross" : "in" : outer ? "out" : "none") + val("minorTickMark", "none") + val("tickLblPos", says(set, "display-label") === "false" ? "none" : place === "outside-start" ? "low" : place === "outside-end" ? "high" : "nextTo") + look(set) + text(set) + val("crossAx", cross);
    var at = says(set, "axis-position");
    out += second ? val("crosses", "max") : at !== undefined && at !== "start" && at !== "end" && !isNaN(at) && +at ? val("crossesAt", at) : val("crosses", at === "end" ? "max" : "autoZero");
    if (kind === "val" && up) out += val("crossBetween", groups[0].kind === "area" || /scatter|bubble/.test(groups[0].kind) ? "midCat" : "between");
    return "<c:" + kind + "Ax>" + out + (step ? val("majorUnit", step) : "") + "</c:" + kind + "Ax>";
  }
  if (!/^(pie|doughnut)$/.test(groups[0].kind)) [false, true].forEach(function (second) {
    var used = groups.filter(function (g) { return g.second === second; })[0];
    if (!used) return;
    function of(dimension) { return axes.filter(function (a) { return vwOdfAttr(a, "chart:dimension") === dimension && /secondary/.test(vwOdfAttr(a, "chart:name") || "") === second; })[0]; }
    body += axis(of("x"), second ? 3 : 1, second ? 4 : 2, /scatter|bubble/.test(used.kind) ? "val" : "cat", second) + axis(of("y"), second ? 4 : 2, second ? 3 : 1, "val", second);
  });

  var legend = vwOdfKid(chart, "chart:legend"), head = title(vwOdfKid(chart, "chart:title")), wall = vwOdfKid(plot, "chart:wall"), back = "";
  if (wall && vwOdfAttr(wall, "chart:style-name")) back = look(style(wall));
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    val("roundedCorners", 0) + "<c:chart>" + head + val("autoTitleDeleted", head ? 0 : 1) + (deep ? "<c:view3D>" + val("rotX", groups[0].kind === "pie" ? 30 : 15) + val("rotY", groups[0].kind === "pie" ? 0 : 20) + val("rAngAx", 1) + "</c:view3D>" : "") + "<c:plotArea><c:layout/>" + body + back + "</c:plotArea>" +
    (legend ? "<c:legend>" + val("legendPos", { start: "l", end: "r", top: "t", bottom: "b", "top-end": "tr" }[vwOdfAttr(legend, "chart:legend-position")] || "r") + val("overlay", 0) + look(style(legend)) + text(style(legend)) + "</c:legend>" : "") +
    val("plotVisOnly", 1) + val("dispBlanksAs", { "leave-gap": "gap", "use-zero": "zero", "ignore": "span" }[says(whole, "treat-empty-cells") || says(base, "treat-empty-cells")] || "gap") + "</c:chart>" + look(whole) + text(whole) + "</c:chartSpace>";
}

/* An angle a chart gives, in whole degrees, or null */
function vwOdfAngle(text) {
  var n = parseFloat(text);
  return isNaN(n) ? null : /rad/.test(text) && !/grad/.test(text) ? n * 180 / Math.PI : n;
}

/* A paragraph's text with its spaces and tabs */
function vwOdfWords(p) {
  var out = "";
  (function walk(el) {
    for (var c = el.firstChild; c; c = c.nextSibling) {
      if (c.nodeType === 3 || c.nodeType === 4) {
        var t = c.nodeValue.replace(/[ \t\r\n]+/g, " ");
        out += /\s$|^$/.test(out) && t.charAt(0) === " " && !/\u0001$/.test(out) ? t.slice(1) : t;
      } else if (c.nodeType === 1) {
        var name = vwOdfName(c);
        if (name === "text:s") out += new Array(Math.min(vwOdfCount(c, "text:c", 1), 1000) + 1).join(" ") + "\u0001";
        else if (name === "text:tab") out += "\t\u0001";
        else if (name === "text:line-break") out += "\n\u0001";
        else if (!/^(office:annotation|text:note|draw:)/.test(name)) walk(c);
      }
    }
  })(p);
  return out.replace(/\u0001/g, "");
}
