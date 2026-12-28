"use strict";

/*
 * A chart of an .xls, which is a run of records of its own within its sheet's, written out as the
 * chart part an .xlsx has, for drawml-chart.js to draw. Excel 2007 and later say in those records
 * how each part looks in DrawingML too, and that is what is taken where it is there.
 */

var VW_XLS_CHART_SPACE = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/* The chart whose records start at [at] of [b], as a tree: { t, d, kids }, and the values it keeps, by kind, series and point */
function vwXlsChartTree(b, at) {
  var root = { t: 0, d: null, kids: [] }, open = [root], last = root, kept = {}, kind = 0, inner = 0, r, n;
  for (var first = true; at + 4 <= b.length; first = false) {
    var type = b[at] | b[at + 1] << 8, size = b[at + 2] | b[at + 3] << 8, d = b.subarray(at + 4, at + 4 + size);
    at += 4 + size;
    if (type === VW_XLS_BOF && !first) inner++;
    if (type === VW_XLS_EOF && inner-- <= 0) break;
    if (inner > 0 || first) continue;
    if (type === 0x1033) open.push(last);
    else if (type === 0x1034) { if (open.length > 1) last = open.pop(); }
    else if (type === 0x1065) kind = d[0];
    else if (type === 0x0203 || type === 0x0204 || type === 0x0201) {
      r = new VwBytes(d);
      n = r.u16();
      var col = r.u16();
      r.u16();
      var list = (kept[kind] = kept[kind] || {})[col] = kept[kind][col] || [];
      if (n < 32000) list[n] = type === 0x0203 ? r.f64() : type === 0x0204 ? r.marked() : null;
    } else {
      if (type === 0x003C && last.t === 0x08A4) last.d = vwJoined([last.d, d]);
      else open[open.length - 1].kids.push(last = { t: type, d: d, kids: [] });
    }
  }
  root.kept = kept;
  return root;
}

function vwXlsOne(node, type) {
  return node ? node.kids.filter(function (k) { return k.t === type; })[0] || null : null;
}

function vwXlsAll(node, type) {
  return node ? node.kids.filter(function (k) { return k.t === type; }) : [];
}

/* Writes one chart. [writer] is the VwArtWriter that knows the workbook's colours */
function VwXlsChart(tree, book, writer) {
  this.tree = tree;
  this.book = book;
  this.writer = writer;
}

/* The DrawingML said of part [context] of a node, renamed to [name], or null */
VwXlsChart.prototype.said = function (node, type, name, context) {
  var head = type === 0x08A4 ? 24 : 20, one = vwXlsAll(node, type).filter(function (k) { return k.d.length > head && (type !== 0x08A4 || (k.d[12] | k.d[13] << 8) === (context || 0)); })[0];
  if (!one || writerPlain(this)) return null;
  var xml = vwXmlText(one.d.subarray(head)), m = /<([\w]+:)?(spPr|txPr|rich)\b[^>]*?(\/)?>/.exec(xml);
  if (!m) return null;
  if (m[3]) return "<c:" + name + "/>";
  var end = xml.lastIndexOf("</");
  return "<c:" + name + ">" + xml.slice(m.index + m[0].length, end) + "</c:" + name + ">";
  function writerPlain(self) { return self.writer.host.plain; }
};

VwXlsChart.prototype.solid = function (hex) {
  return '<a:solidFill><a:srgbClr val="' + hex + '"/></a:solidFill>';
};

/* Whether Excel 2007 or later left the looks of a node to itself: it says how they are, but with nothing in it */
VwXlsChart.prototype.left = function (node, context) {
  return !!node && !this.writer.host.plain && vwXlsAll(node, 0x08A4).some(function (k) { return k.d.length <= 24 && (k.d[12] | k.d[13] << 8) === (context || 0); });
};

/* A line from a LineFormat, "" for one left to Excel in a workbook with a theme to take it from */
VwXlsChart.prototype.line = function (one, own) {
  if (!one) return "";
  var r = new VwBytes(one.d), hex = vwXlHex([r.u8(), r.u8(), r.u8()]), kind, wide, flags;
  r.u8();
  kind = r.u16();
  wide = r.i16();
  flags = r.u16();
  if (kind === 5) return "<a:ln><a:noFill/></a:ln>";
  if (flags & 1 && this.book.modern && !this.writer.host.plain) return "";
  if (flags & 1 && own) hex = own;
  if (kind >= 6) hex = vwBlend("FFFFFF", hex, [0.75, 0.5, 0.25][kind - 6] || 1);
  var dash = { 1: "lgDash", 2: "sysDash", 3: "lgDashDot", 4: "lgDashDotDot" }[kind];
  return '<a:ln w="' + ({ "-1": 3175, 0: 9525, 1: 25400, 2: 38100 }[wide] || 9525) + '">' + this.solid(hex) + (dash ? '<a:prstDash val="' + dash + '"/>' : "") + "</a:ln>";
};

VwXlsChart.prototype.area = function (one, gel, own) {
  if (!one) return "";
  var d = one.d, kind = d[8] | d[9] << 8, auto = d[10] & 1, front = vwXlHex([d[0], d[1], d[2]]), back = vwXlHex([d[4], d[5], d[6]]);
  if (auto && this.book.modern && !this.writer.host.plain) return "";
  if (!kind) return "<a:noFill/>";
  if (gel) {
    var props = vwArtProps({ d: null, kids: vwArtRead(gel.d) });
    if (props[0x180] && props[0x180].v >= 4 || props[0x181] && kind === 1) return this.writer.fill(props);
  }
  if (auto && own) front = own;
  var share = VW_XL_PATTERN[VW_XLS_PATTERNS[kind]] || 1;
  return this.solid(share === 1 ? front : vwBlend(back, front, share));
};

/* The looks of a node with a line and an area, as spPr */
VwXlsChart.prototype.looks = function (node, ink, edge) {
  if (!node) return "";
  var said = this.said(node, 0x08A4, "spPr");
  if (said) return said;
  if (this.left(node)) return "";
  var inner = this.area(vwXlsOne(node, 0x100A), vwXlsOne(node, 0x1066), ink) + this.line(vwXlsOne(node, 0x1007), edge);
  return inner ? "<c:spPr>" + inner + "</c:spPr>" : "";
};

/* Words' font as txPr, from a Text or an axis' Tick, or "" for the chart's own */
VwXlsChart.prototype.font = function (node, turn, ink) {
  var said = this.said(node, 0x08A5, "txPr");
  if (said) return said;
  var one = vwXlsOne(node, 0x1026), run = this.run(one ? one.d[0] | one.d[1] << 8 : null, ink);
  if (!run && !turn) return "";
  var rot = !turn ? "" : turn === 255 ? ' vert="wordArtVert"' : ' rot="' + (turn > 90 ? (turn - 90) * 60000 : -turn * 60000) + '"';
  return "<c:txPr><a:bodyPr" + rot + "/><a:lstStyle/><a:p><a:pPr>" + (run || "<a:defRPr/>") + "</a:pPr></a:p></c:txPr>";
};

VwXlsChart.prototype.run = function (n, ink, tag) {
  var f = n === null ? null : this.book.fontOf(n);
  if (!f || !f.pt) return "";
  tag = tag || "defRPr";
  ink = ink || (f.ink !== null && f.ink !== undefined ? this.book.colour(f.ink, null) : null);
  return "<a:" + tag + ' sz="' + Math.round(f.pt * 100) + '" b="' + (f.b ? 1 : 0) + '" i="' + (f.i ? 1 : 0) + '">' + (ink ? this.solid(ink) : "") + '<a:latin typeface="' + vwXmlEscape(f.name) + '"/></a:' + tag + ">";
};

/* What a series or a title takes from the workbook: { kind: 1 for its own words, 2 for cells, f, format, text } */
VwXlsChart.prototype.source = function (node, id) {
  var at = -1;
  node.kids.forEach(function (k, i) { if (k.t === 0x1051 && k.d[0] === id) at = i; });
  if (at < 0) return { kind: 0, f: null, text: null };
  var d = node.kids[at].d, next = node.kids[at + 1], size = d[6] | d[7] << 8;
  return {
    kind: d[1], format: d[2] & 1 ? this.book.format(d[4] | d[5] << 8) : null, f: size ? vwXlsFormula(d.subarray(8, 8 + size), { r: 0, c: 0 }, this.book) : null,
    text: next && next.t === 0x100D ? new VwBytes(next.d, 2).text(1) : null
  };
};

/* Values as a chart part has them, with where in the workbook they come from */
VwXlsChart.prototype.values = function (tag, source, kept) {
  kept = kept || [];
  if (!source.f && !kept.length) return "";
  var words = tag === "c:cat" ? kept.some(function (v) { return typeof v === "string"; }) : false, list = "";
  if (tag === "c:xVal" && kept.some(function (v) { return typeof v === "string"; })) kept = kept.map(function (v, i) { return i + 1; });
  for (var i = 0; i < kept.length; i++) if (kept[i] !== undefined && kept[i] !== null) list += '<c:pt idx="' + i + '"><c:v>' + vwXmlEscape(String(kept[i])) + "</c:v></c:pt>";
  var kind = words ? "str" : "num", cache = list ? "<c:" + kind + "Cache>" + (words ? "" : "<c:formatCode>" + vwXmlEscape(source.format || "General") + "</c:formatCode>") + '<c:ptCount val="' + kept.length + '"/>' + list + "</c:" + kind + "Cache>" : "";
  if (!source.f) return "<" + tag + ">" + cache.replace(/Cache/g, "Lit") + "</" + tag + ">";
  return "<" + tag + "><c:" + kind + "Ref><c:f>" + vwXmlEscape(source.f) + "</c:f>" + cache + "</c:" + kind + "Ref></" + tag + ">";
};

/* A title's words and where they go, [node] being its Text */
VwXlsChart.prototype.title = function (node) {
  if (!node) return "";
  var d = node.d, flags = d[24] | d[25] << 8, source = this.source(node, 0), rich = this.said(node, 0x08A6, "rich"), ink = flags & 1 ? null : vwXlHex([d[4], d[5], d[6]]), turn = d.length >= 32 ? d[30] | d[31] << 8 : 0, tx = "";
  if (flags & 0x40) return "";
  if (rich) tx = "<c:tx>" + rich + "</c:tx>";
  else if (source.kind === 2 && source.f) tx = "<c:tx><c:strRef><c:f>" + vwXmlEscape(source.f) + "</c:f>" + (source.text ? '<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>' + vwXmlEscape(source.text) + "</c:v></c:pt></c:strCache>" : "") + "</c:strRef></c:tx>";
  else if (source.text) {
    var one = vwXlsOne(node, 0x1026), base = one ? one.d[0] | one.d[1] << 8 : null, runs = vwXlsOne(node, 0x1050), cuts = [[0, base]], self = this;
    if (runs) {
      var r = new VwBytes(runs.d), n = r.u16();
      cuts = [];
      while (n-- > 0 && r.left() >= 4) cuts.push([r.u16(), r.u16()]);
      if (!cuts.length || cuts[0][0]) cuts.unshift([0, base]);
    }
    var said = this.said(node, 0x08A5, "txPr"), body = said ? (/<a:pPr[^]*?<\/a:pPr>/.exec(said) || [""])[0] : "", paragraphs = [""];
    cuts.forEach(function (cut, i) {
      source.text.slice(cut[0], cuts[i + 1] ? cuts[i + 1][0] : undefined).split(/\r\n?|\n/).forEach(function (words, k) {
        if (k) paragraphs.push("");
        if (words) paragraphs[paragraphs.length - 1] += "<a:r>" + (said ? "" : self.run(cut[1], ink, "rPr")) + "<a:t>" + vwXmlEscape(words) + "</a:t></a:r>";
      });
    });
    tx = "<c:tx><c:rich>" + (said ? (/<a:bodyPr[^]*?(?:\/>|<\/a:bodyPr>)/.exec(said) || ["<a:bodyPr/>"])[0] : "<a:bodyPr" + (turn ? turn === 255 ? ' vert="wordArtVert"' : ' rot="' + (turn > 90 ? (turn - 90) * 60000 : -turn * 60000) + '"' : "") + "/>") + "<a:lstStyle/>" +
      paragraphs.map(function (p) { return "<a:p>" + (body || (base === null ? "" : "<a:pPr>" + self.run(base, ink) + "</a:pPr>")) + p + "</a:p>"; }).join("") + "</c:rich></c:tx>";
  } else if (!(flags & 0x10)) return "";
  return "<c:title>" + tx + this.placed(node) + '<c:overlay val="0"/>' + this.looks(vwXlsOne(node, 0x1032)) + (tx ? "" : this.font(node, turn, ink)) + "</c:title>";
};

/* Where a title or a legend was put by hand */
VwXlsChart.prototype.placed = function (node) {
  var one = vwXlsOne(node, 0x089D);
  if (!one || one.d.length < 58) return "<c:layout/>";
  var r = new VwBytes(one.d, 18), modes = [r.u16(), r.u16(), r.u16(), r.u16()], at = [r.f64(), r.f64(), r.f64(), r.f64()];
  return vwXlsLayout(modes, at, null);
};

function vwXlsLayout(modes, at, target) {
  if (!modes[0] && !modes[1]) return "<c:layout/>";
  return "<c:layout><c:manualLayout>" + (target ? '<c:layoutTarget val="' + target + '"/>' : "") + ["x", "y", "w", "h"].map(function (k, i) { return modes[i] === 2 ? "<c:" + k + 'Mode val="edge"/>' : ""; }).join("") +
    ["x", "y", "w", "h"].map(function (k, i) { return modes[i] ? "<c:" + k + ' val="' + at[i] + '"/>' : ""; }).join("") + "</c:manualLayout></c:layout>";
}

/* The colours Excel 97 to 2003 gives series in turn, for areas and for lines */
VwXlsChart.prototype.auto = function (i, line) {
  return this.book.colour((line ? 32 : 24) + i % 8 + (Math.floor(i / 8) % 2 ? line ? -8 : 8 : 0), "000000");
};

/* What a data label shows, from its Text or a series' own flags */
VwXlsChart.prototype.labels = function (node, flags, extra) {
  var shows = { Val: false, CatName: false, Percent: false, SerName: false, BubbleSize: false }, place = "", font = "", format = "", gap = "";
  if (flags !== null) {
    shows.Val = !!(flags & 1);
    shows.Percent = !!(flags & 6);
    shows.CatName = !!(flags & 20);
    shows.BubbleSize = !!(flags & 32);
    shows.SerName = !!(flags & 64);
  }
  if (node) {
    var d = node.d, how = d[24] | d[25] << 8, more = vwXlsOne(node, 0x086B);
    if (how & 0x40) return '<c:delete val="1"/>';
    if (flags === null) {
      shows.Val = !!(how & 4);
      shows.Percent = !!(how & 0x1800);
      shows.CatName = !!(how & 0x4800);
      shows.BubbleSize = !!(how & 0x2000);
    }
    if (more && more.d.length >= 14) {
      how = more.d[12] | more.d[13] << 8;
      shows = { SerName: !!(how & 1), CatName: !!(how & 2), Val: !!(how & 4), Percent: !!(how & 8), BubbleSize: !!(how & 16) };
      var said = new VwBytes(more.d, 14);
      if (said.left() >= 3) gap = said.marked();
    }
    place = { 1: "outEnd", 2: "inEnd", 3: "ctr", 4: "inBase", 5: "t", 6: "b", 7: "l", 8: "r", 9: "bestFit" }[d[28] & 15] || "";
    font = this.font(node, 0, d[24] & 1 ? null : vwXlHex([d[4], d[5], d[6]]));
    var own = vwXlsOne(node, 0x104E);
    if (own) format = '<c:numFmt formatCode="' + vwXmlEscape(this.book.format(own.d[0] | own.d[1] << 8) || "General") + '" sourceLinked="0"/>';
  }
  if (!shows.Val && !shows.CatName && !shows.Percent && !shows.SerName && !shows.BubbleSize) return "";
  return format + (node ? this.looks(vwXlsOne(node, 0x1032)) : "") + font + (place && !extra ? '<c:dLblPos val="' + place + '"/>' : "") + '<c:showLegendKey val="0"/>' +
    ["Val", "CatName", "SerName", "Percent", "BubbleSize"].map(function (k) { return "<c:show" + k + ' val="' + (shows[k] ? 1 : 0) + '"/>'; }).join("") + (gap ? "<c:separator>" + vwXmlEscape(gap) + "</c:separator>" : "");
};

var VW_XLS_MARKS = ["none", "square", "diamond", "triangle", "x", "star", "dot", "dash", "circle", "plus"];

VwXlsChart.prototype.marker = function (node, own) {
  var one = vwXlsOne(node, 0x1009);
  if (!one) return "";
  var d = one.d, kind = VW_XLS_MARKS[d[8] | d[9] << 8] || "circle", flags = d[10], size = Math.round(new VwBytes(d, 16).u32() / 20) || 5, inner;
  if (kind !== "none" && flags & 1 && this.book.modern && !this.writer.host.plain) return "";
  if (kind === "none") return '<c:marker><c:symbol val="none"/></c:marker>';
  inner = this.said(node, 0x08A4, "spPr", 1);
  if (!inner && !this.left(node, 1)) {
    var edge = flags & 1 && own ? own : vwXlHex([d[0], d[1], d[2]]), back = flags & 1 && own ? own : vwXlHex([d[4], d[5], d[6]]);
    inner = "<c:spPr>" + (flags & 16 ? "<a:noFill/>" : this.solid(back)) + "<a:ln>" + (flags & 32 ? "<a:noFill/>" : this.solid(edge)) + "</a:ln></c:spPr>";
  }
  return '<c:marker><c:symbol val="' + kind + '"/><c:size val="' + Math.max(2, Math.min(72, size)) + '"/>' + inner + "</c:marker>";
};

/* The [n]th series, drawn as [kind] */
VwXlsChart.prototype.series = function (node, n, order, kind, vary) {
  var self = this, book = this.book, plain = !book.modern || this.writer.host.plain, lined = /^(line|scatter|radar)$/.test(kind), whole = null, points = [], out = '<c:idx val="' + n + '"/><c:order val="' + order + '"/>', name = this.source(node, 0), kept = this.tree.kept;
  vwXlsAll(node, 0x1006).forEach(function (f) { var at = f.d[0] | f.d[1] << 8; if (at === 0xFFFF) whole = f; else points.push([at, f]); });
  if (name.text || name.f) {
    out += "<c:tx>" + (name.f ? "<c:strRef><c:f>" + vwXmlEscape(name.f) + "</c:f>" + (name.text ? '<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>' + vwXmlEscape(name.text) + "</c:v></c:pt></c:strCache>" : "") + "</c:strRef>" : "<c:v>" + vwXmlEscape(name.text) + "</c:v>") + "</c:tx>";
  }
  var ink = plain ? this.auto(n, lined) : null, base = whole || this.whole || null;
  function look(f, i) {
    var own = plain ? self.auto(i, lined) : null;
    if (lined) return self.said(f, 0x08A4, "spPr") || self.left(f) ? self.said(f, 0x08A4, "spPr") || "" : (function (l) { return l ? "<c:spPr>" + l + "</c:spPr>" : ""; })(self.line(vwXlsOne(f, 0x1007), own));
    return self.looks(f, own, plain ? "000000" : null);
  }
  if (base) out += look(base, n);
  else if (plain) out += "<c:spPr>" + (lined ? "" : this.solid(ink)) + "<a:ln>" + this.solid(lined ? ink : "000000") + "</a:ln></c:spPr>";
  if (lined) out += base ? this.marker(base, ink) : plain && this.markless ? '<c:marker><c:symbol val="none"/></c:marker>' : "";
  function burst(f) { var p = f && vwXlsOne(f, 0x100B), v = p ? p.d[0] | p.d[1] << 8 : 0; return v ? '<c:explosion val="' + v + '"/>' : ""; }
  if (kind === "pie") out += burst(base);
  var values = (kept[1] || {})[n] || [], seen = {};
  points.forEach(function (p) {
    seen[p[0]] = true;
    out += '<c:dPt><c:idx val="' + p[0] + '"/>' + (lined ? self.marker(p[1], ink) : "") + (kind === "pie" ? burst(p[1]) : "") + look(p[1], vary ? p[0] : n) + "</c:dPt>";
  });
  if (plain && vary && !lined) for (var k = 0; k < values.length && k < 200; k++) if (!seen[k]) out += '<c:dPt><c:idx val="' + k + '"/><c:spPr>' + this.solid(this.auto(k)) + "<a:ln>" + this.solid("000000") + "</a:ln></c:spPr></c:dPt>";
  var attached = base && vwXlsOne(base, 0x100C), all = "", each = "";
  this.words.forEach(function (w) {
    var link = new VwBytes(vwXlsOne(w, 0x1027).d, 2), of = link.u16(), at = link.u16();
    if (of !== n) return;
    if (at === 0xFFFF) all = self.labels(w, null);
    else { var said = self.labels(w, null); if (said) each += '<c:dLbl><c:idx val="' + at + '"/>' + said + "</c:dLbl>"; }
  });
  if (!all && attached) all = this.labels(this.wording, attached.d[0] | attached.d[1] << 8, true);
  if (all || each) out += "<c:dLbls>" + each + (all || '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>') + "</c:dLbls>";
  this.trends.forEach(function (t) {
    if (t.of !== n) return;
    var r = new VwBytes(t.d), type = r.u8(), power = r.u8(), way = ["poly", "exp", "log", "power", "movingAvg"][type] || "linear";
    r.skip(10);
    var ahead = r.f64(), behind = r.f64();
    if (type === 0 && power <= 1) way = "linear";
    out += "<c:trendline>" + self.looks(vwXlsAll(t.node, 0x1006)[0]) + '<c:trendlineType val="' + way + '"/>' + (way === "poly" ? '<c:order val="' + power + '"/>' : way === "movingAvg" ? '<c:period val="' + power + '"/>' : "") +
      (ahead > 0 ? '<c:forward val="' + ahead + '"/>' : "") + (behind > 0 ? '<c:backward val="' + behind + '"/>' : "") + '<c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>';
  });
  var crossed = kind === "scatter" || kind === "bubble";
  out += this.values(crossed ? "c:xVal" : "c:cat", this.source(node, 2), (kept[2] || {})[n]) + this.values(crossed ? "c:yVal" : "c:val", this.source(node, 1), values);
  if (kind === "bubble") out += this.values("c:bubbleSize", this.source(node, 3), (kept[3] || {})[n]);
  var smooth = base && vwXlsOne(base, 0x105D);
  if (kind === "line" || kind === "scatter") out += '<c:smooth val="' + (smooth && smooth.d[0] & 1 ? 1 : 0) + '"/>';
  return "<c:ser>" + out + "</c:ser>";
};

/* One of the chart's groups of series, all drawn alike: its element, with the ids of its axes */
VwXlsChart.prototype.group = function (node, list, axes) {
  var self = this, vary = !!(node.d[16] & 1), one, flags, name, kind, before = "", after = "", grouping = "";
  function word(d, at) { return d[at] | d[at + 1] << 8; }
  this.whole = vwXlsOne(node, 0x1006);
  this.markless = false;
  if ((one = vwXlsOne(node, 0x1017))) {
    flags = word(one.d, 4);
    kind = "bar";
    name = "barChart";
    grouping = flags & 4 ? "percentStacked" : flags & 2 ? "stacked" : "clustered";
    before = '<c:barDir val="' + (flags & 1 ? "bar" : "col") + '"/><c:grouping val="' + grouping + '"/>';
    after = '<c:gapWidth val="' + word(one.d, 2) + '"/><c:overlap val="' + -(word(one.d, 0) << 16 >> 16) + '"/>';
    this.across = !!(flags & 1);
  } else if ((one = vwXlsOne(node, 0x1018)) || (one = vwXlsOne(node, 0x101A))) {
    flags = word(one.d, 0);
    kind = one.t === 0x1018 ? "line" : "area";
    name = kind + "Chart";
    before = '<c:grouping val="' + (flags & 2 ? "percentStacked" : flags & 1 ? "stacked" : "standard") + '"/>';
    if (kind === "line") {
      vwXlsAll(node, 0x101C).forEach(function (c) {
        if (word(c.d, 0) !== 1) return;
        var drawn = node.kids[node.kids.indexOf(c) + 1];
        after += "<c:hiLowLines>" + (drawn && drawn.t === 0x1007 && self.line(drawn) ? "<c:spPr>" + self.line(drawn) + "</c:spPr>" : "") + "</c:hiLowLines>";
      });
      var bars = vwXlsAll(node, 0x103D);
      if (bars.length === 2) after += '<c:upDownBars><c:gapWidth val="' + word(bars[0].d, 0) + '"/><c:upBars>' + this.looks(bars[0]) + "</c:upBars><c:downBars>" + this.looks(bars[1]) + "</c:downBars></c:upDownBars>";
      after += '<c:marker val="1"/>';
    }
  } else if ((one = vwXlsOne(node, 0x1019))) {
    kind = "pie";
    var hole = word(one.d, 2);
    name = hole ? "doughnutChart" : "pieChart";
    after = '<c:firstSliceAng val="' + word(one.d, 0) + '"/>' + (hole ? '<c:holeSize val="' + hole + '"/>' : "");
  } else if ((one = vwXlsOne(node, 0x1061))) {
    kind = "pie";
    name = "ofPieChart";
    before = '<c:ofPieType val="' + (one.d[0] === 2 ? "bar" : "pie") + '"/>';
  } else if ((one = vwXlsOne(node, 0x101B))) {
    flags = word(one.d, 4);
    kind = flags & 1 ? "bubble" : "scatter";
    name = kind + "Chart";
    if (kind === "scatter") before = '<c:scatterStyle val="lineMarker"/>';
    else after = '<c:bubbleScale val="' + word(one.d, 0) + '"/><c:showNegBubbles val="' + (flags & 2 ? 1 : 0) + '"/><c:sizeRepresents val="' + (word(one.d, 2) === 2 ? "w" : "area") + '"/>';
  } else if ((one = vwXlsOne(node, 0x103E)) || (one = vwXlsOne(node, 0x1040))) {
    kind = one.t === 0x103E ? "radar" : "fill";
    name = "radarChart";
    before = '<c:radarStyle val="' + (kind === "fill" ? "filled" : "marker") + '"/>';
  } else if (vwXlsOne(node, 0x103F)) {
    kind = "area";
    name = "areaChart";
    before = '<c:grouping val="standard"/>';
  } else return "";
  this.kind = kind;
  return "<c:" + name + ">" + before + '<c:varyColors val="' + (vary ? 1 : 0) + '"/>' + list.map(function (s) { return self.series(s.node, s.n, s.n, kind, vary && (kind === "pie" || list.length === 1)); }).join("") + after +
    (kind === "pie" ? "" : axes.map(function (id) { return '<c:axId val="' + id + '"/>'; }).join("")) + "</c:" + name + ">";
};

/* An axis: [other] is the one it meets, whose own records say where */
VwXlsChart.prototype.axis = function (node, type, id, cross, other, how) {
  var values = type === 1 || how.crossed, out, self = this, lines = {}, last = null;
  if (!node) return "<c:" + (values ? "valAx" : "catAx") + '><c:axId val="' + id + '"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="' + how.at + '"/><c:crossAx val="' + cross + '"/></c:' + (values ? "valAx" : "catAx") + ">";
  node.kids.forEach(function (k) {
    if (k.t === 0x1021) last = k.d[0];
    else if (k.t === 0x1007 && last !== null) { lines[last] = k; last = null; }
  });
  function range(n) { var one = vwXlsOne(n, 0x101F); if (!one) return null; var r = new VwBytes(one.d); return { v: [r.f64(), r.f64(), r.f64(), r.f64(), r.f64()], f: r.u16() }; }
  function steps(n) { var one = vwXlsOne(n, 0x1020); if (!one) return null; var r = new VwBytes(one.d); return { cross: r.u16(), label: r.u16(), mark: r.u16(), f: r.u16() }; }
  var own = range(node), cat = steps(node), met = range(other), metCat = steps(other), tick = vwXlsOne(node, 0x101E), t = tick && tick.d;
  out = '<c:axId val="' + id + '"/><c:scaling>' + (own && own.f & 0x20 ? '<c:logBase val="10"/>' : "") + '<c:orientation val="' + (own && own.f & 0x40 || cat && cat.f & 4 ? "maxMin" : "minMax") + '"/>' +
    (own && !(own.f & 2) ? '<c:max val="' + (own.f & 0x20 ? Math.pow(10, own.v[1]) : own.v[1]) + '"/>' : "") + (own && !(own.f & 1) ? '<c:min val="' + (own.f & 0x20 ? Math.pow(10, own.v[0]) : own.v[0]) + '"/>' : "") + "</c:scaling>";
  var said = lines[0] ? this.said(node, 0x08A4, "spPr", 0) : null, drawn = said || this.left(node, 0) ? said || "" : (lines[0] ? this.line(lines[0]) : "<a:ln><a:noFill/></a:ln>");
  out += '<c:delete val="0"/><c:axPos val="' + how.at + '"/>';
  [[1, "major"], [2, "minor"]].forEach(function (g) {
    if (!lines[g[0]]) return;
    var l = self.said(node, 0x08A4, "spPr", g[0]) || (self.left(node, g[0]) ? "" : self.line(lines[g[0]]));
    out += "<c:" + g[1] + "Gridlines>" + (l && l.indexOf("<c:") !== 0 ? "<c:spPr>" + l + "</c:spPr>" : l) + "</c:" + g[1] + "Gridlines>";
  });
  out += this.title(how.title);
  var form = vwXlsOne(node, 0x104E), code = form ? this.book.format(form.d[0] | form.d[1] << 8) || "General" : null;
  out += '<c:numFmt formatCode="' + vwXmlEscape(code || "General") + '" sourceLinked="' + (code && code !== "General" ? 0 : 1) + '"/>';
  if (t) {
    out += '<c:majorTickMark val="' + (["none", "in", "out", "cross"][t[0]] || "out") + '"/><c:minorTickMark val="' + (["none", "in", "out", "cross"][t[1]] || "none") + '"/><c:tickLblPos val="' + (["none", "low", "high", "nextTo"][t[2]] || "nextTo") + '"/>';
  }
  if (drawn) out += drawn.indexOf("<c:") === 0 ? drawn : "<c:spPr>" + drawn + "</c:spPr>";
  if (t) {
    var flags = t[24] | t[25] << 8, turn = t.length >= 30 ? t[28] | t[29] << 8 : 0;
    out += this.font(node, flags & 0x20 ? 0 : turn || [0, 255, 90, 180][flags >> 2 & 7] || 0, flags & 1 ? null : vwXlHex([t[4], t[5], t[6]]));
  }
  out += '<c:crossAx val="' + cross + '"/>';
  if (met) out += met.f & 0x80 ? '<c:crosses val="max"/>' : met.f & 0x10 ? '<c:crosses val="autoZero"/>' : '<c:crossesAt val="' + (met.f & 0x20 ? Math.pow(10, met.v[4]) : met.v[4]) + '"/>';
  else if (metCat) out += metCat.f & 2 ? '<c:crosses val="max"/>' : metCat.cross > 1 ? '<c:crossesAt val="' + metCat.cross + '"/>' : '<c:crosses val="autoZero"/>';
  if (values) {
    if (type === 1) out += '<c:crossBetween val="' + (metCat && metCat.f & 1 ? "between" : "midCat") + '"/>';
    if (own && !(own.f & 4)) out += '<c:majorUnit val="' + own.v[2] + '"/>';
    if (own && !(own.f & 8)) out += '<c:minorUnit val="' + own.v[3] + '"/>';
  } else if (cat) out += (cat.label > 1 ? '<c:tickLblSkip val="' + cat.label + '"/>' : "") + (cat.mark > 1 ? '<c:tickMarkSkip val="' + cat.mark + '"/>' : "");
  return "<c:" + (values ? "valAx" : "catAx") + ">" + out + "</c:" + (values ? "valAx" : "catAx") + ">";
};

VwXlsChart.prototype.legend = function (node) {
  if (!node) return "";
  var d = node.d, more = vwXlsOne(node, 0x089D), place, layout = this.placed(node), r = new VwBytes(d), text = vwXlsOne(node, 0x1025);
  if (more && more.d.length >= 18) place = ["b", "tr", "t", "r", "l"][(more.d[16] >> 1) & 15];
  else place = { 0: "b", 1: "tr", 2: "t", 3: "r", 4: "l" }[d[16]];
  if (!place) {
    var at = [r.u32(), r.u32(), r.u32(), r.u32()].map(function (v) { return v / 4000; });
    place = "r";
    layout = vwXlsLayout([2, 2, 1, 1], at, null);
  }
  return '<c:legend><c:legendPos val="' + place + '"/>' + layout + '<c:overlay val="0"/>' + this.looks(vwXlsOne(node, 0x1032)) + (this.said(node, 0x08A5, "txPr") || (text ? this.font(text, 0, text.d[24] & 1 ? null : vwXlHex([text.d[4], text.d[5], text.d[6]])) : "")) + "</c:legend>";
};

/* The whole of it, or null for a chart with no series */
VwXlsChart.prototype.xml = function () {
  var root = vwXlsOne(this.tree, 0x1002), self = this, book = this.book, groups = [], byGroup = {}, legend = null, plot = "", axes = "", layout = "";
  if (!root) return null;
  var d = root.d.length >= 16 ? new VwBytes(root.d, 8) : null;
  this.size = d ? [d.i32() / 65536, d.i32() / 65536] : null;
  this.trends = [];
  this.words = [];
  this.wording = null;
  var titles = {}, props = vwXlsOne(root, 0x1044), flags = props ? props.d[0] | props.d[1] << 8 : 2;
  root.kids.forEach(function (k, i) {
    if (k.t !== 0x1025) return;
    var before = root.kids[i - 1], link = vwXlsOne(k, 0x1027);
    if (before && before.t === 0x1024) { if (before.d[0] >= 2 || !self.wording) self.wording = k; return; }
    if (!link) return;
    if (link.d[0] === 4) self.words.push(k);
    else titles[link.d[0]] = k;
  });
  vwXlsAll(root, 0x1003).forEach(function (node, n) {
    var parent = vwXlsOne(node, 0x104A), trend = vwXlsOne(node, 0x104B), link = vwXlsOne(node, 0x1045);
    if (parent) {
      if (trend) self.trends.push({ of: (parent.d[0] | parent.d[1] << 8) - 1, d: trend.d, node: node });
      return;
    }
    var g = link ? link.d[0] | link.d[1] << 8 : 0;
    (byGroup[g] = byGroup[g] || []).push({ node: node, n: n });
  });
  var k = 0;
  vwXlsAll(root, 0x1041).forEach(function (side) {
    var second = side.d[0] === 1, ids = second ? [3, 4] : [1, 2], own = {}, named = {}, kinds = "", drawn = [];
    vwXlsAll(side, 0x101D).forEach(function (a) { own[a.d[0]] = a; });
    vwXlsAll(side, 0x1025).forEach(function (t) { var link = vwXlsOne(t, 0x1027); if (link) named[link.d[0]] = t; });
    self.across = false;
    vwXlsAll(side, 0x1014).forEach(function (g) {
      legend = legend || vwXlsOne(g, 0x1015);
      var made = byGroup[k] ? self.group(g, byGroup[k], ids) : "";
      k++;
      if (made) { kinds += made; drawn.push(self.kind); }
    });
    if (!kinds) return;
    groups.push(kinds);
    if (drawn.every(function (n) { return n === "pie"; })) return;
    var crossed = /scatter|bubble/.test(drawn[0]), titleOf = second ? {} : { 0: titles[3], 1: titles[2] };
    axes += self.axis(own[0], 0, ids[0], ids[1], own[1], { crossed: crossed, at: self.across ? second ? "r" : "l" : second ? "t" : "b", title: named[3] || titleOf[0] }) +
      self.axis(own[1], 1, ids[1], ids[0], own[0], { crossed: crossed, at: self.across ? second ? "t" : "b" : second ? "r" : "l", title: named[2] || titleOf[1] });
    if (second) return;
    var frame = vwXlsOne(side, 0x1032), pos = vwXlsOne(side, 0x104F), ground = vwXlsOne(side, 0x1035);
    plot = ground && frame ? self.looks(frame) : "";
    if (flags & 8 && pos && pos.d.length >= 20) {
      var p = new VwBytes(pos.d, 4), at = [p.i16(), (p.skip(2), p.i16()), (p.skip(2), p.i16()), (p.skip(2), p.i16())].map(function (v) { return v / 4000; });
      if (at[2] > 0 && at[3] > 0) layout = vwXlsLayout([2, 2, 1, 1], at, "outer");
    }
  });
  if (!groups.length) return null;
  var exact = vwXlsOne(root, 0x08A7);
  if (exact && exact.d.length >= 66) {
    var r = new VwBytes(exact.d, 16), inner = r.u16() & 1;
    r.skip(8);
    layout = vwXlsLayout([r.u16(), r.u16(), r.u16(), r.u16()], [r.f64(), r.f64(), r.f64(), r.f64()], inner ? "inner" : "outer");
  }
  var title = this.title(titles[1]);
  return '<?xml version="1.0" encoding="UTF-8"?><c:chartSpace ' + VW_XLS_CHART_SPACE + "><c:chart>" + title + '<c:autoTitleDeleted val="' + (title ? 0 : 1) + '"/><c:plotArea>' + (layout || "<c:layout/>") + groups.join("") + axes + plot +
    "</c:plotArea>" + this.legend(legend) + '<c:plotVisOnly val="' + (flags & 2 ? 1 : 0) + '"/><c:dispBlanksAs val="' + (["gap", "zero", "span"][props ? props.d[2] : 0] || "gap") + '"/></c:chart>' +
    this.looks(vwXlsOne(root, 0x1032)) + (this.said(root, 0x08A5, "txPr") || (this.wording ? this.font(this.wording, 0, null) : "")) + "</c:chartSpace>";
};
