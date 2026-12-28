"use strict";

/*
 * What lies over an .xls's cells: its drawings, in office-art.js' form, with the records beside them
 * that say what each is and what it says, written out as the parts an .xlsx keeps them in.
 */

/* Puts together a sheet's drawings from its records as they come: see vwXlsSheet */
function VwXlsArt() {
  this.parts = [];
  this.objects = [];
  this.texts = [];
  this.last = "";
  this.want = 0;
  this.runs = 0;
}

VwXlsArt.prototype.take = function (type, d, at) {
  var t = this.texts[this.texts.length - 1];
  if (type === 0x00EC) {
    this.parts.push(d);
    this.last = "art";
  } else if (type === 0x005D) {
    this.objects.push({ d: d, chart: null });
    this.last = "art";
  } else if (type === 0x01B6) {
    this.want = d[10] | d[11] << 8;
    this.runs = this.want ? d[12] | d[13] << 8 : 0;
    this.texts.push({ d: d, text: "", runs: [] });
    this.last = "text";
  } else if (type === 0x003C && this.last) {
    // A text goes on in such records, and then so does the drawing itself
    if (this.last === "text" && this.want > 0) {
      var got = new VwBytes(d), words = got.chars(this.want, got.u8() & 1);
      t.text += words;
      this.want -= words.length || this.want;
    } else if (this.last === "text" && this.runs > 0) {
      var r = new VwBytes(d);
      while (r.left() >= 8) { t.runs.push([r.u16(), r.u16()]); r.skip(4); }
      this.runs -= d.length;
    } else this.parts.push(d);
  } else if (type === VW_XLS_BOF) {
    if (this.objects.length) this.objects[this.objects.length - 1].chart = at;
    // The sheet's drawing goes on after its chart
    this.last = "art";
  } else if (type !== VW_XLS_EOF) this.last = "";
};

/* The parts of a workbook's drawings, made as each sheet's are asked for. [book] is what vwXlsStyles knows of the workbook */
function VwXlsParts(book, group) {
  this.book = book;
  this.made = {};
  this.group = group;
  this.pictures = null;
}

VwXlsParts.prototype.part = function (path) {
  var got = this.made[path.replace(/^\//, "").toLowerCase()];
  return got === undefined ? null : got;
};

/* Lists what lies over sheet [k], as vwXlsxArt does an .xlsx's */
VwXlsParts.prototype.art = function (k, sheet) {
  var self = this, book = this.book, art = sheet.over, rels = [], known = {}, controls = [], sums = {}, name = "xl/drawings/drawing" + k + ".xml", object = 0, words = 0, charts = 0;
  function rel(path, type) {
    if (!known[path]) {
      known[path] = "rId" + (rels.length + 1);
      rels.push('<Relationship Id="' + known[path] + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + type + '" Target="/' + path + '"/>');
    }
    return known[path];
  }
  if (!this.pictures) this.pictures = this.group.length ? vwArtPictures(vwArtRead(vwJoined(this.group))[0]) : [];
  var host = {
    ns: "xdr", plain: !!window.vwArtPlain,
    colour: function (v) {
      var hex = v >>> 24 & 0x08 || v >>> 24 & 1 ? book.colour(v & 0xFFFF, v & 1 ? "FFFFFF" : "000000") : vwXlHex([v & 255, v >>> 8 & 255, v >>> 16 & 255]);
      return '<a:srgbClr val="' + hex + '"/>';
    },
    blip: function (n) {
      var p = self.pictures[n - 1], path = p && "xl/media/image" + n + "." + p.name;
      if (!p) return null;
      self.made[path] = p.content;
      return rel(path, "image");
    },
    keep: function (path, bytes) {
      path = "xl/media/own" + k + "." + (rels.length + 1) + path.replace(/^.*(?=\.)/, "");
      self.made[path] = bytes;
      return rel(path, "image");
    },
    text: function (node) { return node.vwText ? vwXlsWords(node.vwText, book) : ""; },
    special: function (node, props, box, called) {
      var o = node.vwObject;
      if (!o) return null;
      if (o.type === 0x19 || o.hidden) return "";
      if (o.type === 5 && o.chart !== null) return frame(chart(o.chart), box, called);
      if (o.control && !props[0x104]) {
        if (node.vwAt) controls.push(Object.assign({ kind: "control", type: o.control, image: null, checked: o.checked, text: node.vwText ? node.vwText.text : o.label || "" }, node.vwAt));
        return "";
      }
      return null;
    }
  };
  var writer = new VwArtWriter(host);
  function chart(at) {
    var one = new VwXlsChart(vwXlsChartTree(book.b, at), book, writer), xml = one.xml();
    if (!xml) return null;
    var path = "xl/charts/chart" + k + "_" + ++charts + ".xml";
    self.made[path] = new TextEncoder().encode(xml);
    return { id: rel(path, "chart"), size: one.size };
  }
  function frame(made, box, called) {
    return made ? '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>' + called + "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" + vwArtFrame(box, 0, false, false).replace(/<(\/?)a:xfrm/g, "<$1xdr:xfrm") +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="' + made.id + '"/></a:graphicData></a:graphic></xdr:graphicFrame>' : "";
  }
  /* Each shape with the records that go with it, which come in the same order */
  function pair(node) {
    (node.kids || []).forEach(function (kid) {
      if (kid.t === 0xF011) node.vwObject = vwXlsObject(art.objects[object++]);
      else if (kid.t === 0xF00D) node.vwText = art.texts[words++];
      else pair(kid);
    });
  }
  function wide(c) { var col = sheet.cols[c]; return col ? col.hidden ? 0 : col.w : sheet.width; }
  function high(r) { var row = sheet.rows[r]; return row ? row.hidden ? 0 : row.h : sheet.height; }
  function place(d) {
    var r = new VwBytes(d, 2);
    function end() { var c = r.u16(), x = r.u16(), y = r.u16(), q = r.u16(); return { c: c, x: Math.min(1, x / 1024) * wide(c), r: y, y: Math.min(1, q / 256) * high(y) }; }
    var from = end();
    return { from: from, to: end() };
  }
  var out = "";
  if (sheet.chart) {
    var whole = chart(sheet.chartAt);
    if (whole) {
      var size = whole.size && whole.size[0] > 0 ? whole.size : [720, 480], w = Math.round(size[0] * 12700), h = Math.round(size[1] * 12700);
      out = '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="' + w + '" cy="' + h + '"/>' + frame(whole, { x: 0, y: 0, w: w, h: h }, '<xdr:cNvPr id="2" name="Chart"/>') + "<xdr:clientData/></xdr:absoluteAnchor>";
    }
  } else if (art && art.parts.length) {
    var drawing = vwArtRead(vwJoined(art.parts))[0], all = vwArtKid(drawing, 0xF003);
    pair(drawing);
    // The first is the drawing itself, which holds the rest
    (all ? all.kids.slice(1) : []).forEach(function (node) {
      var head = node.t === 0xF003 ? node.kids[0] : node, anchor = head && vwArtKid(head, 0xF010);
      if (!anchor || anchor.d.length < 18) return;
      var at = place(anchor.d), l = sum(wide, at.from.c) + at.from.x, t = sum(high, at.from.r) + at.from.y;
      node.vwAt = at;
      if (head !== node) head.vwAt = at;
      var made = writer.shape(node, { x: 0, y: 0, w: Math.max(0, sum(wide, at.to.c) + at.to.x - l) * VW_XL_EMU, h: Math.max(0, sum(high, at.to.r) + at.to.y - t) * VW_XL_EMU });
      if (made) out += "<xdr:twoCellAnchor>" + corner("from", at.from) + corner("to", at.to) + made + "<xdr:clientData/></xdr:twoCellAnchor>";
    });
  }
  function sum(of, n) {
    var key = (of === wide ? "c" : "r") + n, total = 0;
    if (sums[key] === undefined) {
      for (var i = 0; i < n; i++) total += of(i);
      sums[key] = total;
    }
    return sums[key];
  }
  function corner(tag, p) {
    return "<xdr:" + tag + "><xdr:col>" + p.c + "</xdr:col><xdr:colOff>" + Math.round(p.x * VW_XL_EMU) + "</xdr:colOff><xdr:row>" + p.r + "</xdr:row><xdr:rowOff>" + Math.round(p.y * VW_XL_EMU) + "</xdr:rowOff></xdr:" + tag + ">";
  }
  sheet.over = null;
  if (!out) return controls;
  function write(path, xml) { self.made[path] = new TextEncoder().encode('<?xml version="1.0" encoding="UTF-8"?>' + xml); }
  write(name, '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + out + "</xdr:wsDr>");
  write("xl/drawings/_rels/drawing" + k + ".xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels.join("") + "</Relationships>");
  write("xl/worksheets/_rels/sheet" + k + ".xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="/' + name + '"/></Relationships>');
  return vwXlsxArt("xl/worksheets/sheet" + k + ".xml", function (path) { return self.part(path); }, null).concat(controls);
};

var VW_XLS_CONTROLS = { 7: "Button", 0x0B: "Checkbox", 0x0C: "Radio", 0x0D: "Edit", 0x0E: "Label", 0x12: "List", 0x13: "GBox", 0x14: "Drop" };

/* What an OBJ record says a shape is */
function vwXlsObject(one) {
  if (!one) return null;
  var r = new VwBytes(one.d), out = { type: 0, chart: one.chart, hidden: false, control: null, checked: false };
  while (r.left() >= 4) {
    var type = r.u16(), size = r.u16(), end = r.at + size;
    if (type === 0x15) {
      out.type = r.u16();
      r.u16();
      // One Excel put there itself, as the arrow of a list a cell is chosen from
      out.hidden = !!(r.u16() & 0x100);
      out.control = VW_XLS_CONTROLS[out.type] || null;
    } else if (type === 0x12 || type === 0x0A) out.checked = r.u16() === 1;
    else if (type === 0 || size > 8224) break;
    r.at = end;
  }
  return out;
}

/* A shape's words as an .xlsx has them, from its TXO record and those it goes on in */
function vwXlsWords(t, book) {
  var how = t.d[0] | t.d[1] << 8, turn = t.d[2] | t.d[3] << 8, algn = { 2: "ctr", 3: "r", 4: "just", 7: "dist" }[how >> 1 & 7] || "l", anchor = { 2: "ctr", 3: "b", 4: "just", 7: "dist" }[how >> 4 & 7] || "t";
  var paragraphs = [""], runs = t.runs.length ? t.runs : [[0, 0]];
  runs.forEach(function (run, i) {
    var f = book.fontOf(run[1]), ink = f.ink !== null && f.ink !== undefined ? book.colour(f.ink, null) : null;
    var pr = '<a:rPr lang="en-US" sz="' + Math.round((f.pt || 10) * 100) + '" b="' + (f.b ? 1 : 0) + '" i="' + (f.i ? 1 : 0) + '"' + (f.u ? ' u="' + (f.u === 2 ? "dbl" : "sng") + '"' : "") + (f.s ? ' strike="sngStrike"' : "") +
      (f.va ? ' baseline="' + (f.va === "superscript" ? 30000 : -25000) + '"' : "") + '><a:solidFill><a:srgbClr val="' + (ink || "000000") + '"/></a:solidFill><a:latin typeface="' + vwXmlEscape(f.name || "Arial") + '"/></a:rPr>';
    t.text.slice(run[0], runs[i + 1] ? runs[i + 1][0] : undefined).split(/\r\n?|\n/).forEach(function (words, k) {
      if (k) paragraphs.push("");
      if (words) paragraphs[paragraphs.length - 1] += "<a:r>" + pr + "<a:t>" + vwXmlEscape(words) + "</a:t></a:r>";
    });
  });
  return '<xdr:txBody><a:bodyPr vertOverflow="clip" wrap="square"' + ({ 1: ' vert="wordArtVert"', 2: ' vert="vert270"', 3: ' vert="vert"' }[turn] || "") + ' anchor="' + anchor + '"/><a:lstStyle/>' +
    paragraphs.map(function (p) { return '<a:p><a:pPr algn="' + algn + '"/>' + p + "</a:p>"; }).join("") + "</xdr:txBody>";
}
