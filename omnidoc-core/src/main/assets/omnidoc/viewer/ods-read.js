"use strict";

/*
 * OpenDocument spreadsheets, the .ods that LibreOffice and Google Sheets write, and Excel can, read
 * and written again as an .xlsx, for xlsx.html to open as any other. SheetJS reads their values and
 * no more. odf-parts.js has how their styles come down from one another and how their shapes are
 * drawn, and odf-chart.js their charts.
 */

/* The most rows and columns a sheet has, and the most cells all of one's repeats may come to */
var VW_ODS_ROWS = 1048576, VW_ODS_COLS = 16384, VW_ODS_CELLS = 3e6;
/* The most bytes of a file's cells read with their looks. SheetJS, left with more, takes more memory yet for their values. */
var VW_ODS_MOST = 80e6;
var VW_ODS_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
var VW_ODS_MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
var VW_ODS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

/* Whether some bytes are such a file: a zip whose first part says so */
function vwIsOds(bytes) {
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4B) return /<office:document[\s>][^]*office:spreadsheet|opendocument\.spreadsheet/.test(String.fromCharCode.apply(null, bytes.subarray(0, 4000)));
  var head = String.fromCharCode.apply(null, bytes.subarray(30, 100));
  return /^mimetypeapplication\/vnd\.oasis\.opendocument\.spreadsheet/.test(head) || vwExt === "ods" && /^(mimetype|content\.xml|META-INF)/.test(head);
}

/* ---- Formulas ---- */

/* Functions the two call by other names */
var VW_ODS_NAMES = { "COM.MICROSOFT.": "", "ORG.OPENOFFICE.": "", "ORG.LIBREOFFICE.": "" };
var VW_ODS_LEGACY = { CHIDIST: "CHIDIST", CHIINV: "CHIINV", CHITEST: "CHITEST", FDIST: "FDIST", FINV: "FINV", NORMSDIST: "NORMSDIST", NORMSINV: "NORMSINV", TDIST: "TDIST" };

/* A place such as Sheet1.A1 or .$A$1:.B2, without its brackets, as a formula of an .xlsx has it */
function vwOdsPlace(text) {
  var m = /^\$?('(?:[^']|'')*'|[^.':]*)\.(\$?[A-Z]*\$?\d*)(?::\$?('(?:[^']|'')*'|[^.':]*)\.(\$?[A-Z]*\$?\d*))?$/.exec(text) || /^()(\$?[A-Z]+\$?\d+)(?::()(\$?[A-Z]+\$?\d+))?$/.exec(text);
  if (!m || /#REF!/.test(text)) return "#REF!";
  function name(s) { return /^'/.test(s) ? s.slice(1, -1).replace(/''/g, "'") : s; }
  var sheet = name(m[1]), last = m[3] !== undefined ? name(m[3]) : "";
  if (sheet) {
    var both = sheet + (last && last !== sheet ? ":" + last : "");
    sheet = (/^[A-Za-z_\u0080-\uffff][\w\u0080-\uffff.]*$/.test(both) && !/^[A-Z]{1,3}\d+$/i.test(both) ? both : "'" + both.replace(/'/g, "''") + "'") + "!";
  }
  return sheet + m[2] + (m[4] ? ":" + m[4] : "");
}

/* A formula as an .xlsx has one: "of:=SUM([.A1:.A5];2)" is SUM(A1:A5,2) */
function vwOdsFormula(text) {
  var m = /^\s*(?:(of|oooc|msoxl|\w+):)?=?([^]*)$/.exec(text), kind = m[1] || "of", body = m[2], out = "", at = 0, array = 0;
  if (kind === "msoxl") return body;
  while (at < body.length) {
    var c = body.charAt(at), end;
    if (c === '"') {
      end = at + 1;
      while (end < body.length && (body.charAt(end) !== '"' || body.charAt(end + 1) === '"')) end += body.charAt(end) === '"' ? 2 : 1;
      out += body.slice(at, end + 1);
      at = end + 1;
    } else if (c === "[") {
      end = at + 1;
      while (end < body.length && body.charAt(end) !== "]") {
        if (body.charAt(end) === "'") { end++; while (end < body.length && body.charAt(end) !== "'") end++; }
        end++;
      }
      out += vwOdsPlace(body.slice(at + 1, end));
      at = end + 1;
    } else if (c === "$" && body.charAt(at + 1) === "$") at += 2;
    else {
      var word = /^[A-Z][A-Z0-9_.]*(?=\s*\()/i.exec(body.slice(at, at + 120));
      if (word) {
        var name = word[0], k;
        for (k in VW_ODS_NAMES) if (name.indexOf(k) === 0) name = name.slice(k.length);
        if (name.indexOf("LEGACY.") === 0) name = VW_ODS_LEGACY[name.slice(7)] || name.slice(7);
        out += name;
        at += word[0].length;
        continue;
      }
      if (/[A-Za-z_]/.test(c)) {
        word = /^[A-Za-z_][\w.]*/.exec(body.slice(at))[0];
        out += word;
        at += word.length;
        continue;
      }
      if (c === "{") array++;
      if (c === "}") array--;
      out += array && c === ";" ? "," : array && c === "|" ? ";" : c === ";" || c === "~" ? "," : c === "!" ? " " : c;
      at++;
    }
  }
  return out;
}

/* ---- Styles ---- */

function vwOdsLine(tag, text) {
  var b = vwOdfBorder(text);
  if (!b) return "<" + tag + "/>";
  var heavy = b.pt >= 1.3, kind = b.kind === "double" || b.kind === "double-thin" ? "double" : b.kind === "dotted" ? "dotted" : b.kind === "dashed" || b.kind === "fine-dashed" ? heavy ? "mediumDashed" : "dashed" : b.kind === "dash-dot" ? heavy ? "mediumDashDot" : "dashDot" :
    b.kind === "dash-dot-dot" ? heavy ? "mediumDashDotDot" : "dashDotDot" : b.pt >= 2.1 ? "thick" : heavy ? "medium" : "thin";
  return "<" + tag + ' style="' + kind + '"><color rgb="FF' + b.hex + '"/></' + tag + ">";
}

function vwOdsBorder(c) {
  var up = c["style:diagonal-bl-tr"], down = c["style:diagonal-tl-br"], line = vwOdfBorder(up) ? up : down;
  return "<border" + (vwOdfBorder(up) ? ' diagonalUp="1"' : "") + (vwOdfBorder(down) ? ' diagonalDown="1"' : "") + ">" + vwOdsLine("left", c["fo:border-left"]) + vwOdsLine("right", c["fo:border-right"]) + vwOdsLine("top", c["fo:border-top"]) + vwOdsLine("bottom", c["fo:border-bottom"]) + vwOdsLine("diagonal", line) + "</border>";
}

function vwOdsFont(styles, t, tag) {
  var name = styles.font(t), size = vwOdfPt(t["fo:font-size"]), hex = vwOdfHex(t["fo:color"]), under = t["style:text-underline-style"], through = t["style:text-line-through-style"], up = t["style:text-position"] || "", heavy = t["fo:font-weight"], leant = t["fo:font-style"], out = "";
  if (heavy) out += /bold|[6-9]00/.test(heavy) ? "<b/>" : tag ? "" : '<b val="0"/>';
  if (leant) out += leant !== "normal" ? "<i/>" : tag ? "" : '<i val="0"/>';
  if (through) out += through !== "none" ? "<strike/>" : tag ? "" : '<strike val="0"/>';
  if (under) out += under === "none" ? tag ? "" : '<u val="none"/>' : t["style:text-underline-type"] === "double" ? '<u val="double"/>' : "<u/>";
  if (/^(super|[1-9])/.test(up)) out += '<vertAlign val="superscript"/>';
  else if (/^(sub|-)/.test(up)) out += '<vertAlign val="subscript"/>';
  if (size) out += '<sz val="' + Math.round(size * 100) / 100 + '"/>';
  if (hex && t["style:use-window-font-color"] !== "true") out += '<color rgb="FF' + hex + '"/>';
  return out + (name ? "<" + (tag || "name") + ' val="' + vwXmlEscape(name) + '"/>' : "");
}

/* styles.xml, a cell format, a font, a fill and a border at a time, each kept once */
function VwOdsLooks(styles) {
  var self = this;
  this.styles = styles;
  this.of = {};
  this.lists = { font: [], fill: ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'], border: ["<border><left/><right/><top/><bottom/><diagonal/></border>"], xf: [], dxf: [], format: [] };
  this.known = { font: {}, fill: {}, border: {}, xf: {}, dxf: {}, format: {} };
  for (var kind in this.lists) this.lists[kind].forEach(function (x, i) { self.known[kind][x] = i; });
  this.cell("Default");
}

VwOdsLooks.prototype.keep = function (kind, xml) {
  if (this.known[kind][xml] === undefined) this.known[kind][xml] = this.lists[kind].push(xml) - 1;
  return this.known[kind][xml];
};

/* The number of the cell format for the style [name] */
VwOdsLooks.prototype.cell = function (name) {
  if (this.of[name] !== undefined) return this.of[name];
  var s = this.styles.get("content", "table-cell", name), c = s.cell || {}, p = s.para || {}, fill = vwOdfHex(c["fo:background-color"]), code = vwOdfDataCode(this.styles, s.data), align = "";
  var h = c["style:repeat-content"] === "true" ? "fill" : c["style:text-align-source"] === "value-type" ? null : { start: "left", left: "left", end: "right", right: "right", center: "center", justify: "justify" }[p["fo:text-align"]];
  var v = { top: "top", middle: "center", bottom: "bottom" }[c["style:vertical-align"]], turn = vwOdfAngle(c["style:rotation-angle"]), room = vwOdfPt(p["fo:margin-left"]) || vwOdfPt(p["fo:margin-right"]);
  if (h) align += ' horizontal="' + h + '"';
  if (v) align += ' vertical="' + v + '"';
  if (c["style:direction"] === "ttb") align += ' textRotation="255"';
  else if (turn) {
    turn = Math.round(((turn % 360) + 360) % 360);
    align += ' textRotation="' + (turn <= 90 ? turn : turn >= 270 ? 90 + 360 - turn : 0) + '"';
  }
  if (c["fo:wrap-option"] === "wrap") align += ' wrapText="1"';
  if (c["style:shrink-to-fit"] === "true") align += ' shrinkToFit="1"';
  if (room && h) align += ' indent="' + Math.min(15, Math.round(room / 10)) + '"';
  var xml = '<xf numFmtId="' + (code && code !== "General" ? 164 + this.keep("format", code) : 0) + '" fontId="' + this.keep("font", "<font>" + vwOdsFont(this.styles, s.text || {}) + "</font>") + '" fillId="' + (fill ? this.keep("fill", '<fill><patternFill patternType="solid"><fgColor rgb="FF' + fill + '"/></patternFill></fill>') : 0) +
    '" borderId="' + this.keep("border", vwOdsBorder(c)) + '"' + (align ? ' applyAlignment="1"><alignment' + align + "/></xf>" : "/>");
  return this.of[name] = this.keep("xf", xml);
};

/* The number of what a rule gives a cell, from the style it names: what that says beyond the sheet's own */
VwOdsLooks.prototype.rule = function (name) {
  var s = {}, self = this;
  this.styles.chain("content", "table-cell", name).forEach(function (node) {
    if (vwOdfAttr(node, "style:name") !== "Default") s = vwOdfOver(s, self.styles.read(node));
  });
  var c = s.cell || {}, fill = vwOdfHex(c["fo:background-color"]), t = {}, k;
  for (k in s.text) if (/color|weight-?$|font-weight$|font-style$|underline-(style|type)$|line-through-style$/.test(k) && !/asian|complex|background/.test(k)) t[k] = s.text[k];
  var font = vwOdsFont(this.styles, t), edged = VW_ODF_SIDES.some(function (side) { return vwOdfBorder(c["fo:border-" + side]); });
  return this.keep("dxf", "<dxf>" + (font ? "<font>" + font + "</font>" : "") + (fill ? '<fill><patternFill patternType="solid"><bgColor rgb="FF' + fill + '"/></patternFill></fill>' : "") + (edged ? vwOdsBorder(c) : "") + "</dxf>");
};

VwOdsLooks.prototype.xml = function () {
  var l = this.lists;
  return VW_ODS_HEAD + "<styleSheet " + VW_ODS_MAIN + ">" + (l.format.length ? "<numFmts>" + l.format.map(function (f, i) { return '<numFmt numFmtId="' + (164 + i) + '" formatCode="' + vwXmlEscape(f) + '"/>'; }).join("") + "</numFmts>" : "") + "<fonts>" + l.font.join("") + "</fonts><fills>" + l.fill.join("") + "</fills><borders>" + l.border.join("") +
    '</borders><cellStyleXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs>' + l.xf.join("") + "</cellXfs><dxfs>" + l.dxf.join("") + "</dxfs></styleSheet>";
};

/* ---- Rules ---- */

function vwOdsOrder(a, b) { return a.r0 - b.r0 || a.c0 - b.c0; }

/* What a condition asks, "cell-content()>10" or as LibreOffice has it ">10", as a rule's attributes and formulas */
function vwOdsCondition(text) {
  var said = String(text || "").replace(/^\s*(of|oooc):/, "").trim(), m;
  function f(s) { return "<formula>" + vwXmlEscape(vwOdsFormula(s)) + "</formula>"; }
  /* The parts of a list, at the marks between them that are in no brackets */
  function parts(s) {
    var deep = 0, word = false, out = [""];
    s.split("").forEach(function (c) {
      if (c === '"') word = !word;
      if (!word && /[(\[{]/.test(c)) deep++;
      if (!word && /[)\]}]/.test(c)) deep--;
      if (!word && !deep && (c === "," || c === ";")) out.push(""); else out[out.length - 1] += c;
    });
    return out;
  }
  if ((m = /^(?:is-true-formula|formula-is)\(([^]*)\)$/.exec(said))) return { type: "expression", body: f(m[1]) };
  if ((m = /^(?:cell-content-is-)?(not-)?between\(([^]*)\)$/.exec(said))) return { type: "cellIs", more: ' operator="' + (m[1] ? "notBetween" : "between") + '"', body: parts(m[2]).slice(0, 2).map(f).join("") };
  if ((m = /^(?:cell-content\(\)\s*)?(<=|>=|!=|<>|<|>|=)([^]*)$/.exec(said))) {
    return { type: "cellIs", more: ' operator="' + { "<": "lessThan", ">": "greaterThan", "<=": "lessThanOrEqual", ">=": "greaterThanOrEqual", "=": "equal", "!=": "notEqual", "<>": "notEqual" }[m[1]] + '"', body: f(m[2]) };
  }
  if ((m = /^(top|bottom)-(elements|percent)\(([\d.]+)\)$/.exec(said))) return { type: "top10", more: ' rank="' + m[3] + '"' + (m[1] === "bottom" ? ' bottom="1"' : "") + (m[2] === "percent" ? ' percent="1"' : ""), body: "" };
  if ((m = /^(above|below)(-equal)?-average$/.exec(said))) return { type: "aboveAverage", more: (m[1] === "below" ? ' aboveAverage="0"' : "") + (m[2] ? ' equalAverage="1"' : ""), body: "" };
  if ((m = /^(begins-with|ends-with|contains-text|not-contains-text)\(\s*"?([^]*?)"?\s*\)$/.exec(said))) {
    return { type: { "begins-with": "beginsWith", "ends-with": "endsWith", "contains-text": "containsText", "not-contains-text": "notContainsText" }[m[1]], more: ' text="' + vwXmlEscape(m[2]) + '"', body: "" };
  }
  var plain = { duplicate: "duplicateValues", unique: "uniqueValues", "is-error": "containsErrors", "is-no-error": "notContainsErrors" }[said];
  return plain ? { type: plain, body: "" } : null;
}

/* The rules LibreOffice keeps beside a sheet's cells, its scales, bars and icons with them */
function vwOdsNewRules(box, looks) {
  var out = "", order = 0;
  vwOdfKids(box, "calcext:conditional-format").forEach(function (cf) {
    var where = (vwOdfAttr(cf, "calcext:target-range-address") || "").trim().split(/\s+(?=(?:[^']*'[^']*')*[^']*$)/).map(function (r) { return vwOdsPlace(r).replace(/^.*!/, ""); }).filter(function (r) { return r && r !== "#REF"; }).join(" "), rules = "";
    function limit(e) {
      var type = { minimum: "min", maximum: "max", "auto-minimum": "min", "auto-maximum": "max", percent: "percent", percentile: "percentile", formula: "formula" }[vwOdfAttr(e, "calcext:type")] || "num", v = vwOdfAttr(e, "calcext:value");
      return '<cfvo type="' + type + '"' + (type === "min" || type === "max" ? "" : ' val="' + vwXmlEscape(type === "formula" ? vwOdsFormula(v || "") : v || "0") + '"') + "/>";
    }
    function ink(hex) { return '<color rgb="FF' + (vwOdfHex(hex) || "638EC6") + '"/>'; }
    vwOdfKids(cf).forEach(function (rule) {
      var kind = vwOdfName(rule), entries = vwOdfKids(rule), said, head = 'priority="' + ++order + '"';
      if (kind === "calcext:condition") {
        said = vwOdsCondition(vwOdfAttr(rule, "calcext:value"));
        if (said) rules += '<cfRule type="' + said.type + '" dxfId="' + looks.rule(vwOdfAttr(rule, "calcext:apply-style-name")) + '" ' + head + ' stopIfTrue="1"' + (said.more || "") + ">" + said.body + "</cfRule>";
      } else if (kind === "calcext:date-is") {
        said = { today: "today", yesterday: "yesterday", tomorrow: "tomorrow", "last-7-days": "last7Days", "this-week": "thisWeek", "last-week": "lastWeek", "next-week": "nextWeek", "this-month": "thisMonth", "last-month": "lastMonth", "next-month": "nextMonth" }[vwOdfAttr(rule, "calcext:date")];
        if (said) rules += '<cfRule type="timePeriod" timePeriod="' + said + '" dxfId="' + looks.rule(vwOdfAttr(rule, "calcext:style")) + '" ' + head + "/>";
      } else if (kind === "calcext:color-scale") {
        rules += '<cfRule type="colorScale" ' + head + "><colorScale>" + entries.map(limit).join("") + entries.map(function (e) { return ink(vwOdfAttr(e, "calcext:color")); }).join("") + "</colorScale></cfRule>";
      } else if (kind === "calcext:data-bar") {
        rules += '<cfRule type="dataBar" ' + head + "><dataBar>" + entries.slice(0, 2).map(limit).join("") + ink(vwOdfAttr(rule, "calcext:positive-color")) + "</dataBar></cfRule>";
      } else if (kind === "calcext:icon-set") {
        rules += '<cfRule type="iconSet" ' + head + '><iconSet iconSet="' + vwXmlEscape(vwOdfAttr(rule, "calcext:icon-set-type") || "3TrafficLights1") + '"' + (vwOdfAttr(rule, "calcext:show-value") === "false" ? ' showValue="0"' : "") + ">" + entries.map(limit).join("") + "</iconSet></cfRule>";
      }
    });
    if (where && rules) out += '<conditionalFormatting sqref="' + where + '">' + rules + "</conditionalFormatting>";
  });
  return out;
}

/* ---- Values ---- */

/* A date as the number of its day, from the way ISO has it, or null */
function vwOdsDay(text) {
  var m = /^(-?\d{4,})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?/.exec(text || "");
  if (!m) return null;
  var day = Date.UTC(+m[1], m[2] - 1, +m[3]) / 864e5 + 25569;
  // Excel takes 1900 for a leap year
  if (day < 61) day--;
  return day + ((+m[4] || 0) * 3600 + (+m[5] || 0) * 60 + (+m[6] || 0)) / 86400;
}

function vwOdsTime(text) {
  var m = /^(-)?P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$/.exec(text || "");
  return m ? (m[1] ? -1 : 1) * ((+m[2] || 0) + ((+m[3] || 0) * 3600 + (+m[4] || 0) * 60 + (+m[5] || 0)) / 86400) : null;
}

var VW_ODS_ERRORS = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)$/;

/* ---- The file ---- */

function VwOdsBook(read) {
  var self = this;
  this.read = read;
  this.files = {};
  this.types = "";
  this.strings = [];
  this.string = {};
  this.media = {};
  this.counts = { chart: 0, media: 0, drawing: 0, comments: 0 };
  this.cells = VW_ODS_CELLS;
  this.xml = function (path) { var b = read(path); return b ? new TextDecoder().decode(b) : null; };
}

/* The relationships of a part, as they are found */
function vwOdsRels(book, path) {
  var list = [], known = {};
  return {
    add: function (kind, target, outside) {
      var key = kind + " " + target;
      if (!known[key]) {
        known[key] = "rId" + (list.length + 1);
        list.push('<Relationship Id="' + known[key] + '" Type="' + VW_ODS_REL + kind + '" Target="' + vwXmlEscape(target) + '"' + (outside ? ' TargetMode="External"' : "") + "/>");
      }
      return known[key];
    },
    done: function () {
      if (list.length) book.files[path.replace(/([^\/]*)$/, "_rels/$1.rels")] = VW_ODS_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + list.join("") + "</Relationships>";
    }
  };
}

VwOdsBook.prototype.part = function (path, type, xml) {
  this.files[path] = xml;
  this.types += '<Override PartName="/' + path + '" ContentType="application/vnd.openxmlformats-officedocument.' + type + '+xml"/>';
};

/* A cell's text as one of the workbook's strings. Its runs are kept where they differ. */
VwOdsBook.prototype.text = function (paras) {
  var styles = this.styles, runs = [], rich = false;
  paras.forEach(function (p, i) {
    if (i) runs.push([null, "\n"]);
    var space = true;
    (function walk(el, look) {
      for (var c = el.firstChild; c; c = c.nextSibling) {
        var n = c.nodeType === 1 ? vwOdfName(c) : "";
        if (c.nodeType === 3 || c.nodeType === 4) {
          var t = c.nodeValue.replace(/[ \t\r\n]+/g, " ");
          if (space && t.charAt(0) === " ") t = t.slice(1);
          if (!t) continue;
          space = t.charAt(t.length - 1) === " ";
          runs.push([look, t]);
        } else if (n === "text:s") { runs.push([look, new Array(Math.min(vwOdfCount(c, "text:c", 1), 1000) + 1).join(" ")]); space = false; }
        else if (n === "text:tab") { runs.push([look, "\t"]); space = false; }
        else if (n === "text:line-break") { runs.push([look, "\n"]); space = false; }
        else if (n === "text:span") {
          var own = vwOdsFont(styles, vwOdfOver({ text: {} }, { text: styles.chain("content", "text", vwOdfAttr(c, "text:style-name")).reduce(function (all, s) { return vwOdfOver(all, styles.read(s)); }, {}).text || {} }).text, "rFont");
          if (own) rich = true;
          walk(c, own || look);
        } else if (n && !/^(office:annotation|draw:)/.test(n)) walk(c, look);
      }
    })(p, null);
  });
  var words = runs.map(function (r) { return r[1]; }).join(""), xml = rich ? runs.map(function (r) { return "<r>" + (r[0] ? "<rPr>" + r[0] + "</rPr>" : "") + '<t xml:space="preserve">' + vwXmlEscape(r[1]) + "</t></r>"; }).join("") : '<t xml:space="preserve">' + vwXmlEscape(words) + "</t>";
  if (!words) return null;
  if (this.string[xml] === undefined) this.string[xml] = this.strings.push("<si>" + xml + "</si>") - 1;
  return { n: this.string[xml], words: words };
};

/* A shape's words, as a drawing has them */
VwOdsBook.prototype.words = function (node, look, bent) {
  var styles = this.styles, kids = vwOdfKids(node), out = "", said = false;
  function props(t) {
    var hex = vwOdfHex(t["fo:color"]), size = vwOdfPt(t["fo:font-size"]), font = styles.font(t), under = t["style:text-underline-style"], up = (t["style:text-position"] || "").trim().split(/\s+/)[0], by = up === "super" ? 0.3 : up === "sub" ? -0.25 : vwOdfShare(up);
    return (size ? ' sz="' + Math.round(size * 100) + '"' : "") + (/bold|[6-9]00/.test(t["fo:font-weight"] || "") ? ' b="1"' : "") + (/italic|oblique/.test(t["fo:font-style"] || "") ? ' i="1"' : "") + (under && under !== "none" ? ' u="sng"' : "") + (t["style:text-line-through-style"] && t["style:text-line-through-style"] !== "none" ? ' strike="sngStrike"' : "") + (by ? ' baseline="' + Math.round(by * 1e5) + '"' : "") + ">" +
      (bent ? bent.line + bent.paint : hex ? vwOdfInk(hex) : "") + (font ? '<a:latin typeface="' + vwXmlEscape(font) + '"/>' : "");
  }
  function para(p, bullet) {
    var s = styles.get("content", "paragraph", vwOdfAttr(p, "text:style-name")), set = vwOdfOver({ para: look.para || {}, text: look.text || {} }, { para: s.para || {}, text: s.text || {} }), base = set.text, runs = "", share = vwOdfShare(set.para["fo:line-height"]), v;
    (function walk(el, t) {
      for (var c = el.firstChild; c; c = c.nextSibling) {
        var n = c.nodeType === 1 ? vwOdfName(c) : "", words = c.nodeType === 3 ? c.nodeValue.replace(/[ \t\r\n]+/g, " ") : n === "text:s" ? new Array(Math.min(vwOdfCount(c, "text:c", 1), 1000) + 1).join(" ") : n === "text:tab" ? "\t" : "";
        if (words) { said = true; runs += "<a:r><a:rPr" + props(t) + "</a:rPr><a:t>" + vwXmlEscape(words) + "</a:t></a:r>"; }
        else if (n === "text:line-break") runs += "<a:br/>";
        else if (n === "text:span") walk(c, vwOdfOver({ text: t }, { text: styles.chain("content", "text", vwOdfAttr(c, "text:style-name")).reduce(function (all, one) { return vwOdfOver(all, styles.read(one)); }, {}).text || {} }).text);
        else if (n) walk(c, t);
      }
    })(p, base);
    var align = { center: "ctr", end: "r", right: "r", justify: "just" }[set.para["fo:text-align"]] || "l";
    out += '<a:p><a:pPr algn="' + align + '"' + ((v = vwOdfPt(set.para["fo:margin-left"])) ? ' marL="' + vwOdfEmu(v) + '"' : "") + ((v = vwOdfPt(set.para["fo:text-indent"])) ? ' indent="' + vwOdfEmu(v) + '"' : "") + ">" + (share && share !== 1 ? '<a:lnSpc><a:spcPct val="' + Math.round(share * 1e5) + '"/></a:lnSpc>' : "") +
      ((v = vwOdfPt(set.para["fo:margin-top"])) ? '<a:spcBef><a:spcPts val="' + Math.round(v * 100) + '"/></a:spcBef>' : "") + ((v = vwOdfPt(set.para["fo:margin-bottom"])) ? '<a:spcAft><a:spcPts val="' + Math.round(v * 100) + '"/></a:spcAft>' : "") + (bullet ? '<a:buChar char="' + vwXmlEscape(bullet) + '"/>' : "") + "</a:pPr>" + runs + "<a:endParaRPr" + props(base) + "</a:endParaRPr></a:p>";
  }
  (function each(list, bullet) {
    list.forEach(function (k) {
      var n = vwOdfName(k);
      if (n === "text:p" || n === "text:h") para(k, bullet);
      else if (n === "text:list") {
        var style = styles.lists[vwOdfAttr(k, "text:style-name")];
        each(vwOdfKids(k), style && style.firstElementChild && vwOdfAttr(style.firstElementChild, "text:bullet-char") || bullet);
      } else if (n === "text:list-item" || n === "text:list-header") each(vwOdfKids(k), bullet);
    });
  })(kids, null);
  return said ? out : "";
};

/* The sheet [table], the [i]th, written as an .xlsx has one */
VwOdsBook.prototype.sheet = function (table, i, view) {
  var book = this, styles = this.styles, looks = this.looks, digit = this.digit, path = "xl/worksheets/sheet" + (i + 1) + ".xml", rels = vwOdsRels(this, path), look = styles.get("content", "table", vwOdfAttr(table, "table:style-name")).table || {};
  var cols = [], defaults = [], rows = [], merges = [], joined = [], links = "", notes = "", art = [], ruled = {}, lastRow = -1, r = 0, plain = null;

  (function columns(el, hidden) {
    vwOdfKids(el).forEach(function (c) {
      var n = vwOdfName(c);
      if (n === "table:table-column") {
        var many = Math.min(vwOdfCount(c, "table:number-columns-repeated", 1), VW_ODS_COLS - defaults.length), set = styles.get("content", "table-column", vwOdfAttr(c, "table:style-name")).column || {}, w = vwOdfPt(set["style:column-width"]), base = vwOdfAttr(c, "table:default-cell-style-name"), s = base ? looks.cell(base) : 0;
        var seen = vwOdfAttr(c, "table:visibility"), px = w === null ? null : w * 96 / 72;
        if (many <= 0) return;
        cols.push('<col min="' + (defaults.length + 1) + '" max="' + (defaults.length + many) + '"' + (px === null ? "" : ' width="' + Math.round(px / digit * 1e4) / 1e4 + '" customWidth="1"') + (s ? ' style="' + s + '"' : "") + (hidden || seen && seen !== "visible" ? ' hidden="1"' : "") + "/>");
        if (defaults.length + many >= 256 && many > 100 && px) plain = px / digit;
        for (; many > 0; many--) defaults.push(base || null);
      } else if (/^table:table-(columns|header-columns|column-group)$/.test(n)) columns(c, hidden || vwOdfAttr(c, "table:display") === "false");
    });
  })(table, false);

  function draw(node, c, at) {
    var p = vwOdfName(node) === "draw:g" ? vwOdfAround(node) : vwOdfPlace(node), xml;
    if (!p || /^draw:(control|glue-point)$/.test(vwOdfName(node))) return;
    xml = book.shapes.shape(node, "content", null, false);
    if (!xml) return;
    // One on its side is bounded as it looks there
    var side = ((Math.round(p.turn || 0) % 180) + 180) % 180, w = p.w, h = p.h, x = p.x, y = p.y;
    if (side >= 45 && side < 135) { x += (w - h) / 2; y += (h - w) / 2; w = p.h; h = p.w; }
    var size = '<xdr:ext cx="' + vwOdfEmu(w) + '" cy="' + vwOdfEmu(h) + '"/>', order = vwOdfCount(node, "draw:z-index", art.length);
    art.push([order, c === null ? '<xdr:absoluteAnchor><xdr:pos x="' + vwOdfEmu(x) + '" y="' + vwOdfEmu(y) + '"/>' + size + xml + "<xdr:clientData/></xdr:absoluteAnchor>" :
      "<xdr:oneCellAnchor><xdr:from><xdr:col>" + c + "</xdr:col><xdr:colOff>" + vwOdfEmu(x) + "</xdr:colOff><xdr:row>" + at + "</xdr:row><xdr:rowOff>" + vwOdfEmu(y) + "</xdr:rowOff></xdr:from>" + size + xml + "<xdr:clientData/></xdr:oneCellAnchor>"]);
  }

  function row(el, hidden) {
    var many = Math.min(vwOdfCount(el, "table:number-rows-repeated", 1), VW_ODS_ROWS - r), set = styles.get("content", "table-row", vwOdfAttr(el, "table:style-name")).row || {}, tall = vwOdfPt(set["style:row-height"]), seen = vwOdfAttr(el, "table:visibility"), base = vwOdfAttr(el, "table:default-cell-style-name");
    var c = 0, cells = [], full = false, art1 = [];
    if (many <= 0) return;
    vwOdfKids(el).forEach(function (cell) {
      var name = vwOdfName(cell), again = Math.min(vwOdfCount(cell, "table:number-columns-repeated", 1), VW_ODS_COLS - c);
      if (!/^table:(covered-)?table-cell$/.test(name) || again <= 0) return;
      var own = vwOdfAttr(cell, "table:style-name"), type = vwOdfAttr(cell, "office:value-type") || vwOdfAttr(cell, "calcext:value-type"), formula = vwOdfAttr(cell, "table:formula"), body = "", t = "", paras = vwOdfKids(cell, "text:p"), covered = name === "table:covered-table-cell";
      // Cells joined to one that says nothing of theirs have its lines round them
      if (!own && covered) joined.forEach(function (m) { if (r <= m.r1 && c >= m.c0 && c <= m.c1) own = m.own; });
      own = own || base;
      var v = null, words = paras.length ? book.text(paras) : null;
      if (words && VW_ODS_ERRORS.test(words.words) && (formula || vwOdfAttr(cell, "calcext:value-type") === "error")) { v = words.words; t = ' t="e"'; }
      else if (type === "float" || type === "currency" || type === "percentage") v = vwOdfAttr(cell, "office:value");
      else if (type === "date") v = vwOdsDay(vwOdfAttr(cell, "office:date-value"));
      else if (type === "time") v = vwOdsTime(vwOdfAttr(cell, "office:time-value"));
      else if (type === "boolean") { v = vwOdfAttr(cell, "office:boolean-value") === "true" ? 1 : 0; t = ' t="b"'; }
      if (v === null && words) {
        if (formula) { v = vwXmlEscape(words.words); t = ' t="str"'; } else { v = words.n; t = ' t="s"'; }
      } else if (v === null && vwOdfAttr(cell, "office:string-value")) { v = vwXmlEscape(vwOdfAttr(cell, "office:string-value")); t = ' t="str"'; }
      if (formula) {
        var spread = vwOdfCount(cell, "table:number-matrix-columns-spanned", 0), f = vwOdsFormula(formula);
        body += "<f" + (spread ? ' t="array" ref="' + vwOdsRef(r, r + vwOdfCount(cell, "table:number-matrix-rows-spanned", 1) - 1, c, c + spread - 1) + '"' : "") + ">" + vwXmlEscape(f) + "</f>";
      }
      if (v !== null) body += "<v>" + v + "</v>";
      if (body) full = true;
      var mapped = own && vwOdfKid(styles.own.content["table-cell/" + own], "style:map");
      if (mapped) (ruled[own] = ruled[own] || []).push({ r0: r, r1: r + many - 1, c0: c, c1: c + again - 1 });
      var wide = vwOdfCount(cell, "table:number-columns-spanned", 1), down = vwOdfCount(cell, "table:number-rows-spanned", 1);
      if (!covered && (wide > 1 || down > 1)) {
        joined = joined.filter(function (m) { return m.r1 >= r; });
        joined.push({ r1: r + down - 1, c0: c, c1: c + wide - 1, own: own });
      }
      if (!covered && (wide > 1 || down > 1)) merges.push('<mergeCell ref="' + vwOdsRef(r, r + down - 1, c, c + wide - 1) + '"/>');
      vwOdfKids(cell).forEach(function (kid) {
        var n = vwOdfName(kid);
        if (/^draw:/.test(n)) draw(kid, c, r);
        else if (n === "office:annotation") {
          var said = vwOdfKids(kid, "text:p").map(vwOdfWords).join("\n");
          if (said) notes += '<comment ref="' + vwOdsRef(r, r, c, c) + '" authorId="0"><text><t xml:space="preserve">' + vwXmlEscape(said) + "</t></text></comment>";
        }
      });
      paras.forEach(function (p) {
        vwOdfAll(p, "draw:frame").concat(vwOdfAll(p, "draw:custom-shape")).forEach(function (d) { if (vwOdfName(d.parentNode) === "text:p" && d.parentNode === p) draw(d, c, r); });
        var a = vwOdfAll(p, "text:a")[0], to = a && vwOdfAttr(a, "xlink:href");
        if (!to) return;
        if (to.charAt(0) === "#") links += '<hyperlink ref="' + vwOdsRef(r, r, c, c) + '" location="' + vwXmlEscape(vwOdsPlace(to.slice(1))) + '"/>';
        else if (/^(https?|mailto|tel|ftp):/i.test(to)) links += '<hyperlink ref="' + vwOdsRef(r, r, c, c) + '" r:id="' + rels.add("hyperlink", to, true) + '"/>';
      });
      if (body || own) cells.push({ c: c, n: again, body: body, t: t, s: own ? looks.cell(own) : defaults[c] ? looks.cell(defaults[c]) : 0, own: own });
      c += again;
    });
    // A style that runs on to the end of the sheet is the row's own
    var last = cells[cells.length - 1], all = null;
    if (last && !last.body && last.n > 500) { cells.pop(); if (last.s) all = last.s; }
    var hide = hidden || seen && seen !== "visible", head = (tall !== null ? ' ht="' + Math.round(tall * 100) / 100 + '"' + (set["style:use-optimal-row-height"] === "true" ? "" : ' customHeight="1"') : "") + (all !== null ? ' s="' + all + '" customFormat="1"' : "") + (hide ? ' hidden="1"' : "");
    if (full) lastRow = r;
    // Empty rows to the foot of the sheet say how tall the rest of it is, and are not there
    if (!full && many > 1000 && !hide) {
      if (tall !== null && many > 20000) book.rowTall = tall;
      if (cells.length || all) for (var k = 0; k < 200; k++) rows.push(write(r + k, true));
      r += many;
      return;
    }
    function write(at) {
      var out = "";
      cells.forEach(function (cell) {
        for (var j = 0; j < cell.n && book.cells > 0; j++, book.cells--) out += '<c r="' + vwOdsColumn(cell.c + j) + (at + 1) + '"' + (cell.s ? ' s="' + cell.s + '"' : "") + (cell.body ? cell.t + ">" + cell.body + "</c>" : "/>");
      });
      return '<row r="' + (at + 1) + '"' + head + ">" + out + "</row>";
    }
    if (cells.length || head) for (var a = 0; a < many && book.cells > 0; a++) rows.push(write(r + a));
    r += many;
  }
  book.rowTall = null;
  (function body(el, hidden) {
    vwOdfKids(el).forEach(function (one) {
      var n = vwOdfName(one);
      if (n === "table:table-row") row(one, hidden);
      else if (/^table:table-(rows|header-rows|row-group)$/.test(n)) body(one, hidden || vwOdfAttr(one, "table:display") === "false");
      else if (n === "table:shapes") vwOdfKids(one).forEach(function (d) { draw(d, null, 0); });
    });
  })(table, false);

  // The rules in the styles of cells, for all the cells that have each
  var newer = vwOdfKid(table, "calcext:conditional-formats"), rules = newer ? vwOdsNewRules(newer, looks) : "", order = 0;
  if (!newer) Object.keys(ruled).forEach(function (name) {
    var ranges = vwOdsRanges(ruled[name]), out = "";
    vwOdfKids(styles.own.content["table-cell/" + name], "style:map").forEach(function (m) {
      var said = vwOdsCondition(vwOdfAttr(m, "style:condition")), base = /\.?\$?([A-Z]+)\$?(\d+)$/.exec(vwOdfAttr(m, "style:base-cell-address") || "");
      // Its formulas are for the cell it names, which the ranges must begin at
      if (base) {
        var c0 = vwColumnOf(base[1]), r0 = +base[2] - 1;
        ranges.sort(function (a, b) { return (b.c0 === c0 && b.r0 === r0) - (a.c0 === c0 && a.r0 === r0) || vwOdsOrder(a, b); });
      }
      if (said) out += '<cfRule type="' + said.type + '" dxfId="' + looks.rule(vwOdfAttr(m, "style:apply-style-name")) + '" priority="' + ++order + '" stopIfTrue="1"' + (said.more || "") + ">" + said.body + "</cfRule>";
    });
    if (out) rules += '<conditionalFormatting sqref="' + ranges.map(function (g) { return vwOdsRef(g.r0, g.r1, g.c0, g.c1); }).join(" ") + '">' + out + "</conditionalFormatting>";
  });

  var drawing = "", older = "";
  if (art.length) {
    var name = "drawing" + ++this.counts.drawing + ".xml";
    art.sort(function (a, b) { return a[0] - b[0]; });
    this.part("xl/drawings/" + name, "drawing", VW_ODS_HEAD + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + art.map(function (x) { return x[1]; }).join("") + "</xdr:wsDr>");
    this.drawn.done("xl/drawings/" + name);
    drawing = '<drawing r:id="' + rels.add("drawing", "../drawings/" + name) + '"/>';
  }
  if (notes) {
    var said = "comments" + ++this.counts.comments + ".xml";
    this.part("xl/" + said, "spreadsheetml.comments", VW_ODS_HEAD + "<comments " + VW_ODS_MAIN + "><authors><author></author></authors><commentList>" + notes + "</commentList></comments>");
    rels.add("comments", "../" + said);
  }
  var pane = "", across = view.HorizontalSplitMode === "2" ? +view.HorizontalSplitPosition || 0 : 0, down = view.VerticalSplitMode === "2" ? +view.VerticalSplitPosition || 0 : 0;
  if (across || down) pane = '<pane xSplit="' + across + '" ySplit="' + down + '" state="frozen"/>';
  var tab = vwOdfHex(look["tableooo:tab-color"]) || vwOdfHex(look["table:tab-color"]) || vwOdfHex(look["?:tab-color"]);
  rels.done();
  return this.part(path, "spreadsheetml.worksheet", VW_ODS_HEAD + "<worksheet " + VW_ODS_MAIN + ">" + (tab ? '<sheetPr><tabColor rgb="FF' + tab + '"/></sheetPr>' : "") + '<sheetViews><sheetView workbookViewId="0"' + (view.ShowGrid === "false" ? ' showGridLines="0"' : "") + (view.ShowZeroValues === "false" ? ' showZeros="0"' : "") + (view.HasColumnRowHeaders === "false" ? ' showRowColHeaders="0"' : "") +
    (/^rl/.test(look["style:writing-mode"] || "") ? ' rightToLeft="1"' : "") + ">" + pane + '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="' + (this.rowTall || 15) + '"' + (plain ? ' defaultColWidth="' + Math.round(plain * 1e4) / 1e4 + '"' : "") + "/>" + (cols.length ? "<cols>" + cols.join("") + "</cols>" : "") + "<sheetData>" + rows.join("") + "</sheetData>" +
    (merges.length ? "<mergeCells>" + merges.join("") + "</mergeCells>" : "") + rules + (links ? "<hyperlinks>" + links + "</hyperlinks>" : "") + drawing + "</worksheet>");
};

var vwOdsLetters = [];
function vwOdsColumn(c) {
  return vwOdsLetters[c] || (vwOdsLetters[c] = XLSX.utils.encode_col(c));
}

function vwOdsRef(r0, r1, c0, c1) {
  var first = vwOdsColumn(c0) + (r0 + 1);
  return r0 === r1 && c0 === c1 ? first : first + ":" + vwOdsColumn(c1) + (r1 + 1);
}

/* Cells row by row put together where they stand one under another */
function vwOdsRanges(list) {
  var out = [], open = {};
  list.forEach(function (g) {
    var key = g.c0 + ":" + g.c1, had = open[key];
    if (had && had.r1 === g.r0 - 1) had.r1 = g.r1;
    else out.push(open[key] = { r0: g.r0, r1: g.r1, c0: g.c0, c1: g.c1 });
  });
  return out.sort(vwOdsOrder);
}

/* What the file says of how it was last looked at: { active, sheets: by name } */
function vwOdsViews(xml) {
  var out = { active: null, sheets: {} };
  if (!xml) return out;
  var doc = vwOdfParse(xml, "settings");
  vwOdfAll(doc, "config:config-item").forEach(function (item) {
    var name = vwOdfAttr(item, "config:name"), up = item.parentNode, box = up && up.parentNode;
    if (name === "ActiveTable" && !out.active) out.active = item.textContent;
    if (box && vwOdfAttr(box, "config:name") === "Tables") {
      var sheet = vwOdfAttr(up, "config:name");
      (out.sheets[sheet] = out.sheets[sheet] || {})[name] = item.textContent;
    } else if (/^(ShowGrid|ShowZeroValues|HasColumnRowHeaders)$/.test(name)) out[name] = item.textContent;
  });
  return out;
}

/* How large the zip [bytes] says its content.xml is, without opening it, or 0 */
function vwOdsLarge(bytes) {
  var view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), end = bytes.length - 22, at, n;
  while (end >= 0 && end > bytes.length - 65600 && view.getUint32(end, true) !== 0x06054B50) end--;
  if (end < 0 || view.getUint32(end, true) !== 0x06054B50) return 0;
  at = view.getUint32(end + 16, true);
  while (at + 46 <= bytes.length && view.getUint32(at, true) === 0x02014B50) {
    n = view.getUint16(at + 28, true);
    if (n === 11 && String.fromCharCode.apply(null, bytes.subarray(at + 46, at + 57)) === "content.xml") return view.getUint32(at + 24, true);
    at += 46 + n + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
  }
  return 0;
}

/* The bytes of an .xlsx of the .ods in [bytes], or null for one too large to read so */
function vwOdsAsXlsx(bytes) {
  if (bytes[0] === 0x50 && vwOdsLarge(bytes) > VW_ODS_MOST) return null;
  var zipped = bytes[0] === 0x50, zip = zipped ? XLSX.CFB.read(bytes, { type: "array" }) : null, paths = {};
  if (zip) zip.FullPaths.forEach(function (p, i) { paths[p.replace(/^Root Entry\//, "").toLowerCase()] = zip.FileIndex[i]; });
  function read(path) {
    if (!zipped) return /^(content|styles)\.xml$/.test(path) ? bytes : null;
    var file = paths[path.toLowerCase()];
    return file && file.content && file.content.length ? file.content instanceof Uint8Array ? file.content : new Uint8Array(file.content) : null;
  }
  var book = new VwOdsBook(read), manifest = book.xml("META-INF/manifest.xml") || "";
  if (/<manifest:encryption-data[\s>]/.test(manifest)) throw new Error("This workbook is protected by a password, and this viewer cannot open password-protected OpenDocument files.");
  var raw = read("content.xml");
  if (!raw) throw new Error("This file has no workbook inside it.");
  if (raw.length > VW_ODS_MOST) return null;
  var content = vwOdfParse(book.xml("content.xml"), "workbook"), named = book.xml("styles.xml"), sheetBox = vwOdfAll(content, "office:spreadsheet")[0];
  if (!sheetBox) throw new Error("This is not an OpenDocument spreadsheet.");
  book.styles = new VwOdfStyles(content, named ? vwOdfParse(named, "styles") : null);
  book.looks = new VwOdsLooks(book.styles);
  book.office = /<meta:generator>[^<]*Microsoft/.test(book.xml("meta.xml") || "");
  var base = book.styles.get("content", "table-cell", "Default").text || {}, normal = vwNormal(book.styles.font(base) || "Calibri", vwOdfPt(base["fo:font-size"]) || 11);
  book.digit = normal.digit;

  /* The parts of the drawing being written, whose relationships are not known until it is named */
  function drawn() {
    var rels = vwOdsRels(book, "xl/drawings/new");
    book.drawn = { rels: rels, done: function (path) {
      rels.done();
      var was = "xl/drawings/_rels/new.rels";
      if (book.files[was]) { book.files[path.replace(/([^\/]*)$/, "_rels/$1.rels")] = book.files[was]; delete book.files[was]; }
      drawn();
    } };
  }
  drawn();
  function pictureOf(image) {
    var path = (vwOdfAttr(image, "xlink:href") || "").replace(/^\.\//, ""), held = vwOdfKid(image, "office:binary-data"), b = null;
    if (held) {
      try {
        var text = atob(held.textContent.replace(/\s+/g, ""));
        b = new Uint8Array(text.length);
        for (var i = 0; i < text.length; i++) b[i] = text.charCodeAt(i);
        path = "held" + (held.vwKey = held.vwKey || ++book.counts.media);
      } catch (e) {
        return null;
      }
    } else if (path) b = read(path);
    return b ? { path: path, b: b, kind: vwOdfPictureKind(b, path) } : null;
  }
  book.shapes = new VwOdfShapes({
    sheet: true, styles: book.styles,
    picture: function (image) {
      var p = pictureOf(image);
      if (!p || !p.kind) return null;
      if (!book.media[p.path]) {
        book.media[p.path] = "image" + ++book.counts.media + "." + p.kind;
        book.files["xl/media/" + book.media[p.path]] = p.b;
      }
      return book.drawn.rels.add("image", "../media/" + book.media[p.path]);
    },
    bytes: function (image) { return (pictureOf(image) || {}).b; },
    text: function (node, look, bent) { return book.words(node, look, bent); },
    chart: function (object) {
      var path = (vwOdfAttr(object, "xlink:href") || "").replace(/^\.\//, "").replace(/\/?$/, "/"), xml = book.xml(path + "content.xml"), looks = book.xml(path + "styles.xml");
      if (!xml || !/<chart:chart[\s>]/.test(xml)) return null;
      try {
        var made = vwOdfChart(vwOdfParse(xml, "chart"), looks ? vwOdfParse(looks, "chart") : null, vwOdfDataCode, book.office);
        if (!made) return null;
        var name = "chart" + ++book.counts.chart + ".xml";
        book.part("xl/charts/" + name, "drawingml.chart", made);
        return book.drawn.rels.add("chart", "../charts/" + name);
      } catch (e) {
        console.warn("ods: chart", e);
        return null;
      }
    }
  });

  var views = vwOdsViews(book.xml("settings.xml")), rels = vwOdsRels(book, "xl/workbook.xml"), sheets = "", active = 0, names = "", tables = vwOdfKids(sheetBox, "table:table");
  tables.forEach(function (table, i) {
    var name = vwOdfAttr(table, "table:name") || "Sheet" + (i + 1), view = views.sheets[name] || {}, look = book.styles.get("content", "table", vwOdfAttr(table, "table:style-name")).table || {};
    ["ShowGrid", "ShowZeroValues", "HasColumnRowHeaders"].forEach(function (k) { if (view[k] === undefined && views[k] !== undefined) view[k] = views[k]; });
    if (name === views.active) active = i;
    book.sheet(table, i, view);
    sheets += '<sheet name="' + vwXmlEscape(name) + '" sheetId="' + (i + 1) + '"' + (look["table:display"] === "false" ? ' state="hidden"' : "") + ' r:id="' + rels.add("worksheet", "worksheets/sheet" + (i + 1) + ".xml") + '"/>';
    each(vwOdfKid(table, "table:named-expressions"), i);
  });
  function each(box, home) {
    vwOdfKids(box).forEach(function (n) {
      var name = vwOdfAttr(n, "table:name"), at = vwOdfAttr(n, "table:cell-range-address"), says = at ? vwOdfRange(at) : vwOdsFormula(vwOdfAttr(n, "table:expression") || "");
      if (name && says) names += '<definedName name="' + vwXmlEscape(name) + '"' + (home === null ? "" : ' localSheetId="' + home + '"') + ">" + vwXmlEscape(says) + "</definedName>";
    });
  }
  each(vwOdfKid(sheetBox, "table:named-expressions"), null);
  rels.add("styles", "styles.xml");
  if (book.strings.length) {
    rels.add("sharedStrings", "sharedStrings.xml");
    book.part("xl/sharedStrings.xml", "spreadsheetml.sharedStrings", VW_ODS_HEAD + "<sst " + VW_ODS_MAIN + ">" + book.strings.join("") + "</sst>");
  }
  book.part("xl/styles.xml", "spreadsheetml.styles", book.looks.xml());
  book.part("xl/workbook.xml", "spreadsheetml.sheet.main", VW_ODS_HEAD + "<workbook " + VW_ODS_MAIN + '><bookViews><workbookView activeTab="' + active + '"/></bookViews><sheets>' + sheets + "</sheets>" + (names ? "<definedNames>" + names + "</definedNames>" : "") + "</workbook>");
  rels.done();
  var out = XLSX.CFB.utils.cfb_new({ root: "R" });
  function add(path, content) { XLSX.CFB.utils.cfb_add(out, "/" + path, typeof content === "string" ? new TextEncoder().encode(content) : content); }
  add("[Content_Types].xml", VW_ODS_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="svg" ContentType="image/svg+xml"/>' + book.types + "</Types>");
  add("_rels/.rels", VW_ODS_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + VW_ODS_REL + 'officeDocument" Target="xl/workbook.xml"/></Relationships>');
  Object.keys(book.files).forEach(function (path) { add(path, book.files[path]); });
  var made = XLSX.CFB.write(out, { fileType: "zip", type: "array" });
  return made instanceof Uint8Array ? made : new Uint8Array(made);
}
