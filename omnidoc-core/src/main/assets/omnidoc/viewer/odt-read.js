"use strict";

/*
 * OpenDocument text, the .odt that LibreOffice, OpenOffice and Google Docs write, and Word can, read
 * and written again as the parts of a .docx, for docx.html to draw as any other. odf-parts.js has
 * how its styles come down from one another and how its shapes are drawn, and word-parts.js the parts.
 *
 * The styles a person named stay styles there, and what a program put over them, in the numbered
 * ones it makes, is written on each paragraph and run. The document is shown with its changes
 * accepted, as its author last saw it.
 */

/* Repeated rows and cells past this many are left out, since a few bytes can ask for a million */
var VW_ODT_REPEATS = 10000;
var VW_ODT_INDEXES = /^text:(table-of-content|illustration-index|table-index|object-index|user-index|alphabetical-index|bibliography)$/;
var VW_ODT_NUMBERS = { "1": "decimal", a: "lowerLetter", A: "upperLetter", i: "lowerRoman", I: "upperRoman", "一, 二, 三, ...": "chineseCounting", "①, ②, ③, ...": "decimalEnclosedCircle" };
var VW_ODT_LINES = { solid: "single", dotted: "dotted", dashed: "dashed", "double": "double", groove: "threeDEngrave", ridge: "threeDEmboss", inset: "inset", outset: "outset", "dot-dash": "dotDash", "dot-dot-dash": "dotDotDash", "fine-dashed": "dashSmallGap", "double-thin": "double", wave: "wave" };

function vwOdtTwips(pt) {
  return Math.round(pt * 20);
}

/* ---- Runs ---- */

/* Text properties as a run's, in text that is [around] points large where they do not say */
function vwOdtRun(doc, t, around) {
  var out = "", styles = doc.styles, font = styles.font(t), east = styles.font(t, "-asian"), cs = styles.font(t, "-complex"), v;
  function flag(name, tag, is) {
    if (t[name] !== undefined) out += "<w:" + tag + (is(t[name]) ? "/>" : ' w:val="0"/>');
  }
  function heavy(w) { return /bold|[6-9]00/.test(w); }
  function leant(s) { return s !== "normal"; }
  if (font || east || cs) out += "<w:rFonts" + [["ascii", font], ["hAnsi", font], ["eastAsia", east], ["cs", cs]].map(function (f) { return f[1] ? " w:" + f[0] + '="' + vwXmlEscape(f[1]) + '"' : ""; }).join("") + "/>";
  flag("fo:font-weight", "b", heavy);
  flag("style:font-weight-complex", "bCs", heavy);
  flag("fo:font-style", "i", leant);
  flag("style:font-style-complex", "iCs", leant);
  if (t["fo:text-transform"]) out += '<w:caps w:val="' + (t["fo:text-transform"] === "uppercase" ? 1 : 0) + '"/>';
  if (t["fo:font-variant"]) out += '<w:smallCaps w:val="' + (t["fo:font-variant"] === "small-caps" ? 1 : 0) + '"/>';
  var through = t["style:text-line-through-style"], twice = t["style:text-line-through-type"] === "double";
  if (through !== undefined) out += through === "none" ? '<w:strike w:val="0"/><w:dstrike w:val="0"/>' : twice ? "<w:dstrike/>" : "<w:strike/>";
  flag("style:text-outline", "outline", function (s) { return s === "true"; });
  if (t["fo:text-shadow"] !== undefined && t["fo:text-shadow"] !== "none") out += "<w:shadow/>";
  if (t["style:font-relief"] === "embossed") out += "<w:emboss/>";
  if (t["style:font-relief"] === "engraved") out += "<w:imprint/>";
  if (t["text:display"] === "none") out += "<w:vanish/>";
  if (t["style:use-window-font-color"] === "true") out += '<w:color w:val="auto"/>';
  else if (vwOdfHex(t["fo:color"])) out += '<w:color w:val="' + vwOdfHex(t["fo:color"]) + '"/>';
  v = vwOdfPt(t["fo:letter-spacing"]);
  if (v !== null || t["fo:letter-spacing"] === "normal") out += '<w:spacing w:val="' + vwOdtTwips(v || 0) + '"/>';
  v = vwOdfShare(t["style:text-scale"]);
  if (v) out += '<w:w w:val="' + Math.round(v * 100) + '"/>';
  if (t["style:letter-kerning"]) out += '<w:kern w:val="' + (t["style:letter-kerning"] === "true" ? 1 : 0) + '"/>';
  var size = vwOdfPt(t["fo:font-size"]);
  // Raised text is so far up, and so much smaller, in shares of its size
  var up = t["style:text-position"], share = 1;
  if (up) {
    var parts = up.trim().split(/\s+/), by = parts[0] === "super" ? 0.33 : parts[0] === "sub" ? -0.33 : vwOdfShare(parts[0]) || 0;
    share = parts.length > 1 ? vwOdfShare(parts[1]) || 1 : by ? 0.58 : 1;
    if (!by) out += '<w:vertAlign w:val="baseline"/><w:position w:val="0"/>';
    else if (/^su/.test(parts[0]) || Math.abs(share - 0.6) < 0.09) { out += '<w:vertAlign w:val="' + (by > 0 ? "superscript" : "subscript") + '"/>'; share = 1; }
    else out += '<w:position w:val="' + Math.round(by * (size || around || 11) * 2) + '"/>';
  }
  if (size) out += '<w:sz w:val="' + Math.round(size * share * 2) + '"/>';
  if (vwOdfPt(t["style:font-size-complex"])) out += '<w:szCs w:val="' + Math.round(vwOdfPt(t["style:font-size-complex"]) * 2) + '"/>';
  if (vwOdfHex(t["fo:background-color"])) out += '<w:shd w:val="clear" w:color="auto" w:fill="' + vwOdfHex(t["fo:background-color"]) + '"/>';
  var under = t["style:text-underline-style"];
  if (under !== undefined) {
    var thick = /bold|thick/.test(t["style:text-underline-width"] || ""), kind = { solid: thick ? "thick" : "single", dotted: thick ? "dottedHeavy" : "dotted", dash: thick ? "dashedHeavy" : "dash", "long-dash": thick ? "dashLongHeavy" : "dashLong",
      "dot-dash": thick ? "dashDotHeavy" : "dotDash", "dot-dot-dash": thick ? "dashDotDotHeavy" : "dotDotDash", wave: thick ? "wavyHeavy" : "wave" }[under] || "none";
    if (t["style:text-underline-type"] === "double") kind = under === "wave" ? "wavyDouble" : "double";
    else if (kind === "single" && t["style:text-underline-mode"] === "skip-white-space") kind = "words";
    out += '<w:u w:val="' + kind + '"' + (vwOdfHex(t["style:text-underline-color"]) ? ' w:color="' + vwOdfHex(t["style:text-underline-color"]) + '"' : "") + "/>";
  }
  if (t["fo:language"] && t["fo:language"] !== "none") out += '<w:lang w:val="' + vwXmlEscape(t["fo:language"] + (t["fo:country"] && t["fo:country"] !== "none" ? "-" + t["fo:country"] : "")) + '"/>';
  return out;
}

/* ---- Paragraphs ---- */

function vwOdtEdges(set, sides, room) {
  var said = false, out = sides.map(function (side) {
    var text = set["fo:border-" + side], b = vwOdfBorder(text), gap = vwOdfPt(set["fo:padding-" + side]);
    if (text === undefined) return "";
    said = true;
    if (!b) return "<w:" + side + ' w:val="nil"/>';
    return "<w:" + side + ' w:val="' + (VW_ODT_LINES[b.kind] || "single") + '" w:sz="' + Math.max(2, Math.round((b.kind === "double" ? b.pt / 3 : b.pt) * 8)) + '" w:space="' + (room ? Math.min(31, Math.round(gap || 0)) : 0) + '" w:color="' + b.hex + '"/>';
  }).join("");
  return said ? out : "";
}

/*
 * Paragraph properties as a .docx's. [s] is what one style says; [whole] is that with all it has from
 * others, by which an indent is known whole, and tab stops are places from.
 */
function vwOdtPara(doc, s, whole) {
  var p = s.para || {}, out = "", v, all = (whole || s).para || {};
  if (p["fo:keep-with-next"]) out += '<w:keepNext w:val="' + (p["fo:keep-with-next"] === "always" ? 1 : 0) + '"/>';
  if (p["fo:keep-together"]) out += '<w:keepLines w:val="' + (p["fo:keep-together"] === "always" ? 1 : 0) + '"/>';
  if (p["fo:widows"] !== undefined || p["fo:orphans"] !== undefined) out += '<w:widowControl w:val="' + (+p["fo:widows"] || +p["fo:orphans"] ? 1 : 0) + '"/>';
  if (p["style:writing-mode"] && /^(lr|rl)/.test(p["style:writing-mode"])) out += '<w:bidi w:val="' + (/^rl/.test(p["style:writing-mode"]) ? 1 : 0) + '"/>';
  v = { start: "start", left: "left", end: "end", right: "right", center: "center", justify: "both" }[p["fo:text-align"]];
  if (v) out += '<w:jc w:val="' + v + '"/>';
  // Spacing
  var gaps = "", line = p["fo:line-height"], least = vwOdfPt(p["style:line-height-at-least"]);
  v = vwOdfPt(p["fo:margin-top"]);
  if (v !== null) gaps += ' w:before="' + Math.max(0, vwOdtTwips(v)) + '" w:beforeAutospacing="0"';
  v = vwOdfPt(p["fo:margin-bottom"]);
  if (v !== null) gaps += ' w:after="' + Math.max(0, vwOdtTwips(v)) + '" w:afterAutospacing="0"';
  if (vwOdfShare(line) !== null) gaps += ' w:line="' + Math.round(vwOdfShare(line) * 240) + '" w:lineRule="auto"';
  else if (line === "normal") gaps += ' w:line="240" w:lineRule="auto"';
  else if (vwOdfPt(line) !== null) gaps += ' w:line="' + vwOdtTwips(vwOdfPt(line)) + '" w:lineRule="exact"';
  else if (least) gaps += ' w:line="' + vwOdtTwips(least) + '" w:lineRule="atLeast"';
  else if (vwOdfPt(p["style:line-spacing"])) gaps += ' w:line="' + vwOdtTwips(vwOdfPt(p["style:line-spacing"]) + 13.8) + '" w:lineRule="atLeast"';
  if (gaps) out += "<w:spacing" + gaps + "/>";
  // Indents
  var ind = "", first = vwOdfPt(p["fo:text-indent"]);
  v = vwOdfPt(p["fo:margin-left"]);
  if (v !== null) ind += ' w:left="' + vwOdtTwips(v) + '"';
  v = vwOdfPt(p["fo:margin-right"]);
  if (v !== null) ind += ' w:right="' + vwOdtTwips(v) + '"';
  if (first !== null) ind += first < 0 ? ' w:hanging="' + -vwOdtTwips(first) + '"' : ' w:firstLine="' + vwOdtTwips(first) + '"';
  if (ind) out += "<w:ind" + ind + "/>";
  if (p["style:contextual-spacing"]) out += '<w:contextualSpacing w:val="' + (p["style:contextual-spacing"] === "true" ? 1 : 0) + '"/>';
  var edges = vwOdtEdges(p, VW_ODF_SIDES, true);
  if (edges) out += "<w:pBdr>" + edges + "</w:pBdr>";
  if (vwOdfHex(p["fo:background-color"])) out += '<w:shd w:val="clear" w:color="auto" w:fill="' + vwOdfHex(p["fo:background-color"]) + '"/>';
  if (s.tabs) {
    var from = doc.tabsFromIndent ? vwOdfPt(all["fo:margin-left"]) || 0 : 0, own = {}, stops = vwOdfKids(s.tabs, "style:tab-stop").map(function (t) {
      var at = vwOdtTwips((vwOdfPt(vwOdfAttr(t, "style:position")) || 0) + from), lead = vwOdfAttr(t, "style:leader-style"), sign = vwOdfAttr(t, "style:leader-text");
      own[at] = true;
      return '<w:tab w:val="' + ({ right: "right", center: "center", "char": "decimal" }[vwOdfAttr(t, "style:type")] || "left") + '" w:pos="' + at + '"' +
        (lead && lead !== "none" || sign && sign !== " " ? ' w:leader="' + (sign === "." || lead === "dotted" ? "dot" : sign === "-" || lead === "dash" ? "hyphen" : sign === "·" ? "middleDot" : "underscore") + '"' : "") + "/>";
    }).join("");
    // A style's tab stops are all it has, and those of the one it is of are not among them
    (s.$tabs || []).forEach(function (at) { if (!own[at]) stops += '<w:tab w:val="clear" w:pos="' + at + '"/>'; });
    if (stops) out += "<w:tabs>" + stops + "</w:tabs>";
  }
  return out;
}

function vwOdtStops(doc, whole) {
  var from = doc.tabsFromIndent ? vwOdfPt((whole.para || {})["fo:margin-left"]) || 0 : 0;
  return whole.tabs ? vwOdfKids(whole.tabs, "style:tab-stop").map(function (t) { return vwOdtTwips((vwOdfPt(vwOdfAttr(t, "style:position")) || 0) + from); }) : [];
}

/* styles.xml: the document's own look, and each paragraph style a person named */
function vwOdtStyles(doc) {
  var styles = doc.styles, base = styles.defaults.paragraph ? styles.read(styles.defaults.paragraph) : {}, out = "";
  var para = vwOdtPara(doc, base);
  if (!/<w:widowControl/.test(para)) para += '<w:widowControl w:val="0"/>';
  out += "<w:docDefaults><w:rPrDefault><w:rPr>" + vwOdtRun(doc, base.text || {}) + "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>" + para + "</w:pPr></w:pPrDefault></w:docDefaults>";
  for (var key in styles.named) {
    if (key.indexOf("paragraph/") !== 0) continue;
    var node = styles.named[key], name = key.slice(10), own = styles.read(node), up = vwOdfAttr(node, "style:parent-style-name"), whole = styles.get("styles", "paragraph", name), label = vwOdfAttr(node, "style:display-name") || name;
    if (up && !styles.named["paragraph/" + up]) up = null;
    // A size in per cent is worked out here, where what it is of is known
    if (own.text && vwOdfShare(own.text["fo:font-size"]) !== null) own.text["fo:font-size"] = whole.text["fo:font-size"];
    if (own.tabs && up) own.$tabs = vwOdtStops(doc, styles.get("styles", "paragraph", up));
    var level = vwOdfAttr(node, "style:default-outline-level"), list = own.list && vwOdtNumbering(doc, own.list, 0);
    out += '<w:style w:type="paragraph" w:styleId="' + vwXmlEscape(name) + '"' + (name === "Standard" || name === "Normal" ? ' w:default="1"' : "") + '><w:name w:val="' + vwXmlEscape(label === "Standard" ? "Normal" : label) + '"/>' + (up ? '<w:basedOn w:val="' + vwXmlEscape(up) + '"/>' : "") +
      "<w:pPr>" + vwOdtPara(doc, own, whole) + (+level ? '<w:outlineLvl w:val="' + (level - 1) + '"/>' : "") + "</w:pPr><w:rPr>" + vwOdtRun(doc, own.text || {}) + "</w:rPr></w:style>";
  }
  return out;
}

/* ---- Lists ---- */

/* A level of a list style as one of numbering.xml's */
function vwOdtLevel(doc, node, n) {
  var kind = vwOdfName(node), place = vwOdfKid(node, "style:list-level-properties"), aligned = vwOdfKid(place, "style:list-level-label-alignment"), read = doc.styles.read(node), look = read.text || {}, named = vwOdfAttr(node, "text:style-name");
  if (named) look = vwOdfOver({ text: doc.styles.get("styles", "text", named).text || {} }, { text: look }).text;
  var text = "", format = "bullet", before = vwOdfPt(vwOdfAttr(place, "text:space-before")) || 0, wide = vwOdfPt(vwOdfAttr(place, "text:min-label-width")) || 0, left = before + wide, hang = wide, follow = "tab", stop = null;
  if (kind === "text:list-level-style-bullet") {
    text = (vwOdfAttr(node, "style:num-prefix") || "") + (vwOdfAttr(node, "text:bullet-char") || "\u2022") + (vwOdfAttr(node, "style:num-suffix") || "");
    var share = vwOdfShare(vwOdfAttr(node, "text:bullet-relative-size"));
    if (share && !look["fo:font-size"] && doc.size) look = vwOdfOver({ text: look }, { text: { "fo:font-size": doc.size * share + "pt" } }).text;
  } else if (kind === "text:list-level-style-image") text = "\u2022";
  else {
    var said = vwOdfAttr(node, "style:num-format"), show = vwOdfCount(node, "text:display-levels", 1), template = vwOdfAttr(node, "loext:num-list-format");
    format = said ? VW_ODT_NUMBERS[said] || "decimal" : "none";
    if (template) text = template.replace(/%(\d+)%/g, "%$1");
    else if (said) for (var l = Math.max(1, n - show + 1); l <= n; l++) text += (text ? "." : "") + "%" + l;
    if (!template) text = (vwOdfAttr(node, "style:num-prefix") || "") + text + (vwOdfAttr(node, "style:num-suffix") || "");
  }
  if (aligned) {
    left = vwOdfPt(vwOdfAttr(aligned, "fo:margin-left")) || 0;
    hang = -(vwOdfPt(vwOdfAttr(aligned, "fo:text-indent")) || 0);
    follow = { space: "space", nothing: "nothing" }[vwOdfAttr(aligned, "text:label-followed-by")] || "tab";
    stop = vwOdfPt(vwOdfAttr(aligned, "text:list-tab-stop-position"));
  }
  return '<w:lvl w:ilvl="' + (n - 1) + '"><w:start w:val="' + vwOdfCount(node, "text:start-value", 1) + '"/><w:numFmt w:val="' + format + '"/>' + (follow === "tab" ? "" : '<w:suff w:val="' + follow + '"/>') + '<w:lvlText w:val="' + vwXmlEscape(text) + '"/><w:lvlJc w:val="' +
    ({ end: "right", right: "right", center: "center" }[vwOdfAttr(place, "fo:text-align")] || "left") + '"/><w:pPr>' + (stop !== null ? '<w:tabs><w:tab w:val="num" w:pos="' + vwOdtTwips(stop) + '"/></w:tabs>' : "") + '<w:ind w:left="' + vwOdtTwips(left) + '" ' + (hang < 0 ? 'w:firstLine="' + -vwOdtTwips(hang) : 'w:hanging="' + vwOdtTwips(hang)) + '"/></w:pPr><w:rPr>' + vwOdtRun(doc, look) + "</w:rPr></w:lvl>";
}

/*
 * The number of a list in numbering.xml. Lists of one number count on from one another, so one that
 * starts again has a number of its own. [starts] are the levels that start at a number, by level.
 */
function vwOdtNumbering(doc, name, again, starts) {
  var node = name === "\u0001outline" ? doc.styles.outline : doc.styles.lists[name], kind = doc.kinds[name];
  if (!node) return 0;
  if (kind === undefined) {
    kind = doc.kinds[name] = doc.abstracts.length;
    doc.abstracts.push('<w:abstractNum w:abstractNumId="' + kind + '"><w:multiLevelType w:val="multilevel"/>' + vwOdfKids(node).map(function (l) {
      var n = vwOdfCount(l, "text:level", 0);
      return n >= 1 && n <= 9 ? vwOdtLevel(doc, l, n) : "";
    }).join("") + "</w:abstractNum>");
    doc.firsts[name] = 0;
  }
  if (!again && !starts && doc.firsts[name]) return doc.firsts[name];
  var over = "";
  if (again || starts) vwOdfKids(node).forEach(function (l) {
    var n = vwOdfCount(l, "text:level", 0), from = starts && starts[n] !== undefined ? starts[n] : vwOdfCount(l, "text:start-value", 1);
    if (n >= 1 && n <= 9 && !/bullet|image/.test(l.localName)) over += '<w:lvlOverride w:ilvl="' + (n - 1) + '"><w:startOverride w:val="' + from + '"/></w:lvlOverride>';
  });
  doc.nums.push('<w:num w:numId="' + (doc.nums.length + 1) + '"><w:abstractNumId w:val="' + kind + '"/>' + over + "</w:num>");
  if (!doc.firsts[name]) doc.firsts[name] = doc.nums.length;
  return doc.nums.length;
}

/* ---- Blocks ---- */

function vwOdtHidden(section) {
  return vwOdfAttr(section, "text:display") === "none" || vwOdfAttr(section, "text:display") === "condition" && vwOdfAttr(section, "text:is-hidden") === "true";
}

/*
 * What is in [el], as blocks put after those in [ctx.out]: a paragraph as { pr, runs }, and a table as
 * xml. [ctx] says also which part they go in, whose automatic styles they have, and the list they are of.
 */
function vwOdtBlocks(doc, el, ctx) {
  for (var c = el.firstElementChild; c; c = c.nextElementSibling) {
    var n = vwOdfName(c);
    if (n === "text:p" || n === "text:h") vwOdtParagraph(doc, c, ctx);
    else if (n === "text:list") vwOdtList(doc, c, ctx);
    else if (n === "text:numbered-paragraph") {
      var name = vwOdfAttr(c, "text:style-name");
      vwOdtBlocks(doc, c, vwOdtInside(ctx, { list: name, level: vwOdfCount(c, "text:level", 1), num: { id: vwOdtNumbering(doc, name, false) }, item: { told: false } }));
    } else if (n === "text:section" || VW_ODT_INDEXES.test(n)) vwOdtSection(doc, c, ctx);
    else if (n === "text:index-body" || n === "text:index-title") vwOdtBlocks(doc, c, ctx);
    else if (n === "table:table") vwOdtTable(doc, c, ctx);
    else if (/^draw:/.test(n)) {
      // One set on the page and not on a paragraph is hung on the next there is
      doc.waiting.push([c, ctx.scope]);
    }
  }
}

function vwOdtInside(ctx, more) {
  var out = {}, k;
  for (k in ctx) out[k] = ctx[k];
  for (k in more) out[k] = more[k];
  return out;
}

function vwOdtSection(doc, node, ctx) {
  if (vwOdtHidden(node)) return;
  var set = doc.styles.get(ctx.scope, "section", vwOdfAttr(node, "text:style-name")), many = set.columns && vwOdfCount(set.columns, "fo:column-count", 1) > 1;
  var inner = VW_ODT_INDEXES.test(vwOdfName(node)) ? vwOdfKid(node, "text:index-body") || node : node;
  if (!many || !ctx.top) { vwOdtBlocks(doc, inner, ctx); return; }
  // A part of the page in columns: one of its own, and another after it
  var page = doc.page;
  if (ctx.out.length > doc.ended) vwOdtEnd(doc, ctx, { master: page.master, start: "continuous", columns: set.columns });
  else page.columns = set.columns;
  vwOdtBlocks(doc, inner, ctx);
  if (ctx.out.length > doc.ended) vwOdtEnd(doc, ctx, { master: doc.page.master, start: "continuous", columns: null });
}

/* Closes the part of the document that is open, and opens [next] */
function vwOdtEnd(doc, ctx, next) {
  var last = ctx.out[ctx.out.length - 1], end = vwOdtPage(doc, doc.page);
  if (!last || typeof last === "string" || last.end) ctx.out.push(last = { pr: '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>', runs: "" });
  // Word leaves no page empty between a page break and a new part right after it
  if (last.blank && next.start === "nextPage") last.pr = last.pr.replace("<w:pageBreakBefore/>", "");
  last.end = end;
  doc.ended = ctx.out.length;
  doc.page = next;
}

/* What asks for a new page before a block at the top of the document */
function vwOdtTurn(doc, ctx, look) {
  var before = (look.para || look.table || {})["fo:break-before"], after = (look.para || look.table || {})["fo:break-after"], number = (look.para || look.table || {})["style:page-number"], turn = doc.turn;
  doc.turn = after === "page" || after === "column" ? after : null;
  if (!ctx.top) return "";
  if (look.master) {
    if (!ctx.out.length) { doc.page.master = look.master; if (+number) doc.page.number = +number; return ""; }
    vwOdtEnd(doc, ctx, { master: look.master, start: "nextPage", number: +number || null, columns: null });
    return "";
  }
  if (!ctx.out.length || doc.ended === ctx.out.length && doc.page.start === "nextPage") return "";
  return before === "page" || turn === "page" ? "page" : before === "column" || turn === "column" ? "column" : "";
}

function vwOdtParagraph(doc, node, ctx) {
  var styles = doc.styles, name = vwOdfAttr(node, "text:style-name"), whole = styles.get(ctx.scope, "paragraph", name), apart = styles.apart(ctx.scope, "paragraph", name), own = apart.own, turn = vwOdtTurn(doc, ctx, whole), pr = "", at = ctx.out.length;
  var named = apart.named, heading = vwOdfName(node) === "text:h", level = heading ? Math.max(1, vwOdfCount(node, "text:outline-level", 1)) : 0;
  // A heading in a style the file does not have looks as one does where nothing is said
  if (heading && !styles.chain(ctx.scope, "paragraph", name).some(function (s) { return vwOdfAttr(s, "style:name"); })) {
    own.text = vwOdfOver({ text: { "fo:font-weight": "bold", "fo:font-size": [18, 16, 14, 13, 12][Math.min(level, 5) - 1] + "pt" } }, { text: own.text || {} }).text;
    own.para = vwOdfOver({ para: { "fo:margin-top": "12pt", "fo:margin-bottom": "6pt", "fo:keep-with-next": "always" } }, { para: own.para || {} }).para;
  }
  if (own.tabs && named) own.$tabs = vwOdtStops(doc, styles.get("styles", "paragraph", named));
  if (own.text && vwOdfShare(own.text["fo:font-size"]) !== null) own.text["fo:font-size"] = (whole.text || {})["fo:font-size"];
  if (named) pr += '<w:pStyle w:val="' + vwXmlEscape(named) + '"/>';
  if (turn === "page") pr += "<w:pageBreakBefore/>";
  // The list it is in, or for a heading in none the way the document numbers its headings
  var list = null, depth = ctx.level;
  if (ctx.item) {
    var of = ctx.list || whole.list, id = ctx.num.id || (of ? ctx.num.id = vwOdtNumbering(doc, of, ctx.num.again) : 0), empty = vwOdfAttr(node, "text:is-list-header") === "true";
    if (id && depth <= 9) list = { id: id, told: ctx.item.told || ctx.item.header || empty, style: of };
    ctx.item.told = true;
  } else if (level && styles.outline && level <= 9 && vwOdfAttr(node, "text:is-list-header") !== "true") {
    var l = vwOdfKids(styles.outline).filter(function (o) { return vwOdfCount(o, "text:level", 0) === level; })[0], restart = vwOdfAttr(node, "text:start-value"), starts = {};
    if (l && vwOdfAttr(l, "style:num-format")) {
      if (restart !== null) starts[level] = +restart;
      list = { id: restart !== null ? doc.outline = vwOdtNumbering(doc, "\u0001outline", true, starts) : doc.outline || (doc.outline = vwOdtNumbering(doc, "\u0001outline", false)), style: "\u0001outline" };
      depth = level;
    }
  }
  var set = vwOdtPara(doc, own, whole);
  if (list && list.told) {
    // More of an item after its first paragraph stands under that one's words
    var node1 = styles.lists[list.style] && vwOdfKids(styles.lists[list.style]).filter(function (o) { return vwOdfCount(o, "text:level", 0) === depth; })[0], in1 = node1 && /<w:ind w:left="(-?\d+)"/.exec(vwOdtLevel(doc, node1, depth));
    if (in1 && !/<w:ind /.test(set)) set += '<w:ind w:left="' + in1[1] + '" w:firstLine="0"/>';
    pr += '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>';
  } else if (list) pr += '<w:numPr><w:ilvl w:val="' + (depth - 1) + '"/><w:numId w:val="' + list.id + '"/></w:numPr>';
  else if (whole.list && named && !ctx.item) pr += '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>';
  if (level) pr += '<w:outlineLvl w:val="' + Math.min(8, level - 1) + '"/>';
  if (ctx.frame) pr += ctx.frame;
  var held = { runs: "", space: true, scope: ctx.scope, part: ctx.part, ctx: ctx, para: own.text || {}, look: own.text || {}, link: "", whole: whole };
  if (turn === "column") held.runs += '<w:r><w:br w:type="column"/></w:r>';
  if (ctx.mark) { held.runs += ctx.mark; ctx.mark = ""; }
  if (doc.waiting.length && !ctx.inShape) doc.waiting.splice(0).forEach(function (w) { held.scope = w[1]; vwOdtDrawing(doc, w[0], held); held.scope = ctx.scope; });
  if (own.drop && vwOdfCount(own.drop, "style:lines", 1) > 1) pr += vwOdtDrop(doc, node, own.drop, held, pr + set);
  vwOdtInline(doc, node, held);
  // A formula alone on its line is written larger than one among words
  if (/^<m:oMath [^]*<\/m:oMath>$/.test(held.runs) && held.runs.indexOf("<m:oMath ", 1) < 0) {
    held.runs = '<m:oMathPara xmlns:m="' + VW_ODT_MATH + '"><m:oMathParaPr><m:jc m:val="' + ({ center: "center", end: "right", right: "right" }[(whole.para || {})["fo:text-align"]] || "left") + '"/></m:oMathParaPr>' + held.runs + "</m:oMathPara>";
  }
  ctx.out.push({ blank: doc.byWord && turn === "page" && !held.runs && !list, pr: pr + set + vwWordHolds("rPr", vwOdtRun(doc, own.text || {})), runs: held.runs });
}

/* Letters that hang down over several lines are a frame of their own before the paragraph */
function vwOdtDrop(doc, node, drop, held, pr) {
  var many = vwOdfCount(drop, "style:length", 1), lines = vwOdfCount(drop, "style:lines", 2), size = vwOdfPt((held.whole.text || {})["fo:font-size"]) || 12;
  if (vwOdfAttr(drop, "style:length") === "word" || !node.firstChild) return "";
  var first = node.firstChild;
  while (first && first.nodeType !== 3) first = first.firstChild;
  if (!first) return "";
  var letters = first.nodeValue.replace(/^\s+/, "").slice(0, many);
  first.nodeValue = first.nodeValue.replace(/^\s+/, "").slice(many);
  held.ctx.out.push({ pr: pr + '<w:framePr w:dropCap="drop" w:lines="' + lines + '" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/><w:spacing w:before="0" w:after="0" w:line="' + Math.round(lines * size * 1.15 * 20) + '" w:lineRule="exact"/>',
    runs: "<w:r><w:rPr>" + vwOdtRun(doc, held.look) + '<w:sz w:val="' + Math.round(size * lines * 1.55 * 2) + '"/></w:rPr>' + vwWordText(letters, "t") + "</w:r>" });
  return "";
}

function vwOdtList(doc, node, ctx) {
  var level = (ctx.level || 0) + 1, name = vwOdfAttr(node, "text:style-name") || ctx.list, num = ctx.item && level > 1 && name === ctx.list ? ctx.num : null, on = vwOdfAttr(node, "text:continue-list"), id = vwOdfAttr(node, "xml:id");
  if (!num) {
    if (on && doc.listOf[on]) num = doc.listOf[on];
    else if (vwOdfAttr(node, "text:continue-numbering") === "true" && doc.lastOf[name]) num = doc.lastOf[name];
    else num = { id: name ? vwOdtNumbering(doc, name, !!doc.lastOf[name] || !!doc.firsts[name]) : 0, again: true };
  }
  if (id) doc.listOf[id] = num;
  if (name) doc.lastOf[name] = num;
  vwOdfKids(node).forEach(function (item) {
    var header = vwOdfName(item) === "text:list-header", start = vwOdfAttr(item, "text:start-value");
    if (!header && vwOdfName(item) !== "text:list-item") return;
    if (start !== null && name) {
      var starts = {};
      starts[level] = +start || 0;
      num.id = vwOdtNumbering(doc, name, true, starts);
    }
    vwOdtBlocks(doc, item, vwOdtInside(ctx, { list: name, level: level, num: num, item: { header: header, told: false } }));
  });
}

/* Blocks as they are written in the end. [cell] is whether they are all there is in their place. */
function vwOdtWritten(blocks, closed) {
  var out = blocks.map(function (b) {
    if (typeof b === "string") return b;
    return "<w:p>" + vwWordHolds("pPr", b.pr + (b.end || "")) + b.runs + "</w:p>";
  }).join("");
  return closed ? vwWordClosed(out) : out;
}

/* ---- Tables ---- */

function vwOdtTable(doc, node, ctx) {
  var styles = doc.styles, look = styles.get(ctx.scope, "table", vwOdfAttr(node, "table:style-name")), t = look.table || {}, turn = vwOdtTurn(doc, ctx, look), widths = [], fallback = [];
  if (turn) ctx.out.push({ pr: '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>', runs: '<w:r><w:br w:type="' + turn + '"/></w:r>' });
  if (t["table:display"] === "false") return;
  (function columns(el) {
    vwOdfKids(el).forEach(function (c) {
      if (vwOdfName(c) === "table:table-column") {
        var name = vwOdfAttr(c, "table:style-name"), set = styles.get(ctx.scope, "table-column", name).column || {}, w = vwOdfPt(set["style:column-width"]);
        if (w === null && parseFloat(set["style:rel-column-width"])) w = parseFloat(set["style:rel-column-width"]) / 20;
        for (var n = Math.min(vwOdfCount(c, "table:number-columns-repeated", 1), 256); n > 0; n--) { widths.push(w); fallback.push(vwOdfAttr(c, "table:default-cell-style-name")); }
      } else if (/^table:table-(columns|header-columns|column-group)$/.test(vwOdfName(c))) columns(c);
    });
  })(node);
  var known = widths.length && widths.every(function (w) { return w !== null; }), total = widths.reduce(function (sum, w) { return sum + (w || 0); }, 0);
  var wide = vwOdfPt(t["style:width"]), share = vwOdfShare(t["style:rel-width"]);
  if (known && wide && total && Math.abs(total - wide) > 1) widths = widths.map(function (w) { return w * wide / total; });
  if (!known) { var room = (wide || doc.wide || 468) / Math.max(1, widths.length); widths = widths.map(function () { return room; }); }

  var down = [], rows = "", first = null;
  function cell(c, at, own) {
    var name = vwOdfAttr(c, "table:style-name") || fallback[at], s = styles.get(ctx.scope, "table-cell", name), set = s.cell || {}, across = Math.max(1, Math.min(vwOdfCount(c, "table:number-columns-spanned", 1), 1000)), tall = vwOdfCount(c, "table:number-rows-spanned", 1), pr = "";
    var w = widths.slice(at, at + across).reduce(function (sum, x) { return sum + x; }, 0);
    pr += '<w:tcW w:w="' + vwOdtTwips(w) + '" w:type="dxa"/>' + (across > 1 ? '<w:gridSpan w:val="' + across + '"/>' : "") + (tall > 1 ? '<w:vMerge w:val="restart"/>' : "");
    var look1 = vwOdtEdges(set, VW_ODF_SIDES);
    if (vwOdfBorder(set["style:diagonal-tl-br"])) look1 += '<w:tl2br w:val="single" w:sz="' + Math.round(vwOdfBorder(set["style:diagonal-tl-br"]).pt * 8) + '" w:color="' + vwOdfBorder(set["style:diagonal-tl-br"]).hex + '"/>';
    if (vwOdfBorder(set["style:diagonal-bl-tr"])) look1 += '<w:tr2bl w:val="single" w:sz="' + Math.round(vwOdfBorder(set["style:diagonal-bl-tr"]).pt * 8) + '" w:color="' + vwOdfBorder(set["style:diagonal-bl-tr"]).hex + '"/>';
    var fill = vwOdfHex(set["fo:background-color"]) || own || vwOdfHex(t["fo:background-color"]);
    pr += vwWordHolds("tcBorders", look1) + (fill ? '<w:shd w:val="clear" w:color="auto" w:fill="' + fill + '"/>' : "") + "<w:tcMar>" + VW_ODF_SIDES.map(function (side) { return "<w:" + side + ' w:w="' + vwOdtTwips(vwOdfPt(set["fo:padding-" + side]) || 0) + '" w:type="dxa"/>'; }).join("") + "</w:tcMar>";
    if (/^(tb|bt)/.test(set["style:writing-mode"] || "")) pr += '<w:textDirection w:val="' + (/^bt/.test(set["style:writing-mode"]) ? "btLr" : "tbRl") + '"/>';
    // Word says of text that runs up only that its letters are not turned back
    else if (set["style:glyph-orientation-vertical"] === "0" && set["style:direction"] !== "ttb" || vwOdfAngle(set["style:rotation-angle"]) === 90) pr += '<w:textDirection w:val="btLr"/>';
    else if (vwOdfAngle(set["style:rotation-angle"]) === 270) pr += '<w:textDirection w:val="tbRl"/>';
    var v = { middle: "center", bottom: "bottom" }[set["style:vertical-align"]];
    if (v) pr += '<w:vAlign w:val="' + v + '"/>';
    if (!first) first = set;
    if (tall > 1) for (var i = 0; i < across; i++) down[at + i] = { left: tall - 1, across: i ? 0 : across, pr: pr.replace('<w:vMerge w:val="restart"/>', "<w:vMerge/>") };
    var out = [];
    vwOdtBlocks(doc, c, { out: out, part: ctx.part, scope: ctx.scope, frame: "", inShape: ctx.inShape });
    return { xml: "<w:tc><w:tcPr>" + pr + "</w:tcPr>" + vwOdtWritten(out, true) + "</w:tc>", across: across };
  }
  function row(r, head) {
    var s = styles.get(ctx.scope, "table-row", vwOdfAttr(r, "table:style-name")), set = s.row || {}, tall = vwOdfPt(set["style:row-height"]), least = vwOdfPt(set["style:min-row-height"]), at = 0, cells = "", own = vwOdfHex(set["fo:background-color"]);
    var cellsOf = vwOdfKids(r).filter(function (c) { return /^table:(covered-)?table-cell$/.test(vwOdfName(c)); }), k = 0, again = 0;
    // A cell another covers from above is said to go on; one covered from its side is in that already
    while (at < widths.length || k < cellsOf.length) {
      var c = cellsOf[k], span = down[at];
      if (!c && !span) break;
      if (span && span.left > 0) {
        if (span.across) cells += "<w:tc><w:tcPr>" + span.pr + "</w:tcPr><w:p/></w:tc>";
        span.left--;
        at++;
        if (c && ++again >= vwOdfCount(c, "table:number-columns-repeated", 1)) { again = 0; k++; }
        continue;
      }
      if (!c) break;
      if (vwOdfName(c) === "table:covered-table-cell") { if (++again >= vwOdfCount(c, "table:number-columns-repeated", 1)) { again = 0; k++; } if (!cells) at++; continue; }
      if (again && doc.repeats-- <= 0) { again = 0; k++; continue; }
      var made = cell(c, at, own);
      cells += made.xml;
      at += made.across;
      if (++again >= vwOdfCount(c, "table:number-columns-repeated", 1)) { again = 0; k++; }
      // Those after it that it covers across have no place of their own
      if (made.across > 1 && !again) for (var skip = made.across - 1; skip > 0 && cellsOf[k] && vwOdfName(cellsOf[k]) === "table:covered-table-cell";) {
        var many = vwOdfCount(cellsOf[k], "table:number-columns-repeated", 1);
        if (many > skip) { again = skip; break; }
        skip -= many;
        k++;
      }
    }
    if (!cells) return "";
    return "<w:tr>" + vwWordHolds("trPr", (set["fo:keep-together"] === "always" ? "<w:cantSplit/>" : "") + (tall || least ? '<w:trHeight w:val="' + vwOdtTwips(tall || least) + '" w:hRule="' + (tall ? "exact" : "atLeast") + '"/>' : "") + (head ? "<w:tblHeader/>" : "")) + cells + "</w:tr>";
  }
  (function body(el, head) {
    vwOdfKids(el).forEach(function (r) {
      var name = vwOdfName(r);
      if (name === "table:table-row") {
        for (var n = Math.min(vwOdfCount(r, "table:number-rows-repeated", 1), VW_ODT_REPEATS), i = 0; i < n && (!i || doc.repeats-- > 0); i++) rows += row(r, head);
      } else if (/^table:table-(rows|header-rows|row-group)$/.test(name)) body(r, name === "table:table-header-rows");
    });
  })(node, false);
  if (!rows) return;
  var place = t["table:align"], left = vwOdfPt(t["fo:margin-left"]) || 0;
  ctx.out.push('<w:tbl><w:tblPr><w:tblW w:w="' + (share ? Math.round(share * 5000) + '" w:type="pct' : vwOdtTwips(wide || total || 0) + '" w:type="dxa') + '"/>' + (/rl/.test(t["style:writing-mode"] || "") ? "<w:bidiVisual/>" : "") + (place === "center" || place === "right" ? '<w:jc w:val="' + place + '"/>' : '<w:tblInd w:w="' + vwOdtTwips(left) + '" w:type="dxa"/>') +
    (doc.byWord ? "" : '<w:tblLayout w:type="fixed"/>') + (t["table:border-model"] === "separating" ? "" : "") + '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' + widths.map(function (w) { return '<w:gridCol w:w="' + vwOdtTwips(w) + '"/>'; }).join("") + "</w:tblGrid>" + rows + "</w:tbl>");
}

/* ---- Inside a paragraph ---- */

/*
 * [held] is the paragraph as it is written: its runs so far; the text properties in force, those over
 * its style's; and whether the last thing written was a space, into which more white space goes, as the
 * format has it: real runs of spaces and real tabs are elements.
 */
function vwOdtInline(doc, node, held) {
  for (var c = node.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 3 || c.nodeType === 4) {
      var text = c.nodeValue.replace(/[ \t\r\n]+/g, " ");
      if (held.space && text.charAt(0) === " ") text = text.slice(1);
      if (!text) continue;
      held.space = text.charAt(text.length - 1) === " ";
      vwOdtPut(doc, held, vwWordText(text, "t"));
    } else if (c.nodeType === 1) vwOdtInner(doc, c, held);
  }
}

function vwOdtPut(doc, held, inner) {
  if (held.runKey !== held.look) { held.runKey = held.look; held.runPr = vwWordHolds("rPr", vwOdtRun(doc, held.look, vwOdfPt(((held.whole || {}).text || {})["fo:font-size"]))); }
  held.runs += "<w:r>" + held.runPr + inner + "</w:r>";
}

function vwOdtField(doc, held, code, c) {
  var was = held.runs;
  held.runs = "";
  vwOdtInline(doc, c, held);
  if (!held.runs) vwOdtPut(doc, held, "<w:t>1</w:t>");
  held.runs = was + '<w:fldSimple w:instr=" ' + vwXmlEscape(code) + ' ">' + held.runs + "</w:fldSimple>";
  held.space = false;
}

function vwOdtInner(doc, c, held) {
  var n = vwOdfName(c), was;
  if (/^draw:/.test(n)) {
    if (n === "draw:a") { vwOdtInline(doc, c, held); return; }
    if (n !== "draw:control") vwOdtDrawing(doc, c, held);
    held.space = false;
  } else if (n === "text:span") {
    was = held.look;
    held.look = vwOdfOver({ text: was }, { text: vwOdtSpan(doc, held.scope, vwOdfAttr(c, "text:style-name")) }).text;
    vwOdtInline(doc, c, held);
    held.look = was;
  } else if (n === "text:s") {
    vwOdtPut(doc, held, vwWordText(new Array(Math.min(vwOdfCount(c, "text:c", 1), 1000) + 1).join(" "), "t"));
    held.space = false;
  } else if (n === "text:tab") { vwOdtPut(doc, held, "<w:tab/>"); held.space = false; }
  else if (n === "text:line-break") { vwOdtPut(doc, held, "<w:br/>"); held.space = false; }
  else if (n === "text:a") {
    var to = vwOdfAttr(c, "xlink:href") || "", runs = held.runs, style = vwOdfAttr(c, "text:style-name");
    was = held.look;
    if (style) held.look = vwOdfOver({ text: was }, { text: vwOdtSpan(doc, held.scope, style) }).text;
    held.runs = "";
    vwOdtInline(doc, c, held);
    held.look = was;
    if (to.charAt(0) === "#") held.runs = '<w:hyperlink w:anchor="' + vwXmlEscape(decodeURIComponent(to.slice(1).replace(/%(?![0-9a-f]{2})/gi, "%25")).replace(/\|(outline|region|frame|graphic|ole|table)$/, "")) + '">' + held.runs + "</w:hyperlink>";
    else if (/^(https?|mailto|tel|ftp):/i.test(to)) held.runs = '<w:hyperlink r:id="' + held.part.rel("hyperlink", to, true) + '">' + held.runs + "</w:hyperlink>";
    held.runs = runs + held.runs;
  } else if (n === "text:note") vwOdtNote(doc, c, held);
  else if (n === "text:bookmark" || n === "text:bookmark-start" || n === "text:reference-mark" || n === "text:reference-mark-start") {
    held.runs += '<w:bookmarkStart w:id="' + ++doc.marks + '" w:name="' + vwXmlEscape(vwOdfAttr(c, "text:name") || "") + '"/><w:bookmarkEnd w:id="' + doc.marks + '"/>';
  } else if (n === "text:page-number") {
    var move = vwOdfCount(c, "text:page-adjust", 0), which = vwOdfAttr(c, "text:select-page");
    if (move || which && which !== "current") vwOdtInline(doc, c, held);
    else vwOdtField(doc, held, "PAGE" + ({ i: " \\* roman", I: " \\* ROMAN", a: " \\* alphabetic", A: " \\* ALPHABETIC" }[vwOdfAttr(c, "style:num-format")] || ""), c);
  } else if (n === "text:page-count") vwOdtField(doc, held, "NUMPAGES", c);
  else if (n === "text:ruby") {
    var base = vwOdfKid(c, "text:ruby-base"), over = vwOdfKid(c, "text:ruby-text");
    if (base) vwOdtInline(doc, base, held);
    if (over && over.textContent) vwOdtPut(doc, held, vwWordText("(" + over.textContent + ")", "t"));
  } else if (n === "text:soft-page-break" || n === "text:tracked-changes" || n === "text:hidden-text" || n === "text:hidden-paragraph" || n === "text:script" || /^office:/.test(n)) {
    // Where another program ended its page, what was deleted, and notes in the margin are not shown
  } else if (/^text:/.test(n)) vwOdtInline(doc, c, held);
}

/* What a character style says, with all it has from those it is of */
function vwOdtSpan(doc, scope, name) {
  var key = scope + "/" + name;
  if (doc.spans[key]) return doc.spans[key];
  var out = {};
  doc.styles.chain(scope, "text", name).forEach(function (s) { out = vwOdfOver(out, doc.styles.read(s)); });
  return doc.spans[key] = out.text || {};
}

function vwOdtNote(doc, node, held) {
  var kind = vwOdfAttr(node, "text:note-class") === "endnote" ? "endnote" : "footnote", body = vwOdfKid(node, "text:note-body"), cite = vwOdfKid(node, "text:note-citation"), said = vwOdfAttr(cite, "text:label"), store = doc.notes[kind], how = doc.noteLooks[kind] || {};
  if (!body) return;
  if (!store.part) store.part = doc.parts.part(kind + "s.xml", kind + "s");
  var id = store.push(""), out = [];
  function mark(look, inner) { return "<w:r><w:rPr>" + (/<w:vertAlign w:val="su|<w:position w:val="[1-9]/.test(look) ? look : look + '<w:vertAlign w:val="superscript"/>') + "</w:rPr>" + inner + "</w:r>"; }
  var own = vwOdtRun(doc, vwOdtSpan(doc, "styles", how.inNote)), first = body.querySelector("*"), spaced = first && /^\s/.test(first.textContent) || first && first.firstElementChild && /^text:(s|tab)$/.test(vwOdfName(first.firstElementChild));
  vwOdtBlocks(doc, body, { out: out, part: store.part, scope: held.scope, inShape: true, frame: "", mark: mark(own, said ? vwWordText(said, "t") : "<w:" + kind + "Ref/>") + (spaced ? "" : '<w:r><w:t xml:space="preserve"> </w:t></w:r>') });
  store[id - 1] = "<w:" + kind + ' w:id="' + id + '">' + vwOdtWritten(out, true) + "</w:" + kind + ">";
  held.runs += mark(vwOdtRun(doc, vwOdfOver({ text: vwOdtSpan(doc, "styles", how.inText) }, { text: held.look }).text), "<w:" + kind + "Reference" + (said ? ' w:customMarkFollows="1"' : "") + ' w:id="' + id + '"/>' + (said ? vwWordText(said, "t") : ""));
  held.space = false;
}

/* ---- Drawings ---- */

function vwOdtDrawing(doc, node, held) {
  var p = vwOdfName(node) === "draw:g" ? vwOdfAround(node) : vwOdfPlace(node), g = doc.styles[vwOdfName(node) === "draw:frame" ? "bare" : "get"](held.scope, "graphic", vwOdfAttr(node, "draw:style-name")).graphic || {}, kind = vwOdfAttr(node, "text:anchor-type"), box = vwOdfKid(node, "draw:text-box");
  if (!p) return;
  var part = held.part, inline = kind === "as-char", h = g["style:horizontal-pos"], rel = g["style:horizontal-rel"] || "", v = g["style:vertical-pos"], down = g["style:vertical-rel"] || "", wrap = g["style:wrap"], order = vwOdfCount(node, "draw:z-index", 0) + 1;
  var formula = vwOdfKid(node, "draw:object"), math = formula && vwOdtMath(doc, formula);
  if (math) { held.runs += math; return; }
  var across = { from: /^page$/.test(rel) ? "page" : /page-content/.test(rel) ? "margin" : /page-start/.test(rel) ? "leftMargin" : /page-end/.test(rel) ? "rightMargin" : rel === "char" ? "character" : "column", align: /^(left|center|right|inside|outside)$/.test(h || "") ? h : null, at: vwOdfEmu(p.x) };
  // One whose width is its words' is a frame in Word, which no shape is
  if (box && p.free && !inline) {
    vwOdtBlocks(doc, box, { out: held.ctx.out, part: part, scope: held.scope, inShape: true, frame: '<w:framePr w:wrap="' + (wrap === "none" ? "notBeside" : "around") + '" w:hAnchor="' + (across.from === "column" ? "text" : across.from === "page" ? "page" : "margin") + '"' + (across.align ? ' w:xAlign="' + across.align + '"' : ' w:x="' + vwOdtTwips(p.x) + '"') +
      ' w:vAnchor="' + (/^page$/.test(down) ? "page" : /page-content/.test(down) ? "margin" : "text") + '" w:y="' + Math.max(1, vwOdtTwips(p.y)) + '"/>' });
    return;
  }
  if (box && !p.w) p.w = 72;
  if (box && !p.h) p.h = 14;
  if (vwOdfShare(vwOdfAttr(node, "style:rel-width")) && !p.w) p.w = doc.wide * vwOdfShare(vwOdfAttr(node, "style:rel-width"));
  var was = doc.drawing;
  doc.drawing = { part: part, scope: held.scope };
  var shape = doc.shapes.shape(node, held.scope, { x: 0, y: 0 });
  doc.drawing = was;
  if (!shape) return;
  var at = { w: vwOdfEmu(p.w), h: vwOdfEmu(p.h) };
  if (!inline) {
    var gap = function (side) {
      // Word leaves out the room beside a shape where it is what it gives one itself
      var room = vwOdfPt(g["fo:margin-" + side]);
      return vwOdfEmu(room !== null ? room : doc.byWord && /left|right/.test(side) ? 9 : 0);
    }, free = wrap === "run-through" || !wrap && !box;
    at.x = across;
    at.y = { from: /^page$/.test(down) ? "page" : /page-content/.test(down) ? "margin" : /^(char|line|text|baseline)$/.test(down) ? "line" : "paragraph", align: { top: "top", middle: "center", bottom: "bottom" }[v] || null, at: vwOdfEmu(p.y) };
    if (kind === "page") {
      if (!rel) at.x.from = "page";
      if (!down) at.y.from = "page";
    }
    if (at.y.align && at.y.from === "paragraph") { at.y.at = 0; at.y.align = v === "top" ? null : at.y.align; }
    at.wrap = wrap === "none" ? "TopAndBottom" : free ? "None" : g["style:wrap-contour"] === "true" ? "Tight" : "Square";
    at.side = { left: "left", right: "right", dynamic: "largest", biggest: "largest" }[wrap] || "bothSides";
    at.behind = free && g["style:run-through"] === "background";
    at.order = order;
    at.dist = [gap("top"), gap("right"), gap("bottom"), gap("left")];
  }
  held.runs += "<w:r>" + (vwOdtBent(doc, node, held.scope, at) || vwWordDrawing(shape, at, ++doc.drawn)) + "</w:r>";
}

/* Words drawn along a path, as the VML Word keeps them in, or "" for a shape that is not that */
function vwOdtBent(doc, node, scope, at) {
  var geometry = vwOdfKid(node, "draw:enhanced-geometry"), p = vwOdfPlace(node), g = doc.styles.get(scope, "graphic", vwOdfAttr(node, "draw:style-name")).graphic || {}, first = vwOdfAll(node, "text:span")[0];
  if (vwOdfAttr(geometry, "draw:text-path") !== "true") return "";
  var type = { textArchUp: 144, textArchDown: 145, textCircle: 146, textWave1: 156, textSlantUp: 172, textSlantDown: 173, textFadeRight: 168, textFadeLeft: 169, textFadeUp: 170, textFadeDown: 171, textInflate: 161, textTriangle: 138, textTriangleInverted: 139, textChevron: 140,
    textChevronInverted: 141, textStop: 137 }[vwOdfWarp(geometry)] || 136, line = vwOdfAll(node, "text:p")[0], para = line ? doc.styles.get(scope, "paragraph", vwOdfAttr(line, "text:style-name")).text || {} : {}, t = first ? vwOdfOver({ text: para }, { text: vwOdtSpan(doc, scope, vwOdfAttr(first, "text:style-name")) }).text : para;
  function pt(v) { return Math.round(v * 100) / 100 + "pt"; }
  function edge(from) { return /margin|page/.test(from) ? from : "text"; }
  var style = (at.x ? "position:absolute;z-index:" + (at.behind ? -1 : 1) * at.order + ";margin-left:" + pt(at.x.at / 12700) + ";margin-top:" + pt(at.y.at / 12700) + ";mso-position-horizontal-relative:" + edge(at.x.from) + ";mso-position-vertical-relative:" + edge(at.y.from) +
    (at.x.align ? ";mso-position-horizontal:" + at.x.align : "") + (at.y.align ? ";mso-position-vertical:" + at.y.align : "") + ";" : "") + "width:" + pt(p.w) + ";height:" + pt(p.h) + (p.turn ? ";rotation:" + Math.round(p.turn) : "");
  var fill = vwOdfHex(g["draw:fill-color"]), stroke = vwOdfHex(g["svg:stroke-color"]);
  return '<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" type="#_x0000_t' + type + '" style="' + style + '"' + (g["draw:fill"] === "none" || !fill ? ' filled="f"' : ' fillcolor="#' + fill + '"') + (g["draw:stroke"] === "none" || !stroke ? ' stroked="f"' : ' strokecolor="#' + stroke + '" strokeweight="' + pt(vwOdfPt(g["svg:stroke-width"]) || 0.5) + '"') +
    '><v:textpath style="font-family:' + vwXmlEscape("'" + (doc.styles.font(t) || "Arial") + "'") + (/bold|[6-9]00/.test(t["fo:font-weight"] || "") ? ";font-weight:bold" : "") + (/italic/.test(t["fo:font-style"] || "") ? ";font-style:italic" : "") + '" string="' + vwXmlEscape(vwOdfAll(node, "text:p").map(vwOdfWords).join("\n")) + '"/></v:shape></w:pict>';
}

/* A formula, which the file has as MathML, as Word's */
var VW_ODT_MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math";
function vwOdtMath(doc, object) {
  var own = vwOdfKid(object, "math:math"), path = (vwOdfAttr(object, "xlink:href") || "").replace(/^\.\//, "").replace(/\/?$/, "/"), xml = own ? null : doc.texts[path + "content.xml"];
  if (!own && !(xml && /<(?:\w+:)?math[\s>]/.test(xml.slice(0, 2000)))) return "";
  var root = own || vwOdfParse(xml, "formula").documentElement;
  function hold(tag, inner) { return "<m:" + tag + ">" + inner + "</m:" + tag + ">"; }
  function set(tag, value) { return "<m:" + tag + ' m:val="' + vwXmlEscape(value) + '"/>'; }
  function all(el) { return [].map.call(el.children, one).join(""); }
  function trimmed(el) { return el.textContent.replace(/[ \t\r\n]+/g, " ").replace(/^ | $/g, ""); }
  /* Letters: one alone slants, and a word of them, as a function's name is, stands */
  function run(el, plain) {
    var text = trimmed(el), v = el.getAttribute("mathvariant"), pr = "";
    if (!text) return "";
    if (plain) pr = "<m:nor/>";
    else if (v) {
      var face = /double-struck|script|fraktur|sans-serif|monospace/.exec(v), thick = /bold/.test(v), leant = /italic/.test(v);
      pr = (face ? set("scr", face[0]) : "") + set("sty", thick ? leant ? "bi" : "b" : leant ? "i" : "p");
    } else if (el.localName === "mi" && /^[A-Za-z]{2,}$/.test(text)) pr = set("sty", "p");
    return hold("r", (pr ? hold("rPr", pr) : "") + '<m:t xml:space="preserve">' + vwXmlEscape(text) + "</m:t>");
  }
  function big(el) { var t = el ? el.textContent.trim() : ""; return /^[\u220f-\u2211\u222b-\u2233\u22c0-\u22c3\u2a00-\u2a09]$/.test(t) ? t : ""; }
  function nary(sign, where, below, above) {
    return hold("nary", hold("naryPr", set("chr", sign) + set("limLoc", where) + (below ? "" : set("subHide", 1)) + (above ? "" : set("supHide", 1))) + hold("sub", below) + hold("sup", above) + "<m:e/>");
  }
  var over = { "^": "\u0302", "\u02c6": "\u0302", "~": "\u0303", "\u02dc": "\u0303", "\u02d9": "\u0307", "\u00a8": "\u0308", "\u2192": "\u20d7", "\u20d7": "\u20d7", "\u2190": "\u20d6", "\u2194": "\u20e1", "\u02d8": "\u0306", "\u02c7": "\u030c", "\u00b4": "\u0301", "`": "\u0300", "\u02da": "\u030a" };
  /* What stands above [base], or under it: a mark on it, a line, a brace, or something of its own */
  function mark(base, el, top) {
    var c = el ? trimmed(el) : "", up = top ? "top" : "bot";
    if (!el) return base;
    if (/^[\u00af\u203e\u0304\u0305_\u0332\u2212\u0331]$/.test(c) && el.localName === "mo") return hold("bar", hold("barPr", set("pos", up)) + hold("e", base));
    if (/^[\u23dc-\u23df]$/.test(c)) return hold("groupChr", hold("groupChrPr", set("chr", c) + set("pos", up)) + hold("e", base));
    if (top && over[c] && el.localName === "mo") return hold("acc", hold("accPr", set("chr", over[c])) + hold("e", base));
    return hold(top ? "limUpp" : "limLow", hold("e", base) + hold("lim", one(el)));
  }
  function one(el) {
    var k = el.children, n = el.localName, sign;
    function kid(i) { return k[i] ? one(k[i]) : ""; }
    if (/^(mi|mn|mo)$/.test(n)) return run(el);
    if (/^(mtext|ms)$/.test(n)) return run(el, true);
    if (/^(annotation|annotation-xml|mspace|maligngroup|malignmark|none|mprescripts)$/.test(n)) return "";
    if (n === "mfrac") return hold("f", (el.getAttribute("bevelled") === "true" ? hold("fPr", set("type", "skw")) : /^0(\D|$)/.test(el.getAttribute("linethickness") || "") ? hold("fPr", set("type", "noBar")) : "") + hold("num", kid(0)) + hold("den", kid(1)));
    if (/^(msub|msup|msubsup)$/.test(n) && (sign = big(k[0]))) return nary(sign, "subSup", n === "msup" ? "" : kid(1), n === "msub" ? "" : kid(n === "msup" ? 1 : 2));
    if (n === "msup") return hold("sSup", hold("e", kid(0)) + hold("sup", kid(1)));
    if (n === "msub") return hold("sSub", hold("e", kid(0)) + hold("sub", kid(1)));
    if (n === "msubsup") return hold("sSubSup", hold("e", kid(0)) + hold("sub", kid(1)) + hold("sup", kid(2)));
    if (n === "mmultiscripts") {
      var at = [].findIndex.call(k, function (c) { return c.localName === "mprescripts"; }), base = kid(0);
      if (at !== 1 && k.length > 2) base = hold("sSubSup", hold("e", base) + hold("sub", kid(1)) + hold("sup", kid(2)));
      return at < 0 ? base : hold("sPre", hold("sub", kid(at + 1)) + hold("sup", kid(at + 2)) + hold("e", base));
    }
    if (n === "msqrt") return hold("rad", hold("radPr", set("degHide", 1)) + "<m:deg/>" + hold("e", all(el)));
    if (n === "mroot") return hold("rad", hold("deg", kid(1)) + hold("e", kid(0)));
    if (n === "menclose") return /box/.test(el.getAttribute("notation") || "") ? hold("borderBox", hold("e", all(el))) : all(el);
    if (n === "mphantom") return hold("phant", hold("phantPr", set("show", 0)) + hold("e", all(el)));
    if (n === "munderover" || n === "munder" || n === "mover") {
      if ((sign = big(k[0]))) return nary(sign, "undOvr", n === "mover" ? "" : kid(1), n === "munder" ? "" : kid(n === "mover" ? 1 : 2));
      var out = n === "mover" ? kid(0) : mark(kid(0), k[1], false);
      return n === "munder" ? out : mark(out, k[n === "mover" ? 1 : 2], true);
    }
    if (n === "mtable") return hold("m", [].map.call(k, function (r) { return hold("mr", [].map.call(r.children, function (c) { return hold("e", all(c)); }).join("")); }).join(""));
    if (n === "mfenced") {
      var open = el.getAttribute("open"), close = el.getAttribute("close"), sep = el.getAttribute("separators");
      return hold("d", hold("dPr", set("begChr", open === null ? "(" : open.trim()) + set("sepChr", sep === null ? "," : sep.trim().charAt(0)) + set("endChr", close === null ? ")" : close.trim())) + [].map.call(k, function (c) { return hold("e", one(c)); }).join(""));
    }
    return all(el);
  }
  return '<m:oMath xmlns:m="' + VW_ODT_MATH + '">' + all(root) + "</m:oMath>";
}

/* ---- Pages ---- */

function vwOdtMaster(doc, name) {
  return doc.styles.masters.filter(function (m) { return vwOdfAttr(m, "style:name") === name; })[0] || doc.styles.masters.filter(function (m) { return vwOdfAttr(m, "style:name") === "Standard"; })[0] || doc.styles.masters[0] || null;
}

/* The header or footer [tag] of a page style as a part, by the id the document knows it by, or null */
function vwOdtHead(doc, master, tag) {
  var el = vwOdfKid(master, "style:" + tag), key = vwOdfAttr(master, "style:name") + "/" + tag;
  if (!el || vwOdfAttr(el, "style:display") === "false") return null;
  if (doc.heads[key] === undefined) {
    var kind = /^header/.test(tag) ? "header" : "footer", part = doc.parts.part(kind + ++doc.pageParts + ".xml", kind === "header" ? "header" : "footer"), out = [];
    // A header can be in three parts, across
    var regions = vwOdfKids(el).filter(function (r) { return /^style:region-/.test(vwOdfName(r)); });
    (regions.length ? regions : [el]).forEach(function (r) { vwOdtBlocks(doc, r, { out: out, part: part, scope: "styles", inShape: true, frame: "" }); });
    // The space between it and the page's text, which one that grows with its words keeps
    var set = vwOdfKid(vwOdfKid(doc.styles.layouts[vwOdfAttr(master, "style:page-layout-name")], "style:" + kind + "-style"), "style:header-footer-properties"), edge = out[kind === "header" ? out.length - 1 : 0];
    var gap = vwOdfPt(vwOdfAttr(set, kind === "header" ? "fo:margin-bottom" : "fo:margin-top")) || 0, name = kind === "header" ? "after" : "before";
    if (gap && !doc.byWord && edge && typeof edge === "object") {
      var had = new RegExp('(<w:spacing [^>]*w:' + name + '=")(-?\\d+)').exec(edge.pr);
      if (had) edge.pr = edge.pr.replace(had[0], had[1] + (+had[2] + vwOdtTwips(gap)));
      else if (/<w:spacing /.test(edge.pr)) edge.pr = edge.pr.replace("<w:spacing ", "<w:spacing w:" + name + '="' + vwOdtTwips(gap) + '" ');
      else edge.pr += "<w:spacing w:" + name + '="' + vwOdtTwips(gap) + '"/>';
    }
    part.write("<w:" + (kind === "header" ? "hdr" : "ftr") + VW_WORD_SPACES + ">" + vwOdtWritten(out, true) + "</w:" + (kind === "header" ? "hdr" : "ftr") + ">");
    doc.heads[key] = doc.body.rel(kind, part.name);
  }
  return doc.heads[key];
}

function vwOdtPage(doc, page) {
  var master = vwOdtMaster(doc, page.master), follow = master && vwOdfAttr(master, "style:next-style-name"), first = null, refs = "";
  // A page style that gives way to another after a page is that one's first page
  if (follow && follow !== vwOdfAttr(master, "style:name") && vwOdtMaster(doc, follow)) { first = master; master = vwOdtMaster(doc, follow); }
  var layout = doc.styles.layouts[vwOdfAttr(master, "style:page-layout-name")], read = layout ? doc.styles.read(layout) : {}, p = read.page || {};
  function pt(name, other) { var v = vwOdfPt(p[name]); return v === null ? other : v; }
  var w = pt("fo:page-width", 595.3), h = pt("fo:page-height", 841.9), m = VW_ODF_SIDES.reduce(function (all, side) { all[side] = pt("fo:margin-" + side, 56.7) + pt("fo:padding-" + side, 0); return all; }, {});
  function room(kind) {
    var el = vwOdfKid(master, "style:" + kind), set = vwOdfKid(vwOdfKid(layout, "style:" + kind + "-style"), "style:header-footer-properties");
    if (!el && !(first && vwOdfKid(first, "style:" + kind)) || !set || el && vwOdfAttr(el, "style:display") === "false") return 0;
    return (vwOdfPt(vwOdfAttr(set, "fo:min-height")) || vwOdfPt(vwOdfAttr(set, "svg:height")) || 0) + (vwOdfPt(vwOdfAttr(set, kind === "header" ? "fo:margin-bottom" : "fo:margin-top")) || 0);
  }
  var above = room("header"), below = room("footer");
  doc.wide = w - m.left - m.right;
  function ref(m1, tag, type, kind) {
    var id = m1 && vwOdtHead(doc, m1, tag);
    if (id) refs += "<w:" + kind + 'Reference w:type="' + type + '" r:id="' + id + '"/>';
    return id;
  }
  ["header", "footer"].forEach(function (kind) {
    ref(master, kind, "default", kind);
    if (ref(master, kind + "-left", "even", kind)) doc.even = true;
    if (first) ref(first, kind, "first", kind);
    else if (ref(master, kind + "-first", "first", kind)) page.first = true;
  });
  var columns = page.columns || read.columns, many = columns ? vwOdfCount(columns, "fo:column-count", 1) : 1, cols = "";
  if (many > 1) {
    var gap = vwOdfPt(vwOdfAttr(columns, "fo:column-gap")), list = vwOdfKids(columns, "style:column"), sum = 0, spans = list.map(function (c) { var n = parseFloat(vwOdfAttr(c, "style:rel-width")) || 1; sum += n; return n; });
    var ends = list.map(function (c) { return [vwOdfPt(vwOdfAttr(c, "fo:start-indent")) || 0, vwOdfPt(vwOdfAttr(c, "fo:end-indent")) || 0]; }), even = spans.every(function (n) { return Math.abs(n - spans[0]) / spans[0] < 0.02; });
    if (gap === null && ends.length > 1) gap = ends[0][1] + ends[1][0];
    cols = '<w:cols w:num="' + many + '" w:space="' + vwOdtTwips(gap || 0) + '"' + (vwOdfKid(columns, "style:column-sep") && vwOdfAttr(vwOdfKid(columns, "style:column-sep"), "style:style") !== "none" ? ' w:sep="1"' : "") +
      (even || list.length !== many ? "/>" : ' w:equalWidth="0">' + spans.map(function (n, i) { return '<w:col w:w="' + vwOdtTwips(doc.wide * n / sum - ends[i][0] - ends[i][1]) + '" w:space="' + (i < many - 1 ? vwOdtTwips(ends[i][1] + ends[i + 1][0]) : 0) + '"/>'; }).join("") + "</w:cols>");
  }
  var edges = vwOdtEdges(p, VW_ODF_SIDES, true).replace(/<w:\w+ w:val="nil"\/>/g, "");
  var format = VW_ODT_NUMBERS[p["style:num-format"]];
  return "<w:sectPr>" + refs + '<w:type w:val="' + (page.start || "nextPage") + '"/><w:pgSz w:w="' + vwOdtTwips(w) + '" w:h="' + vwOdtTwips(h) + '"' + (w > h ? ' w:orient="landscape"' : "") + '/><w:pgMar w:top="' + vwOdtTwips(m.top + above) + '" w:right="' + vwOdtTwips(m.right) + '" w:bottom="' + vwOdtTwips(m.bottom + below) + '" w:left="' + vwOdtTwips(m.left) +
    '" w:header="' + vwOdtTwips(m.top) + '" w:footer="' + vwOdtTwips(m.bottom) + '" w:gutter="0"/>' + (edges ? '<w:pgBorders w:offsetFrom="text">' + edges + "</w:pgBorders>" : "") + (page.number || format && format !== "decimal" ? "<w:pgNumType" + (format && format !== "decimal" ? ' w:fmt="' + format + '"' : "") + (page.number ? ' w:start="' + page.number + '"' : "") + "/>" : "") + cols +
    (first || page.first ? "<w:titlePg/>" : "") + "</w:sectPr>";
}

/* ---- The file ---- */

/* The bytes of a .docx of the .odt in [buffer], or of the one file of XML some keep it in */
function vwOdtAsDocx(buffer) {
  var zipped = new Uint8Array(buffer, 0, 1)[0] === 0x50, texts = {}, zip = null;
  return (zipped ? JSZip.loadAsync(buffer).then(function (z) {
    zip = z;
    return Promise.all(Object.keys(z.files).filter(function (n) { return /\.xml$/.test(n); }).map(function (n) {
      if (z.files[n]._data && z.files[n]._data.uncompressedSize > VW_ODF_MOST) throw new Error("This document is too large to open here.");
      return z.file(n).async("string").then(function (t) { texts[n] = t; });
    }));
  }) : Promise.resolve().then(function () { texts["content.xml"] = texts["styles.xml"] = new TextDecoder().decode(buffer); })).then(function () {
    if (/<manifest:encryption-data[\s>]/.test(texts["META-INF/manifest.xml"] || "")) throw new Error("This document is protected by a password, and this viewer cannot open password-protected OpenDocument files.");
    if (!texts["content.xml"]) throw new Error("This file has no document inside it.");
    // The bytes of pictures, where one is cut: how much depends on how large it is of itself
    var bytes = {}, cut = /fo:clip="rect\([^)"]*[1-9]/.test(texts["content.xml"] + (texts["styles.xml"] || ""));
    return Promise.all(!zip ? [] : Object.keys(zip.files).filter(function (n) { return !zip.files[n].dir && !/\.(xml|rdf|bin)$|^(mimetype|Thumbnails\/|Configurations2\/)/.test(n); }).map(function (n) {
      return zip.file(n).async("uint8array").then(function (b) { bytes[n] = { kind: vwOdfPictureKind(b, n), b: cut ? b : null }; }, function () {});
    })).then(function () { return vwOdtDocument(texts, zip, bytes); });
  });
}

function vwOdtDocument(texts, zip, bytes) {
  var content = vwOdfParse(texts["content.xml"], "text"), looks = texts["styles.xml"] ? vwOdfParse(texts["styles.xml"], "styles") : null, text = vwOdfAll(content, "office:text")[0];
  if (!text) throw new Error("This is not an OpenDocument text document.");
  var parts = new VwWordParts(), doc = {
    styles: new VwOdfStyles(content, looks), parts: parts, body: parts.part("document.xml", "document.main"), texts: texts, abstracts: [], nums: [], kinds: {}, firsts: {}, listOf: {}, lastOf: {}, outline: 0, spans: {}, notes: { footnote: [], endnote: [] },
    noteLooks: {}, waiting: [], heads: {}, pageParts: 0, page: { master: "Standard", start: "nextPage", columns: null }, ended: 0, turn: null, marks: 0, drawn: 0, charts: 0, repeats: VW_ODT_REPEATS, wide: 468, even: false,
    byWord: /<meta:generator>[^<]*Microsoft/.test(texts["meta.xml"] || ""), tabsFromIndent: !/config:name="TabsRelativeToIndent"[^>]*>\s*false/.test(texts["settings.xml"] || "")
  };
  var base = doc.styles.get("content", "paragraph", "");
  doc.size = vwOdfPt((base.text || {})["fo:font-size"]);
  [looks, content].forEach(function (d) {
    vwOdfAll(d, "text:notes-configuration").forEach(function (n) {
      doc.noteLooks[vwOdfAttr(n, "text:note-class") || "footnote"] = { inText: vwOdfAttr(n, "text:citation-body-style-name"), inNote: vwOdfAttr(n, "text:citation-style-name"), format: VW_ODT_NUMBERS[vwOdfAttr(n, "style:num-format")], start: vwOdfCount(n, "text:start-value", 0), again: vwOdfAttr(n, "text:start-numbering-at") };
    });
  });

  /* The picture an element names, or holds: { key, kind, content } */
  function pictureOf(image) {
    var held = vwOdfKid(image, "office:binary-data");
    if (held) {
      try {
        var raw = atob(held.textContent.replace(/\s+/g, "")), b = new Uint8Array(raw.length);
        for (var i = 0; i < raw.length; i++) b[i] = raw.charCodeAt(i);
        return { key: "held" + (held.vwKey = held.vwKey || ++doc.drawn), kind: vwOdfPictureKind(b, ""), content: b, b: b };
      } catch (e) {
        return null;
      }
    }
    var path = (vwOdfAttr(image, "xlink:href") || "").replace(/^\.\//, ""), got = bytes[path];
    return got && got.kind ? { key: path, kind: got.kind, content: function () { return zip.file(path).async("uint8array"); }, b: got.b } : null;
  }
  doc.shapes = new VwOdfShapes({
    sheet: false, styles: doc.styles,
    picture: function (image) {
      var p = pictureOf(image);
      return p ? doc.drawing.part.picture(p.key, { name: p.kind, content: p.content }) : null;
    },
    bytes: function (image) { return (pictureOf(image) || {}).b; },
    text: function (node) {
      var out = [];
      vwOdtBlocks(doc, node, { out: out, part: doc.drawing.part, scope: doc.drawing.scope, inShape: true, frame: "" });
      return out.length ? vwOdtWritten(out, true) : "";
    },
    chart: function (object) {
      var path = (vwOdfAttr(object, "xlink:href") || "").replace(/^\.\//, "").replace(/\/?$/, "/"), xml = texts[path + "content.xml"];
      if (!xml || !/<chart:chart[\s>]/.test(xml)) return null;
      try {
        var made = vwOdfChart(vwOdfParse(xml, "chart"), texts[path + "styles.xml"] ? vwOdfParse(texts[path + "styles.xml"], "chart") : null, vwOdfDataCode, doc.byWord);
        if (!made) return null;
        var name = "charts/chart" + ++doc.charts + ".xml";
        parts.files["word/" + name] = made;
        return doc.drawing.part.rel("chart", name);
      } catch (e) {
        console.warn("odt: chart", e);
        return null;
      }
    }
  });

  var styles = vwOdtStyles(doc), blocks = [];
  vwOdtBlocks(doc, text, { out: blocks, part: doc.body, scope: "content", top: true, frame: "" });
  if (doc.waiting.length) vwOdtParagraph(doc, content.createElementNS(VW_ODF_URIS.text, "p"), { out: blocks, part: doc.body, scope: "content", top: true, frame: "" });
  var end = vwOdtPage(doc, doc.page);
  ["footnote", "endnote"].forEach(function (kind) {
    var store = doc.notes[kind];
    if (!store.length) return;
    store.part.write("<w:" + kind + "s" + VW_WORD_SPACES + ">" + store.join("") + "</w:" + kind + "s>");
    doc.body.rel(kind + "s", kind + "s.xml");
  });
  function rest(name, xml) {
    parts.part(name + ".xml", name).write("<w:" + name + VW_WORD_SPACES + ">" + xml + "</w:" + name + ">");
    doc.body.rel(name, name + ".xml");
  }
  rest("styles", styles);
  if (doc.nums.length) rest("numbering", doc.abstracts.join("") + doc.nums.join(""));
  function notes(kind, other) {
    var n = doc.noteLooks[kind] || {};
    return "<w:" + kind + 'Pr><w:numFmt w:val="' + (n.format || other) + '"/>' + (n.start ? '<w:numStart w:val="' + (n.start + 1) + '"/>' : "") + (n.again === "page" ? '<w:numRestart w:val="eachPage"/>' : "") + "</w:" + kind + "Pr>";
  }
  rest("settings", (doc.even ? "<w:evenAndOddHeaders/>" : "") + '<w:defaultTabStop w:val="' + vwOdtTwips(vwOdfPt((base.para || {})["style:tab-stop-distance"]) || 36) + '"/>' + notes("footnote", "decimal") + notes("endnote", "lowerRoman") +
    '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>');
  var ground = null, master = vwOdtMaster(doc, "Standard"), layout = master && doc.styles.layouts[vwOdfAttr(master, "style:page-layout-name")];
  if (layout) ground = vwOdfHex((doc.styles.read(layout).page || {})["fo:background-color"]);
  doc.body.write("<w:document" + VW_WORD_SPACES + ">" + (ground && ground !== "FFFFFF" ? '<w:background w:color="' + ground + '"/>' : "") + "<w:body>" + vwOdtWritten(blocks) + end + "</w:body></w:document>");
  return parts.zip();
}
