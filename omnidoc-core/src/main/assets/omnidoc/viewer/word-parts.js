"use strict";

/*
 * A Word document put together as the parts a .docx has. The readers of .doc and .rtf files write
 * what they read as WordprocessingML with this, and the page then draws it as it does any .docx:
 * with Word's pages, headers, notes, columns, lists and shapes.
 */

var VW_WORD_SPACES = ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
  ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"' +
  ' xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"';
var VW_WORD_RELATION = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
var VW_WORD_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.";

/* What both files number, in the order they number it */
var VW_WORD_LINES = ("none single thick double single dotted dashed dotDash dotDotDash triple thinThickSmallGap thickThinSmallGap thinThickThinSmallGap " +
  "thinThickMediumGap thickThinMediumGap thinThickThinMediumGap thinThickLargeGap thickThinLargeGap thinThickThinLargeGap wave doubleWave " +
  "dashSmallGap dashDotStroked threeDEmboss threeDEngrave outset inset").split(" ");
var VW_WORD_SHADES = ("clear solid pct5 pct10 pct20 pct25 pct30 pct40 pct50 pct60 pct70 pct75 pct80 pct90 horzStripe vertStripe reverseDiagStripe diagStripe " +
  "horzCross diagCross thinHorzStripe thinVertStripe thinReverseDiagStripe thinDiagStripe thinHorzCross thinDiagCross").split(" ").concat(
  [, , , , , , , , , "pct5", "pct10", "pct12", "pct15", "pct20", "pct20", "pct25", "pct30", "pct35", "pct37", "pct40", "pct45", "pct50", "pct50", "pct55", "pct60",
    "pct62", "pct65", "pct70", "pct70", "pct75", "pct80", "pct85", "pct87", "pct90", "pct95", "pct95"]);
var VW_WORD_NUMBERS = ("decimal upperRoman lowerRoman upperLetter lowerLetter ordinal cardinalText ordinalText hex chicago ideographDigital japaneseCounting " +
  "aiueo iroha decimalFullWidth decimalHalfWidth japaneseLegal japaneseDigitalTenThousand decimalEnclosedCircle decimalFullWidth2 aiueoFullWidth " +
  "irohaFullWidth decimalZero bullet ganada chosung decimalEnclosedFullstop decimalEnclosedParen decimalEnclosedCircleChinese ideographEnclosedCircle " +
  "ideographTraditional ideographZodiac ideographZodiacTraditional taiwaneseCounting ideographLegalTraditional taiwaneseCountingThousand " +
  "taiwaneseDigital chineseCounting chineseLegalSimplified chineseCountingThousand decimal koreanDigital koreanCounting koreanLegal koreanDigital2 " +
  "hebrew1 arabicAlpha hebrew2 arabicAbjad hindiVowels hindiConsonants hindiNumbers hindiCounting thaiLetters thaiNumbers thaiCounting " +
  "vietnameseCounting numberInDash russianLower russianUpper").split(" ");

/* Languages by the number Windows has for them, those whose hyphens and quotes the page may go by */
var VW_WORD_LANGUAGES = { 0x401: "ar-SA", 0x402: "bg-BG", 0x403: "ca-ES", 0x404: "zh-TW", 0x405: "cs-CZ", 0x406: "da-DK", 0x407: "de-DE", 0x408: "el-GR", 0x409: "en-US", 0x40A: "es-ES", 0x40B: "fi-FI",
  0x40C: "fr-FR", 0x40D: "he-IL", 0x40E: "hu-HU", 0x410: "it-IT", 0x411: "ja-JP", 0x412: "ko-KR", 0x413: "nl-NL", 0x414: "nb-NO", 0x415: "pl-PL", 0x416: "pt-BR", 0x418: "ro-RO", 0x419: "ru-RU", 0x41A: "hr-HR",
  0x41B: "sk-SK", 0x41D: "sv-SE", 0x41E: "th-TH", 0x41F: "tr-TR", 0x420: "ur-PK", 0x422: "uk-UA", 0x424: "sl-SI", 0x429: "fa-IR", 0x42A: "vi-VN", 0x439: "hi-IN", 0x445: "bn-IN", 0x449: "ta-IN", 0x44A: "te-IN",
  0x804: "zh-CN", 0x807: "de-CH", 0x809: "en-GB", 0x80A: "es-MX", 0x80C: "fr-BE", 0x816: "pt-PT", 0xC07: "de-AT", 0xC09: "en-AU", 0xC0A: "es-ES", 0xC0C: "fr-CA", 0x1009: "en-CA", 0x4009: "en-IN" };

function vwWordLanguage(n) {
  return VW_WORD_LANGUAGES[n] || null;
}

function vwWordNumber(n) {
  return n === 255 ? "none" : VW_WORD_NUMBERS[n] || "decimal";
}

/*
 * Properties as elements. [props] holds each by its name: its attributes; or a string, written as
 * it is; or { kids: more of them }. One that is null is left out.
 */
function vwWordProps(props) {
  var out = "";
  for (var name in props) {
    var p = props[name];
    if (p === null || p === undefined || name.charAt(0) === "$") continue;
    if (typeof p === "string") out += p;
    else if (p.kids) {
      var inner = vwWordProps(p.kids);
      if (inner) out += "<w:" + name + ">" + inner + "</w:" + name + ">";
    } else {
      out += "<w:" + name;
      for (var a in p) if (p[a] !== null && p[a] !== undefined) out += " w:" + a + '="' + (typeof p[a] === "string" ? vwXmlEscape(p[a]) : p[a]) + '"';
      out += "/>";
    }
  }
  return out;
}

function vwWordHolds(name, inner) {
  return inner ? "<w:" + name + ">" + inner + "</w:" + name + ">" : "";
}

/* The attributes [more] put into the property [name] beside those it has */
function vwWordPut(props, name, more) {
  var had = props[name];
  if (!had || typeof had === "string") had = props[name] = {};
  for (var a in more) had[a] = more[a];
}

/* ---- Parts ---- */

function VwWordParts() {
  this.files = {};
  this.types = "";
  this.media = {};
  this.pictures = 0;
}

/* A part that can point at others: [name] its path under word/, [type] what it is */
VwWordParts.prototype.part = function (name, type) {
  var self = this, known = {}, list = [], xml = "";
  return {
    name: name,
    /* The id by which this part knows [target], given it if it has none */
    rel: function (kind, target, outside) {
      var key = kind + " " + target;
      if (!known[key]) {
        known[key] = "rId" + (list.length + 1);
        list.push('<Relationship Id="' + known[key] + '" Type="' + VW_WORD_RELATION + kind + '" Target="' + vwXmlEscape(target) + '"' + (outside ? ' TargetMode="External"' : "") + "/>");
      }
      return known[key];
    },
    /* The same of a picture: { name: its kind, content: its bytes, or a function that answers them later } */
    picture: function (key, picture) {
      if (!self.media[key]) {
        self.media[key] = "media/image" + ++self.pictures + "." + picture.name;
        self.files["word/" + self.media[key]] = picture.content;
      }
      return this.rel("image", self.media[key]);
    },
    write: function (content) {
      xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + content;
      self.files["word/" + name] = xml;
      self.types += '<Override PartName="/word/' + name + '" ContentType="' + VW_WORD_TYPE + type + '+xml"/>';
      if (list.length) self.files["word/_rels/" + name + ".rels"] = vwWordRelations(list.join(""));
    }
  };
};

function vwWordRelations(list) {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + list + "</Relationships>";
}

/* All of it as the bytes of a .docx. A picture that cannot be had is left out by itself. */
VwWordParts.prototype.zip = function () {
  var zip = new JSZip(), files = this.files;
  zip.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="svg" ContentType="image/svg+xml"/>' + this.types + "</Types>");
  zip.file("_rels/.rels", vwWordRelations('<Relationship Id="rId1" Type="' + VW_WORD_RELATION + 'officeDocument" Target="word/document.xml"/>'));
  return Promise.all(Object.keys(files).map(function (path) {
    var content = files[path];
    return Promise.resolve(typeof content === "function" ? content() : content).then(function (bytes) {
      if (bytes) zip.file(path, bytes);
    }, function () {});
  })).then(function () { return zip.generateAsync({ type: "arraybuffer", compression: "STORE" }); });
};

/* ---- Drawings ---- */

/*
 * A shape as VwArtWriter makes one, in the names Word has for its own. The two differ in what holds
 * a shape, and in a group, which is called otherwise where it is not in another.
 */
function vwWordShape(xml) {
  return xml.replace(/<(\/?)wps:sp>/g, "<$1wps:wsp>").replace(/<(\/?)wps:(pic|nvPicPr|cNvPicPr|blipFill)([\s>\/])/g, "<$1pic:$2$3")
    .replace(/<wps:nvSpPr>[^]*?<\/wps:nvSpPr>/g, "<wps:cNvSpPr/>").replace(/<(\/?)wps:(grpSp|grpSpPr|nvGrpSpPr|cNvGrpSpPr)([\s>\/])/g, "<$1wpg:$2$3")
    .replace(/^<wpg:grpSp>([^]*)<\/wpg:grpSp>$/, "<wpg:wgp>$1</wpg:wgp>");
}

var VW_WORD_GRAPHIC = { wsp: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape", wgp: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup", pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  chart: "http://schemas.openxmlformats.org/drawingml/2006/chart" };

/*
 * The run's drawing around such a shape. [at] says where it goes: w and h, its size in EMU, and for one
 * that does not stand in the line x and y, each { from, align, at }, wrap, side, polygon, behind, order
 * and dist, the room about it from the top round.
 */
function vwWordDrawing(shape, at, id) {
  var kind = /^<\w+:(\w+)/.exec(shape);
  if (!kind || !VW_WORD_GRAPHIC[kind[1]]) return "";
  var size = '<wp:extent cx="' + Math.max(0, Math.round(at.w)) + '" cy="' + Math.max(0, Math.round(at.h)) + '"/>';
  var graphic = '<wp:docPr id="' + id + '" name="Drawing ' + id + '"/><a:graphic><a:graphicData uri="' + VW_WORD_GRAPHIC[kind[1]] + '">' + shape + "</a:graphicData></a:graphic>";
  if (!at.x) return '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' + size + graphic + "</wp:inline></w:drawing>";
  function place(name, p) {
    return "<wp:position" + name + ' relativeFrom="' + p.from + '">' + (p.align ? "<wp:align>" + p.align + "</wp:align>" : "<wp:posOffset>" + Math.round(p.at) + "</wp:posOffset>") + "</wp:position" + name + ">";
  }
  var d = at.dist || [0, 114300, 0, 114300], wrap = at.wrap || "None", polygon = "";
  if (/Tight|Through/.test(wrap)) {
    var ring = [];
    for (var a = 0; a <= 24; a++) ring.push([Math.round(10800 - 10800 * Math.cos(a * Math.PI / 12)), Math.round(10800 - 10800 * Math.sin(a * Math.PI / 12))]);
    var points = at.polygon && at.polygon.length > 2 ? at.polygon : at.round ? ring : [[0, 0], [0, 21600], [21600, 21600], [21600, 0], [0, 0]];
    polygon = '<wp:wrapPolygon edited="0">' + points.map(function (p, i) { return "<wp:" + (i ? "lineTo" : "start") + ' x="' + p[0] + '" y="' + p[1] + '"/>'; }).join("") + "</wp:wrapPolygon>";
  }
  return '<w:drawing><wp:anchor distT="' + d[0] + '" distR="' + d[1] + '" distB="' + d[2] + '" distL="' + d[3] + '" simplePos="0" relativeHeight="' + at.order + '" behindDoc="' + (at.behind ? 1 : 0) + '" locked="0" layoutInCell="' +
    (at.outOfCell ? 0 : 1) + '" allowOverlap="1"><wp:simplePos x="0" y="0"/>' + place("H", at.x) + place("V", at.y) + size + "<wp:wrap" + wrap + (/None|TopAndBottom/.test(wrap) ? "" : ' wrapText="' + (at.side || "bothSides") + '"') + ">" + polygon + "</wp:wrap" + wrap + ">" +
    graphic + "</wp:anchor></w:drawing>";
}

/* A colour the way both files number one, red in its lowest byte, as six digits */
function vwWordHex(v) {
  return ((1 << 24) + ((v & 255) << 16) + (v & 0xFF00) + (v >>> 16 & 255)).toString(16).slice(1).toUpperCase();
}

/*
 * The shapes Office 2007 or later wrote hold their newer form too, each in a zip of its own, whose
 * bytes are [blobs]. Answers, later, the parts of each by its key.
 */
function vwWordOpenShapes(blobs) {
  var out = {};
  if (window.vwArtPlain) return Promise.resolve(out);
  return Promise.all(blobs.map(function (d) {
    return JSZip.loadAsync(d).then(function (zip) {
      var parts = {}, names = Object.keys(zip.files).filter(function (n) { return !zip.files[n].dir; });
      return Promise.all(names.map(function (n) {
        return zip.file(n).async(/\.(xml|rels)$/.test(n) ? "string" : "uint8array").then(function (v) { parts[n.toLowerCase()] = v; });
      })).then(function () { out[vwWordShapeKey(d)] = parts; });
    }).catch(function () {});
  })).then(function () { return out; });
}

/* What such bytes are known by: where they are in the file */
function vwWordShapeKey(d) {
  return d.vwKey || d.byteOffset;
}

/*
 * What writes shapes for [part]. [modern] is what vwWordOpenShapes answered, and [host] what the file
 * knows of them: colour(v) its six digits, or null; blip(n) its picture; text(node, props) the paragraphs in it.
 */
function vwWordArtWriter(part, modern, host) {
  function side(props, id, other) { return props[id] ? props[id].v | 0 : other; }
  function held(node, props) {
    var words = host.text(node, props);
    return words && "<wps:txbx><w:txbxContent>" + words + "</w:txbxContent></wps:txbx>";
  }
  return new VwArtWriter({
    ns: "wps", plain: !!window.vwArtPlain,
    colour: function (v) {
      var hex = host.colour(v);
      return hex ? '<a:srgbClr val="' + hex + '"/>' : null;
    },
    blip: function (n) {
      var p = host.blip(n);
      return p ? part.picture("art" + n, p) : null;
    },
    text: function (node, props) {
      var anchor = side(props, 0x87, 0);
      return held(node, props) + '<wps:bodyPr rot="0" vert="' + ({ 1: "vert", 2: "vert270", 3: "vert", 5: "vert" }[side(props, 0x88, 0)] || "horz") + '" wrap="' + (side(props, 0x85, 0) === 2 ? "none" : "square") + '" lIns="' + side(props, 0x81, 91440) + '" tIns="' + side(props, 0x82, 45720) +
        '" rIns="' + side(props, 0x83, 91440) + '" bIns="' + side(props, 0x84, 45720) + '" anchor="' + (["t", "ctr", "b", "t", "ctr", "b"][anchor] || "t") + '" anchorCtr="' + (anchor > 2 && anchor < 6 ? 1 : 0) + '">' +
        (side(props, 0xBF, 0) & 2 ? "<a:spAutoFit/>" : "<a:noAutofit/>") + "</wps:bodyPr>";
    },
    modern: function (bytes, frame, props, node) {
      var key = vwWordShapeKey(bytes), parts = modern[key], xml = parts && parts["drs/e2odoc.xml"], m = /<(wps:wsp|pic:pic)[\s>][^]*<\/\1>/.exec(xml || "");
      if (!m) return null;
      var rels = {}, re = /<Relationship\s[^>]*>/g, one, text = held(node, props);
      while ((one = re.exec(parts["drs/_rels/e2odoc.xml.rels"] || ""))) {
        var id = /\sId="([^"]*)"/.exec(one[0]), target = /\sTarget="([^"]*)"/.exec(one[0]), path = target && ("drs/" + target[1]).replace(/^drs\/\//, "").replace(/[^\/]+\/\.\.\//g, "").toLowerCase();
        if (id && parts[path]) rels[id[1]] = part.picture("own" + key + path, { name: path.replace(/^.*\./, ""), content: parts[path] });
      }
      return m[0].replace(/<a:xfrm[^]*?<\/a:xfrm>/, function () { return frame; }).replace(/<wps:(txbx|linkedTxbx)(\s[^>]*)?(\/>|>[^]*?<\/wps:\1>)/, function () { return text; })
        .replace(/(\sr:(?:embed|link|id|pict)=")([^"]*)"/g, function (all, head, id) { return head + (rels[id] || "") + '"'; });
    }
  });
}

/*
 * The shape or group [node] as a drawing beside the text. [spot] is what the text says of where it goes:
 * x, y, w and h in twentieths of a point, and in the file's own numbers what x and y count from, wrap and
 * side; and behind and order. The shape itself can say better.
 */
function vwWordFloating(part, node, spot, id) {
  var head = node.t === 0xF003 ? node.kids[0] : node, props = vwArtProps(head), w = spot.w * 635, h = spot.h * 635;
  function v(id, other) { return props[id] ? props[id].v | 0 : other; }
  var x = { from: ["margin", "page", "column", "character"][v(0x390, spot.acrossFrom)] || "column", align: [null, "left", "center", "right", "inside", "outside"][v(0x38F, 0)], at: spot.x * 635 };
  var y = { from: ["margin", "page", "paragraph", "line"][v(0x392, spot.downFrom)] || "paragraph", align: [null, "top", "center", "bottom", "inside", "outside"][v(0x391, 0)], at: spot.y * 635 };
  var outline = vwArtList(props[0x383]), kind = (vwArtKid(head, 0xF00A) || {}).n, at = {
    w: w, h: h, x: x, y: y, order: spot.order, behind: spot.behind || part.writer.says(props, 0x3BF, 0x20, false), wrap: { 0: "Square", 1: "TopAndBottom", 2: "Square", 4: "Tight", 5: "Through" }[spot.wrap], side: ["bothSides", "left", "right", "largest"][spot.side],
    polygon: outline.map(function (p) { return outline.size === 8 ? [p.i32(), p.i32()] : [p.i16(), p.i16()]; }), dist: [v(0x385, 0), v(0x386, 114300), v(0x387, 0), v(0x384, 114300)],
    round: kind === 3 || kind === 120,
    outOfCell: props[0x3BF] && props[0x3BF].v & 0x80000000 && !(props[0x3BF].v & 0x8000)
  };
  if (node === head && vwWordIsWordArt(node, props)) return vwWordWordArt(part.writer, node, props, at);
  var made = vwWordShape(part.writer.shape(node, { x: 0, y: 0, w: w, h: h }));
  return made ? vwWordDrawing(made, at, id) : "";
}

/* Whether a shape is WordArt of the kind before Office 2007: words stretched over its box */
function vwWordIsWordArt(node, props) {
  var own = vwArtKid(node, 0xF00A);
  return !!own && own.n >= 136 && own.n <= 175 && !!props[0xC0];
}

/* Such a shape as the VML a .docx keeps it in, [at] as vwWordDrawing has it */
function vwWordWordArt(writer, node, props, at) {
  var type = vwArtKid(node, 0xF00A).n, turn = (vwArtSigned(props, 4, 0) / 65536 % 360 + 360) % 360, flags = new VwBytes(vwArtKid(node, 0xF00A).d, 4).u32();
  function words(id) { return props[id] && props[id].d ? new VwBytes(props[id].d).chars(props[id].d.length >> 1, true).replace(/\0+$/, "") : ""; }
  function ink(id, other) {
    var m = /val="(\w{6})"/.exec(writer.colour(vwArtNum(props, id, other), props) || "");
    return m ? "#" + m[1] : "black";
  }
  function pt(v) { return Math.round(v / 127) / 100 + "pt"; }
  var w = at.w, h = at.h, style = at.x ? "position:absolute;z-index:" + (at.behind ? at.order - 2147483648 : at.order) + ";margin-left:" + pt(at.x.at) + ";margin-top:" + pt(at.y.at) +
    ";mso-position-horizontal-relative:" + (/margin|page/.test(at.x.from) ? at.x.from : "text") + ";mso-position-vertical-relative:" + (/margin|page/.test(at.y.from) ? at.y.from : "text") +
    (at.x.align ? ";mso-position-horizontal:" + at.x.align : "") + (at.y.align ? ";mso-position-vertical:" + at.y.align : "") + ";" : "";
  style += "width:" + pt(w) + ";height:" + pt(h) + (turn ? ";rotation:" + Math.round(turn) : "") + (flags & 0xC0 ? ";flip:" + (flags & 0x40 ? "x" : "") + (flags & 0x80 ? "y" : "") : "");
  var fade = vwArtNum(props, 0x182, 65536), filled = writer.says(props, 0x1BF, 0x10, true), lined = writer.says(props, 0x1FF, 8, true);
  return '<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" type="#_x0000_t' + type + '" style="' + style + '"' + (filled ? ' fillcolor="' + ink(0x181, 0xFFFFFF) + '"' : ' filled="f"') + (lined ? ' strokecolor="' + ink(0x1C0, 0) + '" strokeweight="' + pt(vwArtNum(props, 0x1CB, 9525)) + '"' : ' stroked="f"') + ">" +
    (fade < 65536 ? '<v:fill opacity="' + fade + 'f"/>' : "") + '<v:textpath style="font-family:' + vwXmlEscape("'" + words(0xC5) + "'") + (writer.says(props, 0xFF, 0x20, false) ? ";font-weight:bold" : "") + (writer.says(props, 0xFF, 0x10, false) ? ";font-style:italic" : "") +
    '" string="' + vwXmlEscape(words(0xC0)) + '"/>' + (at.wrap && at.wrap !== "None" ? '<w10:wrap xmlns:w10="urn:schemas-microsoft-com:office:word" type="' + at.wrap.charAt(0).toLowerCase() + at.wrap.slice(1) + '"/>' : "") + "</v:shape></w:pict>";
}

/* A picture by itself, in its own size [w] by [h] in EMU; [cut] what is cropped of each side, from the left, in shares */
function vwWordPicture(rel, w, h, cut, look) {
  return '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + rel + '"/><a:srcRect' +
    (cut ? ["l", "t", "r", "b"].map(function (k, i) { return cut[i] ? " " + k + '="' + Math.round(cut[i] * 1e5) + '"' : ""; }).join("") : "") +
    '/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + Math.round(w) + '" cy="' + Math.round(h) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + (look || "") + "</pic:spPr></pic:pic>";
}

/* ---- Tables ---- */

/*
 * A table from its rows, whose cells the two files give by where their edges are and not by columns.
 * [rows] are { edges: in twentieths of a point, cells: [{ xml, props, across }], props }, across
 * marking a cell that is one with that before it. [gap] is the room beside a cell's text.
 */
function vwWordTable(rows, props, gap) {
  var all = [], grid = [];
  rows.forEach(function (row) { all.push.apply(all, row.edges.slice(0, row.cells.length + 1)); });
  // Edges a hair apart are one
  all.sort(function (a, b) { return a - b; }).forEach(function (e) { if (!grid.length || e - grid[grid.length - 1] > 10) grid.push(e); });
  function column(e) {
    var best = 0;
    for (var i = 1; i < grid.length; i++) if (Math.abs(grid[i] - e) < Math.abs(grid[best] - e)) best = i;
    return best;
  }
  // Which side one that runs from the right is at is said of the page here, and of the way it runs in a .docx
  if (props.bidiVisual) props.jc = props.jc && props.jc.val === "center" ? props.jc : props.jc && props.jc.val === "right" ? null : { val: "right" };
  // Where a Word before 2013 sets a table in, it is the text of its first cell that stands there
  var first = rows[0].cells[0], own = first && first.props.tcMar && first.props.tcMar.kids.left;
  if (props.tblInd && own && own.w > gap) props.tblInd.w -= own.w - gap;
  if (!props.tblInd) props.tblInd = { w: (grid[0] || 0) + gap, type: "dxa" };
  var last = grid.length - 1;
  return "<w:tbl><w:tblPr>" + vwWordProps(props) + "</w:tblPr><w:tblGrid>" + grid.slice(1).map(function (e, i) { return '<w:gridCol w:w="' + (e - grid[i]) + '"/>'; }).join("") + "</w:tblGrid>" + rows.map(function (row) {
    var cells = "", at = column(row.edges[0] || 0), from = at, rowProps = "";
    for (var c = 0; c < row.cells.length; c++) {
      var cell = row.cells[c], to = c + 1;
      while (to < row.cells.length && row.cells[to].across) to++;
      var end = Math.max(at + 1, column(row.edges[to] === undefined ? row.edges[row.edges.length - 1] || 0 : row.edges[to]));
      cells += '<w:tc><w:tcPr><w:tcW w:w="' + (cell.free ? '0" w:type="auto' : Math.max(0, (row.edges[to] || 0) - (row.edges[c] || 0)) + '" w:type="dxa') + '"/>' + (end - at > 1 ? '<w:gridSpan w:val="' + (end - at) + '"/>' : "") + vwWordProps(cell.props) + "</w:tcPr>" + (cell.xml || "<w:p/>") + "</w:tc>";
      at = end;
      c = to - 1;
    }
    if (from > 0) rowProps += '<w:gridBefore w:val="' + from + '"/><w:wBefore w:w="' + (grid[from] - grid[0]) + '" w:type="dxa"/>';
    if (at < last) rowProps += '<w:gridAfter w:val="' + (last - at) + '"/><w:wAfter w:w="' + (grid[last] - grid[at]) + '" w:type="dxa"/>';
    return "<w:tr>" + vwWordHolds("trPr", rowProps + vwWordProps(row.props)) + cells + "</w:tr>";
  }).join("") + "</w:tbl>";
}

/* What may close a table's place: Word wants a paragraph after one at the end of a cell or a page's part */
function vwWordClosed(xml) {
  return !xml || /<\/w:tbl>$/.test(xml) ? xml + "<w:p/>" : xml;
}

/* Text as a run's elements, its tabs and breaks as their own */
function vwWordText(text, tag) {
  return text ? "<w:" + tag + ' xml:space="preserve">' + vwXmlEscape(text) + "</w:" + tag + ">" : "";
}
