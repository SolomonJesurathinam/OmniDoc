"use strict";

/*
 * What the readers of OpenDocument files share: odt-read.js, which makes a .docx of a document, and
 * ods-read.js, which makes an .xlsx of a workbook. Both files are a zip of XML, content.xml with
 * what is in it and styles.xml with the looks it has by name. Here is how their styles come down
 * from one another, and their shapes and charts written in the language Office draws them in.
 */

var VW_ODF_SPACES = {
  "urn:oasis:names:tc:opendocument:xmlns:office:1.0": "office", "urn:oasis:names:tc:opendocument:xmlns:style:1.0": "style",
  "urn:oasis:names:tc:opendocument:xmlns:text:1.0": "text", "urn:oasis:names:tc:opendocument:xmlns:table:1.0": "table",
  "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0": "draw", "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0": "fo",
  "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0": "svg", "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0": "number",
  "urn:oasis:names:tc:opendocument:xmlns:chart:1.0": "chart", "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0": "presentation",
  "urn:oasis:names:tc:opendocument:xmlns:config:1.0": "config", "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0": "dr3d",
  "http://www.w3.org/1999/xlink": "xlink", "http://purl.org/dc/elements/1.1/": "dc", "http://www.w3.org/1998/Math/MathML": "math",
  "http://www.w3.org/XML/1998/namespace": "xml", "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0": "calcext",
  "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0": "loext"
};
var VW_ODF_URIS = Object.keys(VW_ODF_SPACES).reduce(function (all, uri) { all[VW_ODF_SPACES[uri]] = uri; return all; }, {});

/* The largest XML this opens in one go, in bytes: more would not fit beside its tree in a phone's memory */
var VW_ODF_MOST = 80e6;

function vwOdfParse(xml, what) {
  var doc = new DOMParser().parseFromString(xml, "application/xml");
  if (doc.getElementsByTagName("parsererror").length) throw new Error("The " + what + " inside this file is damaged.");
  return doc;
}

/* An element's name with the prefix the format gives it, whichever the file does */
function vwOdfName(el) {
  return (VW_ODF_SPACES[el.namespaceURI] || "?") + ":" + el.localName;
}

/* The attribute [name], "fo:color" say, or null */
function vwOdfAttr(el, name) {
  var cut = name.indexOf(":");
  return el ? el.getAttributeNS(VW_ODF_URIS[name.slice(0, cut)], name.slice(cut + 1)) : null;
}

function vwOdfCount(el, name, other) {
  var n = parseInt(vwOdfAttr(el, name), 10);
  return isNaN(n) ? other : n;
}

function vwOdfKids(el, name) {
  var out = [];
  for (var c = el && el.firstElementChild; c; c = c.nextElementSibling) if (!name || vwOdfName(c) === name) out.push(c);
  return out;
}

function vwOdfKid(el, name) {
  for (var c = el && el.firstElementChild; c; c = c.nextElementSibling) if (vwOdfName(c) === name) return c;
  return null;
}

function vwOdfAll(el, name) {
  var cut = name.indexOf(":");
  return el ? [].slice.call(el.getElementsByTagNameNS(VW_ODF_URIS[name.slice(0, cut)], name.slice(cut + 1))) : [];
}

/* A length in points, or null for what is not one */
var VW_ODF_UNITS = { pt: 1, "in": 72, inch: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, px: 0.75, "": 1 };
function vwOdfPt(text) {
  var m = /^\s*([-+]?[\d.]+(?:e[-+]?\d+)?)\s*(pt|inch|in|cm|mm|pc|px|)\s*$/i.exec(text || "");
  return m && !isNaN(m[1]) ? +m[1] * VW_ODF_UNITS[m[2].toLowerCase()] : null;
}

function vwOdfShare(text) {
  var m = /^\s*(-?[\d.]+)\s*%\s*$/.exec(text || "");
  return m ? +m[1] / 100 : null;
}

function vwOdfHex(text) {
  var m = /^\s*#([0-9a-f]{6})\s*$/i.exec(text || "");
  return m ? m[1].toUpperCase() : null;
}

function vwOdfEmu(pt) {
  return Math.round((pt || 0) * 12700);
}

/* A border as { kind, pt, hex }, null for none */
function vwOdfBorder(text) {
  if (!text || /^\s*(none|hidden)?\s*$/.test(text)) return null;
  var out = { kind: "solid", pt: 0.75, hex: "000000" };
  text.trim().split(/\s+/).forEach(function (word) {
    if (vwOdfHex(word)) out.hex = vwOdfHex(word);
    else if (word === "thin" || word === "medium" || word === "thick") out.pt = { thin: 0.75, medium: 1.5, thick: 2.25 }[word];
    else if (vwOdfPt(word) !== null) out.pt = vwOdfPt(word);
    else out.kind = word;
  });
  return out.kind === "none" || out.kind === "hidden" || !out.pt ? null : out;
}

/* ---------------------------------------------------------------------------------------------
 * Styles
 * --------------------------------------------------------------------------------------------- */

/* What a style's children say of, by a short name for each */
var VW_ODF_SETS = { "text-properties": "text", "paragraph-properties": "para", "table-cell-properties": "cell", "table-properties": "table", "table-column-properties": "column",
  "table-row-properties": "row", "graphic-properties": "graphic", "chart-properties": "chart", "section-properties": "section", "page-layout-properties": "page",
  "drawing-page-properties": "slide", "header-footer-properties": "head" };

/* Those that say one thing of all four sides, written for each */
var VW_ODF_SIDES = ["top", "right", "bottom", "left"];

/*
 * The styles of a file's two documents. Those a program made for itself, its automatic ones, are
 * numbered apart in each, so whoever asks for one says which it was met in: "content" or "styles".
 */
function VwOdfStyles(content, styles) {
  var self = this;
  this.named = {};
  this.own = { content: {}, styles: {} };
  this.defaults = {};
  this.lists = {};
  this.fonts = {};
  this.layouts = {};
  this.data = {};
  this.draws = {};
  this.masters = [];
  this.outline = null;
  this.done = {};
  function take(box, into) {
    vwOdfKids(box).forEach(function (s) {
      var kind = vwOdfName(s), name = vwOdfAttr(s, "style:name");
      if (kind === "style:style") into[vwOdfAttr(s, "style:family") + "/" + name] = s;
      else if (kind === "style:default-style") self.defaults[vwOdfAttr(s, "style:family")] = s;
      else if (kind === "text:list-style") self.lists[name] = s;
      else if (kind === "text:outline-style") self.outline = s;
      else if (kind === "style:page-layout") self.layouts[name] = s;
      else if (/^number:/.test(kind)) self.data[name] = s;
      else if (/^draw:|^svg:/.test(kind)) self.draws[s.localName + "/" + vwOdfAttr(s, "draw:name")] = s;
    });
  }
  [[styles, "styles"], [content, "content"]].forEach(function (d) {
    if (!d[0]) return;
    take(vwOdfAll(d[0], "office:styles")[0], self.named);
    take(vwOdfAll(d[0], "office:automatic-styles")[0], self.own[d[1]]);
    vwOdfKids(vwOdfAll(d[0], "office:font-face-decls")[0], "style:font-face").forEach(function (f) {
      self.fonts[vwOdfAttr(f, "style:name")] = { name: (vwOdfAttr(f, "svg:font-family") || "").replace(/^["']|["']$/g, ""), kind: vwOdfAttr(f, "style:font-family-generic"), pitch: vwOdfAttr(f, "style:font-pitch") };
    });
    vwOdfKids(vwOdfAll(d[0], "office:master-styles")[0], "style:master-page").forEach(function (m) { self.masters.push(m); });
  });
}

VwOdfStyles.prototype.node = function (scope, family, name) {
  return this.own[scope][family + "/" + name] || this.named[family + "/" + name] || null;
};

/* What one style's element says itself: { text: { "fo:color": ... }, para: ..., } and tabs, columns, and the style it is of */
VwOdfStyles.prototype.read = function (node) {
  var out = {};
  vwOdfKids(node).forEach(function (set) {
    var name = VW_ODF_SETS[set.localName];
    if (!name) return;
    var bag = out[name] = {}, i;
    for (i = 0; i < set.attributes.length; i++) {
      var a = set.attributes[i], as = VW_ODF_SPACES[a.namespaceURI] + ":" + a.localName;
      if (/^fo:(margin|padding|border)$/.test(as)) {
        VW_ODF_SIDES.forEach(function (side) { if (bag[as + "-" + side] === undefined) bag[as + "-" + side] = a.value; });
      } else bag[as] = a.value;
    }
    // One of a side by itself, whichever of the two is written first
    VW_ODF_SIDES.forEach(function (side) {
      ["fo:margin-", "fo:padding-", "fo:border-"].forEach(function (p) {
        var one = vwOdfAttr(set, p + side);
        if (one !== null) bag[p + side] = one;
      });
    });
    vwOdfKids(set).forEach(function (kid) {
      var what = vwOdfName(kid);
      if (what === "style:tab-stops") out.tabs = kid;
      else if (what === "style:columns") out.columns = kid;
      else if (what === "style:background-image" && vwOdfAttr(kid, "xlink:href")) out.back = kid;
      else if (what === "chart:label-separator") out.separator = kid.textContent;
      else if (what === "style:drop-cap") out.drop = kid;
    });
  });
  [["master", "style:master-page-name"], ["list", "style:list-style-name"], ["data", "style:data-style-name"]].forEach(function (a) {
    var v = vwOdfAttr(node, a[1]);
    if (v !== null) out[a[0]] = v;
  });
  return out;
};

/* What a style says put over what those before it did */
function vwOdfOver(under, over) {
  var out = {}, k, a;
  for (k in under) out[k] = under[k];
  for (k in over) {
    var bag = over[k];
    if (!bag || typeof bag !== "object" || bag.nodeType || !under[k]) { out[k] = bag; continue; }
    var both = {};
    for (a in under[k]) both[a] = under[k][a];
    for (a in bag) {
      // A size in per cent is one of the size before it
      if (a === "fo:font-size" && vwOdfShare(bag[a]) !== null) {
        if (vwOdfPt(both[a]) !== null) both[a] = vwOdfPt(both[a]) * vwOdfShare(bag[a]) + "pt";
      } else {
        // A font by its name takes the place of one by its family, and the other way about
        if (a === "style:font-name") delete both["fo:font-family"];
        if (a === "fo:font-family" && !bag["style:font-name"]) delete both["style:font-name"];
        both[a] = bag[a];
      }
    }
    out[k] = both;
  }
  return out;
}

/* A style with all it has from others, its family's own first. Also the nearest of them a person named, as $named. */
VwOdfStyles.prototype.get = function (scope, family, name) {
  var key = scope + "/" + family + "/" + name;
  if (this.done[key]) return this.done[key];
  var chain = this.chain(scope, family, name), self = this, out = {};
  if (this.defaults[family]) out = this.read(this.defaults[family]);
  chain.forEach(function (node) { out = vwOdfOver(out, self.read(node)); });
  return this.done[key] = out;
};

/* A style as get gives it but for its family's own, which is of shapes and not of the frames that are in the family too */
VwOdfStyles.prototype.bare = function (scope, family, name) {
  var self = this;
  return this.chain(scope, family, name).reduce(function (out, node) { return vwOdfOver(out, self.read(node)); }, {});
};

/* The elements a style is made of, the furthest first */
VwOdfStyles.prototype.chain = function (scope, family, name) {
  var chain = [], node = name ? this.node(scope, family, name) : null;
  while (node && chain.length < 64 && chain.indexOf(node) < 0) {
    chain.unshift(node);
    var up = vwOdfAttr(node, "style:parent-style-name");
    node = up ? this.node(scope, family, up) : null;
  }
  return chain;
};

/* A style as the one a person named and what a program put over it: { named, own } */
VwOdfStyles.prototype.apart = function (scope, family, name) {
  var node = name ? this.own[scope][family + "/" + name] : null, own = {}, steps = 0;
  var list = [];
  while (node && steps++ < 64) {
    list.unshift(this.read(node));
    name = vwOdfAttr(node, "style:parent-style-name");
    node = name ? this.own[scope][family + "/" + name] : null;
  }
  list.forEach(function (s) { own = vwOdfOver(own, s); });
  return { named: name && this.named[family + "/" + name] ? name : null, own: own };
};

/* The font a set of text properties is in, by its name, or null */
VwOdfStyles.prototype.font = function (t, which) {
  var name = t["style:font-name" + (which || "")], family = t[(which ? "style:font-family" : "fo:font-family") + (which || "")];
  if (name && this.fonts[name] && this.fonts[name].name) return this.fonts[name].name;
  return family ? family.split(",")[0].trim().replace(/^["']|["']$/g, "") : name || null;
};

/* ---------------------------------------------------------------------------------------------
 * Colours and lines, as DrawingML
 * --------------------------------------------------------------------------------------------- */

function vwOdfInk(hex, clear) {
  return '<a:solidFill><a:srgbClr val="' + hex + '">' + (clear !== null && clear !== undefined && clear < 1 ? '<a:alpha val="' + Math.round(clear * 1e5) + '"/>' : "") + "</a:srgbClr></a:solidFill>";
}

/* One colour mixed with another */
function vwOdfMix(a, b, share) {
  var out = "";
  for (var i = 0; i < 6; i += 2) out += (256 + Math.round(parseInt(a.substr(i, 2), 16) * (1 - share) + parseInt(b.substr(i, 2), 16) * share)).toString(16).slice(1);
  return out.toUpperCase();
}

/* An angle in degrees: a bare number is in tenths of one */
function vwOdfTurn(text) {
  var n = parseFloat(text) || 0;
  return /deg/.test(text || "") ? n : /grad/.test(text || "") ? n * 0.9 : /rad/.test(text || "") ? n * 180 / Math.PI : n / 10;
}

/* The fill graphic properties [g] give, or "" where they say nothing of one. [picture] gives a picture's relation by its path. */
VwOdfStyles.prototype.fill = function (g, picture) {
  var kind = g["draw:fill"] || "", hex = vwOdfHex(g["draw:fill-color"]), clear = vwOdfShare(g["draw:opacity"]);
  if (!kind) {
    var back = vwOdfHex(g["fo:background-color"]);
    return back ? vwOdfInk(back, vwOdfShare(g["style:background-transparency"]) === null ? 1 : 1 - vwOdfShare(g["style:background-transparency"])) : g["fo:background-color"] === "transparent" ? "<a:noFill/>" : "";
  }
  if (kind === "none") return "<a:noFill/>";
  if (kind === "gradient") {
    var made = this.draws["gradient/" + g["draw:fill-gradient-name"]];
    if (made) return vwOdfGradient(made, clear);
  } else if (kind === "hatch") {
    var lines = this.draws["hatch/" + g["draw:fill-hatch-name"]], ink = vwOdfHex(vwOdfAttr(lines, "draw:color")), turn = Math.round(vwOdfTurn(vwOdfAttr(lines, "draw:rotation")) / 45) * 45 % 180;
    if (ink) return '<a:pattFill prst="' + (/double|triple/.test(vwOdfAttr(lines, "draw:style") || "") ? turn % 90 ? "openDmnd" : "smGrid" : { 0: "ltHorz", 45: "ltUpDiag", 90: "ltVert", 135: "ltDnDiag" }[turn]) + '"><a:fgClr><a:srgbClr val="' + ink + '"/></a:fgClr><a:bgClr><a:srgbClr val="' + (hex || "FFFFFF") + '"/></a:bgClr></a:pattFill>';
  } else if (kind === "bitmap" && picture) {
    var image = this.draws["fill-image/" + g["draw:fill-image-name"]], rel = image && picture(image);
    if (rel) return '<a:blipFill><a:blip r:embed="' + rel + '">' + (clear !== null && clear < 1 ? '<a:alphaModFix amt="' + Math.round(clear * 1e5) + '"/>' : "") + "</a:blip>" + (g["style:repeat"] === "stretch" ? "<a:stretch><a:fillRect/></a:stretch>" : '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>') + "</a:blipFill>";
  }
  return hex ? vwOdfInk(hex, clear) : "";
};

function vwOdfGradient(node, clear) {
  var kind = vwOdfAttr(node, "draw:style") || "linear", start = vwOdfHex(vwOdfAttr(node, "draw:start-color")) || "FFFFFF", end = vwOdfHex(vwOdfAttr(node, "draw:end-color")) || "000000";
  var edge = Math.min(0.99, vwOdfShare(vwOdfAttr(node, "draw:border")) || 0), stops = [];
  function dim(hex, name) {
    var v = vwOdfShare(vwOdfAttr(node, name));
    return v === null || v === 1 ? hex : vwOdfMix("000000", hex, v);
  }
  start = dim(start, "draw:start-intensity");
  end = dim(end, "draw:end-intensity");
  // Newer files give every stop there is
  vwOdfKids(node).forEach(function (s) {
    var hex = vwOdfHex(s.getAttributeNS(VW_ODF_URIS.loext, "color-value") || vwOdfAttr(s, "svg:stop-color")), at = s.getAttributeNS(VW_ODF_URIS.svg, "offset");
    if (hex && at !== null) stops.push([/%/.test(at) ? parseFloat(at) / 100 : +at, hex]);
  });
  if (stops.length < 2) stops = [[0, start], [1, end]];
  var around = !/^(linear|axial)$/.test(kind);
  if (kind === "axial") stops = stops.map(function (s) { return [0.5 - s[0] / 2, s[1]]; }).reverse().concat(stops.map(function (s) { return [0.5 + s[0] / 2, s[1]]; }).slice(1)).map(function (s, i, all) { return [s[0], all[i][1]]; });
  else if (around) stops = stops.map(function (s) { return [(1 - s[0]) * (1 - edge), s[1]]; }).reverse();
  else stops = stops.map(function (s) { return [edge + s[0] * (1 - edge), s[1]]; });
  if (kind === "axial") stops.forEach(function (s) { s[0] = Math.round(s[0] * 1e4) / 1e4; });
  var alpha = clear !== null && clear < 1 ? '<a:alpha val="' + Math.round(clear * 1e5) + '"/>' : "", ang = ((90 - vwOdfTurn(vwOdfAttr(node, "draw:angle"))) % 360 + 360) % 360;
  var x = vwOdfShare(vwOdfAttr(node, "draw:cx")), y = vwOdfShare(vwOdfAttr(node, "draw:cy"));
  x = Math.round((x === null ? 0.5 : x) * 1e5);
  y = Math.round((y === null ? 0.5 : y) * 1e5);
  return '<a:gradFill rotWithShape="1"><a:gsLst>' + stops.map(function (s) { return '<a:gs pos="' + Math.round(s[0] * 1e5) + '"><a:srgbClr val="' + s[1] + '">' + alpha + "</a:srgbClr></a:gs>"; }).join("") + "</a:gsLst>" +
    (around ? '<a:path path="' + (/square|rect/.test(kind) ? "rect" : "circle") + '"><a:fillToRect l="' + x + '" t="' + y + '" r="' + (1e5 - x) + '" b="' + (1e5 - y) + '"/></a:path>' : '<a:lin ang="' + Math.round(ang * 60000) + '" scaled="0"/>') + "</a:gradFill>";
}

/* The line about a shape, "" where [g] says nothing of one */
VwOdfStyles.prototype.line = function (g) {
  var kind = g["draw:stroke"], hex = vwOdfHex(g["svg:stroke-color"]), wide = vwOdfPt(g["svg:stroke-width"]), self = this;
  if (!kind && g["fo:border-top"] !== undefined) {
    var edge = vwOdfBorder(g["fo:border-top"]) || vwOdfBorder(g["fo:border-left"]);
    return edge ? '<a:ln w="' + vwOdfEmu(edge.pt) + '">' + vwOdfInk(edge.hex) + "</a:ln>" : "<a:ln><a:noFill/></a:ln>";
  }
  if (!kind) return "";
  if (kind === "none") return "<a:ln><a:noFill/></a:ln>";
  var dash = "";
  if (kind === "dash") {
    // Its dots and dashes are given one by one, and Office has a few kinds of its own
    var made = this.draws["stroke-dash/" + g["draw:stroke-dash"]], w = Math.max(wide || 0.75, 0.75);
    var part = function (n) {
      var v = vwOdfAttr(made, "draw:dots" + n + "-length");
      return !made || !vwOdfCount(made, "draw:dots" + n, 0) ? 0 : vwOdfShare(v) !== null ? vwOdfShare(v) : (vwOdfPt(v) || w) / w;
    };
    var one = part(1), two = part(2), dots = made ? vwOdfCount(made, "draw:dots1", 0) + vwOdfCount(made, "draw:dots2", 0) : 1, long = Math.max(one, two);
    dash = '<a:prstDash val="' + (!made ? "dash" : one && two && Math.abs(one - two) > 0.5 ? (long > 6 ? "lgDashDot" : "dashDot") + (dots > 2 && long > 6 ? "Dot" : "") : long <= 1.5 ? "sysDot" : long <= 3.2 ? "sysDash" : long > 6 ? "lgDash" : "dash") + '"/>';
  }
  function end(name, tag) {
    var marker = g["draw:marker-" + name];
    if (!marker) return "";
    var node = self.draws["marker/" + marker], label = (vwOdfAttr(node, "draw:display-name") || marker) + "", size = (vwOdfPt(g["draw:marker-" + name + "-width"]) || 0) / Math.max(wide || 0.75, 0.75);
    var type = /oval|circle|dot/i.test(label) ? "oval" : /diamond|square 45/i.test(label) ? "diamond" : /stealth|concave/i.test(label) ? "stealth" : /open|line arrow/i.test(label) ? "arrow" : "triangle";
    return "<a:" + tag + ' type="' + type + '" w="' + (size && size < 2.5 ? "sm" : size > 4 ? "lg" : "med") + '" len="' + (size && size < 2.5 ? "sm" : size > 4 ? "lg" : "med") + '"/>';
  }
  var join = g["draw:stroke-linejoin"];
  return '<a:ln w="' + vwOdfEmu(wide || 0) + '"' + (g["svg:stroke-linecap"] === "round" ? ' cap="rnd"' : g["svg:stroke-linecap"] === "square" ? ' cap="sq"' : "") + ">" + vwOdfInk(hex || "000000", vwOdfShare(g["svg:stroke-opacity"])) + dash +
    (join === "round" ? "<a:round/>" : join === "bevel" ? "<a:bevel/>" : join === "miter" ? '<a:miter lim="800000"/>' : "") + end("start", "headEnd") + end("end", "tailEnd") + "</a:ln>";
};

VwOdfStyles.prototype.shadow = function (g) {
  if (g["draw:shadow"] !== "visible") return "";
  var x = vwOdfPt(g["draw:shadow-offset-x"]) || 0, y = vwOdfPt(g["draw:shadow-offset-y"]) || 0, clear = vwOdfShare(g["draw:shadow-opacity"]);
  return '<a:effectLst><a:outerShdw blurRad="' + vwOdfEmu(vwOdfPt(g["loext:shadow-blur"])) + '" dist="' + vwOdfEmu(Math.sqrt(x * x + y * y)) + '" dir="' + Math.round(((Math.atan2(y, x) * 180 / Math.PI + 360) % 360) * 60000) +
    '" algn="tl" rotWithShape="0"><a:srgbClr val="' + (vwOdfHex(g["draw:shadow-color"]) || "808080") + '">' + (clear !== null && clear < 1 ? '<a:alpha val="' + Math.round(clear * 1e5) + '"/>' : "") + "</a:srgbClr></a:outerShdw></a:effectLst>";
};

/* ---------------------------------------------------------------------------------------------
 * Outlines
 * --------------------------------------------------------------------------------------------- */

/* A path as DrawingML writes one, from places in a box of [w] by [h] */
function VwOdfPath(w, h, place) {
  var k = w > 0 && h > 0 ? Math.max(1, Math.min(1e4, 1e6 / Math.max(w, h))) : 1, paths = [], out = "", look = "", last = [0, 0], begun = null;
  function pt(x, y) {
    var p = place ? place(x, y) : [x, y];
    return '<a:pt x="' + Math.round(p[0] * k) + '" y="' + Math.round(p[1] * k) + '"/>';
  }
  var self = this;
  this.at = function () { return last; };
  this.M = function (x, y) { out += "<a:moveTo>" + pt(x, y) + "</a:moveTo>"; last = begun = [x, y]; };
  this.L = function (x, y) { out += "<a:lnTo>" + pt(x, y) + "</a:lnTo>"; last = [x, y]; };
  this.C = function (a, b, c, d, x, y) { out += "<a:cubicBezTo>" + pt(a, b) + pt(c, d) + pt(x, y) + "</a:cubicBezTo>"; last = [x, y]; };
  this.Z = function () { if (out) out += "<a:close/>"; if (begun) last = begun; };
  /* Part of an ellipse about (cx, cy), from one angle by another, in radians clockwise */
  this.arc = function (cx, cy, rx, ry, from, sweep, join) {
    // Never more than once round, however the file has it
    if (Math.abs(sweep) > Math.PI * 2) sweep = Math.PI * 2 * (sweep < 0 ? -1 : 1);
    var n = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - 1e-6)), step = sweep / n, bend = 4 / 3 * Math.tan(step / 4);
    var x = cx + rx * Math.cos(from), y = cy + ry * Math.sin(from);
    if (join === "move" || !out) self.M(x, y); else if (Math.abs(x - last[0]) + Math.abs(y - last[1]) > 1e-6 * (w + h)) self.L(x, y);
    for (var i = 0; i < n; i++) {
      var a = from + i * step, b = a + step;
      self.C(cx + rx * (Math.cos(a) - bend * Math.sin(a)), cy + ry * (Math.sin(a) + bend * Math.cos(a)), cx + rx * (Math.cos(b) + bend * Math.sin(b)), cy + ry * (Math.sin(b) - bend * Math.cos(b)), cx + rx * Math.cos(b), cy + ry * Math.sin(b));
    }
  };
  this.look = function (more) { look += more; };
  this.next = function () {
    if (out) paths.push('<a:path w="' + Math.round(w * k) + '" h="' + Math.round(h * k) + '"' + look + ">" + out + "</a:path>");
    out = look = "";
  };
  this.xml = function (rect) {
    self.next();
    return paths.length ? "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>" + (rect || "") + "<a:pathLst>" + paths.join("") + "</a:pathLst></a:custGeom>" : "";
  };
}

/* What a shape's formulas say, each read once. They are sums over the shape's box, its handles and one another. */
function vwOdfSums(node, box, adjust) {
  var own = {}, done = {}, funcs = { abs: Math.abs, sqrt: Math.sqrt, sin: Math.sin, cos: Math.cos, tan: Math.tan, atan: Math.atan, atan2: Math.atan2, min: Math.min, max: Math.max,
    "if": function (a, b, c) { return a > 0 ? b : c; } };
  vwOdfKids(node, "draw:equation").forEach(function (e) { own[vwOdfAttr(e, "draw:name")] = vwOdfAttr(e, "draw:formula") || "0"; });
  function sum(text, deep) {
    var words = text.match(/\?[\w.]+|\$\d+|[\d.]+(?:e[-+]?\d+)?|[a-z][a-z0-9]*|[-+*\/(),]/gi) || [], at = 0;
    function one() {
      var w = words[at++];
      if (w === "-") return -one();
      if (w === "+") return one();
      if (w === "(") { var v = add(); at++; return v; }
      if (w === undefined) return 0;
      if (w.charAt(0) === "?") return value(w.slice(1), deep + 1);
      if (w.charAt(0) === "$") return adjust[+w.slice(1)] || 0;
      if (/^[\d.]/.test(w)) return +w || 0;
      if (words[at] === "(") {
        var args = [];
        do { at++; args.push(add()); } while (words[at] === ",");
        at++;
        return funcs[w] ? funcs[w].apply(null, args) : 0;
      }
      return w === "pi" ? Math.PI : box[w] || 0;
    }
    function times() {
      var v = one();
      while (words[at] === "*" || words[at] === "/") v = words[at++] === "*" ? v * one() : v / one();
      return v;
    }
    function add() {
      var v = times();
      while (words[at] === "+" || words[at] === "-") v = words[at++] === "+" ? v + times() : v - times();
      return v;
    }
    var v = add();
    return isFinite(v) ? v : 0;
  }
  function value(name, deep) {
    if (deep > 200 || own[name] === undefined) return 0;
    if (done[name] === undefined) {
      done[name] = 0;
      done[name] = sum(own[name], deep);
    }
    return done[name];
  }
  return function (word) {
    return word.charAt(0) === "?" ? value(word.slice(1), 0) : word.charAt(0) === "$" ? adjust[+word.slice(1)] || 0 : /^[-\d.]/.test(word) ? +word || 0 : box[word] || 0;
  };
}

/* How many places each command of an enhanced path takes at a time */
var VW_ODF_TAKES = { M: 2, L: 2, C: 6, Z: 0, N: 0, F: 0, S: 0, T: 6, U: 6, A: 8, B: 8, W: 8, V: 8, X: 2, Y: 2, Q: 4, G: 4, H: 0, I: 0, J: 0, K: 0 };

/* A shape with its own outline, the draw:enhanced-geometry [node], as one of DrawingML's, [w] by [h] points */
function vwOdfOutline(node, w, h) {
  var view = (vwOdfAttr(node, "svg:viewBox") || "0 0 21600 21600").trim().split(/[\s,]+/).map(Number), text = vwOdfAttr(node, "draw:enhanced-path");
  if (!text || view.length !== 4) return "";
  var wide = view[2] || w * 12700, tall = view[3] || h * 12700;
  var adjust = (vwOdfAttr(node, "draw:modifiers") || "").trim().split(/[\s,]+/).map(Number);
  // Past its stretch point an outline moves with the longer side rather than being drawn out: its box
  // grows, and so do its sums, which go by the box's sides, and the numbers past that point move over
  var bendX = vwOdfAttr(node, "draw:path-stretchpoint-x"), bendY = vwOdfAttr(node, "draw:path-stretchpoint-y"), moreX = 0, moreY = 0;
  if (w > 0 && h > 0 && wide === tall) {
    if (bendX !== null && w > h) moreX = wide * (w / h - 1);
    if (bendY !== null && h > w) moreY = tall * (h / w - 1);
  }
  function place(x, y) { return [x - view[0], y - view[1]]; }
  var W = wide + moreX, H = tall + moreY, sum = vwOdfSums(node, { left: view[0], top: view[1], right: view[0] + W, bottom: view[1] + H, width: W, height: H, xstretch: +bendX || 0, ystretch: +bendY || 0, hasstroke: 1, hasfill: 1,
    logwidth: w * 2540 / 72, logheight: h * 2540 / 72 }, adjust);
  function value(word, i) {
    var v = sum(word);
    return /^[-+.\d]/.test(word) ? v + (i % 2 ? moreY && v > +bendY ? moreY : 0 : moreX && v > +bendX ? moreX : 0) : v;
  }
  var path = new VwOdfPath(W, H), words = text.match(/[A-Z]|\?[\w.]+|\$\d+|[-+]?(?:\d*\.\d+|\d+)(?:e[-+]?\d+)?|[a-z]{3,}/g) || [], at = 0, command = "M";
  function turned(x, y, cx, cy, rx, ry) { return Math.atan2((y - cy) / (ry || 1), (x - cx) / (rx || 1)); }
  while (at < words.length) {
    if (/^[A-Z]$/.test(words[at])) command = words[at++];
    var takes = VW_ODF_TAKES[command];
    if (takes === undefined) { at++; continue; }
    if (!takes) {
      if (command === "Z") path.Z();
      else if (command === "N") path.next();
      else if (command === "F") path.look(' fill="none"');
      else if (command === "S") path.look(' stroke="0"');
      if (at < words.length && !/^[A-Z]$/.test(words[at])) at++;
      continue;
    }
    if (at + takes > words.length) break;
    var v = words.slice(at, at + takes).map(value), p = path.at(), i, q;
    at += takes;
    if (command === "M") { q = place(v[0], v[1]); path.M(q[0], q[1]); command = "L"; }
    else if (command === "L") { q = place(v[0], v[1]); path.L(q[0], q[1]); }
    else if (command === "C") { q = place(v[0], v[1]).concat(place(v[2], v[3]), place(v[4], v[5])); path.C(q[0], q[1], q[2], q[3], q[4], q[5]); }
    else if (command === "Q") {
      q = place(v[0], v[1]).concat(place(v[2], v[3]));
      path.C(p[0] + (q[0] - p[0]) * 2 / 3, p[1] + (q[1] - p[1]) * 2 / 3, q[2] + (q[0] - q[2]) * 2 / 3, q[3] + (q[1] - q[3]) * 2 / 3, q[2], q[3]);
    } else if (command === "X" || command === "Y") {
      // A quarter of an ellipse, that sets out along x or along y; several in a row take turns
      q = place(v[0], v[1]);
      var k = 0.5522847;
      if (command === "X") path.C(p[0] + (q[0] - p[0]) * k, p[1], q[0], q[1] - (q[1] - p[1]) * k, q[0], q[1]);
      else path.C(p[0], p[1] + (q[1] - p[1]) * k, q[0] - (q[0] - p[0]) * k, q[1], q[0], q[1]);
      command = command === "X" ? "Y" : "X";
    } else if (command === "T" || command === "U") {
      q = place(v[0], v[1]);
      // Office writes some angles as it keeps them, in 65536ths of a degree
      if (Math.abs(v[4]) >= 65536 || Math.abs(v[5]) >= 65536) { v[4] /= 65536; v[5] /= 65536; }
      var from = v[4] * Math.PI / 180, sweep = (v[5] - v[4]) * Math.PI / 180;
      path.arc(q[0], q[1], v[2], v[3], from, sweep, command === "U" ? "move" : "line");
    } else if (command === "G") {
      var turn = v[2] * Math.PI / 180;
      path.arc(p[0] - v[0] * Math.cos(turn), p[1] - v[1] * Math.sin(turn), v[0], v[1], turn, v[3] * Math.PI / 180, "line");
    } else {
      // An ellipse in a box, between where lines to two places leave it: A and B against the clock, W and V with it
      var a = place(v[0], v[1]), b = place(v[2], v[3]), cx = (a[0] + b[0]) / 2, cy = (a[1] + b[1]) / 2, rx = Math.abs(b[0] - a[0]) / 2, ry = Math.abs(b[1] - a[1]) / 2;
      var s = place(v[4], v[5]), e = place(v[6], v[7]), t0 = turned(s[0], s[1], cx, cy, rx, ry), t1 = turned(e[0], e[1], cx, cy, rx, ry), clock = command === "W" || command === "V";
      i = t1 - t0;
      if (clock) while (i <= 0) i += Math.PI * 2; else while (i >= 0) i -= Math.PI * 2;
      path.arc(cx, cy, rx, ry, t0, i, command === "A" || command === "W" ? "line" : "move");
    }
  }
  var area = (vwOdfAttr(node, "draw:text-areas") || "").trim().split(/[\s,]+/), rect = "";
  if (area.length >= 4) {
    var l = place(value(area[0], 0), value(area[1], 1)), r = place(value(area[2], 0), value(area[3], 1));
    rect = '<a:rect l="' + vwOdfEmu(l[0] / W * w) + '" t="' + vwOdfEmu(l[1] / H * h) + '" r="' + vwOdfEmu(r[0] / W * w) + '" b="' + vwOdfEmu(r[1] / H * h) + '"/>';
  }
  return path.xml(rect);
}

/* An SVG path, or a polygon's points, in the box [view], as a shape's outline */
function vwOdfSvg(d, view) {
  var v = (view || "").trim().split(/[\s,]+/).map(Number), words = d.match(/[a-z]|[-+]?(?:\d*\.\d+|\d+\.?)(?:e[-+]?\d+)?/gi) || [], at = 0, command = "M", back = null;
  if (v.length !== 4 || v.some(isNaN)) return "";
  var path = new VwOdfPath(v[2], v[3]);
  function n() { return +words[at++] || 0; }
  while (at < words.length) {
    if (/[a-z]/i.test(words[at])) command = words[at++];
    var from = path.at(), rel = command === command.toLowerCase(), dx = rel ? from[0] : -v[0], dy = rel ? from[1] : -v[1], c = command.toUpperCase(), a, b, e, f, x, y, was = at;
    if (c === "Z") { path.Z(); back = null; continue; }
    if (c === "M") { x = n() + dx; y = n() + dy; path.M(x, y); command = rel ? "l" : "L"; back = null; }
    else if (c === "L") { x = n() + dx; path.L(x, n() + dy); back = null; }
    else if (c === "H") { path.L(n() + dx, from[1]); back = null; }
    else if (c === "V") { path.L(from[0], n() + dy); back = null; }
    else if (c === "C" || c === "S") {
      if (c === "C") { a = n() + dx; b = n() + dy; } else { a = back ? 2 * from[0] - back[0] : from[0]; b = back ? 2 * from[1] - back[1] : from[1]; }
      e = n() + dx; f = n() + dy; x = n() + dx; y = n() + dy;
      path.C(a, b, e, f, x, y);
      back = [e, f];
    } else if (c === "Q" || c === "T") {
      if (c === "Q") { a = n() + dx; b = n() + dy; } else { a = back ? 2 * from[0] - back[0] : from[0]; b = back ? 2 * from[1] - back[1] : from[1]; }
      x = n() + dx; y = n() + dy;
      path.C(from[0] + (a - from[0]) * 2 / 3, from[1] + (b - from[1]) * 2 / 3, x + (a - x) * 2 / 3, y + (b - y) * 2 / 3, x, y);
      back = [a, b];
    } else if (c === "A") { at += 5; x = n() + dx; path.L(x, n() + dy); back = null; }
    else at++;
    if (at === was) break;
  }
  return path.xml();
}

/* ---------------------------------------------------------------------------------------------
 * Shapes
 * --------------------------------------------------------------------------------------------- */

/* Where a shape is and which way it is turned: { x, y, w, h } in points and turn in degrees with the clock */
function vwOdfPlace(node) {
  function pt(name) { return vwOdfPt(vwOdfAttr(node, name)); }
  var out = { x: pt("svg:x") || 0, y: pt("svg:y") || 0, w: pt("svg:width"), h: pt("svg:height"), turn: 0 };
  if (vwOdfAttr(node, "svg:x1") !== null) {
    var x1 = pt("svg:x1") || 0, y1 = pt("svg:y1") || 0, x2 = pt("svg:x2") || 0, y2 = pt("svg:y2") || 0;
    return { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), turn: 0, flipX: x2 < x1, flipY: y2 < y1 };
  }
  if (out.w === null || out.h === null) {
    var box = vwOdfKid(node, "draw:text-box");
    if (out.w === null) out.free = true;
    if (out.h === null) out.grows = true;
    if (out.w === null) out.w = vwOdfPt(vwOdfAttr(box, "fo:min-width")) || 0;
    if (out.h === null) out.h = vwOdfPt(vwOdfAttr(box, "fo:min-height")) || vwOdfPt(vwOdfAttr(node, "fo:min-height")) || 0;
  }
  var moves = vwOdfAttr(node, "draw:transform");
  if (moves) {
    var x = out.w / 2, y = out.h / 2, re = /(\w+)\s*\(([^)]*)\)/g, m;
    while ((m = re.exec(moves))) {
      var a = m[2].trim().split(/[\s,]+/);
      if (m[1] === "translate") { x += vwOdfPt(a[0]) || 0; y += vwOdfPt(a[1]) || 0; }
      else if (m[1] === "scale") { x *= +a[0] || 1; y *= +(a[1] || a[0]) || 1; }
      else if (m[1] === "rotate") {
        var t = parseFloat(a[0]) || 0, was = x;
        x = was * Math.cos(t) + y * Math.sin(t);
        y = y * Math.cos(t) - was * Math.sin(t);
        out.turn -= t * 180 / Math.PI;
      }
    }
    out.x = x - out.w / 2;
    out.y = y - out.h / 2;
  }
  return out;
}

/* The box about all in a group */
function vwOdfAround(node) {
  var all = null;
  vwOdfKids(node).forEach(function (kid) {
    if (!/^draw:/.test(vwOdfName(kid)) || /^draw:glue-point/.test(vwOdfName(kid))) return;
    var p = vwOdfName(kid) === "draw:g" ? vwOdfAround(kid) : vwOdfPlace(kid);
    if (!p) return;
    all = all ? { x: Math.min(all.x, p.x), y: Math.min(all.y, p.y), right: Math.max(all.right, p.x + p.w), bottom: Math.max(all.bottom, p.y + p.h) } : { x: p.x, y: p.y, right: p.x + p.w, bottom: p.y + p.h };
    all.w = all.right - all.x;
    all.h = all.bottom - all.y;
  });
  return all;
}

/*
 * What writes shapes. [host] is where they go: sheet, whether that is an .xlsx's drawing or a .docx;
 * styles; picture(node), the relation of the picture an element names; bytes(node), what is in it;
 * text(node, look, how), the words in it, as that file writes them; and chart(node), the relation of a chart.
 */
function VwOdfShapes(host) {
  this.host = host;
  this.count = 1;
}

VwOdfShapes.prototype.frame = function (p, tag, more) {
  return "<" + tag + ":xfrm" + (p.turn ? ' rot="' + Math.round(((p.turn % 360) + 360) % 360 * 60000) + '"' : "") + (p.flipX ? ' flipH="1"' : "") + (p.flipY ? ' flipV="1"' : "") +
    '><a:off x="' + vwOdfEmu(p.x) + '" y="' + vwOdfEmu(p.y) + '"/><a:ext cx="' + vwOdfEmu(p.w) + '" cy="' + vwOdfEmu(p.h) + '"/>' + (more || "") + "</" + tag + ":xfrm>";
};

VwOdfShapes.prototype.name = function (node, tag) {
  var title = vwOdfKid(node, "svg:title"), desc = vwOdfKid(node, "svg:desc");
  return "<" + tag + ':cNvPr id="' + ++this.count + '" name="' + vwXmlEscape(vwOdfAttr(node, "draw:name") || "Shape " + this.count) + '" descr="' + vwXmlEscape((desc && desc.textContent) || (title && title.textContent) || "") + '"/>';
};

/*
 * The shape, picture or group [node] with all in it. [scope] is where its style is, and [at] its
 * place, if other than the one it gives itself: a .docx has it start at nought.
 */
VwOdfShapes.prototype.shape = function (node, scope, at, inside) {
  var host = this.host, self = this, kind = vwOdfName(node), sheet = host.sheet, own = sheet ? "xdr" : "wps";
  if (kind === "draw:a") return node.firstElementChild ? this.shape(node.firstElementChild, scope, at, inside) : "";
  var p = kind === "draw:g" ? vwOdfAround(node) : vwOdfPlace(node);
  if (!p) return "";
  if (kind === "draw:g") {
    var box = { x: p.x, y: p.y, w: p.w, h: p.h }, kids = vwOdfKids(node).map(function (kid) { return /^draw:/.test(vwOdfName(kid)) ? self.shape(kid, scope, null, true) : ""; }).join("");
    var g = sheet ? "xdr" : "wpg", outer = at || p, name = !sheet && !inside ? "<wpg:cNvGrpSpPr/>" : "<" + g + ":nvGrpSpPr>" + this.name(node, g) + "<" + g + ":cNvGrpSpPr/></" + g + ":nvGrpSpPr>";
    if (!kids) return "";
    var tag = sheet || inside ? g + ":grpSp" : "wpg:wgp";
    return "<" + tag + ">" + name + "<" + g + ":grpSpPr>" + this.frame({ x: outer.x, y: outer.y, w: p.w, h: p.h }, "a", '<a:chOff x="' + vwOdfEmu(box.x) + '" y="' + vwOdfEmu(box.y) + '"/><a:chExt cx="' + vwOdfEmu(box.w) + '" cy="' + vwOdfEmu(box.h) + '"/>') + "</" + g + ":grpSpPr>" + kids + "</" + tag + ">";
  }
  var look = host.styles.get(scope, vwOdfAttr(node, "draw:style-name") || !vwOdfAttr(node, "presentation:style-name") ? "graphic" : "presentation", vwOdfAttr(node, "draw:style-name") || vwOdfAttr(node, "presentation:style-name"));
  if (kind === "draw:frame") look = host.styles.bare(scope, "graphic", vwOdfAttr(node, "draw:style-name"));
  var gr = look.graphic || {}, geometry = vwOdfKid(node, "draw:enhanced-geometry");
  if (geometry) {
    if (vwOdfAttr(geometry, "draw:mirror-horizontal") === "true") p.flipX = !p.flipX;
    if (vwOdfAttr(geometry, "draw:mirror-vertical") === "true") p.flipY = !p.flipY;
  }
  if (at) { p.x = at.x; p.y = at.y; }
  var frame = this.frame(p, "a"), paint = host.styles.fill(gr, host.picture), line = host.styles.line(gr), shadow = host.styles.shadow(gr);
  if (kind === "draw:frame") {
    var chart = vwOdfKid(node, "draw:object"), images = vwOdfKids(node, "draw:image"), rel = chart && host.chart(chart, p);
    if (rel) {
      if (!sheet) return inside ? "" : '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="' + rel + '"/>';
      return '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>' + this.name(node, "xdr") + "<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" + this.frame(p, "xdr") +
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="' + rel + '"/></a:graphicData></a:graphic></xdr:graphicFrame>';
    }
    if (images.length) {
      var got = null, image = null;
      images.some(function (one) { return (got = host.picture(one)) && (image = one); });
      if (got) {
        var pic = sheet ? "xdr" : "pic", cut = vwOdfCut(gr["fo:clip"], function () { return host.bytes(image); });
        return "<" + pic + ":pic><" + pic + ":nvPicPr>" + this.name(node, pic) + "<" + pic + ":cNvPicPr/></" + pic + ":nvPicPr><" + pic + ':blipFill><a:blip r:embed="' + got + '">' + vwOdfTint(gr) + "</a:blip>" +
          (cut ? "<a:srcRect" + ["l", "t", "r", "b"].map(function (k, i) { return cut[i] ? " " + k + '="' + Math.round(cut[i] * 1e5) + '"' : ""; }).join("") + "/>" : "") + "<a:stretch><a:fillRect/></a:stretch></" + pic + ":blipFill><" + pic + ":spPr>" + frame +
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + line + shadow + "</" + pic + ":spPr></" + pic + ":pic>";
      }
    }
    if (!vwOdfKid(node, "draw:text-box")) return "";
  }
  var shape = "", straight = false, path = vwOdfAttr(node, "svg:d"), points = vwOdfAttr(node, "draw:points");
  if (geometry) shape = vwOdfOutline(geometry, p.w, p.h);
  else if (kind === "draw:line" || kind === "draw:measure") straight = true;
  else if (kind === "draw:connector") {
    straight = !path;
    if (path) {
      // Its path is in hundredths of a millimetre, about the page or the shape
      shape = vwOdfSvg(path, vwOdfAttr(node, "svg:viewBox") || "");
      p.flipX = p.flipY = false;
      frame = this.frame(p, "a");
      straight = !shape;
    }
  } else if (path) shape = vwOdfSvg(path, vwOdfAttr(node, "svg:viewBox"));
  else if (points) shape = vwOdfSvg("M" + points.trim().replace(/\s+/g, " L ") + (kind === "draw:polygon" ? " Z" : ""), vwOdfAttr(node, "svg:viewBox"));
  if (!shape) {
    var corner = vwOdfPt(vwOdfAttr(node, "draw:corner-radius")), round = /^draw:(ellipse|circle)$/.test(kind), part = round && vwOdfAttr(node, "draw:kind"), angles = "";
    if (part && part !== "full") angles = '<a:gd name="adj1" fmla="val ' + Math.round((360 - parseFloat(vwOdfAttr(node, "draw:end-angle"))) % 360 * 60000) + '"/><a:gd name="adj2" fmla="val ' + Math.round((360 - parseFloat(vwOdfAttr(node, "draw:start-angle"))) % 360 * 60000) + '"/>';
    shape = '<a:prstGeom prst="' + (straight ? { standard: "bentConnector3", curve: "curvedConnector3" }[kind === "draw:connector" ? vwOdfAttr(node, "draw:type") || "standard" : ""] || "line" : angles ? { section: "pie", cut: "chord", arc: "arc" }[part] || "ellipse" : round ? "ellipse" : corner ? "roundRect" : "rect") + '"><a:avLst>' + angles +
      (corner && !round ? '<a:gd name="adj" fmla="val ' + Math.round(Math.min(0.5, corner / Math.max(1, Math.min(p.w, p.h))) * 1e5) + '"/>' : "") + "</a:avLst></a:prstGeom>";
  }
  if (straight || kind === "draw:polyline" || kind === "draw:connector") paint = "<a:noFill/>";
  var box1 = vwOdfKid(node, "draw:text-box"), warp = geometry && vwOdfAttr(geometry, "draw:text-path") === "true";
  // Words along a path are the drawing, and the path is not
  var spPr = "<" + own + ":spPr>" + frame + (warp ? '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln>' : shape + paint + line + shadow) + "</" + own + ":spPr>";
  var words = host.text(box1 || node, look, warp ? { paint: paint, line: line } : null);
  function room(side, other) {
    var v = vwOdfPt(gr["fo:padding-" + side]);
    return vwOdfEmu(v === null ? other : v);
  }
  var upright = gr["draw:textarea-vertical-align"] || gr["style:vertical-align"], mode = (look.para || {})["style:writing-mode"] || gr["style:writing-mode"], spin = geometry && +vwOdfAttr(geometry, "draw:text-rotate-angle") || 0;
  var body = "<" + (sheet ? "a" : "wps") + ':bodyPr rot="' + Math.round(((-spin % 360) + 360) % 360 * 60000) % 21600000 + '" vert="' + (/^tb/.test(mode || "") ? "vert" : /^bt/.test(mode || "") ? "vert270" : "horz") + '" wrap="' + (gr["fo:wrap-option"] === "no-wrap" || warp ? "none" : "square") + '" lIns="' + room("left", 0) +
    '" tIns="' + room("top", 0) + '" rIns="' + room("right", 0) + '" bIns="' + room("bottom", 0) + '" anchor="' + (upright === "middle" ? "ctr" : upright === "bottom" ? "b" : "t") + '">' + (warp ? '<a:prstTxWarp prst="' + vwOdfWarp(geometry) + '"><a:avLst/></a:prstTxWarp>' : "") +
    (gr["draw:auto-grow-height"] === "true" || p.grows ? "<a:spAutoFit/>" : "<a:noAutofit/>") + "</" + (sheet ? "a" : "wps") + ":bodyPr>";
  if (sheet) return "<xdr:sp><xdr:nvSpPr>" + this.name(node, "xdr") + "<xdr:cNvSpPr/></xdr:nvSpPr>" + spPr + (words ? "<xdr:txBody>" + body + "<a:lstStyle/>" + words + "</xdr:txBody>" : "") + "</xdr:sp>";
  return "<wps:wsp>" + (inside ? this.name(node, "wps") : "") + "<wps:cNvSpPr/>" + spPr + (words ? "<wps:txbx><w:txbxContent>" + words + "</w:txbxContent></wps:txbx>" : "") + body + "</wps:wsp>";
};

/* The way words are bent along the path of [geometry]: two lines are level, and curves an arch or its like */
function vwOdfWarp(geometry) {
  var type = vwOdfAttr(geometry, "draw:type") || "", said = /^fontwork-(\w[\w-]*)/.exec(type), ooxml = /^ooxml-(text\w+)/.exec(type);
  if (ooxml) return ooxml[1];
  return said ? { "arch-up-curve": "textArchUp", "arch-down-curve": "textArchDown", "circle-curve": "textCircle", "slant-up": "textSlantUp", "slant-down": "textSlantDown", "chevron-up": "textChevron", "chevron-down": "textChevronInverted", "fade-up": "textFadeUp",
    "fade-down": "textFadeDown", "fade-right": "textFadeRight", "fade-left": "textFadeLeft", inflate: "textInflate", "triangle-up": "textTriangle", "triangle-down": "textTriangleInverted", stop: "textStop", wave: "textWave1" }[said[1]] || "textPlain" : "textPlain";
}

/* What is done to a picture's colours */
function vwOdfTint(g) {
  var light = vwOdfShare(g["draw:luminance"]), sharp = vwOdfShare(g["draw:contrast"]), clear = vwOdfShare(g["draw:image-opacity"]);
  return (clear !== null && clear < 1 ? '<a:alphaModFix amt="' + Math.round(clear * 1e5) + '"/>' : "") + (g["draw:color-mode"] === "greyscale" ? "<a:grayscl/>" : g["draw:color-mode"] === "mono" ? '<a:biLevel thresh="50000"/>' : "") +
    (light || sharp ? '<a:lum bright="' + Math.round((light || 0) * 1e5) + '" contrast="' + Math.round((sharp || 0) * 1e5) + '"/>' : "");
}

/* What is cut off a picture's sides, from the left round, in shares of it: the file has lengths of the size it is of itself */
function vwOdfCut(clip, bytes) {
  var m = /rect\(\s*([^)]*)\)/.exec(clip || ""), sides = m ? m[1].trim().split(/[\s,]+/).map(vwOdfPt) : [], b;
  if (sides.length !== 4 || !sides.some(function (v) { return v && Math.abs(v) > 0.05; }) || !(b = bytes())) return null;
  var size = vwOdfPictureSize(b);
  return size ? [sides[3] / size[0], sides[0] / size[1], sides[1] / size[0], sides[2] / size[1]].map(function (v) { return v || 0; }) : null;
}

/* The size a PNG, JPEG, GIF or BMP is of itself, in points, or null */
function vwOdfPictureSize(b) {
  function two(at) { return b[at] << 8 | b[at + 1]; }
  function four(at) { return two(at) * 65536 + two(at + 2); }
  var at;
  if (b[0] === 0x89 && b[1] === 0x50) {
    var w = four(16), h = four(20), x = 0, y = 0;
    for (at = 8; at + 12 < b.length && at < 4096; at += 12 + four(at)) {
      if (four(at + 4) === 0x70485973 && b[at + 16] === 1) { x = four(at + 8); y = four(at + 12); }
      if (four(at + 4) === 0x49444154) break;
    }
    return [w * (x ? 72 / (x * 0.0254) : 0.75), h * (y ? 72 / (y * 0.0254) : 0.75)];
  }
  if (b[0] === 0xFF && b[1] === 0xD8) {
    var dx = 96, dy = 96;
    for (at = 2; at + 9 < b.length && b[at] === 0xFF; at += 2 + two(at + 2)) {
      if (b[at + 1] === 0xE0 && b[at + 4] === 0x4A && b[at + 11]) {
        dx = two(at + 12) * (b[at + 11] === 2 ? 2.54 : 1) || 96;
        dy = two(at + 14) * (b[at + 11] === 2 ? 2.54 : 1) || 96;
      }
      if (b[at + 1] >= 0xC0 && b[at + 1] <= 0xCF && b[at + 1] !== 0xC4 && b[at + 1] !== 0xC8 && b[at + 1] !== 0xCC) return [two(at + 7) * 72 / dx, two(at + 5) * 72 / dy];
    }
  }
  if (b[0] === 0x47 && b[1] === 0x49) return [(b[6] | b[7] << 8) * 0.75, (b[8] | b[9] << 8) * 0.75];
  if (b[0] === 0x42 && b[1] === 0x4D) return [(b[18] | b[19] << 8) * 0.75, (b[22] | b[23] << 8) * 0.75];
  return null;
}

/* What kind of picture some bytes are, by the ending such a file has */
function vwOdfPictureKind(b, name) {
  if (b[0] === 0x89) return "png";
  if (b[0] === 0xFF && b[1] === 0xD8) return "jpeg";
  if (b[0] === 0x47 && b[1] === 0x49) return "gif";
  if (b[0] === 0x42 && b[1] === 0x4D) return "bmp";
  if (b[0] === 1 && !b[1] && b[40] === 0x20 && b[41] === 0x45) return "emf";
  if (b[0] === 0xD7 && b[1] === 0xCD || b[0] === 1 && b[2] === 9) return "wmf";
  if (b[0] === 0x52 && b[1] === 0x49 && b[8] === 0x57) return "webp";
  if (b[0] === 0x49 && b[1] === 0x49 || b[0] === 0x4D && b[1] === 0x4D) return "tiff";
  return /\.svg$/i.test(name) || b[0] === 0x3C ? "svg" : null;
}

/* ---------------------------------------------------------------------------------------------
 * Number formats
 * --------------------------------------------------------------------------------------------- */

/* The code Office has for a number format, by its style [name], or null for one that is not there */
function vwOdfDataCode(styles, name) {
  var node = name && styles.data[name];
  if (!node) return null;
  if (node.vwCode === undefined) {
    node.vwCode = "General";
    node.vwCode = vwOdfCode(styles, node);
  }
  return node.vwCode;
}

function vwOdfQuoted(text) {
  return !text ? "" : /^[ \-+$()\/:,.%]$/.test(text) ? (/^[%.,\/]$/.test(text) ? '"' + text + '"' : text) : '"' + text.replace(/"/g, '""') + '"';
}

/* What one style says by itself, with none of those it gives way to */
function vwOdfPattern(styles, node) {
  var kind = node.localName, date = kind === "date-style" || kind === "time-style", out = "", over = vwOdfAttr(node, "number:truncate-on-overflow") === "false", words = vwOdfKid(node, "style:text-properties"), hex = vwOdfHex(vwOdfAttr(words, "fo:color"));
  function many(el, name) { return vwOdfCount(el, name, 0); }
  function zeros(n, sign) { return new Array(Math.max(0, n) + 1).join(sign || "0"); }
  vwOdfKids(node).forEach(function (el) {
    var n = vwOdfName(el), long = vwOdfAttr(el, "number:style") === "long", whole, places, least;
    if (n === "number:text") out += date && /^[\/:.,\- ]$/.test(el.textContent) ? el.textContent : el.textContent === "%" && kind === "percentage-style" ? "%" : vwOdfQuoted(el.textContent);
    else if (n === "number:text-content") out += "@";
    else if (n === "number:currency-symbol") out += vwOdfQuoted(el.textContent);
    else if (n === "number:fill-character") out += "*" + (el.textContent || " ").charAt(0);
    else if (n === "number:number" || n === "number:scientific-number") {
      whole = many(el, "number:min-integer-digits");
      places = vwOdfAttr(el, "number:decimal-places");
      least = vwOdfAttr(el, "number:min-decimal-places");
      // One with no places given shows as many as the number has
      if (n === "number:number" && places === null && whole <= 1 && vwOdfAttr(el, "number:grouping") !== "true") { out += "General"; return; }
      var group = vwOdfAttr(el, "number:grouping") === "true", factor = +vwOdfAttr(el, "number:display-factor") || 1, code = group && whole < 4 ? "#,##0".slice(0, 5 - whole) + zeros(whole) : (whole ? "" : "#") + zeros(whole);
      if (group && !whole) code = "#,###";
      // Words between a number's digits
      var inside = vwOdfKids(el, "number:embedded-text").map(function (t) { return [vwOdfCount(t, "number:position", 0), t.textContent]; }).sort(function (a, b) { return a[0] - b[0]; });
      inside.forEach(function (t) {
        var at = 0, i = code.length;
        while (i > 0 && at < t[0]) if (/[0#]/.test(code.charAt(--i))) at++;
        while (at < t[0]) { code = "#" + code; at++; }
        code = code.slice(0, i) + vwOdfQuoted(t[1]) + code.slice(i);
      });
      places = Math.min(+places || 0, 30);
      if (vwOdfAttr(el, "number:decimal-replacement") === "" && least === null) least = 0;
      least = least === null ? places : Math.min(+least || 0, places);
      if (places) code += "." + zeros(least) + zeros(places - least, "#");
      while (factor >= 1000) { code += ","; factor /= 1000; }
      if (n === "number:scientific-number") code += "E" + (vwOdfAttr(el, "number:forced-exponent-sign") === "false" ? "-" : "+") + zeros(many(el, "number:min-exponent-digits") || 2);
      out += code;
    } else if (n === "number:fraction") {
      whole = vwOdfAttr(el, "number:min-integer-digits");
      var under = vwOdfAttr(el, "number:denominator-value");
      out += (whole === null ? "" : (+whole ? zeros(+whole) : "#") + " ") + zeros(many(el, "number:min-numerator-digits") || 1, "?") + "/" + (under || zeros(many(el, "number:min-denominator-digits") || 1, "?"));
    } else if (n === "number:day") out += long ? "dd" : "d";
    else if (n === "number:month") out += vwOdfAttr(el, "number:textual") === "true" ? long ? "mmmm" : "mmm" : long ? "mm" : "m";
    else if (n === "number:year") out += long ? "yyyy" : "yy";
    else if (n === "number:day-of-week") out += long ? "dddd" : "ddd";
    else if (n === "number:era") out += "";
    else if (n === "number:hours") out += over ? "[h" + (long ? "h" : "") + "]" : long ? "hh" : "h";
    else if (n === "number:minutes") out += over && !/h/.test(out) ? "[mm]" : long ? "mm" : "m";
    else if (n === "number:seconds") {
      places = many(el, "number:decimal-places");
      out += (over && !/[hm]/.test(out) ? "[ss]" : long ? "ss" : "s") + (places ? "." + zeros(Math.min(places, 9)) : "");
    } else if (n === "number:am-pm") out += "AM/PM";
    else if (n === "number:boolean") out += "General";
  });
  if (kind === "text-style" && !out) out = "@";
  var names = { "000000": "Black", "0000FF": "Blue", "00FFFF": "Cyan", "00FF00": "Green", FF00FF: "Magenta", FF0000: "Red", FFFFFF: "White", FFFF00: "Yellow" };
  return (names[hex] ? "[" + names[hex] + "]" : "") + (out || (kind === "boolean-style" ? "General" : ""));
}

/* The parts of a format each hold for some numbers: a style names the others and says when, and is itself for the rest */
function vwOdfCode(styles, node) {
  var own = vwOdfPattern(styles, node), maps = vwOdfKids(node, "style:map").map(function (m) {
    var when = /value\(\)\s*(<=|>=|!=|<>|<|>|=)\s*(-?[\d.]+)/.exec(vwOdfAttr(m, "style:condition") || ""), to = styles.data[vwOdfAttr(m, "style:apply-style-name")];
    return when && to ? { is: when[1].replace("!=", "<>"), than: +when[2], code: vwOdfPattern(styles, to) } : null;
  }).filter(Boolean);
  if (!maps.length) return own;
  var usual = maps.length === 1 ? maps[0].than === 0 && maps[0].is === ">=" : maps[0].than === 0 && maps[0].is === ">" && maps[1].than === 0 && maps[1].is === "<";
  // Three and the text's own, as an accountant's format has them
  if (maps.length === 3 && usual && maps[2].is === "=") return maps[0].code + ";" + maps[1].code + ";" + maps[2].code + ";" + own;
  if (usual) return maps.map(function (m) { return m.code; }).concat(own).join(";");
  return maps.slice(0, 2).map(function (m) { return "[" + m.is + m.than + "]" + m.code; }).concat(own).join(";");
}
