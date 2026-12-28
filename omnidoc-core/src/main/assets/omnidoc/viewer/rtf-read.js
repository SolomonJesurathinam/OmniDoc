"use strict";

/*
 * Rich Text Format, read into the parts of a .docx, which the page then draws as it does any other.
 *
 * An .rtf is one long line of text in which a backslash starts an instruction, \b for bold and \par for
 * the end of a paragraph, and braces mark how far an instruction reaches: formatting set inside a group is
 * forgotten where the group closes. A group can also be a "destination", somewhere other than the page for
 * its text to go: the font table, a footnote, a picture written out in hexadecimal.
 *
 * The text is read in a single pass with a stack of states, one per open brace. A note, a header or the
 * words in a shape are stories of their own, read by the same pass over their own stretch of the file. The
 * groups that say something and are not text (the fonts, the lists, a shape's properties) are small, and
 * are read whole, as trees.
 *
 * Every writer spells the formatting of a paragraph and of its text out in full wherever it applies, and
 * what it leaves out is at its plainest whatever the paragraph's style says. So all of it is compared with
 * the style here, and what differs is written, the plain included.
 */

/*
 * The Windows code page for each \fcharset a font can declare. Text older than Unicode
 * is bytes whose meaning depends on the font they are set in, which is how one file
 * holds Russian and Japanese at once.
 */
var RTF_CHARSETS = {
  0: 1252, 77: 10000, 128: 932, 129: 949, 130: 949, 134: 936, 136: 950, 161: 1253,
  162: 1254, 163: 1258, 177: 1255, 178: 1256, 186: 1257, 204: 1251, 222: 874, 238: 1250,
  254: 437
};

/* What TextDecoder calls each of them. Anything else is read as 1252. */
var RTF_DECODER_NAMES = {
  874: "windows-874", 932: "shift_jis", 936: "gbk", 949: "euc-kr", 950: "big5",
  1250: "windows-1250", 1251: "windows-1251", 1252: "windows-1252", 1253: "windows-1253",
  1254: "windows-1254", 1255: "windows-1255", 1256: "windows-1256", 1257: "windows-1257",
  1258: "windows-1258", 10000: "macintosh", 866: "ibm866", 65001: "utf-8"
};

var RTF_DECODERS = {};

/*
 * The IBM PC's own code pages, which \pc and \pca name: 437, the PC's first, and 850,
 * the one it had in Western Europe. TextDecoder knows neither, so here is each one's
 * half above ASCII, the characters for the bytes 0x80 to 0xFF in order.
 */
var RTF_OEM_PAGES = {
  437:
    "\u00C7\u00FC\u00E9\u00E2\u00E4\u00E0\u00E5\u00E7\u00EA\u00EB\u00E8\u00EF\u00EE\u00EC\u00C4\u00C5" +
    "\u00C9\u00E6\u00C6\u00F4\u00F6\u00F2\u00FB\u00F9\u00FF\u00D6\u00DC\u00A2\u00A3\u00A5\u20A7\u0192" +
    "\u00E1\u00ED\u00F3\u00FA\u00F1\u00D1\u00AA\u00BA\u00BF\u2310\u00AC\u00BD\u00BC\u00A1\u00AB\u00BB" +
    "\u2591\u2592\u2593\u2502\u2524\u2561\u2562\u2556\u2555\u2563\u2551\u2557\u255D\u255C\u255B\u2510" +
    "\u2514\u2534\u252C\u251C\u2500\u253C\u255E\u255F\u255A\u2554\u2569\u2566\u2560\u2550\u256C\u2567" +
    "\u2568\u2564\u2565\u2559\u2558\u2552\u2553\u256B\u256A\u2518\u250C\u2588\u2584\u258C\u2590\u2580" +
    "\u03B1\u00DF\u0393\u03C0\u03A3\u03C3\u00B5\u03C4\u03A6\u0398\u03A9\u03B4\u221E\u03C6\u03B5\u2229" +
    "\u2261\u00B1\u2265\u2264\u2320\u2321\u00F7\u2248\u00B0\u2219\u00B7\u221A\u207F\u00B2\u25A0\u00A0",
  850:
    "\u00C7\u00FC\u00E9\u00E2\u00E4\u00E0\u00E5\u00E7\u00EA\u00EB\u00E8\u00EF\u00EE\u00EC\u00C4\u00C5" +
    "\u00C9\u00E6\u00C6\u00F4\u00F6\u00F2\u00FB\u00F9\u00FF\u00D6\u00DC\u00F8\u00A3\u00D8\u00D7\u0192" +
    "\u00E1\u00ED\u00F3\u00FA\u00F1\u00D1\u00AA\u00BA\u00BF\u00AE\u00AC\u00BD\u00BC\u00A1\u00AB\u00BB" +
    "\u2591\u2592\u2593\u2502\u2524\u00C1\u00C2\u00C0\u00A9\u2563\u2551\u2557\u255D\u00A2\u00A5\u2510" +
    "\u2514\u2534\u252C\u251C\u2500\u253C\u00E3\u00C3\u255A\u2554\u2569\u2566\u2560\u2550\u256C\u00A4" +
    "\u00F0\u00D0\u00CA\u00CB\u00C8\u0131\u00CD\u00CE\u00CF\u2518\u250C\u2588\u2584\u00A6\u00CC\u2580" +
    "\u00D3\u00DF\u00D4\u00D2\u00F5\u00D5\u00B5\u00FE\u00DE\u00DA\u00DB\u00D9\u00FD\u00DD\u00AF\u00B4" +
    "\u00AD\u00B1\u2017\u00BE\u00B6\u00A7\u00F7\u00B8\u00B0\u00A8\u00B7\u00B9\u00B3\u00B2\u25A0\u00A0"
};

/* A decoder for one of RTF_OEM_PAGES, which does what TextDecoder does for the rest. */
function rtfOemDecoder(high) {
  return {
    decode: function (bytes) {
      var out = "";
      for (var i = 0; i < bytes.length; i++) {
        out += bytes[i] < 0x80 ? String.fromCharCode(bytes[i]) : high.charAt(bytes[i] - 0x80);
      }
      return out;
    }
  };
}

function rtfDecoder(codePage) {
  if (!RTF_DECODERS[codePage]) {
    var made;
    try {
      made = RTF_OEM_PAGES[codePage] ? rtfOemDecoder(RTF_OEM_PAGES[codePage])
        : new TextDecoder(RTF_DECODER_NAMES[codePage] || "windows-1252");
    } catch (e) {
      made = new TextDecoder("windows-1252");
    }
    RTF_DECODERS[codePage] = made;
  }
  return RTF_DECODERS[codePage];
}

/* Whether a byte opens a two-byte character in one of the East Asian code pages. */
function rtfIsLead(codePage, b) {
  if (codePage === 932) return (b >= 0x81 && b <= 0x9F) || (b >= 0xE0 && b <= 0xFC);
  if (codePage === 936 || codePage === 949 || codePage === 950) return b >= 0x81 && b <= 0xFE;
  return false;
}

/* The characters that are instructions rather than bytes. */
var RTF_CHARS = {
  emdash: "\u2014", endash: "\u2013", emspace: "\u2003", enspace: "\u2002",
  qmspace: "\u2005", bullet: "\u2022", lquote: "\u2018", rquote: "\u2019",
  ldblquote: "\u201C", rdblquote: "\u201D", zwj: "\u200D", zwnj: "\u200C", zwbo: "\u200B", zwnbo: "\u2060",
  ltrmark: "\u200E", rtlmark: "\u200F", tab: "\t"
};

/* Groups that are not the document's text and are not marked with \* as safe to ignore, as others are */
var RTF_SKIPPED = {};
("info filetbl template comment doccomm private xe tc tcn rxe txe panose falt fname fontemb fontfile ftnsep ftnsepc ftncn aftnsep aftnsepc aftncn " +
  "objdata objclass objname nonshppict shprslt sp sn sv bkmkcolf pn pnseclvl rsidtbl atnid atnauthor annotation atrfstart atrfend atnref atndate atnicn atntime " +
  "nextfile pgdsctbl title subject author operator keywords category company manager creatim revtim printim buptim formfield datafield listpicture mmathPict " +
  // What a table inside a table is for a reader that cannot draw one, which this can
  "nonesttables").split(" ").forEach(function (w) { RTF_SKIPPED[w] = true; });

/* Those marked so that are read all the same */
var RTF_KNOWN = {};
"shppict shpinst fldinst fldrslt ud nesttableprops moMath moMathPara bkmkstart bkmkend listtable listoverridetable revtbl footnote do background".split(" ").forEach(function (w) { RTF_KNOWN[w] = true; });

/* ------------------------------------------------------------------------------------
 * The file as instructions and text
 * ---------------------------------------------------------------------------------- */

var RTF_OPEN = 1, RTF_CLOSE = 2, RTF_WORD = 3, RTF_TEXT = 4, RTF_HEX = 5, RTF_SIGN = 6;

function RtfReader(b, from, to) {
  this.b = b;
  this.at = from;
  this.end = to;
  this.word = "";
  this.num = 0;
  this.has = false;
}

/* What comes next, 0 at the end. A word leaves its name and number; text, where it is: [from, at) */
RtfReader.prototype.next = function () {
  var b = this.b, end = this.end;
  while (this.at < end) {
    var c = b[this.at++];
    if (c === 0x7B) return RTF_OPEN;
    if (c === 0x7D) return RTF_CLOSE;
    if (c === 0x0A || c === 0x0D) continue;   // the file's own line ends, and no part of the text
    if (c !== 0x5C) {
      this.from = this.at - 1;
      while (this.at < end && (c = b[this.at]) !== 0x5C && c !== 0x7B && c !== 0x7D && c !== 0x0A && c !== 0x0D) this.at++;
      return RTF_TEXT;
    }
    c = b[this.at++];
    if (c === 0x27) {
      this.num = parseInt(String.fromCharCode(b[this.at], b[this.at + 1]), 16);
      this.at += 2;
      if (this.num !== this.num) continue;
      return RTF_HEX;
    }
    if ((c | 32) >= 0x61 && (c | 32) <= 0x7A) {
      var from = this.at - 1, n = 0, sign = 1, digits = 0;
      while (this.at < end && (c = b[this.at] | 32) >= 0x61 && c <= 0x7A) this.at++;
      this.word = String.fromCharCode.apply(null, b.subarray(from, Math.min(this.at, from + 64)));
      if (b[this.at] === 0x2D) { sign = -1; this.at++; }
      while (this.at < end && b[this.at] >= 0x30 && b[this.at] <= 0x39) { n = n * 10 + b[this.at++] - 0x30; digits++; }
      if (b[this.at] === 0x20) this.at++;
      this.num = sign * n;
      this.has = digits > 0;
      return RTF_WORD;
    }
    this.num = c;
    return RTF_SIGN;
  }
  return 0;
};

/* On to the brace that closes the group being read, answering where it is */
RtfReader.prototype.skip = function () {
  var b = this.b, end = this.end, deep = 0, at = this.at;
  for (; at < end; at++) {
    var c = b[at];
    if (c === 0x7B) deep++;
    else if (c === 0x7D) { if (!deep--) break; }
    else if (c === 0x5C) {
      at++;
      // \bin, after which that many bytes can be anything at all
      if (b[at] === 0x62 && b[at + 1] === 0x69 && b[at + 2] === 0x6E && b[at + 3] >= 0x30 && b[at + 3] <= 0x39) {
        this.at = at - 1;
        this.next();
        at = this.at + this.num - 1;
      }
    }
  }
  return (this.at = Math.min(at, end));
};

/* A character \u gives, whose number is as signed as the writer liked */
function rtfUnicode(n) {
  return String.fromCharCode(n & 0xFFFF);
}

function rtfSign(c) {
  return c === 0x7E ? "\u00A0" : c === 0x2D ? "\u00AD" : c === 0x5F ? "\u2011" : c === 0x5C || c === 0x7B || c === 0x7D ? String.fromCharCode(c) : "";
}

/* Groups a tree says only the place of: they are long, or are read for themselves */
var RTF_SHUT = { pict: 1, svb: 1, shptxt: 1, dptxbxtext: 1, objdata: 1, datafield: 1 };

/*
 * The group from [from] to its closing brace as a tree: { from, to, star, head: its first word, items },
 * each item a string, an instruction { w, n, has }, or a group.
 */
function rtfTree(doc, from, to) {
  var r = new RtfReader(doc.b, from, to), top = { from: from, to: to, items: [], head: "" }, stack = [], node = top, held = [], page = doc.codePage, uc = 1, skip = 0, kind;
  function text(s) {
    var last = node.items.length - 1;
    if (typeof node.items[last] === "string") node.items[last] += s; else node.items.push(s);
  }
  function flush() {
    if (held.length) text(rtfDecoder(page).decode(new Uint8Array(held)));
    held = [];
  }
  while ((kind = r.next())) {
    if (kind === RTF_HEX) { if (skip > 0) skip--; else held.push(r.num); continue; }
    if (kind === RTF_TEXT) {
      for (var i = r.from; i < r.at; i++) if (skip > 0) skip--; else held.push(doc.b[i]);
      continue;
    }
    if (kind === RTF_SIGN) {
      if (r.num === 0x2A) node.star = true;
      else if (skip > 0) skip--;
      else { flush(); text(rtfSign(r.num)); }
      continue;
    }
    flush();
    if (kind === RTF_OPEN) {
      skip = 0;
      if (stack.length > 400) break;
      var kid = { from: r.at, to: r.at, items: [], head: "", uc: uc, page: page };
      node.items.push(kid);
      stack.push(node);
      node = kid;
    } else if (kind === RTF_CLOSE) {
      skip = 0;
      if (!stack.length) break;
      node.to = r.at - 1;
      uc = node.uc;
      page = node.page;
      node = stack.pop();
    } else {
      var w = r.word;
      if (skip > 0 && RTF_CHARS[w]) { skip--; continue; }
      if (w === "u") { text(rtfUnicode(r.num)); skip = uc; continue; }
      skip = 0;
      if (w === "uc") { uc = Math.max(0, r.num); continue; }
      if (w === "bin") { r.at += Math.max(0, r.num); continue; }
      if (w === "fcharset") page = RTF_CHARSETS[r.num] || doc.codePage;
      if (RTF_CHARS[w]) { text(RTF_CHARS[w]); continue; }
      if (!node.head) node.head = w;
      node.items.push({ w: w, n: r.num, has: r.has });
      if (RTF_SHUT[w]) { node.from = r.at; r.skip(); }
    }
  }
  flush();
  return top;
}

function rtfKids(node, head) {
  return node.items.filter(function (k) { return k.items && (!head || k.head === head); });
}

/* The number that goes with a word of a group */
function rtfSaid(node, word, other) {
  for (var i = node.items.length - 1; i >= 0; i--) if (node.items[i].w === word) return node.items[i].n;
  return other;
}

/* The text of a group, [deep] with that of the groups in it that are text too */
function rtfWords(node, deep) {
  return node.items.map(function (k) {
    if (typeof k === "string") return k;
    if (!deep || !k.items || RTF_SKIPPED[k.head] || /^(bkmkstart|bkmkend)$/.test(k.head)) return "";
    // Of a field within one, what it shows
    if (k.head === "field") return rtfKids(k, "fldrslt").map(function (one) { return rtfWords(one, true); }).join("");
    return k.star && !RTF_KNOWN[k.head] ? "" : rtfWords(k, true);
  }).join("");
}

/* ------------------------------------------------------------------------------------
 * What the file keeps in tables
 * ---------------------------------------------------------------------------------- */

function rtfFonts(doc, tree) {
  // Each is in a group of its own, or, from the oldest writers, all are in one
  var all = rtfKids(tree).filter(function (k) { return k.head !== "fonttbl"; });
  if (!all.length) {
    var one = null;
    tree.items.forEach(function (k) {
      if (k.w === "f") all.push(one = { items: [], head: "f" });
      if (one) one.items.push(k);
    });
  }
  all.forEach(function (k) {
    var n = rtfSaid(k, "f"), set = rtfSaid(k, "fcharset", 1), cpg = rtfSaid(k, "cpg"), other = rtfKids(k, "falt")[0], shape = rtfKids(k, "panose")[0];
    if (n === undefined) return;
    var name = rtfWords(k).split(";")[0].trim(), kind = k.items.filter(function (i) { return /^f(roman|swiss|modern|script|decor)$/.test(i.w || ""); })[0];
    // A font has an entry for each alphabet it is used for, told apart by what follows its name
    if (set > 1) name = name.replace(/ (CE|Cyr|Greek|Tur|Baltic|\((Arabic|Hebrew|Vietnamese|Thai)\))$/, "");
    doc.fonts[n] = {
      name: name || "Times New Roman", other: other ? rtfWords(other).split(";")[0].trim() : "", set: set, page: cpg || (set === 1 ? 0 : RTF_CHARSETS[set]) || 0,
      symbol: set === 2 || /^(symbol|wingdings|webdings|zapf ?dingbats)/i.test(name), far: /^(128|129|130|134|136)$/.test(set), cs: /^(177|178|222)$/.test(set),
      family: { froman: "roman", fswiss: "swiss", fmodern: "modern", fscript: "script", fdecor: "decorative" }[kind && kind.w] || "auto",
      pitch: ["default", "fixed", "variable"][rtfSaid(k, "fprq", 0)] || "default", panose: shape ? rtfWords(shape).replace(/[^0-9a-f]/gi, "") : ""
    };
  });
}

function rtfColours(doc, tree) {
  var rgb = [null, 0, 0];
  doc.colours = [];
  tree.items.forEach(function (k) {
    var at = { red: 0, green: 1, blue: 2 }[k.w];
    if (at !== undefined) rgb[at] = Math.max(0, Math.min(255, k.n));
    else if (typeof k === "string") k.replace(/;/g, function () {
      doc.colours.push(rgb[0] === null ? null : ((1 << 24) + (rgb[0] << 16) + (rgb[1] << 8) + rgb[2]).toString(16).slice(1).toUpperCase());
      rgb = [null, 0, 0];
    });
  });
}

function rtfStyles(doc, tree) {
  rtfKids(tree).forEach(function (k) {
    if (k.head === "ts") { rtfTableStyle(doc, k); return; }
    if (/^(cs|tsrowd|ds)$/.test(k.head) || k.items.some(function (i) { return /^(cs|ts|ds)$/.test(i.w || ""); })) return;
    var g = { cf: doc.plain, pf: {} };
    k.items.forEach(function (i) { if (i.w && i.w !== "s") rtfCharWord(doc, g, i.w, i.n, i.has) || rtfParaWord(doc, g, i.w, i.n, i.has); });
    g.pf.s = rtfSaid(k, "s", 0);
    doc.styles[g.pf.s] = { id: "s" + g.pf.s, name: rtfWords(k).split(";")[0].trim(), chars: rtfRunMap(doc, g.cf), paras: rtfParaMap(doc, g.pf), pf: g.pf };
  });
}

var RTF_STYLE_SIDES = { tsbrdrt: "top", tsbrdrl: "left", tsbrdrb: "bottom", tsbrdrr: "right" };
/* The parts of a table a style can say something of, each over those before it */
var RTF_TABLE_PARTS = ["", "tscbandhorzodd", "tscbandhorzeven", "tscbandvertodd", "tscbandverteven", "tscfirstcol", "tsclastcol", "tscfirstrow", "tsclastrow", "tscnwcell", "tscnecell", "tscswcell", "tscsecell"];

/*
 * A table's style, or what one says of a part of a table: the shades and lines alone, since all else of
 * it is spelled out where the table is. These are too, but by a cell that says nothing of them.
 */
function rtfTableStyle(doc, k) {
  var is = { lines: {} }, g = {}, part = "";
  k.items.forEach(function (i) {
    if (RTF_TABLE_PARTS.indexOf(i.w) > 0) part = i.w;
    else if (RTF_STYLE_SIDES[i.w]) g.line = is.lines[RTF_STYLE_SIDES[i.w]] = {};
    else if (/^(ts|tr)brdr/.test(i.w || "")) g.line = null;
    else if (/^tscell(cfpat|cbpat|pct)$/.test(i.w || "")) is[i.w] = i.n;
    else if (i.w) rtfLineWord(g, i.w, i.n);
  });
  var n = rtfSaid(k, "ts", 0);
  (doc.tables[n] || (doc.tables[n] = {}))[part] = is;
}

/* What the style of its table says of a cell that leaves it unsaid. [parts] are those of the table it is in. */
function rtfCellStyle(doc, style, parts, cell) {
  var held = doc.tables[style], sides = cell.props.tcBorders.kids;
  if (!held) return;
  RTF_TABLE_PARTS.forEach(function (part) {
    var is = held[part], shade;
    if (!is || part && (!parts || !parts[part])) return;
    if (cell.bare && (shade = rtfShade(doc, is.tscellpct, is.tscellcfpat, is.tscellcbpat))) cell.props.shd = shade;
    ["top", "left", "bottom", "right"].forEach(function (s) {
      var line = !cell.said[s] && rtfLine(doc, is.lines[s]);
      if (line) sides[s] = line;
    });
  });
}

/* One level of a list, as a .docx has it */
function rtfLevel(doc, k, n) {
  var g = { cf: {}, pf: {} }, words = rtfKids(k, "leveltext")[0], kind = rtfSaid(k, "levelnfcn", rtfSaid(k, "levelnfc", 0)), text = "";
  k.items.forEach(function (i) { if (i.w) rtfCharWord(doc, g, i.w, i.n, i.has) || rtfParaWord(doc, g, i.w, i.n, i.has); });
  var said = words ? rtfWords(words) : "", font = doc.fonts[g.cf.f];
  // Its first character is how many there are, and a small one the number of that level
  for (var i = 1; i <= said.charCodeAt(0) && i < said.length; i++) {
    var c = said.charCodeAt(i);
    text += c < 9 ? "%" + (c + 1) : c > 127 && c < 256 && font && font.symbol ? String.fromCharCode(0xF000 + c) : said.charAt(i);
  }
  var pPr = {}, paras = rtfParaMap(doc, g.pf), chars = rtfRunMap(doc, g.cf, true);
  if (g.pf.li !== undefined || g.pf.lin !== undefined || g.pf.fi !== undefined) pPr.ind = paras.ind;
  if (paras.tabs) pPr.tabs = paras.tabs;
  return '<w:lvl w:ilvl="' + n + '"><w:start w:val="' + rtfSaid(k, "levelstartat", 1) + '"/><w:numFmt w:val="' + vwWordNumber(kind) + '"/>' + (rtfSaid(k, "levelnorestart") ? '<w:lvlRestart w:val="0"/>' : "") + (rtfSaid(k, "levellegal") ? "<w:isLgl/>" : "") +
    '<w:suff w:val="' + (["tab", "space", "nothing"][rtfSaid(k, "levelfollow", 0)] || "tab") + '"/><w:lvlText w:val="' + vwXmlEscape(kind === 255 ? "" : text) + '"/><w:lvlJc w:val="' + (["left", "center", "right"][rtfSaid(k, "leveljcn", rtfSaid(k, "leveljc", 0))] || "left") + '"/>' +
    vwWordHolds("pPr", vwWordProps(pPr)) + vwWordHolds("rPr", vwWordProps(chars)) + "</w:lvl>";
}

function rtfLists(doc, tree) {
  rtfKids(tree, "list").forEach(function (k) {
    var n = doc.lists.length;
    doc.lists.push('<w:abstractNum w:abstractNumId="' + n + '"><w:multiLevelType w:val="' + (rtfSaid(k, "listsimple") ? "singleLevel" : "multilevel") + '"/>' +
      rtfKids(k, "listlevel").map(function (one, i) { return rtfLevel(doc, one, i); }).join("") + "</w:abstractNum>");
    doc.listAt[rtfSaid(k, "listid")] = n;
  });
}

function rtfOverrides(doc, tree) {
  rtfKids(tree, "listoverride").forEach(function (k) {
    var list = doc.listAt[rtfSaid(k, "listid")], ls = rtfSaid(k, "ls");
    if (list === undefined || ls === undefined || doc.nums[ls]) return;
    doc.nums[ls] = '<w:num w:numId="' + ls + '"><w:abstractNumId w:val="' + list + '"/>' + rtfKids(k, "lfolevel").map(function (one, i) {
      var level = rtfKids(one, "listlevel")[0], start = rtfSaid(one, "listoverridestartat") !== undefined ? rtfSaid(level || one, "levelstartat") : undefined;
      return '<w:lvlOverride w:ilvl="' + i + '">' + (start !== undefined ? '<w:startOverride w:val="' + start + '"/>' : "") + (level && rtfSaid(one, "listoverrideformat") !== undefined ? rtfLevel(doc, level, i) : "") + "</w:lvlOverride>";
    }).join("") + "</w:num>";
  });
}

/* ------------------------------------------------------------------------------------
 * Lines, shades and colours
 * ---------------------------------------------------------------------------------- */

function rtfInk(doc, n) {
  return doc.colours[n] || null;
}

var RTF_LINES = {
  brdrs: "single", brdrth: "thick", brdrdb: "double", brdrdot: "dotted", brdrdash: "dashed", brdrhair: "hair", brdrdashsm: "dashSmallGap", brdrdashd: "dotDash",
  brdrdashdd: "dotDotDash", brdrtriple: "triple", brdrtnthsg: "thickThinSmallGap", brdrthtnsg: "thinThickSmallGap", brdrtnthtnsg: "thinThickThinSmallGap",
  brdrtnthmg: "thickThinMediumGap", brdrthtnmg: "thinThickMediumGap", brdrtnthtnmg: "thinThickThinMediumGap", brdrtnthlg: "thickThinLargeGap", brdrthtnlg: "thinThickLargeGap",
  brdrtnthtnlg: "thinThickThinLargeGap", brdrwavy: "wave", brdrwavydb: "doubleWave", brdrdashdotstr: "dashDotStroked", brdremboss: "threeDEmboss",
  brdrengrave: "threeDEngrave", brdroutset: "outset", brdrinset: "inset", brdrnone: "nil", brdrnil: "nil", brdrtbl: "table"
};

/* A word that says something of the line whose side was named last. */
function rtfLineWord(g, word, n) {
  var line = g.line;
  if (RTF_LINES[word]) { if (line) line.kind = RTF_LINES[word]; return true; }
  if (word === "brdrw") { if (line) line.w = n; }
  else if (word === "brdrcf") { if (line) line.cf = n; }
  else if (word === "brsp") { if (line) line.space = n; }
  else if (word === "brdrsh") { if (line) line.shadow = true; }
  else if (word !== "brdrframe") return false;
  return true;
}

/* It as attributes, null for one that was never said to be of any kind */
function rtfLine(doc, line) {
  if (!line || !line.kind) return null;
  if (line.kind === "nil" || line.kind === "table") return { val: "nil" };
  // Twentieths of a point into eighths. One said to be thick is twice as wide as it says
  var sz = line.w === undefined ? 4 : Math.round(line.w * 0.4);
  if (line.kind === "thick") sz *= 2;
  return { val: line.kind === "hair" || line.kind === "thick" ? "single" : line.kind, sz: line.kind === "hair" ? 1 : Math.max(sz, 1), space: Math.round((line.space || 0) / 20), color: rtfInk(doc, line.cf) || "auto", shadow: line.shadow ? 1 : null };
}

var RTF_PATTERNS = { horiz: "thinHorzStripe", vert: "thinVertStripe", fdiag: "thinReverseDiagStripe", bdiag: "thinDiagStripe", cross: "thinHorzCross", dcross: "thinDiagCross",
  dkhoriz: "horzStripe", dkvert: "vertStripe", dkfdiag: "reverseDiagStripe", dkbdiag: "diagStripe", dkcross: "horzCross", dkdcross: "diagCross" };
var RTF_PERCENTS = [5, 10, 12, 15, 20, 25, 30, 35, 37, 40, 45, 50, 55, 60, 62, 65, 70, 75, 80, 85, 87, 90, 95];

/* A shade, of [part] hundredths of a percent of one colour over another, or a pattern of the two */
function rtfShade(doc, part, front, back, pattern) {
  var fill = rtfInk(doc, back), ink = rtfInk(doc, front), val = pattern || "clear";
  if (!pattern && part >= 10000) val = "solid";
  else if (!pattern && part > 0) val = "pct" + RTF_PERCENTS.reduce(function (a, b) { return Math.abs(b - part / 100) < Math.abs(a - part / 100) ? b : a; });
  if (val === "clear" && !fill) return null;
  return { val: val, color: ink || "auto", fill: fill || "auto" };
}

/* ------------------------------------------------------------------------------------
 * How text looks
 * ---------------------------------------------------------------------------------- */

var RTF_TOGGLES = { b: "b", i: "i", strike: "strike", striked: "dstrike", caps: "caps", scaps: "smallCaps", v: "vanish", embo: "emboss", impr: "imprint", outl: "outline", shad: "shadow", ab: "bCs", ai: "iCs" };

var RTF_UNDERLINES = { ul: "single", uld: "dotted", uldash: "dash", uldashd: "dotDash", uldashdd: "dotDotDash", uldb: "double", ulhwave: "wavyHeavy", ulldash: "dashLong", ulth: "thick", ulthd: "dottedHeavy",
  ulthdash: "dashedHeavy", ulthdashd: "dashDotHeavy", ulthdashdd: "dashDotDotHeavy", ulthldash: "dashLongHeavy", ululdbwave: "wavyDouble", ulw: "words", ulwave: "wave" };

var RTF_MARKS = { "000000": "black", "0000FF": "blue", "00FFFF": "cyan", "00FF00": "green", FF00FF: "magenta", FF0000: "red", FFFF00: "yellow", FFFFFF: "white", "000080": "darkBlue", "008080": "darkCyan",
  "008000": "darkGreen", "800080": "darkMagenta", "800000": "darkRed", "808000": "darkYellow", "808080": "darkGray", C0C0C0: "lightGray" };

/* The looks of a group's text, its own to change: a group's are shared with those within it until one changes */
function rtfOwnChars(g) {
  if (!g.ownChars) { g.cf = Object.assign({}, g.cf); g.ownChars = true; }
  g.cf.$as = null;
  return g.cf;
}

/* A word that says how text looks; answers whether it was one */
function rtfCharWord(doc, g, word, n, has) {
  var on = !has || n !== 0, cf;
  if (RTF_TOGGLES[word]) { rtfOwnChars(g)[RTF_TOGGLES[word]] = on; return true; }
  if (RTF_UNDERLINES[word]) { rtfOwnChars(g).u = on ? RTF_UNDERLINES[word] : null; return true; }
  switch (word) {
    case "plain": g.cf = doc.plain; g.ownChars = false; return true;
    case "ulnone": rtfOwnChars(g).u = null; return true;
    case "ulc": rtfOwnChars(g).ulc = n; return true;
    case "fs": rtfOwnChars(g).sz = n; return true;
    case "afs": rtfOwnChars(g).szCs = n; return true;
    case "cf": rtfOwnChars(g).cf = n; return true;
    case "highlight": rtfOwnChars(g).mark = n; return true;
    case "cb": case "chcbpat": rtfOwnChars(g).back = n; return true;
    case "chcfpat": rtfOwnChars(g).front = n; return true;
    case "chshdng": rtfOwnChars(g).shade = n; return true;
    case "super": rtfOwnChars(g).vert = on ? "superscript" : null; return true;
    case "sub": rtfOwnChars(g).vert = on ? "subscript" : null; return true;
    case "nosupersub": rtfOwnChars(g).vert = null; return true;
    case "up": rtfOwnChars(g).lift = has ? n : 6; return true;
    case "dn": rtfOwnChars(g).lift = has ? -n : -6; return true;
    case "expndtw": rtfOwnChars(g).room = n; return true;
    case "expnd": cf = rtfOwnChars(g); if (!cf.room) cf.room = n * 5; return true;
    case "kerning": rtfOwnChars(g).kern = n; return true;
    case "charscalex": rtfOwnChars(g).wide = n; return true;
    case "lang": rtfOwnChars(g).lang = n; return true;
    case "langfe": rtfOwnChars(g).langFar = n; return true;
    case "accnone": rtfOwnChars(g).em = null; return true;
    case "accdot": rtfOwnChars(g).em = "dot"; return true;
    case "acccomma": rtfOwnChars(g).em = "comma"; return true;
    case "acccircle": rtfOwnChars(g).em = "circle"; return true;
    case "accunderdot": rtfOwnChars(g).em = "underDot"; return true;
    case "chbrdr": g.line = rtfOwnChars(g).box = {}; return true;
    case "revised": case "mvt": rtfOwnChars(g).added = on; return true;
    case "deleted": case "mvf": rtfOwnChars(g).gone = on; return true;
    case "revauth": case "mvauth": rtfOwnChars(g).author = n; return true;
    case "revauthdel": rtfOwnChars(g).authorGone = n; return true;
    // Which characters what follows is for. Of the two directions the last named is the text's own
    case "ltrch": rtfOwnChars(g).rtl = false; return true;
    case "rtlch": rtfOwnChars(g).rtl = true; return true;
    case "fcs": g.for = n ? "far" : null; return true;
    case "loch": g.for = "lo"; return true;
    case "hich": g.for = "hi"; return true;
    case "dbch": g.for = "db"; return true;
    case "af":
      cf = rtfOwnChars(g);
      if (/lo|hi|db/.test(g.for || "")) { cf[g.for] = n; cf.bytes = n; } else cf.af = n;
      return true;
    case "f":
      cf = rtfOwnChars(g);
      cf.f = cf.bytes = n;
      if (g.for === "db") cf.db = n; else cf.lo = cf.hi = undefined;
      return true;
  }
  return false;
}

/*
 * It as a .docx has it, each property by its name, those at their plainest left out. [only] what was
 * said, for a list's numbers, which are in their paragraph's looks but for that.
 */
function rtfRunMap(doc, cf, only) {
  var out = {}, name;
  function font(n) { return doc.fonts[n] ? doc.fonts[n].name : null; }
  function put(name, said) { if (said) out[name] = {}; else if (only && said === false) out[name] = { val: 0 }; }
  ["b", "i", "strike", "dstrike", "caps", "smallCaps", "vanish", "emboss", "imprint", "outline", "shadow"].forEach(function (k) { put(k, cf[k]); });
  // Text that runs from the right has its own looks where other text has those of the other kind
  var main = cf.f === undefined ? null : font(cf.f) || (only ? null : "Times New Roman"), own = doc.fonts[cf.f] || {}, other = cf.af === undefined ? own.cs || cf.rtl ? main : null : font(cf.af);
  put("bCs", cf.rtl || cf.bCs === undefined ? cf.b : cf.bCs);
  put("iCs", cf.rtl || cf.iCs === undefined ? cf.i : cf.iCs);
  if (cf.sz !== undefined || !only) out.sz = { val: cf.sz || 24 };
  if (cf.sz !== undefined || cf.szCs !== undefined || !only) out.szCs = { val: (cf.rtl ? cf.sz : cf.szCs || cf.sz) || 24 };
  var fonts = { ascii: font(cf.lo) || main, hAnsi: font(cf.hi) || main, eastAsia: font(cf.db) || (own.far ? main : null), cs: cf.rtl ? main : other };
  if (own.symbol && !only) fonts.eastAsia = main;
  if (vwWordProps({ x: fonts }).length > 6) out.rFonts = fonts;
  if (cf.u) out.u = { val: cf.u, color: rtfInk(doc, cf.ulc) };
  if (rtfInk(doc, cf.cf)) out.color = { val: rtfInk(doc, cf.cf) };
  var mark = rtfInk(doc, cf.mark), shade = rtfShade(doc, cf.shade, cf.front, cf.back);
  if (mark && RTF_MARKS[mark]) out.highlight = { val: RTF_MARKS[mark] };
  else if (mark) shade = { val: "clear", color: "auto", fill: mark };
  if (shade) out.shd = shade;
  if (cf.vert) out.vertAlign = { val: cf.vert };
  if (cf.lift) out.position = { val: cf.lift };
  if (cf.room) out.spacing = { val: cf.room };
  if (cf.kern) out.kern = { val: cf.kern };
  if (cf.wide && cf.wide !== 100) out.w = { val: cf.wide };
  if (cf.em) out.em = { val: cf.em };
  if (cf.box && rtfLine(doc, cf.box)) out.bdr = rtfLine(doc, cf.box);
  if (cf.rtl && !only) out.rtl = {};
  if (vwWordLanguage(cf.lang) || vwWordLanguage(cf.langFar)) out.lang = { val: vwWordLanguage(cf.lang), eastAsia: vwWordLanguage(cf.langFar) };
  if (!only) for (name in out) out[name] = vwWordProps(rtfOne(name, out[name]));
  return out;
}

function rtfOne(name, value) {
  var one = {};
  one[name] = value;
  return one;
}

/* What turns a property off that a style turns on */
var RTF_PLAIN = {
  u: { val: "none" }, color: { val: "auto" }, highlight: { val: "none" }, shd: { val: "clear", color: "auto", fill: "auto" }, vertAlign: { val: "baseline" }, position: { val: 0 }, spacing: { val: 0 }, kern: { val: 0 },
  w: { val: 100 }, em: { val: "none" }, bdr: { val: "nil" }, lang: null, rFonts: null, sz: null, szCs: null, jc: { val: "left" }, pBdr: null, framePr: null, tabs: null, outlineLvl: { val: 9 }, textAlignment: { val: "auto" },
  numPr: '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>'
};

/* What is in the properties [map] and not in those of [base], as elements */
function rtfBeyond(map, base) {
  var out = "", name;
  for (name in map) if (map[name] !== base[name]) out += map[name];
  for (name in base) if (map[name] === undefined) out += vwWordProps(rtfOne(name, RTF_PLAIN[name] === undefined ? { val: 0 } : RTF_PLAIN[name]));
  return out;
}

function rtfRunLook(doc, cf, style) {
  var held = cf.$as || (cf.$as = {}), key = style ? style.id : "";
  if (held[key] === undefined) held[key] = rtfBeyond(rtfRunMap(doc, cf), style ? style.chars : doc.chars);
  return held[key];
}

/* ------------------------------------------------------------------------------------
 * How a paragraph is set
 * ---------------------------------------------------------------------------------- */

function rtfOwnPara(g) {
  if (!g.ownPara) { g.pf = Object.assign({}, g.pf); g.ownPara = true; }
  return g.pf;
}

/* Words that keep their number, and those that say yes or no, by the name the paragraph has them under */
var RTF_PARA_NUMBERS = {};
"li ri fi lin rin sb sa sl slmult sbauto saauto lisb lisa shading cfpat cbpat outlinelevel absw absh dxfrtext dfrmtxtx dfrmtxty dropcapli dropcapt ls ilvl itap s".split(" ").forEach(function (w) { RTF_PARA_NUMBERS[w] = true; });
var RTF_PARA_FLAGS = { keep: "keepLines", keepn: "keepNext", pagebb: "pageBreakBefore", contextualspace: "contextualSpacing", noline: "suppressLineNumbers", nosnaplinegrid: "noGrid", intbl: "intbl", rtlpar: "bidi" };
var RTF_PARA_SIDES = { brdrt: "top", brdrl: "left", brdrb: "bottom", brdrr: "right", brdrbtw: "between", brdrbar: "bar" };
var RTF_FRAME = {
  phmrg: ["hAnchor", "margin"], phpg: ["hAnchor", "page"], phcol: ["hAnchor", "text"], pvmrg: ["vAnchor", "margin"], pvpg: ["vAnchor", "page"], pvpara: ["vAnchor", "text"],
  posxc: ["xAlign", "center"], posxi: ["xAlign", "inside"], posxo: ["xAlign", "outside"], posxl: ["xAlign", "left"], posxr: ["xAlign", "right"],
  posyil: ["yAlign", "inline"], posyt: ["yAlign", "top"], posyc: ["yAlign", "center"], posyb: ["yAlign", "bottom"], posyin: ["yAlign", "inside"], posyout: ["yAlign", "outside"],
  nowrap: ["wrap", "notBeside"], wraparound: ["wrap", "around"], wraptight: ["wrap", "tight"], wrapthrough: ["wrap", "through"], abslock: ["anchorLock", 1]
};

/* A word that says how a paragraph is set; answers whether it was one */
function rtfParaWord(doc, g, word, n, has) {
  var pf;
  if (RTF_PARA_NUMBERS[word]) { rtfOwnPara(g)[word] = n; return true; }
  if (RTF_PARA_FLAGS[word]) { rtfOwnPara(g)[RTF_PARA_FLAGS[word]] = !has || n !== 0; return true; }
  if (RTF_PARA_SIDES[word]) {
    pf = rtfOwnPara(g);
    pf.lines = Object.assign({}, pf.lines);
    g.line = pf.lines[RTF_PARA_SIDES[word]] = {};
    return true;
  }
  function frame(name, value) {
    pf = rtfOwnPara(g);
    pf.frame = Object.assign({}, pf.frame);
    pf.frame[name] = value;
    return true;
  }
  if (RTF_FRAME[word]) return frame(RTF_FRAME[word][0], RTF_FRAME[word][1]);
  if (/^bg(dk)?(horiz|vert|[fb]diag|d?cross)$/.test(word)) { rtfOwnPara(g).pattern = RTF_PATTERNS[word.slice(2)]; return true; }
  if (word.slice(0, 3) === "tsc" && RTF_TABLE_PARTS.indexOf(word) > 0) {
    pf = rtfOwnPara(g);
    pf.parts = Object.assign({}, pf.parts);
    pf.parts[word] = true;
    return true;
  }
  switch (word) {
    case "pard": g.pf = {}; g.ownPara = true; return true;
    case "ql": case "qr": case "qc": case "qj": case "qd": case "qt": rtfOwnPara(g).jc = { ql: "left", qr: "right", qc: "center", qj: "both", qd: "distribute", qt: "thaiDistribute" }[word]; return true;
    case "qk": rtfOwnPara(g).jc = "both"; return true;
    case "ltrpar": rtfOwnPara(g).bidi = false; return true;
    case "widctlpar": rtfOwnPara(g).widow = true; return true;
    case "nowidctlpar": rtfOwnPara(g).widow = false; return true;
    case "hyphpar": rtfOwnPara(g).noHyphens = has && n === 0; return true;
    case "box": pf = rtfOwnPara(g); pf.lines = Object.assign({}, pf.lines); g.line = pf.lines.top = pf.lines.left = pf.lines.bottom = pf.lines.right = {}; return true;
    case "posx": case "posnegx": return frame("x", n);
    case "posy": case "posnegy": return frame("y", n);
    case "faauto": case "fahang": case "facenter": case "faroman": case "favar": case "fafixed": rtfOwnPara(g).align = { fahang: "top", facenter: "center", faroman: "baseline", favar: "bottom" }[word]; return true;
    case "tqr": case "tqc": case "tqdec": g.tab = { tqr: "right", tqc: "center", tqdec: "decimal" }[word]; return true;
    case "tldot": case "tlmdot": case "tlhyph": case "tlul": case "tlth": case "tleq": g.leader = { tldot: "dot", tlmdot: "middleDot", tlhyph: "hyphen", tlul: "underscore", tlth: "heavy", tleq: "hyphen" }[word]; return true;
    case "tx": case "tb":
      pf = rtfOwnPara(g);
      pf.tabs = Object.assign({}, pf.tabs);
      pf.tabs[n] = '<w:tab w:val="' + (word === "tb" ? "bar" : g.tab || "left") + '"' + (g.leader ? ' w:leader="' + g.leader + '"' : "") + ' w:pos="' + n + '"/>';
      g.tab = g.leader = null;
      return true;
  }
  return false;
}

/* It as a .docx has it, as elements by their names */
function rtfParaMap(doc, pf) {
  var out = {}, bidi = pf.bidi, name;
  if (pf.jc && pf.jc !== (bidi ? "right" : "left")) out.jc = { val: bidi && pf.jc === "left" ? "right" : pf.jc };
  if (bidi) out.bidi = {};
  // Which side comes first is the paragraph's own affair in the newer words, and the older are of the page
  var li = pf.lin !== undefined ? pf.lin : (bidi ? pf.ri : pf.li) || 0, ri = pf.rin !== undefined ? pf.rin : (bidi ? pf.li : pf.ri) || 0, fi = pf.fi || 0;
  out.ind = { left: li, right: ri, firstLine: fi >= 0 ? fi : null, hanging: fi < 0 ? -fi : null };
  var line = pf.sl || 0, spacing = out.spacing = { before: pf.sb || 0, after: pf.sa || 0, line: line ? Math.abs(line) : 240, lineRule: line && pf.slmult !== 1 ? line < 0 ? "exact" : "atLeast" : "auto" };
  if (pf.sbauto) spacing.beforeAutospacing = 1;
  if (pf.saauto) spacing.afterAutospacing = 1;
  if (pf.lisb) spacing.beforeLines = pf.lisb;
  if (pf.lisa) spacing.afterLines = pf.lisa;
  ["contextualSpacing", "keepNext", "keepLines", "pageBreakBefore", "suppressLineNumbers"].forEach(function (k) { if (pf[k]) out[k] = {}; });
  if (pf.widow) out.widowControl = {};
  if (pf.noHyphens) out.suppressAutoHyphens = {};
  if (pf.noGrid) out.snapToGrid = { val: 0 };
  if (pf.align) out.textAlignment = { val: pf.align };
  if (pf.outlinelevel >= 0 && pf.outlinelevel < 9 && pf.outlinelevel !== undefined) out.outlineLvl = { val: pf.outlinelevel };
  var shade = rtfShade(doc, pf.shading, pf.cfpat, pf.cbpat, pf.pattern);
  if (shade) out.shd = shade;
  if (pf.lines) {
    var kids = {};
    ["top", "left", "bottom", "right", "between", "bar"].forEach(function (s) { kids[s] = rtfLine(doc, pf.lines[s]); });
    if (vwWordProps(kids)) out.pBdr = { kids: kids };
  }
  if (pf.tabs) out.tabs = "<w:tabs>" + Object.keys(pf.tabs).map(Number).sort(function (a, b) { return a - b; }).map(function (n) { return pf.tabs[n]; }).join("") + "</w:tabs>";
  if (pf.ls && doc.nums[pf.ls]) out.numPr = '<w:numPr><w:ilvl w:val="' + (pf.ilvl || 0) + '"/><w:numId w:val="' + pf.ls + '"/></w:numPr>';
  if (pf.frame || pf.absw || pf.absh || pf.dropcapli) {
    var frame = Object.assign({ hAnchor: "text", vAnchor: "margin" }, pf.frame);
    if (pf.absw) frame.w = pf.absw;
    if (pf.absh) { frame.h = Math.abs(pf.absh); frame.hRule = pf.absh < 0 ? "exact" : "atLeast"; }
    if (pf.dropcapli) { frame.dropCap = pf.dropcapt === 2 ? "margin" : "drop"; frame.lines = pf.dropcapli; }
    if (pf.dfrmtxtx || pf.dxfrtext) frame.hSpace = pf.dfrmtxtx !== undefined ? pf.dfrmtxtx : pf.dxfrtext;
    if (pf.dfrmtxty || pf.dxfrtext) frame.vSpace = pf.dfrmtxty !== undefined ? pf.dfrmtxty : pf.dxfrtext;
    out.framePr = frame;
  }
  for (name in out) out[name] = vwWordProps(rtfOne(name, out[name]));
  return out;
}

/* What a paragraph says beyond its style */
function rtfParaLook(doc, pf) {
  var style = doc.styles[pf.s || 0], map = rtfParaMap(doc, pf), base = style ? style.paras : doc.paras, out = "";
  if (map.numPr) {
    // Its list says where it is set, unless it does, which a style's word on it is not
    if (pf.li === undefined && pf.lin === undefined && pf.fi === undefined) delete map.ind;
    else base = Object.assign({}, base, { ind: "" });
    if (map.ind === undefined) base = Object.assign({}, base, { ind: undefined });
  }
  // A stop the style has and the paragraph does not is one to take away, and so with its lines
  if (style && style.pf.tabs && map.tabs !== base.tabs) {
    var gone = Object.keys(style.pf.tabs).filter(function (n) { return !pf.tabs || !pf.tabs[n]; }).map(function (n) { return '<w:tab w:val="clear" w:pos="' + n + '"/>'; }).join("");
    map.tabs = "<w:tabs>" + gone + (map.tabs || "").replace(/<\/?w:tabs>/g, "") + "</w:tabs>";
  }
  if (style && base.pBdr && map.pBdr !== base.pBdr) {
    map.pBdr = "<w:pBdr>" + Object.keys(style.pf.lines).filter(function (s) { return !pf.lines || !pf.lines[s]; }).map(function (s) { return "<w:" + s + ' w:val="nil"/>'; }).join("") + (map.pBdr || "").replace(/<\/?w:pBdr>/g, "") + "</w:pBdr>";
  }
  for (var name in base) if (base[name] === undefined) { base = Object.assign({}, base); delete base[name]; }
  out = rtfBeyond(map, base);
  return (style ? '<w:pStyle w:val="' + style.id + '"/>' : "") + out;
}

/* ------------------------------------------------------------------------------------
 * A row
 * ---------------------------------------------------------------------------------- */

function rtfRow() {
  return { cells: [], cell: {}, said: {}, lines: {}, spot: {} };
}

var RTF_ROW_SPOT = {
  tphmrg: ["horzAnchor", "margin"], tphpg: ["horzAnchor", "page"], tphcol: ["horzAnchor", "text"], tpvmrg: ["vertAnchor", "margin"], tpvpg: ["vertAnchor", "page"], tpvpara: ["vertAnchor", "text"],
  tposxc: ["tblpXSpec", "center"], tposxi: ["tblpXSpec", "inside"], tposxo: ["tblpXSpec", "outside"], tposxl: ["tblpXSpec", "left"], tposxr: ["tblpXSpec", "right"],
  tposyt: ["tblpYSpec", "top"], tposyc: ["tblpYSpec", "center"], tposyb: ["tblpYSpec", "bottom"], tposyil: ["tblpYSpec", "inline"], tposyin: ["tblpYSpec", "inside"], tposyout: ["tblpYSpec", "outside"]
};
var RTF_ROW_NUMBERS = { tposx: "tblpX", tposnegx: "tblpX", tposy: "tblpY", tposnegy: "tblpY", tdfrmtxtLeft: "leftFromText", tdfrmtxtRight: "rightFromText", tdfrmtxtTop: "topFromText", tdfrmtxtBottom: "bottomFromText" };
var RTF_ROW_SIDES = { trbrdrt: "top", trbrdrl: "left", trbrdrb: "bottom", trbrdrr: "right", trbrdrh: "insideH", trbrdrv: "insideV" };
var RTF_CELL_SIDES = { clbrdrt: "top", clbrdrl: "left", clbrdrb: "bottom", clbrdrr: "right", cldglu: "tl2br", cldgll: "tr2bl" };

/* A word that says something of the row being described; answers whether it was one */
function rtfRowWord(g, row, word, n, has) {
  var cell = row.cell, m;
  if (word === "cellx") {
    cell.right = n;
    row.cells.push(cell);
    row.cell = {};
    g.line = null;
    return true;
  }
  if (RTF_ROW_SPOT[word]) { row.spot[RTF_ROW_SPOT[word][0]] = RTF_ROW_SPOT[word][1]; return true; }
  if (RTF_ROW_NUMBERS[word]) { row.spot[RTF_ROW_NUMBERS[word]] = n; return true; }
  if (RTF_ROW_SIDES[word]) { g.line = row.lines[RTF_ROW_SIDES[word]] = {}; return true; }
  if (RTF_CELL_SIDES[word]) { if (!cell.lines) cell.lines = {}; g.line = cell.lines[RTF_CELL_SIDES[word]] = {}; return true; }
  if (word === "rtlrow" || word === "taprtl") { row.said.rtl = true; return true; }
  if ((m = /^clbg(dk)?(hor|vert|[fb]diag|d?cross)$/.exec(word))) { cell.pattern = RTF_PATTERNS[(m[1] || "") + (m[2] === "hor" ? "horiz" : m[2])]; return true; }
  if (/^cl/.test(word)) { cell[word] = has ? n : true; return true; }
  if (/^(tr|tb|irow|lastrow|ts$)/.test(word) && word !== "trowd") { row.said[word] = has ? n : true; return true; }
  return false;
}

function rtfWidth(kind, n) {
  return kind === 3 ? { w: n, type: "dxa" } : kind === 2 ? { w: n, type: "pct" } : kind === 1 ? { w: 0, type: "auto" } : null;
}

/* The row as vwWordTable takes one, without what is in its cells */
function rtfRowIs(doc, row) {
  var said = row.said, table = {}, props = {}, out = { cells: [], table: table, props: props, fits: said.trautofit === 1 }, edges = out.edges = [said.trleft || 0];
  var gap = said.trgaph === undefined ? 0 : said.trgaph, pad = {};
  if (said.trqc || said.trqr) table.jc = { val: said.trqc ? "center" : "right" };
  if (said.rtl) table.bidiVisual = {};
  table.tblW = rtfWidth(said.trftsWidth, said.trwWidth);
  if (said.tblind !== undefined && said.tblindtype === 3) table.tblInd = { w: said.tblind, type: "dxa" };
  if (Object.keys(row.spot).length) table.tblpPr = Object.assign({ vertAnchor: "margin", horzAnchor: "text" }, row.spot);
  if (said.trspdl && said.trspdfl === 3) table.tblCellSpacing = { w: said.trspdl, type: "dxa" };
  [["top", "t"], ["left", "l"], ["bottom", "b"], ["right", "r"]].forEach(function (s) {
    if (said["trpadd" + s[1]] !== undefined && said["trpaddf" + s[1]] !== 0) pad[s[0]] = { w: said["trpadd" + s[1]], type: "dxa" };
  });
  ["top", "bottom"].forEach(function (s) { if (!pad[s]) pad[s] = { w: 0, type: "dxa" }; });
  if (!pad.left) pad.left = { w: Math.max(0, gap), type: "dxa" };
  if (!pad.right) pad.right = { w: Math.max(0, gap), type: "dxa" };
  table.tblCellMar = { kids: pad };
  var lines = {}, any = false;
  ["top", "left", "bottom", "right", "insideH", "insideV"].forEach(function (s) { if ((lines[s] = rtfLine(doc, row.lines[s]))) any = true; });
  if (any) table.tblBorders = { kids: lines };
  if (said.trrh) props.trHeight = { val: Math.abs(said.trrh), hRule: said.trrh < 0 ? "exact" : "atLeast" };
  if (said.trhdr) props.tblHeader = {};
  if (said.trkeep) props.cantSplit = {};
  row.cells.forEach(function (cell) {
    var is = {}, sides = {}, room = {};
    edges.push(cell.right);
    if (cell.clvmgf || cell.clvmrg) is.vMerge = { val: cell.clvmgf ? "restart" : "continue" };
    ["top", "left", "bottom", "right", "tl2br", "tr2bl"].forEach(function (s) { sides[s] = cell.lines ? rtfLine(doc, cell.lines[s]) : null; });
    is.tcBorders = { kids: sides };
    is.shd = rtfShade(doc, cell.clshdng, cell.clcfpat, cell.clcbpat, cell.pattern);
    if (cell.clvertalc || cell.clvertalb) is.vAlign = { val: cell.clvertalc ? "center" : "bottom" };
    if (cell.cltxtbrl || cell.cltxbtlr || cell.cltxlrtbv || cell.cltxtbrlv) is.textDirection = { val: cell.cltxtbrl ? "tbRl" : cell.cltxbtlr ? "btLr" : cell.cltxlrtbv ? "lrTbV" : "tbRlV" };
    if (cell.clNoWrap) is.noWrap = {};
    // Word writes the room above a cell's text under the name of that to the left, and the other way about
    [["top", "l"], ["left", "t"], ["bottom", "b"], ["right", "r"]].forEach(function (s) { if (cell["clpad" + s[1]] !== undefined && cell["clpadf" + s[1]] === 3) room[s[0]] = { w: cell["clpad" + s[1]], type: "dxa" }; });
    is.tcMar = { kids: room };
    var told = {};
    ["top", "left", "bottom", "right"].forEach(function (s) { told[s] = sides[s] && cell.lines[s].kind !== "table"; });
    out.cells.push({ props: is, said: told, bare: cell.clcbpat === undefined && cell.clcfpat === undefined && !cell.clshdng && !cell.pattern, across: !!cell.clmrg, free: out.fits && cell.clftsWidth === 1 });
  });
  out.spot = JSON.stringify([table.tblpPr, said.ts]);
  return out;
}

/* ------------------------------------------------------------------------------------
 * Pictures and shapes
 * ---------------------------------------------------------------------------------- */

/* The bytes written out in hexadecimal, or after \bin as they are, from [from] to [to] */
function rtfBytes(b, from, to) {
  var out = new Uint8Array((to - from >> 1) + 1), n = 0, high = -1;
  for (var i = from; i < to; i++) {
    var c = b[i], v = c >= 0x30 && c <= 0x39 ? c - 0x30 : (c |= 32) >= 0x61 && c <= 0x66 ? c - 0x57 : -1;
    if (v < 0) continue;
    if (high < 0) high = v; else { out[n++] = high * 16 + v; high = -1; }
  }
  return out.subarray(0, n);
}

var RTF_PICTURES = { pngblip: "png", jpegblip: "jpeg", emfblip: "emf", wmetafile: "wmf", dibitmap: "bmp", wbitmap: null, macpict: null, pmmetafile: null };

/* The picture in a group: { name, content, w, h: its size in twentieths of a point, cut, props } */
function rtfPicture(doc, from, to) {
  if (doc.pictures[from] !== undefined) return doc.pictures[from];
  var r = new RtfReader(doc.b, from, to), said = {}, name = null, data = null, props = {}, more = {}, kind;
  while ((kind = r.next())) {
    if (kind === RTF_OPEN) {
      var at = r.at, end = r.skip(), tree;
      r.at = end + 1;
      if (doc.b[at] === 0x5C && doc.b[at + 1] === 0x2A && (tree = rtfTree(doc, at, end)).head === "picprop") props = rtfArtProps(doc, tree, more);
    } else if (kind === RTF_WORD) {
      if (RTF_PICTURES[r.word] !== undefined) name = RTF_PICTURES[r.word];
      if (r.word === "bin") { data = doc.b.subarray(r.at, r.at + r.num); r.at += Math.max(0, r.num); }
      else said[r.word] = r.num;
    } else if (kind === RTF_TEXT && !data) {
      // Lines of it, with nothing else between them
      while (r.at < to && doc.b[r.at] !== 0x5C && doc.b[r.at] !== 0x7B && doc.b[r.at] !== 0x7D) r.at++;
      if (r.at - r.from > 1) data = rtfBytes(doc.b, r.from, r.at);
    }
  }
  var w = said.picwgoal || (name === "wmf" ? said.picw / 2540 * 1440 : said.picw * 15) || 0, h = said.pichgoal || (name === "wmf" ? said.pich / 2540 * 1440 : said.pich * 15) || 0;
  var sides = [said.piccropl || 0, said.piccropt || 0, said.piccropr || 0, said.piccropb || 0];
  var out = name ? {
    name: name, props: props, stands: !!more.fPseudoInline, content: name === "wmf" && data ? vwArtPlaced(data, 0, 0, said.picw || w * 2540 / 1440, said.pich || h * 2540 / 1440, w * 635, h * 635) : name === "bmp" && data ? vwArtBitmap(data) : data,
    cut: w && h ? [sides[0] / w, sides[1] / h, sides[2] / w, sides[3] / h] : null,
    w: (w - sides[0] - sides[2]) * (said.picscalex > 0 ? said.picscalex : 100) / 100, h: (h - sides[1] - sides[3]) * (said.picscaley > 0 ? said.picscaley : 100) / 100
  } : null;
  return (doc.pictures[from] = out);
}

/* The properties of a shape, by the names .rtf has for them and the numbers the other files do */
var RTF_ART = {}, RTF_ART_BITS = {};
("rotation 4,dxTextLeft 129,dyTextTop 130,dxTextRight 131,dyTextBottom 132,WrapText 133,anchorText 135,txflTextFlow 136,cdirFont 137,gtextUNICODE 192,gtextAlign 194,gtextSize 195,gtextSpacing 196,gtextFont 197," +
  "cropFromTop 256,cropFromBottom 257,cropFromLeft 258,cropFromRight 259,pib 260,pictureTransparent 263,pictureContrast 264,pictureBrightness 265,pictureGamma 266," +
  "geoLeft 320,geoTop 321,geoRight 322,geoBottom 323,shapePath 324,pVerticies 325,pSegmentInfo 326,adjustValue 327,adjust2Value 328,adjust3Value 329,adjust4Value 330,adjust5Value 331,adjust6Value 332,adjust7Value 333," +
  "adjust8Value 334,adjust9Value 335,adjust10Value 336,pGuides 342,pInscribe 343," +
  "fillType 384,fillColor 385,fillOpacity 386,fillBackColor 387,fillBackOpacity 388,fillCrMod 389,fillBlip 390,fillWidth 393,fillHeight 394,fillAngle 395,fillFocus 396,fillToLeft 397,fillToTop 398,fillToRight 399,fillToBottom 400," +
  "fillRectLeft 401,fillRectTop 402,fillRectRight 403,fillRectBottom 404,fillDztype 405,fillShadePreset 406,fillShadeColors 407,fillShadeType 412," +
  "lineColor 448,lineOpacity 449,lineBackColor 450,lineType 452,lineFillBlip 453,lineWidth 459,lineMiterLimit 460,lineStyle 461,lineDashing 462,lineDashStyle 463,lineStartArrowhead 464,lineEndArrowhead 465," +
  "lineStartArrowWidth 466,lineStartArrowLength 467,lineEndArrowWidth 468,lineEndArrowLength 469,lineJoinStyle 470,lineEndCapStyle 471," +
  "shadowType 512,shadowColor 513,shadowHighlight 514,shadowOpacity 516,shadowOffsetX 517,shadowOffsetY 518,shadowScaleXToX 521,shadowScaleYToX 522,shadowScaleXToY 523,shadowScaleYToY 524,shadowOriginX 528,shadowOriginY 529," +
  "wzName 896,wzDescription 897,pWrapPolygonVertices 899,dxWrapDistLeft 900,dyWrapDistTop 901,dxWrapDistRight 902,dyWrapDistBottom 903,posh 911,posrelh 912,posv 913,posrelv 914").split(",").forEach(function (one) { RTF_ART[one.split(" ")[0]] = +one.split(" ")[1]; });
// Those that say yes or no share a number with others, each its own bit of it
("fFitShapeToText 190,gtextFReverseRows 240,fGtext 241,gtextFVertical 242,gtextFKern 243,gtextFTight 244,gtextFStretch 245,gtextFShrinkFit 246,gtextFBestFit 247,gtextFNormalize 248,gtextFDxMeasure 249,gtextFBold 250," +
  "gtextFItalic 251,gtextFUnderline 252,gtextFShadow 253,gtextFSmallcaps 254,gtextFStrikethrough 255,pictureGray 317,pictureBiLevel 318,fShadowOK 378,f3DOK 379,fLineOK 380,fFillShadeShapeOK 382,fFillOK 383,fRecolorFillAsPicture 441," +
  "fUseShapeAnchor 442,fFilled 443,fHitTestFill 444,fillShape 445,fillUseRect 446,fNoFillHitTest 447,fArrowheadsOK 507,fLine 508,fHitTestLine 509,lineFillShape 510,fNoLineDrawDash 511,fShadow 574,fshadowObscured 575," +
  "fLayoutInCell 944,fStandardHR 946,fNoshadeHR 947,fHorizRule 948,fAllowOverlap 950,fReallyHidden 951,fBehindDocument 954,fHidden 958").split(",").forEach(function (one) { RTF_ART_BITS[one.split(" ")[0]] = +one.split(" ")[1]; });

/* A list, "size;count;one;another" with (x,y) for one that is two, as the bytes the other files have it in */
function rtfArtList(text) {
  var items = text.split(";"), size = +items.shift() || 0, n = +items.shift() || 0, one = size === 0xFFF0 ? 4 : size, d = new Uint8Array(6 + n * one), v = new DataView(d.buffer);
  if (!(size > 0 && n > 0 && n < 65536)) return null;
  v.setUint16(0, n, true);
  v.setUint16(2, n, true);
  v.setUint16(4, size, true);
  items.slice(0, n).forEach(function (item, i) {
    var parts = item.replace(/[()\s]/g, "").split(","), wide = one / parts.length;
    parts.forEach(function (p, k) {
      var at = 6 + i * one + k * wide;
      if (wide >= 4) v.setInt32(at, +p | 0, true); else if (wide >= 2) v.setInt16(at, +p, true); else v.setUint8(at, +p);
    });
  });
  return d;
}

function rtfUtf16(text) {
  var d = new Uint8Array(text.length * 2 + 2);
  for (var i = 0; i < text.length; i++) { d[i * 2] = text.charCodeAt(i) & 255; d[i * 2 + 1] = text.charCodeAt(i) >> 8; }
  return d;
}

/* The properties said in the \sp groups of [tree], as vwArtProps gives a shape's; what is not one of them goes to [more] by its name */
function rtfArtProps(doc, tree, more) {
  var out = {};
  rtfKids(tree, "sp").forEach(function (sp) {
    var name = rtfKids(sp, "sn")[0], value = rtfKids(sp, "sv")[0];
    if (!name) return;
    name = rtfWords(name, true).trim();
    var text = value ? rtfWords(value, true) : "", id = RTF_ART[name], bit = RTF_ART_BITS[name], held = value && rtfKids(value, "pict")[0], n = parseInt(text, 10) || 0;
    if (more) more[name] = n;
    if (bit !== undefined) {
      var group = bit | 63, had = out[group] || (out[group] = { v: 0, d: null }), at = 1 << group - bit;
      had.v = (had.v & ~at | (n ? at : 0) | at << 16) >>> 0;
    } else if (id === undefined) return;
    else if (held) {
      var picture = rtfPicture(doc, held.from, held.to);
      if (picture && picture.content) out[id] = { v: doc.blips.push(picture), d: null };
    }
    else if (id === 192 || id === 197 || id === 896 || id === 897) out[id] = { v: 0, d: rtfUtf16(text) };
    else if (/^\s*\d+;\d+;/.test(text)) out[id] = { v: 0, d: rtfArtList(text) };
    else out[id] = { v: n >>> 0, d: null };
  });
  return out;
}

function rtfInts(list) {
  var d = new Uint8Array(list.length * 4), v = new DataView(d.buffer);
  list.forEach(function (n, i) { v.setInt32(i * 4, n | 0, true); });
  return d;
}

/* A shape or group, as the tree vwArtRead gives for one in the other files: { node, said: where it goes } */
function rtfShape(doc, tree) {
  var inst = rtfKids(tree, "shpinst")[0] || tree, more = {}, props = rtfArtProps(doc, inst, more), group = tree.head === "shpgrp" || more.groupRight !== undefined;
  var own = { t: 0xF004, props: props, kids: [{ t: 0xF00A, n: more.shapeType || 0, d: rtfInts([rtfSaid(inst, "shplid", 0), (more.fFlipH || more.fRelFlipH ? 0x40 : 0) | (more.fFlipV || more.fRelFlipV ? 0x80 : 0)]) }] };
  if (more.relRight !== undefined) {
    own.kids.push({ t: 0xF00F, d: rtfInts([more.relLeft || 0, more.relTop || 0, more.relRight, more.relBottom || 0]) });
    if (more.relRotation && !props[4]) props[4] = { v: more.relRotation, d: null };
  }
  var words = rtfKids(inst, "shptxt")[0], node = own;
  if (words) own.words = words;
  if (group) {
    own.kids.push({ t: 0xF009, d: rtfInts([more.groupLeft || 0, more.groupTop || 0, more.groupRight || 0, more.groupBottom || 0]) });
    node = { t: 0xF003, kids: [own].concat(inst.items.filter(function (k) { return k.items && /^(shp|shpgrp)$/.test(k.head); }).map(function (k) { return rtfShape(doc, k).node; })) };
  }
  return { node: node, inst: inst, more: more };
}

function rtfShapeXml(doc, part, tree) {
  var shape = rtfShape(doc, tree), inst = shape.inst, l = rtfSaid(inst, "shpleft", 0), t = rtfSaid(inst, "shptop", 0), w = rtfSaid(inst, "shpright", 0) - l, h = rtfSaid(inst, "shpbottom", 0) - t;
  if (shape.more.fPseudoInline) {
    var made = vwWordShape(part.writer.shape(shape.node, { x: 0, y: 0, w: w * 635, h: h * 635 }));
    return made ? vwWordDrawing(made, { w: w * 635, h: h * 635 }, ++doc.drawn) : "";
  }
  function from(page, margin) { return rtfSaid(inst, page) !== undefined ? 1 : rtfSaid(inst, margin) !== undefined ? 0 : 2; }
  return vwWordFloating(part, shape.node, { x: l, y: t, w: w, h: h, acrossFrom: from("shpbxpage", "shpbxmargin"), downFrom: from("shpbypage", "shpbymargin"), wrap: rtfSaid(inst, "shpwr", 3), side: rtfSaid(inst, "shpwrk", 0),
    behind: !!rtfSaid(inst, "shpfblwtxt", 0), order: rtfSaid(inst, "shpz", 0) + 1 }, ++doc.drawn);
}

/* A drawing the way Word 6 and Word 95 wrote them: a box, a line or an ellipse, alone or several together */
function rtfOldShapes(doc, part, tree) {
  var out = "", base = { x: 0, y: 0 }, one = null, spot = { acrossFrom: 2, downFrom: 2, wrap: 3, side: 0, behind: false, order: rtfSaid(tree, "dodhgt", 0) };
  function ink(kind, other) { return rtfSaid(one, kind + "r") === undefined ? other : rtfSaid(one, kind + "r", 0) | rtfSaid(one, kind + "g", 0) << 8 | rtfSaid(one, kind + "b", 0) << 16; }
  function done() {
    if (!one) return;
    var x = rtfSaid(one, "dpx", 0), y = rtfSaid(one, "dpy", 0), w = rtfSaid(one, "dpxsize", 0), h = rtfSaid(one, "dpysize", 0), words = rtfKids(one, "dptxbxtext")[0];
    if (one.head === "dpgroup") base = { x: base.x + x, y: base.y + y };
    else {
      var clear = one.head === "dpline" || rtfSaid(one, "dpfillpat", 0) === 0, node = { t: 0xF004, words: words, kids: [{ t: 0xF00A, n: { dpline: 20, dpellipse: 3, dproundr: 2, dptxbx: 202 }[one.head] || 1, d: rtfInts([0, 0]) }], props: {
        385: { v: ink("dpfillbgc", 0xFFFFFF), d: null }, 447: { v: clear ? 0x100000 : 0x100010, d: null }, 448: { v: ink("dplineco", 0), d: null }, 459: { v: rtfSaid(one, "dplinew", 15) * 635, d: null }, 511: { v: rtfSaid(one, "dplinehollow") !== undefined ? 0x80000 : 0x80008, d: null } } };
      out += vwWordFloating(part, node, Object.assign({}, spot, { x: base.x + x, y: base.y + y, w: w, h: h }), ++doc.drawn);
    }
    one = null;
  }
  tree.items.forEach(function (k) {
    if (/^do(bx|by)(page|margin)$/.test(k.w || "")) spot[k.w.charAt(3) === "x" ? "acrossFrom" : "downFrom"] = /page/.test(k.w) ? 1 : 0;
    if (/^dp(group|line|rect|roundr|txbx|ellipse|endgroup|arc|polyline|callout)$/.test(k.w || k.head || "")) {
      done();
      if (/^dp(group|line|rect|txbx|ellipse)$/.test(k.w)) one = { head: k.w, items: [] };
    }
    if (one) { if (k.w === "dproundr") one.head = k.w; one.items.push(k); }
  });
  done();
  return out;
}

/* ------------------------------------------------------------------------------------
 * Equations
 * ---------------------------------------------------------------------------------- */

/* An equation, whose groups are the elements a .docx has it in, each name with an "m" before it */
function rtfMath(doc, node, g) {
  g = { cf: g.cf, pf: {}, ownChars: false };
  var head = node.head, own = /^m[a-zA-Z]/.test(head) && !/^m(ac|v[ft]|vauth|vdate)$/.test(head) ? head.slice(1) : null, out = "";
  if (RTF_SKIPPED[head] || head === "mctrlPr" || node.star && !own && !/^(moMath|moMathPara)$/.test(head)) return "";
  if (own && /Pr$/.test(own)) {
    var side = { 1: "centerGroup", 2: "center", 3: "left", 4: "right" }[rtfSaid(node, "mjc")];
    return "<m:" + own + ">" + (side ? '<m:jc m:val="' + side + '"/>' : "") + rtfKids(node).map(function (k) {
      if (/^mctrlPr$/.test(k.head) || !/^m/.test(k.head)) return "";
      return rtfKids(k).length && !rtfWords(k, true).trim() || /Pr$|^mmcs?$/.test(k.head) ? rtfMath(doc, k, g) : "<m:" + k.head.slice(1) + ' m:val="' + vwXmlEscape(rtfWords(k, true).trim()) + '"/>';
    }).join("") + "</m:" + own + ">";
  }
  if (own === "r") {
    var sty = rtfSaid(node, "msty"), scr = rtfSaid(node, "mscr", 0), text = rtfWords(node, true);
    return text ? "<m:r><m:rPr>" + (rtfSaid(node, "mnor") !== undefined ? "<m:nor/>" : "") + (scr ? '<m:scr m:val="' + (["roman", "script", "fraktur", "double-struck", "sans-serif", "monospace"][scr] || "roman") + '"/>' : "") +
      (sty !== undefined ? '<m:sty m:val="' + (["p", "b", "i", "bi"][sty] || "i") + '"/>' : "") + "</m:rPr><w:rPr>" + rtfRunLook(doc, g.cf, null) + '</w:rPr><m:t xml:space="preserve">' + vwXmlEscape(text) + "</m:t></m:r>" : "";
  }
  node.items.forEach(function (k) {
    if (k.w === "par" || k.w === "line") out += "\u0001";
    else if (k.w) rtfCharWord(doc, g, k.w, k.n, k.has);
    else if (k.items) out += rtfMath(doc, k, g);
    else if (k.trim()) out += "<m:r><w:rPr>" + rtfRunLook(doc, g.cf, null) + '</w:rPr><m:t xml:space="preserve">' + vwXmlEscape(k) + "</m:t></m:r>";
  });
  // Each line of several is an equation to itself
  if (head === "moMath") return "<m:oMath>" + out.replace(/\u0001+$/, "").replace(/\u0001+/g, "</m:oMath></m:oMathPara><m:oMathPara><m:oMath>") + "</m:oMath>";
  if (own) out = out.replace(/\u0001/g, "");
  return own ? "<m:" + own + ">" + out + "</m:" + own + ">" : out;
}

/* ------------------------------------------------------------------------------------
 * Sections
 * ---------------------------------------------------------------------------------- */

var RTF_PAGE_NUMBERS = { pgndec: "decimal", pgnucrm: "upperRoman", pgnlcrm: "lowerRoman", pgnucltr: "upperLetter", pgnlcltr: "lowerLetter", pgndecd: "decimalFullWidth", pgnid: "numberInDash", pgndbnum: "japaneseCounting" };
var RTF_NOTE_NUMBERS = { ar: "decimal", alc: "lowerLetter", auc: "upperLetter", rlc: "lowerRoman", ruc: "upperRoman", chi: "chicago" };
var RTF_PAGE_SIDES = { pgbrdrt: "top", pgbrdrl: "left", pgbrdrb: "bottom", pgbrdrr: "right" };
var RTF_BREAKS = { sbknone: "continuous", sbkcol: "nextColumn", sbkpage: "nextPage", sbkeven: "evenPage", sbkodd: "oddPage" };

/* A word that says something of the section; answers whether it was one */
function rtfSectionWord(doc, g, word, n, has) {
  var s = doc.section, m;
  if (word === "sectd") { doc.section = { refs: s.refs, widths: [], spaces: [], lines: {} }; return true; }
  if (RTF_BREAKS[word]) { s.type = RTF_BREAKS[word]; return true; }
  if (RTF_PAGE_SIDES[word]) { g.line = s.lines[RTF_PAGE_SIDES[word]] = {}; return true; }
  if (RTF_PAGE_NUMBERS[word]) { s.number = RTF_PAGE_NUMBERS[word]; return true; }
  if (word === "colno") { s.col = n - 1; return true; }
  if (word === "colw") { s.widths[s.col || 0] = n; return true; }
  if (word === "colsr") { s.spaces[s.col || 0] = n; return true; }
  if ((m = /^(s?)(a?)ftnn(ar|alc|auc|rlc|ruc|chi)$/.exec(word))) { (m[1] ? s : doc.said)[m[2] + "notes"] = RTF_NOTE_NUMBERS[m[3]]; return true; }
  if (/^(pgwsxn|pghsxn|marglsxn|margrsxn|margtsxn|margbsxn|guttersxn|headery|footery|lndscpsxn|cols|colsx|linebetcol|titlepg|pgnstarts|pgnrestart|pgncont|linemod|linex|linestarts|linerestart|lineppage|linecont|vertalt|vertalc|vertalj|vertalb|pgbrdropt|rtlsect|sectlinegrid|sectspecifyl|sectspecifycl|stextflow|sftnstart|sftnrestart|sftnrstpg|sftnrstcont|sftntj|sftnbj|saftnstart|saftnrestart)$/.test(word)) {
    s[word] = has ? n : true;
    return true;
  }
  if (/^(paperw|paperh|margl|margr|margt|margb|gutter|landscape|facingp|margmirror|deftab|hyphauto|ftnstart|aftnstart|ftnrestart|ftnrstpg|ftntj|viewbksp|aenddoc|aendnotes|rtlgutter|fet)$/.test(word)) {
    doc.said[word] = has ? n : true;
    return true;
  }
  return false;
}

function rtfSection(doc) {
  var s = doc.section, d = doc.said, out = {};
  function v(name, other, last) { return s[name] !== undefined ? s[name] : d[other] !== undefined ? d[other] : last; }
  out.type = { val: s.type || "nextPage" };
  out.pgSz = { w: v("pgwsxn", "paperw", 12240), h: v("pghsxn", "paperh", 15840), orient: s.lndscpsxn || d.landscape ? "landscape" : null };
  out.pgMar = { top: v("margtsxn", "margt", 1440), right: v("margrsxn", "margr", 1800), bottom: v("margbsxn", "margb", 1440), left: v("marglsxn", "margl", 1800), header: v("headery", "", 720), footer: v("footery", "", 720), gutter: v("guttersxn", "gutter", 0) };
  if (s.titlepg) out.titlePg = {};
  if (s.vertalc || s.vertalj || s.vertalb) out.vAlign = { val: s.vertalc ? "center" : s.vertalj ? "both" : "bottom" };
  if (s.rtlsect) out.bidi = {};
  if (s.stextflow) out.textDirection = { val: { 1: "tbRl", 2: "btLr", 3: "tbRlV", 4: "lrTbV", 5: "tbRlV" }[s.stextflow] || "lrTb" };
  if (s.number || s.pgnrestart || s.pgnstarts) out.pgNumType = { fmt: s.number, start: s.pgnrestart ? s.pgnstarts || 1 : null };
  if (s.linemod) out.lnNumType = { countBy: s.linemod, distance: s.linex || null, start: s.linestarts > 1 ? s.linestarts - 1 : null, restart: s.linecont ? "continuous" : s.lineppage ? "newPage" : "newSection" };
  if (s.sectlinegrid && (s.sectspecifyl || s.sectspecifycl)) out.docGrid = { type: "lines", linePitch: s.sectlinegrid };
  var notes = {}, ends = {};
  if (s.notes) notes.numFmt = { val: s.notes };
  if (s.sftnstart > 1) notes.numStart = { val: s.sftnstart };
  if (s.sftnrestart || s.sftnrstpg) notes.numRestart = { val: s.sftnrstpg ? "eachPage" : "eachSect" };
  if (s.sftntj) notes.pos = { val: "beneathText" };
  if (s.anotes) ends.numFmt = { val: s.anotes };
  if (vwWordProps(notes)) out.footnotePr = { kids: notes };
  if (vwWordProps(ends)) out.endnotePr = { kids: ends };
  var lines = {}, any = false, how = s.pgbrdropt || 0;
  ["top", "left", "bottom", "right"].forEach(function (k) { lines[k] = rtfLine(doc, s.lines[k]); if (lines[k] && lines[k].sz) any = true; });
  if (any) out.pgBorders = '<w:pgBorders w:display="' + (["allPages", "firstPage", "notFirstPage"][how & 7] || "allPages") + '" w:zOrder="' + (how >> 3 & 3 ? "back" : "front") + '" w:offsetFrom="' + (how >> 5 & 7 ? "page" : "text") + '">' + vwWordProps(lines) + "</w:pgBorders>";
  out.cols = "<w:cols" + vwWordProps({ x: { num: s.cols || 1, space: s.colsx === undefined ? 720 : s.colsx, sep: s.linebetcol ? 1 : null, equalWidth: s.widths.length ? 0 : null } }).slice(4, -2) +
    (s.widths.length ? ">" + s.widths.map(function (w, i) { return '<w:col w:w="' + w + '" w:space="' + (s.spaces[i] || 0) + '"/>'; }).join("") + "</w:cols>" : "/>");
  var refs = Object.keys(s.refs).map(function (k) { return s.refs[k]; }).join("");
  s.refs = {};
  return "<w:sectPr>" + refs + vwWordProps(out) + "</w:sectPr>";
}

/* A header or footer, for the pages its word names */
function rtfPageStory(doc, word, from, to) {
  var foot = /^foot/.test(word), which = { l: ["even"], r: ["default"], f: ["first"] }[word.slice(6)] || (doc.said.facingp ? ["default", "even"] : ["default"]), kind = foot ? "footer" : "header", tag = foot ? "ftr" : "hdr";
  var part = rtfPart(doc, kind + ++doc.pageParts + ".xml", kind);
  part.write("<w:" + tag + VW_WORD_SPACES + ">" + vwWordClosed(rtfStory(doc, part, from, to)) + "</w:" + tag + ">");
  which.forEach(function (w) { doc.section.refs[kind + w] = "<w:" + kind + 'Reference w:type="' + w + '" r:id="' + doc.body.rel(kind, part.name) + '"/>'; });
}

function rtfPart(doc, name, type) {
  var part = doc.parts.part(name, type);
  // A shape can hold its newer form too, in a zip of its own, and Word goes by the older when it opens an .rtf
  part.writer = vwWordArtWriter(part, {}, {
    colour: function (v) { return v >>> 24 & 0x18 ? null : vwWordHex(v); },
    blip: function (n) { return doc.blips[n - 1]; },
    text: function (node) { return node.words && doc.deep < 5 ? vwWordClosed(rtfStory(doc, part, node.words.from, node.words.to)) : ""; }
  });
  return part;
}

/* ------------------------------------------------------------------------------------
 * The text
 * ---------------------------------------------------------------------------------- */

/*
 * The story from [from] to [to] as paragraphs and tables. [note] is the kind of note it is, if it is one;
 * [inline] asks for the runs alone, of a list's label. The body, which is the whole file, is where the
 * tables are and the only one that has sections.
 */
function rtfStory(doc, part, from, to, note, inline) {
  var b = doc.b, r = new RtfReader(b, from, to), main = part === doc.body && from === doc.from, kind;
  var stack = [], g = { cf: doc.plain, pf: {}, uc: 1, fresh: false }, row = rtfRow(), levels = [{ xml: [], rows: [], cells: [] }];
  var para = { xml: "", label: null, link: null, open: false }, run = null, held = [], heldPage = 0, skip = 0;
  doc.deep++;

  /* ---- Runs ---- */

  function closeRun() {
    if (!run) return;
    if (run.text) run.inner += vwWordText(run.text, run.gone ? "delText" : "t");
    if (run.inner) {
      var xml = "<w:r>" + (run.look ? "<w:rPr>" + run.look + "</w:rPr>" : "") + run.inner + "</w:r>";
      if (run.gone || run.added) {
        var how = run.gone ? "del" : "ins";
        xml = "<w:" + how + ' w:id="' + ++doc.changes + '" w:author="' + vwXmlEscape(doc.authors[run.by] || "Author") + '">' + xml + "</w:" + how + ">";
      }
      if (para.link !== run.link) {
        if (para.link) para.xml += "</w:hyperlink>";
        if (run.link) para.xml += run.link;
        para.link = run.link;
      }
      para.xml += xml;
    }
    run = null;
  }
  function runNow() {
    var cf = g.cf, look = rtfRunLook(doc, cf, doc.styles[g.pf.s || 0]), link = g.link || null;
    if (!run || run.look !== look || run.link !== link || run.gone !== !!cf.gone || run.added !== !!cf.added) {
      closeRun();
      run = { look: look, link: link, gone: !!cf.gone, added: !!cf.added, by: cf.gone ? cf.authorGone || cf.author : cf.author, inner: "", text: "" };
    }
    para.open = true;
    return run;
  }
  function put(xml) {
    var now = runNow();
    if (now.text) { now.inner += vwWordText(now.text, now.gone ? "delText" : "t"); now.text = ""; }
    now.inner += xml;
  }
  /* What stands between runs: a bookmark, an equation */
  function beside(xml) { closeRun(); para.xml += xml; para.open = true; }
  function write(text) {
    if (!text) return;
    if (/[\x00-\x1F\xAD\u2011]/.test(text)) {
      text.split(/([\x00-\x1F\xAD\u2011])/).forEach(function (t) {
        if (t === "\t") put("<w:tab/>");
        else if (t === "\xAD") put("<w:softHyphen/>");
        else if (t === "\u2011") put("<w:noBreakHyphen/>");
        else if (t >= " ") runNow().text += t;
      });
    } else runNow().text += text;
  }

  /* Bytes wait to become text, for one character can be two of them, and those can be written differently */
  function flush() {
    if (!held.length) return;
    var bytes = new Uint8Array(held), font = doc.fonts[g.cf.bytes];
    held = [];
    if (font && font.symbol) {
      var text = "";
      for (var i = 0; i < bytes.length; i++) text += String.fromCharCode(bytes[i] < 0x80 ? bytes[i] : 0xF000 + bytes[i]);
      write(text);
    } else write(rtfDecoder(heldPage).decode(bytes));
  }
  function byte(c) {
    if (skip > 0) { skip--; return; }
    var font = doc.fonts[g.cf.bytes], page = font && font.page || doc.codePage;
    if (page !== heldPage) flush();
    heldPage = page;
    held.push(c);
  }
  function half() {
    for (var i = 0, lead = false; i < held.length; i++) lead = !lead && rtfIsLead(heldPage, held[i]);
    return lead;
  }

  /* ---- Paragraphs and tables ---- */

  function top() { return levels[levels.length - 1]; }
  function table(level) {
    if (!level.rows.length) return "";
    var rows = level.rows, first = rows[0].is;
    level.rows = [];
    return vwWordTable(rows, Object.assign({}, first.table, { tblLayout: { type: first.fits ? "autofit" : "fixed" } }), first.table.tblCellMar.kids.left.w);
  }
  function endRow(level) {
    if (!level.cells.length) return;
    var is = rtfRowIs(doc, row), parts = level.parts || [];
    level.parts = [];
    is.cells.forEach(function (cell, k) { rtfCellStyle(doc, row.said.ts, parts[k], cell); });
    var last = level.rows[level.rows.length - 1];
    // One set elsewhere, or said to be a table's first after one that was its last, begins another
    if (last && (last.is.spot !== is.spot || last.last && row.said.irow === 0)) level.xml.push(table(level));
    while (is.edges.length <= level.cells.length) is.edges.push((is.edges[is.edges.length - 1] || 0) + 1440);
    level.rows.push({ is: is, edges: is.edges, props: is.props, last: !!row.said.lastrow, cells: level.cells.map(function (xml, k) {
      var cell = is.cells[k] || {};
      return { xml: xml, props: cell.props || {}, across: cell.across, free: cell.free };
    }) });
    level.cells = [];
  }
  /* What is of level n and deeper goes into that above */
  function settle(n) {
    while (levels.length - 1 > n) {
      var level = levels[levels.length - 1];
      // Text that never met the end of its cell, or cells that never met that of their row, are kept as they are
      if (level.text) { level.cells.push(vwWordClosed(level.text)); level.text = ""; }
      endRow(level);
      levels.pop();
      var made = level.xml.join("") + table(level);
      if (levels.length === 1) levels[0].xml.push(made); else top().text += made;
    }
  }
  function depth(pf) { return pf.itap > 1 ? pf.itap : pf.intbl || pf.itap === 1 ? 1 : 0; }
  function reach(n) {
    settle(n);
    while (levels.length - 1 < n) levels.push({ xml: [], rows: [], cells: [], text: "" });
  }

  function endPara(n, section) {
    closeRun();
    if (para.link) para.xml += "</w:hyperlink>";
    var pf = g.pf, style = doc.styles[pf.s || 0], mark = rtfRunLook(doc, g.cf, style), label = "";
    if (para.label && !(pf.ls && doc.nums[pf.ls])) label = rtfStory(doc, part, para.label[0], para.label[1], null, true);
    mark = (g.cf.gone ? "<w:del/>" : g.cf.added ? "<w:ins/>" : "") + mark;
    var xml = "<w:p><w:pPr>" + rtfParaLook(doc, pf) + vwWordHolds("rPr", mark) + (section || "") + "</w:pPr>" + label + para.xml + "</w:p>";
    para = { xml: "", label: null, link: null, open: false };
    reach(n);
    if (n) top().text += xml; else levels[0].xml.push(xml);
  }
  function endCell(n) {
    var parts = g.pf.parts;
    endPara(n);
    var level = top();
    (level.parts || (level.parts = []))[level.cells.length] = parts;
    level.cells.push(level.text);
    level.text = "";
  }

  /* ---- Groups that are something else than text ---- */

  function field(tree) {
    var code = rtfWords(tree, true), outer = stack[stack.length - 1] || {}, m;
    rtfMarks(tree).forEach(bookmark);
    if ((m = /^\s*HYPERLINK\s+(?:"([^"]*)"|([^\s\\"]\S*))?/i.exec(code))) {
      var place = /\\l\s+"([^"]*)"/.exec(code), target = (m[1] || m[2] || "").replace(/\\\\/g, "\\");
      outer.link = "<w:hyperlink" + (target ? ' r:id="' + part.rel("hyperlink", target, true) + '"' : "") + (place ? ' w:anchor="' + vwXmlEscape(place[1]) + '"' : "") + ">";
      return;
    }
    if ((m = /^\s*SYMBOL\s+(\d+|0x[0-9a-f]+)/i.exec(code))) {
      var face = /\\f\s*"([^"]*)"/i.exec(code), size = /\\s\s*([\d.]+)/i.exec(code), n = Number(m[1]);
      if (size) rtfOwnChars(g).sz = Math.round(size[1] * 2);
      if (face) put('<w:sym w:font="' + vwXmlEscape(face[1]) + '" w:char="' + (n < 256 ? 0xF000 + n : n).toString(16).toUpperCase() + '"/>');
      else byte(n), flush();
      outer.shown = true;
      return;
    }
    var form = rtfFind(tree, "formfield"), data = form ? rtfFormField(form) : "";
    put(data ? '<w:fldChar w:fldCharType="begin">' + data + "</w:fldChar>" : '<w:fldChar w:fldCharType="begin"/>');
    closeRun();
    put('<w:instrText xml:space="preserve">' + vwXmlEscape(code) + "</w:instrText>");
    closeRun();
    put('<w:fldChar w:fldCharType="separate"/>');
    closeRun();
    outer.coded = true;
  }
  function bookmark(tree) {
    var name = rtfWords(tree, true).trim(), start = tree.head === "bkmkstart";
    if (!name) return;
    if (doc.marks[name] === undefined) doc.marks[name] = ++doc.markCount;
    beside(start ? '<w:bookmarkStart w:id="' + doc.marks[name] + '" w:name="' + vwXmlEscape(name) + '"/>' : '<w:bookmarkEnd w:id="' + doc.marks[name] + '"/>');
  }
  function footnote(at, end) {
    var alt = /^[\s\\*a-z]*?\\ftnalt/.test(String.fromCharCode.apply(null, b.subarray(at, Math.min(end, at + 24)))), is = alt ? "endnote" : "footnote", store = doc.notes[is], id = store.push("") + 0;
    if (!store.part) store.part = rtfPart(doc, is + "s.xml", is + "s");
    put("<w:" + is + "Reference" + (g.called || stack.some(function (s) { return s.called; }) ? "" : ' w:customMarkFollows="1"') + ' w:id="' + id + '"/>');
    g.called = false;
    stack.forEach(function (s) { s.called = false; });
    store[id - 1] = "<w:" + is + ' w:id="' + id + '">' + vwWordClosed(rtfStory(doc, store.part, at, end, is)) + "</w:" + is + ">";
  }
  function picture(at, end) {
    var p = rtfPicture(doc, at, end);
    // One that only stands in for a shape in the line is there for readers that cannot draw it
    if (!p || p.stands) return;
    var w = p.w * 635, h = p.h * 635;
    if (!p.content || !p.name) return;
    put(vwWordDrawing(vwWordPicture(part.picture("rtf" + at, p), w, h, p.cut, part.writer.says(p.props, 0x1FF, 8, false) ? part.writer.line(p.props, false) : ""), { w: w, h: h }, ++doc.drawn));
  }

  /* A group that begins with [word]: answers whether all of it is dealt with. One to pass over is; the rest are gone into. */
  function destination(word) {
    var at = r.at, star = g.star;
    g.star = false;
    if (inline && !/^(f|plain|pard|listtext|pntext)$/.test(word) && star) { r.skip(); return true; }
    switch (word) {
      case "fonttbl": rtfFonts(doc, rtfTree(doc, at, r.skip())); return true;
      case "colortbl": rtfColours(doc, rtfTree(doc, at, r.skip())); return true;
      case "stylesheet": rtfBase(doc); rtfStyles(doc, rtfTree(doc, at, r.skip())); return true;
      case "listtable": rtfBase(doc); rtfLists(doc, rtfTree(doc, at, r.skip())); return true;
      case "listoverridetable": rtfOverrides(doc, rtfTree(doc, at, r.skip())); return true;
      case "revtbl": doc.authors = rtfKids(rtfTree(doc, at, r.skip())).map(function (k) { return rtfWords(k).replace(/;\s*$/, ""); }); return true;
      case "listtext": case "pntext":
        if (inline) return false;
        para.label = [at, r.skip()];
        return true;
      case "footnote": footnote(at, r.skip()); return true;
      case "header": case "headerl": case "headerr": case "headerf": case "footer": case "footerl": case "footerr": case "footerf": {
        var ends = r.skip();
        if (main) rtfPageStory(doc, word, at, ends);
        return true;
      }
      case "fldinst": {
        var tree = rtfTree(doc, at, r.skip());
        tree.head = "";
        // How it looks is said within it
        var first = tree;
        while (first && !first.items.some(function (k) { return typeof k === "string" && k.trim(); })) first = rtfKids(first).filter(function (k) { return !k.star; })[0];
        (first ? first.items : []).forEach(function (k) { if (k.w) rtfCharWord(doc, g, k.w, k.n, k.has); });
        field(tree);
        return true;
      }
      case "fldrslt":
        if ((stack[stack.length - 1] || {}).shown) r.skip();
        return !!(stack[stack.length - 1] || {}).shown;
      case "pict": picture(at, r.skip()); return true;
      case "shp": case "shpgrp": {
        var shape = rtfTree(doc, at, r.skip());
        shape.head = word;
        var xml = rtfShapeXml(doc, part, shape);
        if (xml) put(xml);
        return true;
      }
      case "background": {
        var paper = rtfFind(rtfTree(doc, at, r.skip()), "shp");
        if (paper) doc.paper = rtfShape(doc, paper).node;
        return true;
      }
      case "do": { var old = rtfOldShapes(doc, part, rtfTree(doc, at, r.skip())); if (old) put(old); return true; }
      case "mmath": {
        var math = rtfTree(doc, at, r.skip()), made = rtfKids(math).map(function (k) { return rtfMath(doc, k, g); }).join("");
        if (made) beside(made.replace(/^<m:(oMath|oMathPara)>|(<\/m:oMathPara>)<m:oMathPara>/g, function (all, first, end) { return (end || "") + "<m:" + (first || "oMathPara") + ' xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'; }));
        return true;
      }
      case "bkmkstart": case "bkmkend": { var mark = rtfTree(doc, at, r.skip()); mark.head = word; bookmark(mark); return true; }
      case "upr": {
        // The same twice, the second in Unicode
        var stop = r.skip(), twin = rtfFind(rtfTree(doc, at, stop), "ud");
        if (!twin) return true;
        r.at = twin.from;
        r.next();
        r.next();
        // Two braces close it
        stack.push(g);
        g = { cf: g.cf, pf: g.pf, uc: g.uc, link: g.link, for: g.for, fresh: true };
        return true;
      }
      case "nesttableprops":
        g.outerRow = row;
        row = rtfRow();
        return false;
    }
    if (RTF_SKIPPED[word] || star && !RTF_KNOWN[word]) { r.skip(); return true; }
    return false;
  }

  function instruction(word, n, has) {
    if (RTF_CHARS[word]) { write(RTF_CHARS[word]); return; }
    if (rtfCharWord(doc, g, word, n, has) || rtfLineWord(g, word, n) || rtfParaWord(doc, g, word, n, has)) return;
    switch (word) {
      case "u": write(rtfUnicode(n)); skip = g.uc; return;
      case "uc": g.uc = Math.max(0, n); return;
      case "par": if (!inline) endPara(depth(g.pf)); return;
      case "line": case "softline": put("<w:br/>"); return;
      case "lbr": put('<w:br w:type="textWrapping" w:clear="' + (["none", "left", "right", "all"][n] || "all") + '"/>'); return;
      case "page": put('<w:br w:type="page"/>'); return;
      case "column": put('<w:br w:type="column"/>'); return;
      case "sect":
        if (!main) return;
        endPara(0, rtfSection(doc));
        return;
      case "cell": endCell(1); return;
      case "nestcell": endCell(Math.max(2, depth(g.pf))); return;
      case "row": case "nestrow":
        // What stands between the last cell and here is no paragraph
        settle(word === "row" ? 1 : Math.max(2, levels.length - 1));
        if (levels.length > 1) endRow(top());
        return;
      case "trowd": row = rtfRow(); return;
      case "chftn": if (note) put("<w:" + note + "Ref/>"); else g.called = true; return;
      case "chpgn": put('<w:fldChar w:fldCharType="begin"/>'); closeRun(); put("<w:instrText> PAGE </w:instrText>"); closeRun(); put('<w:fldChar w:fldCharType="separate"/>'); closeRun(); put("<w:t>1</w:t>"); closeRun(); put('<w:fldChar w:fldCharType="end"/>'); return;
      case "bin": r.at += Math.max(0, n); return;
      case "ansicpg": doc.codePage = n || 1252; return;
      case "mac": doc.codePage = 10000; return;
      case "pc": doc.codePage = 437; return;
      case "pca": doc.codePage = 850; return;
      case "deff": doc.deff = n; doc.plain = { f: n, bytes: n }; g.cf = doc.plain; g.ownChars = false; return;
      case "deflang": doc.lang = n; return;
    }
    if (rtfRowWord(g, row, word, n, has)) return;
    if (main || /sxn$/.test(word)) rtfSectionWord(doc, g, word, n, has);
  }

  while ((kind = r.next())) {
    if (kind === RTF_OPEN) {
      flush();
      skip = 0;
      if (stack.length > 2000) docFail("This document is nested too deeply to read.");
      stack.push(g);
      g = { cf: g.cf, pf: g.pf, uc: g.uc, link: g.link, for: g.for, fresh: true };
    } else if (kind === RTF_CLOSE) {
      flush();
      skip = 0;
      if (g.coded) { closeRun(); put('<w:fldChar w:fldCharType="end"/>'); closeRun(); }
      if (g.outerRow) row = g.outerRow;
      if (!stack.length) break;
      var called = g.called;
      g = stack.pop();
      if (called) g.called = true;
      // The brace that closes {\rtf1 ends the document, whatever follows it
      if (main && !stack.length) break;
    } else if (kind === RTF_HEX) {
      g.fresh = false;
      byte(r.num);
    } else if (kind === RTF_TEXT) {
      g.fresh = false;
      for (var i = r.from; i < r.at; i++) {
        var c = b[i];
        if (skip > 0) { skip--; continue; }
        if (c >= 0x80 || held.length && half()) { byte(c); continue; }
        flush();
        // Plain letters go out in one piece
        var start = i;
        while (i + 1 < r.at && b[i + 1] < 0x80) i++;
        for (var a = start; a <= i; a += 8192) write(String.fromCharCode.apply(null, b.subarray(a, Math.min(a + 8192, i + 1))));
      }
    } else if (kind === RTF_SIGN) {
      if (r.num === 0x2A) { g.star = true; continue; }
      flush();
      if (r.num === 0x0A || r.num === 0x0D) { if (!inline) endPara(depth(g.pf)); }   // the same as \par
      else if (skip > 0) skip--;
      else write(rtfSign(r.num));
    } else {
      // A word that stands for a character can be what is there for readers that do not know \u
      if (skip > 0 && RTF_CHARS[r.word]) { flush(); skip--; continue; }
      flush();
      skip = 0;
      if (g.fresh) {
        g.fresh = false;
        if (destination(r.word)) continue;
      }
      instruction(r.word, r.num, r.has);
    }
  }
  flush();
  doc.deep--;
  if (inline) { closeRun(); return para.xml; }
  if (para.open || !levels[0].xml.length && levels.length === 1) endPara(depth(g.pf));
  settle(0);
  return levels[0].xml.join("");
}

/* The first group in a tree that begins with a word, however deep */
function rtfFind(tree, head) {
  for (var i = 0; i < tree.items.length; i++) {
    var k = tree.items[i], found = k.items && (k.head === head ? k : rtfFind(k, head));
    if (found) return found;
  }
  return null;
}

function rtfMarks(tree) {
  var out = [];
  rtfKids(tree).forEach(function (k) { if (/^bkmk(start|end)$/.test(k.head)) out.push(k); else out = out.concat(rtfMarks(k)); });
  return out;
}

/* What a form's field holds */
function rtfFormField(tree) {
  function text(head) { var k = rtfFind(tree, head); return k ? vwXmlEscape(rtfWords(k, true)) : ""; }
  tree = rtfKids(tree).filter(function (k) { return rtfSaid(k, "fftype") !== undefined; })[0] || tree;
  var type = rtfSaid(tree, "fftype", 0), result = rtfSaid(tree, "ffres"), start = rtfSaid(tree, "ffdefres", 0), out = '<w:name w:val="' + text("ffname") + '"/><w:enabled/>';
  if (type === 1) out += "<w:checkBox>" + (rtfSaid(tree, "ffsize") ? '<w:size w:val="' + rtfSaid(tree, "ffhps", 20) + '"/>' : "<w:sizeAuto/>") + '<w:default w:val="' + (start ? 1 : 0) + '"/>' + (result !== undefined && result !== 25 ? '<w:checked w:val="' + result + '"/>' : "") + "</w:checkBox>";
  else if (type === 2) out += "<w:ddList>" + (result !== undefined && result !== 25 ? '<w:result w:val="' + result + '"/>' : "") + '<w:default w:val="' + start + '"/>' + rtfKids(tree, "ffl").map(function (k) { return '<w:listEntry w:val="' + vwXmlEscape(rtfWords(k, true)) + '"/>'; }).join("") + "</w:ddList>";
  else out += "<w:textInput>" + (text("ffdeftext") ? '<w:default w:val="' + text("ffdeftext") + '"/>' : "") + "</w:textInput>";
  return "<w:ffData>" + out + "</w:ffData>";
}

/* ------------------------------------------------------------------------------------
 * Opening the file
 * ---------------------------------------------------------------------------------- */

/* The plainest there is, which the styles are written against, once the fonts are known */
function rtfBase(doc) {
  doc.chars = rtfRunMap(doc, doc.plain);
  doc.paras = rtfParaMap(doc, {});
}

/* The .rtf in [buffer] as the bytes of a .docx */
function vwRtfAsDocx(buffer) {
  var b = new Uint8Array(buffer), doc = {
    b: b, from: 0, codePage: 1252, deff: 0, plain: { f: 0, bytes: 0 }, fonts: {}, colours: [], styles: {}, tables: {}, lists: [], listAt: {}, nums: {}, authors: [], marks: {}, markCount: 0, pictures: {}, blips: [],
    said: {}, section: { refs: {}, widths: [], spaces: [], lines: {} }, notes: { footnote: [], endnote: [] }, deep: 0, drawn: 0, changes: 0, pageParts: 0, parts: new VwWordParts()
  };
  // The document starts at its first brace, whatever mark or space is ahead of it
  while (doc.from < b.length && b[doc.from] !== 0x7B) doc.from++;
  return Promise.resolve().then(function () {
    rtfBase(doc);
    var body = doc.body = rtfPart(doc, "document.xml", ""), words = rtfStory(doc, body, doc.from, b.length), last = rtfSection(doc);
    rtfBase(doc);
    ["footnote", "endnote"].forEach(function (kind) {
      var store = doc.notes[kind];
      if (!store.length) return;
      store.part.write("<w:" + kind + "s" + VW_WORD_SPACES + ">" + store.join("") + "</w:" + kind + "s>");
      body.rel(kind + "s", kind + "s.xml");
    });
    function rest(name, xml, root) {
      if (!xml) return;
      doc.parts.part(name + ".xml", name).write("<w:" + (root || name) + VW_WORD_SPACES + ">" + xml + "</w:" + (root || name) + ">");
      body.rel(name, name + ".xml");
    }
    rest("styles", rtfStylesXml(doc));
    rest("fontTable", Object.keys(doc.fonts).map(function (n) {
      var f = doc.fonts[n];
      return '<w:font w:name="' + vwXmlEscape(f.name) + '">' + (f.other ? '<w:altName w:val="' + vwXmlEscape(f.other) + '"/>' : "") + (/^[0-9a-f]{20}$/i.test(f.panose) ? '<w:panose1 w:val="' + f.panose + '"/>' : "") +
        '<w:charset w:val="' + (256 + f.set).toString(16).slice(-2).toUpperCase() + '"/><w:family w:val="' + f.family + '"/><w:pitch w:val="' + f.pitch + '"/></w:font>';
    }).join(""), "fonts");
    rest("numbering", doc.lists.join("") + Object.keys(doc.nums).map(function (n) { return doc.nums[n]; }).join(""));
    rest("settings", rtfSettings(doc));
    var paper = doc.said.viewbksp && doc.paper && vwArtProps(doc.paper);
    if (paper && paper[0x181] && !(paper[0x180] && paper[0x180].v)) paper = '<w:background w:color="' + vwWordHex(paper[0x181].v) + '"/>'; else paper = "";
    body.write("<w:document" + VW_WORD_SPACES + ">" + paper + "<w:body>" + words + last + "</w:body></w:document>");
    doc.parts.types = doc.parts.types.replace("wordprocessingml.+xml", "wordprocessingml.document.main+xml");
    return doc.parts.zip();
  });
}

function rtfStylesXml(doc) {
  var chars = "", paras = "", name;
  for (name in doc.chars) chars += doc.chars[name];
  for (name in doc.paras) paras += doc.paras[name];
  if (!doc.chars.lang && vwWordLanguage(doc.lang)) chars += '<w:lang w:val="' + vwWordLanguage(doc.lang) + '"/>';
  return "<w:docDefaults><w:rPrDefault><w:rPr>" + chars + "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>" + '<w:widowControl w:val="0"/>' + paras + "</w:pPr></w:pPrDefault></w:docDefaults>" + Object.keys(doc.styles).map(function (n) {
    var style = doc.styles[n];
    return '<w:style w:type="paragraph" w:styleId="' + style.id + '"' + (n === "0" ? ' w:default="1"' : "") + '><w:name w:val="' + vwXmlEscape(style.name || (n === "0" ? "Normal" : "Style " + n)) + '"/>' +
      vwWordHolds("pPr", rtfBeyond(style.paras, doc.paras)) + vwWordHolds("rPr", rtfBeyond(style.chars, doc.chars)) + "</w:style>";
  }).join("");
}

function rtfSettings(doc) {
  var d = doc.said, out = "";
  if (d.margmirror) out += "<w:mirrorMargins/>";
  if (d.hyphauto) out += "<w:autoHyphenation/>";
  if (d.facingp) out += "<w:evenAndOddHeaders/>";
  out += '<w:defaultTabStop w:val="' + (d.deftab || 720) + '"/><w:footnotePr>' + (d.ftntj ? '<w:pos w:val="beneathText"/>' : "") + '<w:numFmt w:val="' + (d.notes || "decimal") + '"/>' + (d.ftnstart > 1 ? '<w:numStart w:val="' + d.ftnstart + '"/>' : "") + (d.ftnrestart || d.ftnrstpg ? '<w:numRestart w:val="' + (d.ftnrstpg ? "eachPage" : "eachSect") + '"/>' : "") +
    '</w:footnotePr><w:endnotePr><w:pos w:val="' + (d.aendnotes ? "sectEnd" : "docEnd") + '"/><w:numFmt w:val="' + (d.anotes || "lowerRoman") + '"/></w:endnotePr>';
  return out + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="11"/></w:compat>';
}
