"use strict";

/*
 * Word 97-2003, the binary .doc, written out as the parts of a .docx for the page to draw.
 *
 * A .doc is a small filesystem (the "compound file": a FAT and a directory of streams)
 * holding three streams that matter. WordDocument starts with the FIB, a table of
 * offsets into the other two, and holds the text. The table stream (0Table or 1Table,
 * the FIB says which) holds everything about the text: which bytes of WordDocument are
 * text and in what order (the "piece table", since a fast-saved file keeps its text in
 * the order it was typed and not the order it is read), the character and paragraph
 * formatting in 512-byte pages keyed by file offset, the styles, the lists, and where
 * the footnotes and headers are. Data holds the pictures.
 *
 * Positions come in two kinds and every bug in a reader of this format is confusing
 * them. A CP is a character's index in the text as read; an FC is a byte offset in
 * WordDocument. The piece table maps one to the other, and the formatting pages are
 * keyed by FC, so to format a character its CP is turned into an FC through the piece
 * it lies in. Nothing here holds an FC longer than it must.
 *
 * Formatting is a run of "sprms", each a two-byte code and an operand, and nearly every one
 * is a property a .docx has too, by another name. So nothing is worked out here: a style's
 * sprms become the style's properties, a paragraph's its own, and which wins is left to the
 * code that draws a .docx. Only tables say more than a .docx does, their cells by where
 * their edges are, and are put into columns by word-parts.js.
 *
 * Word 6 and Word 95 files, which format their text with a different set of codes, are read
 * as text with their paragraphs. One with a password comes here with it off (office-crypt.js).
 */

/* ------------------------------------------------------------------------------------
 * Sprms
 * ---------------------------------------------------------------------------------- */

/*
 * Walks a run of sprms, calling fn(code, operandOffset, operandLength, bytes) for each.
 * The operand's length is in the code's top three bits, except for the variable ones,
 * where the first operand byte says, and two table sprms where the first two do, and
 * count one more than the bytes that follow them.
 */
function docSprms(b, at, end, fn) {
  while (at + 2 <= end) {
    var code = docU16(b, at);
    var spra = code >> 13;
    var len;
    at += 2;
    if (spra === 0 || spra === 1) len = 1;
    else if (spra === 2 || spra === 4 || spra === 5) len = 2;
    else if (spra === 3) len = 4;
    else if (spra === 7) len = 3;
    else if (code === 0xD608 || code === 0xD606) { len = docU16(b, at) - 1; at += 2; }   // counts itself
    else {
      len = b[at];
      at += 1;
      // Tabs too many for a byte to say how long they are, which their two counts say instead
      if (code === 0xC615 && len === 255) { len = 1 + b[at] * 4; len += 1 + b[at + len] * 3; }
    }
    if (at + len > end) break;
    fn(code, at, len, b);
    at += len;
  }
}

/* ------------------------------------------------------------------------------------
 * The document
 * ---------------------------------------------------------------------------------- */

var DOC_LID_CODEPAGES = {
  0x0419: "windows-1251", 0x0422: "windows-1251", 0x0423: "windows-1251", 0x0402: "windows-1251",
  0x042F: "windows-1251", 0x0408: "windows-1253", 0x041F: "windows-1254", 0x040D: "windows-1255",
  0x0401: "windows-1256", 0x0405: "windows-1250", 0x040E: "windows-1250", 0x0415: "windows-1250",
  0x041B: "windows-1250", 0x0424: "windows-1250", 0x041A: "windows-1250", 0x0418: "windows-1250",
  0x0425: "windows-1257", 0x0426: "windows-1257", 0x0427: "windows-1257", 0x042A: "windows-1258",
  0x041E: "windows-874", 0x0411: "shift_jis", 0x0412: "euc-kr", 0x0804: "gbk", 0x0404: "big5"
};

/*
 * Opens the file: the streams, the FIB, and the text as one string in reading order
 * together with the pieces that say where each character's bytes are.
 */
function docOpen(bytes) {
  var file = docCompound(bytes);
  var main = file.stream("WordDocument");
  if (!main || main.length < 0x200) docFail("This is not a Word document: it has no text inside it.");
  if (docU16(main, 0) !== 0xA5EC && docU16(main, 0) !== 0xA5DC) docFail("This is not a Word document.");

  var nFib = docU16(main, 2);
  var flags = docU16(main, 0x0A);
  var old = nFib < 0xC1;
  var doc = {
    main: main,
    table: file.stream(flags & 0x200 ? "1Table" : "0Table"),
    data: file.stream("Data"),
    old: old,
    lid: docU16(main, 6),
    fcMin: docU32(main, 0x18)
  };
  if (!doc.table) {
    if (old) doc.table = main;   // a Word 6 file keeps its tables in the one stream
    else docFail("This Word document is damaged: its table stream is missing.");
  }

  // The FIB's table of offsets: where each structure lies in the table stream
  var entries = {};
  var names = ["stshOrig", "stsh", "fndRef", "fndTxt", "andRef", "andTxt", "sed", "pad", "phe", "glsy",
    "plcfGlsy", "hdd", "bteChpx", "btePapx", "sea", "ffn", "fldMom", "fldHdr", "fldFtn", "fldAtn", "fldMcr",
    "bkmk", "bkf", "bkl", "cmds", "u1", "sttbMcr", "prDrvr", "prEnvPort", "prEnvLand", "wss", "dop", "assoc",
    "clx", "pgdFtn", "autosave", "grpXst", "atnBkmk", "u2", "u3", "spaMom", "spaHdr", "atnBkf", "atnBkl",
    "pms", "formFld", "endRef", "endTxt", "fldEdn", "pgdEdn", "dggInfo", "rmark", "caption", "autoCaption",
    "wkb", "spl", "txbxTxt", "fldTxbx", "hdrTxbxTxt", "fldHdrTxbx", "stwUser", "ttmbd", "cookie", "pgdMother",
    "bkdMother", "pgdFtn2", "bkdFtn", "pgdEdn2", "bkdEdn", "intlFld", "routeSlip", "savedBy", "fnm", "lst",
    "lfo", "txbxBkd", "txbxHdrBkd"];
  var i;
  if (old) {
    for (i = 0; i < 34 && 0x58 + i * 6 + 6 <= main.length; i++) {
      entries[names[i]] = { fc: docU32(main, 0x58 + i * 6), lcb: docU16(main, 0x5C + i * 6) };
    }
    doc.ccp = { text: docI32(main, 0x34), ftn: docI32(main, 0x38), hdd: docI32(main, 0x3C), mcr: docI32(main, 0x40),
      atn: docI32(main, 0x44), edn: 0, txbx: 0, hdrTxbx: 0 };
  } else {
    var count = docU16(main, 0x98);
    for (i = 0; i < names.length && i < count && 0x9A + i * 8 + 8 <= main.length; i++) {
      entries[names[i]] = { fc: docU32(main, 0x9A + i * 8), lcb: docU32(main, 0x9E + i * 8) };
    }
    doc.ccp = { text: docI32(main, 0x4C), ftn: docI32(main, 0x50), hdd: docI32(main, 0x54), mcr: docI32(main, 0x58),
      atn: docI32(main, 0x5C), edn: docI32(main, 0x60), txbx: docI32(main, 0x64), hdrTxbx: docI32(main, 0x68) };
  }
  doc.at = entries;
  doc.ccp.all = doc.ccp.text + doc.ccp.ftn + doc.ccp.hdd + doc.ccp.mcr + doc.ccp.atn + doc.ccp.edn + doc.ccp.txbx + doc.ccp.hdrTxbx;
  if (doc.ccp.all < 0 || doc.ccp.all > 64 * 1024 * 1024) docFail("This Word document is damaged.");

  docPieces(doc);
  return doc;
}

/*
 * The piece table: which bytes hold the text, in reading order. Each piece is a run of
 * characters, held either as one byte each in Windows-1252 or as two in UTF-16, and
 * the text is decoded here in one pass. A file with no piece table, which a Word 6 file
 * that was never fast-saved is, keeps its text in one run from fcMin.
 */
function docPieces(doc) {
  var b = doc.table;
  var clx = doc.at.clx;
  var pieces = [];
  var at = clx ? clx.fc : 0;
  var end = clx ? Math.min(b.length, clx.fc + clx.lcb) : 0;
  doc.prcs = [];

  while (clx && at < end) {
    var kind = b[at];
    if (kind === 1) {
      // A run of sprms a piece can refer to
      var cb = docU16(b, at + 1);
      doc.prcs.push({ at: at + 3, end: Math.min(end, at + 3 + cb) });
      at += 3 + cb;
    } else if (kind === 2) {
      var lcb = docU32(b, at + 1);
      var plc = at + 5;
      var n = Math.floor((lcb - 4) / 12);
      for (var i = 0; i < n; i++) {
        var cpStart = docU32(b, plc + i * 4);
        var cpEnd = docU32(b, plc + (i + 1) * 4);
        var pcd = plc + (n + 1) * 4 + i * 8;
        if (pcd + 8 > end) break;
        var fc = docU32(b, pcd + 2);
        var prm = docU16(b, pcd + 6);
        var wide = true;
        if (!doc.old && (fc & 0x40000000)) { wide = false; fc = (fc & 0x3FFFFFFF) / 2; }
        if (doc.old) wide = false;
        if (cpEnd > cpStart) pieces.push({ cp: cpStart, end: cpEnd, fc: fc, wide: wide, prm: prm });
      }
      break;
    } else {
      break;
    }
  }
  if (!pieces.length) {
    pieces.push({ cp: 0, end: doc.ccp.all, fc: doc.fcMin, wide: false, prm: 0 });
  }

  var decoder;
  try {
    decoder = new TextDecoder(doc.old && DOC_LID_CODEPAGES[doc.lid] ? DOC_LID_CODEPAGES[doc.lid] : "windows-1252");
  } catch (e) {
    decoder = new TextDecoder("windows-1252");
  }
  var parts = [];
  var main = doc.main;
  var total = 0;
  for (var p = 0; p < pieces.length; p++) {
    var piece = pieces[p];
    var chars = piece.end - piece.cp;
    var bytes = chars * (piece.wide ? 2 : 1);
    if (piece.fc + bytes > main.length) {
      chars = Math.max(0, Math.floor((main.length - piece.fc) / (piece.wide ? 2 : 1)));
      bytes = chars * (piece.wide ? 2 : 1);
      piece.end = piece.cp + chars;
    }
    var text;
    if (piece.wide) {
      var codes = new Uint16Array(chars);
      for (var c = 0; c < chars; c++) codes[c] = docU16(main, piece.fc + c * 2);
      text = "";
      for (var s = 0; s < chars; s += 8192) text += String.fromCharCode.apply(null, codes.subarray(s, Math.min(s + 8192, chars)));
    } else {
      text = decoder.decode(main.subarray(piece.fc, piece.fc + bytes));
      // A single-byte piece decodes one character per byte, or the positions drift
      if (text.length !== chars) {
        text = "";
        for (var k = 0; k < chars; k++) text += String.fromCharCode(main[piece.fc + k]);
      }
    }
    piece.text = text;
    piece.cp = total;
    piece.end = total + chars;
    total += chars;
    parts.push(text);
  }
  doc.pieces = pieces;
  doc.text = parts.join("");
  doc.ccp.all = Math.min(doc.ccp.all, doc.text.length);
}

/* The piece a CP lies in, by bisection, and the FC of that CP. */
function docPieceAt(doc, cp) {
  var pieces = doc.pieces;
  var lo = 0;
  var hi = pieces.length - 1;
  while (lo < hi) {
    var mid = (lo + hi) >> 1;
    if (cp < pieces[mid].end) hi = mid; else lo = mid + 1;
  }
  return pieces[lo];
}

/* ------------------------------------------------------------------------------------
 * Formatting pages
 * ---------------------------------------------------------------------------------- */

/*
 * The 512-byte pages that hold character and paragraph formatting, found through a
 * "bin table": a PLC of FC ranges, each naming the page for that range. A page holds
 * up to 255 FC runs and, for each, an offset to its sprms.
 */
function docBinTable(doc, entry) {
  var b = doc.table;
  if (!entry || entry.lcb < 8 || entry.fc + entry.lcb > b.length) return { fcs: [], pages: [] };
  var n = Math.floor((entry.lcb - 4) / 8);
  var fcs = [];
  var pages = [];
  for (var i = 0; i <= n; i++) fcs.push(docU32(b, entry.fc + i * 4));
  for (var j = 0; j < n; j++) pages.push(docU32(b, entry.fc + (n + 1) * 4 + j * 4));
  return { fcs: fcs, pages: pages };
}

/* Every page whose FC range meets [fcFrom, fcTo). */
function docPagesFor(bin, fcFrom, fcTo) {
  var out = [];
  for (var i = 0; i < bin.pages.length; i++) {
    if (bin.fcs[i + 1] > fcFrom && bin.fcs[i] < fcTo) out.push(bin.pages[i]);
  }
  return out;
}

/*
 * The formatting runs of one piece, as [{ cp, end, at, len }] in CP order, at and len
 * being where the run's sprms are in the WordDocument stream. kind is "chp" or "pap":
 * the pages differ in what follows the FC list, and in how a paragraph's sprms begin.
 *
 * They are read once for each piece and kept on it, under kind. A file Word saved whole
 * is one piece, and when its pages were read again for every paragraph, the time a
 * document took to open went as the square of its length.
 */
function docRuns(doc, bin, piece, kind) {
  if (piece[kind]) return piece[kind];
  var main = doc.main;
  var runs = [];
  var width = piece.wide ? 2 : 1;
  var fcFrom = piece.fc;
  var fcTo = piece.fc + (piece.end - piece.cp) * width;
  var pages = docPagesFor(bin, fcFrom, fcTo);

  for (var p = 0; p < pages.length; p++) {
    var page = pages[p] * 512;
    if (page + 512 > main.length) continue;
    var crun = main[page + 511];
    if (!crun || crun > 0x7F) continue;
    for (var r = 0; r < crun; r++) {
      var runFrom = docU32(main, page + r * 4);
      var runTo = docU32(main, page + (r + 1) * 4);
      if (runTo <= fcFrom || runFrom >= fcTo) continue;
      var at, len;
      if (kind === "chp") {
        var off = main[page + (crun + 1) * 4 + r] * 2;
        if (!off) { at = 0; len = 0; }
        else { len = main[page + off]; at = page + off + 1; }
      } else {
        var bx = page + (crun + 1) * 4 + r * (doc.old ? 7 : 13);
        var off2 = main[bx] * 2;
        if (!off2) { at = 0; len = 0; }
        else {
          var cb = main[page + off2];
          if (cb) { len = cb * 2 - 1; at = page + off2 + 1; }
          else { len = main[page + off2 + 1] * 2; at = page + off2 + 2; }
        }
      }
      var cpFrom = piece.cp + Math.floor((Math.max(runFrom, fcFrom) - fcFrom) / width);
      var cpTo = piece.cp + Math.ceil((Math.min(runTo, fcTo) - fcFrom) / width);
      if (cpTo > cpFrom) runs.push({ cp: cpFrom, end: cpTo, at: at, len: len });
    }
  }
  runs.sort(function (x, y) { return x.cp - y.cp; });
  piece[kind] = runs;
  return runs;
}

/*
 * The first of a piece's runs to end after cp, found by bisection, or runs.length. Runs
 * do not overlap, so their ends are in order as their starts are.
 */
function docRunFrom(runs, cp) {
  var lo = 0;
  var hi = runs.length;
  while (lo < hi) {
    var mid = (lo + hi) >> 1;
    if (runs[mid].end <= cp) lo = mid + 1; else hi = mid;
  }
  return lo;
}

/* A PLC: n+1 CPs followed by n entries of size bytes. */
function docPlc(doc, entry, size) {
  var b = doc.table;
  if (!entry || entry.lcb < 4 || entry.fc + entry.lcb > b.length) return { cps: [], at: 0, size: size };
  var n = Math.floor((entry.lcb - 4) / (4 + size));
  var cps = [];
  for (var i = 0; i <= n; i++) cps.push(docU32(b, entry.fc + i * 4));
  return { cps: cps, at: entry.fc + (n + 1) * 4, size: size, n: n };
}

/* ------------------------------------------------------------------------------------
 * Properties
 * ---------------------------------------------------------------------------------- */

/* The sixteen colours the format numbers. 0 is "automatic", which is the ink. */
var DOC_INKS = "auto 000000 0000FF 00FFFF 00FF00 FF00FF FF0000 FFFF00 FFFFFF 000080 008080 008000 800080 800000 808000 808080 C0C0C0".split(" ");
var DOC_HIGHLIGHTS = "none black blue cyan green magenta red yellow white darkBlue darkCyan darkGreen darkMagenta darkRed darkYellow darkGray lightGray".split(" ");
var DOC_UNDERLINES = { 0: "none", 1: "single", 2: "words", 3: "double", 4: "dotted", 6: "thick", 7: "dash", 9: "dotDash", 10: "dotDotDash", 11: "wave", 20: "dottedHeavy",
  23: "dashedHeavy", 25: "dashDotHeavy", 26: "dashDotDotHeavy", 27: "wavyHeavy", 39: "dashLong", 43: "wavyDouble", 55: "dashLongHeavy" };
/* Of what is only on or off: a run's, by code */
var DOC_TOGGLES = { 0x0835: "b", 0x0836: "i", 0x0837: "strike", 0x0838: "outline", 0x0839: "shadow", 0x083A: "smallCaps", 0x083B: "caps", 0x083C: "vanish",
  0x0854: "imprint", 0x0858: "emboss", 0x085C: "bCs", 0x085D: "iCs", 0x085A: "rtl", 0x2A53: "dstrike", 0x0875: "noProof" };
/* A paragraph's */
var DOC_SWITCHES = { 0x2405: "keepLines", 0x2406: "keepNext", 0x2407: "pageBreakBefore", 0x240C: "suppressLineNumbers", 0x2431: "widowControl",
  0x242A: "suppressAutoHyphens", 0x2433: "kinsoku", 0x2434: "wordWrap", 0x2435: "overflowPunct", 0x2436: "topLinePunct", 0x2437: "autoSpaceDE", 0x2438: "autoSpaceDN",
  0x2441: "bidi", 0x246D: "contextualSpacing", 0x2448: "adjustRightInd", 0x2447: "snapToGrid", 0x2470: "mirrorIndents" };
/* And a section's */
var DOC_SIDES = ["top", "left", "bottom", "right", "between", "bar"];

/* A COLORREF: red, green, blue and a byte that says "automatic" when it is 0xFF. */
function docInk(b, at) {
  if (b[at + 3] === 0xFF) return "auto";
  return ((1 << 24) + (b[at] << 16) + (b[at + 1] << 8) + b[at + 2]).toString(16).slice(1).toUpperCase();
}

function docBorder(width, kind, colour, more) {
  if (kind === 0xFF) return { val: "nil" };
  if (!kind) return { val: "none", sz: 0, space: 0, color: "auto" };
  return { val: VW_WORD_LINES[kind] || "single", sz: width, space: more & 31, color: colour, shadow: more & 32 ? 1 : null };
}

/* A border in the old four-byte form: width in eighths of a point, kind, colour, and the room inside it. */
function docBorder80(b, at) {
  if (b[at] === 0xFF && b[at + 1] === 0xFF) return { val: "nil" };
  return docBorder(b[at], b[at + 1], DOC_INKS[b[at + 2] & 31] || "auto", b[at + 3]);
}

/* And the eight-byte form, colour first. */
function docBorder97(b, at) {
  return docBorder(b[at + 4], b[at + 5], docInk(b, at), b[at + 6]);
}

/* Shading: the old two-byte form, ten bits of colour indexes and a pattern. */
function docShade80(b, at) {
  var v = docU16(b, at);
  return v === 0xFFFF ? null : { val: VW_WORD_SHADES[v >> 10] || "clear", color: DOC_INKS[v & 31] || "auto", fill: DOC_INKS[v >> 5 & 31] || "auto" };
}

/* And the ten-byte form: two colours and a pattern. */
function docShade(b, at) {
  var kind = docU16(b, at + 8);
  return kind === 0xFFFF ? null : { val: VW_WORD_SHADES[kind] || "clear", color: docInk(b, at), fill: docInk(b, at + 4) };
}

/*
 * Puts one character sprm into the run properties [out]. [base] says which toggles are on in the
 * styles it is over, which a value of 129 is the opposite of. What is not a property, but what the
 * run's characters are, goes under names with a $.
 */
function docRunSprm(doc, out, base, code, at, len, b) {
  var name = DOC_TOGGLES[code];
  if (name) {
    var v = b[at];
    if (v === 128) delete out[name];
    else out[name] = (v === 129 ? !base[name] : v) ? {} : { val: 0 };
    return;
  }
  switch (code) {
    case 0x4A30:
      out.$style = docU16(b, at);
      out.rStyle = doc.styles[out.$style] ? { val: doc.styles[out.$style].id } : null;
      break;
    case 0x2A33: for (var k in out) if (k !== "rStyle" && k.charAt(0) !== "$") delete out[k]; break;
    case 0x4A4F: vwWordPut(out, "rFonts", { ascii: doc.fontName(docU16(b, at)) }); break;
    case 0x4A50: vwWordPut(out, "rFonts", { eastAsia: doc.fontName(docU16(b, at)) }); break;
    case 0x4A51: vwWordPut(out, "rFonts", { hAnsi: doc.fontName(docU16(b, at)) }); break;
    case 0x4A5E: vwWordPut(out, "rFonts", { cs: doc.fontName(docU16(b, at)) }); break;
    case 0x286F: vwWordPut(out, "rFonts", { hint: ["default", "eastAsia", "cs"][b[at]] || null }); break;
    case 0x4A43: out.sz = { val: docU16(b, at) }; break;
    case 0x4A61: out.szCs = { val: docU16(b, at) }; break;
    case 0x2A42: out.color = { val: DOC_INKS[b[at] & 31] || "auto" }; break;
    case 0x6870: out.color = { val: docInk(b, at) }; break;
    case 0x2A3E: vwWordPut(out, "u", { val: DOC_UNDERLINES[b[at]] || "single" }); break;
    case 0x6877: if (out.u) vwWordPut(out, "u", { color: docInk(b, at) }); else out.$lineInk = docInk(b, at); break;
    case 0x8840: out.spacing = { val: docI16(b, at) }; break;
    case 0x4852: out.w = { val: docU16(b, at) }; break;
    case 0x4845: out.position = { val: docI16(b, at) }; break;
    case 0x484B: out.kern = { val: docU16(b, at) }; break;
    case 0x2A48: out.vertAlign = { val: ["baseline", "superscript", "subscript"][b[at]] || "baseline" }; break;
    case 0x2A0C: out.highlight = { val: DOC_HIGHLIGHTS[b[at] & 31] || "none" }; break;
    case 0x4866: out.shd = docShade80(b, at); break;
    case 0xCA71: if (len >= 10) out.shd = docShade(b, at); break;
    case 0x6865: out.bdr = docBorder80(b, at); break;
    case 0xCA72: if (len >= 8) out.bdr = docBorder97(b, at); break;
    case 0x2A34: out.em = { val: ["none", "dot", "comma", "circle", "underDot"][b[at]] || "none" }; break;
    case 0x486D: case 0x4873: out.lang = doc.language(docU16(b, at)) ? { val: doc.language(docU16(b, at)) } : null; break;
    case 0x0855: out.$special = !!b[at]; break;
    case 0x0806: out.$data = !!b[at]; break;
    case 0x0856: out.$object = !!b[at]; break;
    case 0x6A03: out.$picture = docU32(b, at); break;
    case 0x6A09: out.$symbol = { font: doc.fontName(docU16(b, at)), char: docU16(b, at + 2) }; break;
    case 0x0800: out.$deleted = !!b[at]; break;
    case 0x0801: out.$added = !!b[at]; break;
    case 0x4804: case 0x4863: out.$author = docU16(b, at); break;
  }
}

/*
 * Puts one paragraph sprm into the paragraph properties [out]. Word 97's codes for an alignment or
 * an indent name a side of the page, and those later versions write beside them name the side the
 * paragraph starts from or ends at, as a .docx does, which is the other one in a right-to-left
 * paragraph. Whether it is one is only known once all are read, so the first are kept apart.
 */
function docParagraphSprm(doc, out, code, at, len, b) {
  var name = DOC_SWITCHES[code], v;
  if (name) {
    out[name] = b[at] ? {} : { val: 0 };
    return;
  }
  function edge(side, brc) {
    if (!out.pBdr) out.pBdr = { kids: {} };
    out.pBdr.kids[side] = brc;
  }
  function frame(more) { vwWordPut(out, "framePr", more); }
  switch (code) {
    case 0x2403: out.$jc = b[at]; out.jc = null; break;
    case 0x2461: out.jc = { val: ["left", "center", "right", "both", "distribute", "mediumKashida", "numTab", "highKashida", "lowKashida", "thaiDistribute"][b[at]] || "left" }; break;
    case 0x260A: out.$level = b[at]; break;
    case 0x460B: v = docU16(b, at); out.$list = v > 0xF800 ? 0 : v; break;
    case 0x840F: out.$left = docI16(b, at); break;
    case 0x840E: out.$right = docI16(b, at); break;
    case 0x845E: vwWordPut(out, "ind", { left: docI16(b, at) }); break;
    case 0x845D: vwWordPut(out, "ind", { right: docI16(b, at) }); break;
    case 0x8411: case 0x8460:
      v = docI16(b, at);
      vwWordPut(out, "ind", v < 0 ? { hanging: -v, firstLine: null } : { firstLine: v, hanging: null });
      break;
    case 0x6412:
      v = docI16(b, at);
      vwWordPut(out, "spacing", docU16(b, at + 2) ? { line: v, lineRule: "auto" } : { line: Math.abs(v), lineRule: v < 0 ? "exact" : "atLeast" });
      break;
    case 0xA413: vwWordPut(out, "spacing", { before: docU16(b, at) }); break;
    case 0xA414: vwWordPut(out, "spacing", { after: docU16(b, at) }); break;
    case 0x245B: vwWordPut(out, "spacing", { beforeAutospacing: b[at] ? 1 : 0 }); break;
    case 0x245C: vwWordPut(out, "spacing", { afterAutospacing: b[at] ? 1 : 0 }); break;
    case 0x4439: out.textAlignment = { val: ["top", "center", "baseline", "bottom", "auto"][docU16(b, at)] || "auto" }; break;
    case 0x2640: out.outlineLvl = { val: b[at] }; break;
    case 0x442D: out.shd = docShade80(b, at); break;
    case 0xC64D: if (len >= 10) out.shd = docShade(b, at); break;
    case 0x6424: case 0x6425: case 0x6426: case 0x6427: case 0x6428: case 0x6629: edge(DOC_SIDES[code === 0x6629 ? 5 : code - 0x6424], docBorder80(b, at)); break;
    case 0xC64E: case 0xC64F: case 0xC650: case 0xC651: case 0xC652: case 0xC653: if (len >= 8) edge(DOC_SIDES[code - 0xC64E], docBorder97(b, at)); break;
    case 0xC60D: case 0xC615:
      // Those taken away, each with how near one is to be in the second form, then those put in
      var n = b[at], p = at + 1, tabs = out.$tabs = Object.assign({}, out.$tabs);
      for (v = 0; v < n; v++) tabs[docI16(b, p + v * 2)] = { val: "clear" };
      p += n * (code === 0xC615 ? 4 : 2);
      n = b[p++];
      for (v = 0; v < n && p + n * 2 + v < at + len; v++) {
        var tab = b[p + n * 2 + v];
        tabs[docI16(b, p + v * 2)] = { val: ["left", "center", "right", "decimal", "bar", "left", "num"][tab & 7] || "left", leader: [null, "dot", "hyphen", "underscore", "heavy", "middleDot"][tab >> 3 & 7] };
      }
      break;
    case 0x261B: frame({ vAnchor: ["margin", "page", "text", "text"][b[at] >> 4 & 3], hAnchor: ["text", "margin", "page", "text"][b[at] >> 6 & 3] }); break;
    case 0x8418: v = docI16(b, at); frame({ "-4": { xAlign: "center" }, "-8": { xAlign: "right" }, "-12": { xAlign: "inside" }, "-16": { xAlign: "outside" }, 0: { xAlign: "left" } }[v] || { x: v }); break;
    case 0x8419: v = docI16(b, at); frame({ "-4": { yAlign: "top" }, "-8": { yAlign: "center" }, "-12": { yAlign: "bottom" }, "-16": { yAlign: "inside" }, "-20": { yAlign: "outside" }, 0: {} }[v] || { y: v }); break;
    case 0x841A: v = docI16(b, at); if (v) frame({ w: v }); break;
    case 0x442B: v = docU16(b, at); if (v) frame({ h: v & 0x7FFF, hRule: v & 0x8000 ? "atLeast" : "exact" }); break;
    case 0x2423: frame({ wrap: ["auto", "notBeside", "around", "none", "tight", "through"][b[at]] || "auto" }); break;
    case 0x442C: v = docU16(b, at); if (v & 7) frame({ dropCap: (v & 7) === 2 ? "margin" : "drop", lines: v >> 3 & 31 }); break;
    case 0x842E: frame({ vSpace: docI16(b, at) }); break;
    case 0x842F: frame({ hSpace: docI16(b, at) }); break;
    case 0x2416: out.$inTable = !!b[at]; break;
    case 0x2417: out.$rowEnd = !!b[at]; break;
    case 0x6649: out.$depth = docI32(b, at); break;
    case 0x244B: out.$cellEnd = !!b[at]; break;
    case 0x244C: out.$innerRowEnd = !!b[at]; break;
  }
}

/* What is left once all of a paragraph's sprms are in, put where a .docx has it */
function docParagraphDone(out, rtl) {
  var name;
  if (out.bidi) rtl = out.bidi.val !== 0;
  if (out.$jc !== undefined && !out.jc) out.jc = { val: (rtl ? ["right", "center", "left"] : ["left", "center", "right"])[out.$jc] || (out.$jc === 4 ? "distribute" : "both") };
  [["$left", rtl ? "right" : "left"], ["$right", rtl ? "left" : "right"]].forEach(function (p) {
    if (out[p[0]] !== undefined && (!out.ind || out.ind[p[1]] === undefined)) {
      name = {};
      name[p[1]] = out[p[0]];
      vwWordPut(out, "ind", name);
    }
  });
  if (out.$list !== undefined || out.$level !== undefined) {
    out.numPr = { kids: { ilvl: out.$level === undefined ? null : { val: Math.min(8, out.$level) }, numId: out.$list === undefined ? null : { val: out.$list } } };
  }
  if (out.$tabs) {
    out.tabs = { kids: {} };
    Object.keys(out.$tabs).sort(function (a, b) { return a - b; }).forEach(function (pos) {
      var t = out.$tabs[pos];
      out.tabs.kids["tab" + pos] = '<w:tab w:val="' + t.val + '"' + (t.leader ? ' w:leader="' + t.leader + '"' : "") + ' w:pos="' + pos + '"/>';
    });
  }
  return out;
}

/* A width as tables have them: what it is counted in, then how much */
function docWidth(b, at) {
  var kind = b[at];
  return kind === 0 ? null : { w: kind === 1 ? 0 : docI16(b, at + 1), type: ["nil", "auto", "pct", "dxa"][kind] || "dxa" };
}

/*
 * The properties of a table's row from [list], the sprms on its end mark: { edges, cells, table, row },
 * the cells' and the last two as a .docx has them. sprmTDefTable is the one that matters: the edges of
 * the cells and a description of each. The rest adjust cells by index, over what the definition said.
 */
function docRowProps(list) {
  var out = { edges: [], cells: [], table: {}, row: {}, gap: 108, style: null, look: null, fits: false }, rowEdges = null, pad = {}, spot = {};
  function sides(cell, mask, brc) {
    ["top", "left", "bottom", "right"].forEach(function (s, i) { if (mask & 1 << i) cell.lines[s] = brc; });
    if (mask & 16) cell.lines.tl2br = brc;
    if (mask & 32) cell.lines.tr2bl = brc;
  }
  function each(from, to, fn, step) { for (var i = from; i < to && i < out.cells.length; i += step || 1) fn(out.cells[i], i); }
  list.forEach(function (one) {
    var code = one[0], at = one[1], len = one[2], b = one[3], i, n;
    switch (code) {
      case 0x5400: case 0x548A: out.table.jc = { val: ["left", "center", "right"][docU16(b, at)] || "left" }; break;
      case 0x9602: out.gap = docI16(b, at); break;
      case 0x9407: n = docI16(b, at); out.row.trHeight = n ? { val: Math.abs(n), hRule: n < 0 ? "exact" : "atLeast" } : null; break;
      case 0x3403: case 0x3466: out.row.cantSplit = b[at] ? {} : null; break;
      case 0x3404: out.row.tblHeader = b[at] ? {} : null; break;
      case 0x560B: case 0x5664: out.table.bidiVisual = docU16(b, at) ? {} : null; break;
      case 0x563A: out.style = docU16(b, at); break;
      case 0x740A: out.look = docU16(b, at + 2); break;
      // How far in it is, which where a Word that knew this wrote it is not quite where its first cell starts
      case 0xF661: if (b[at] === 3) out.table.tblInd = { w: docI16(b, at + 1), type: "dxa" }; break;
      case 0x3615: out.fits = !!b[at]; break;
      case 0xF614: out.table.tblW = docWidth(b, at); break;
      case 0xD608: case 0xD606:
        n = b[at];
        if (n > 63 || len < 1 + (n + 1) * 2) break;
        out.edges = [];
        out.cells = [];
        for (i = 0; i <= n; i++) out.edges.push(docI16(b, at + 1 + i * 2));
        var from = at + 1 + (n + 1) * 2;
        for (i = 0; i < n; i++) {
          var t = from + i * 20, grf = t + 20 <= at + len ? docU16(b, t) : 0, cell = { props: {}, lines: {}, pad: {}, across: !!(grf & 2), wide: grf >> 9 & 7 };
          if (grf & 0x20) cell.props.vMerge = { val: grf & 0x40 ? "restart" : "continue" };
          if (grf >> 7 & 3) cell.props.vAlign = { val: ["top", "center", "bottom"][grf >> 7 & 3] };
          if (grf >> 2 & 7) cell.props.textDirection = { val: { 1: "tbRl", 3: "btLr", 4: "lrTbV", 5: "tbRlV" }[grf >> 2 & 7] || "tbRl" };
          if (grf & 0x2000) cell.props.noWrap = {};
          if (t + 20 <= at + len) ["top", "left", "bottom", "right"].forEach(function (s, k) {
            // One of nothing at all leaves the line to the table
            if (docU32(b, t + 4 + k * 4)) cell.lines[s] = docBorder80(b, t + 4 + k * 4);
          });
          out.cells.push(cell);
        }
        break;
      case 0xD61A: case 0xD61B: case 0xD61C: case 0xD61D:
        each(0, len >> 2, function (cell, k) {
          var line = cell.lines[["top", "left", "bottom", "right"][code - 0xD61A]];
          if (line && line.sz && b[at + k * 4 + 3] !== 0xFF) line.color = docInk(b, at + k * 4);
        });
        break;
      case 0xD609: each(0, len >> 1, function (cell, k) { cell.props.shd = docShade80(b, at + k * 2); }); break;
      case 0xD612: case 0xD616: case 0xD60C:
        n = code === 0xD612 ? 0 : code === 0xD616 ? 22 : 44;
        each(n, n + Math.floor(len / 10), function (cell, k) { cell.props.shd = docShade(b, at + (k - n) * 10); });
        break;
      case 0xD62D: case 0xD62E: if (len >= 12) each(b[at], b[at + 1], function (cell) { cell.props.shd = docShade(b, at + 2); }, code === 0xD62E ? 2 : 1); break;
      case 0xD62B: if (len >= 2) each(b[at], b[at] + 1, function (cell) { cell.props.vMerge = b[at + 1] & 1 ? { val: b[at + 1] & 2 ? "restart" : "continue" } : null; }); break;
      case 0xD62C: if (len >= 3) each(b[at], b[at + 1], function (cell) { cell.props.vAlign = { val: ["top", "center", "bottom"][b[at + 2]] || "top" }; }); break;
      case 0xD605: if (len >= 24) rowEdges = [0, 4, 8, 12, 16, 20].map(function (k) { return docBorder80(b, at + k) || { val: "nil" }; }); break;
      case 0xD613: if (len >= 48) rowEdges = [0, 8, 16, 24, 32, 40].map(function (k) { return docBorder97(b, at + k) || { val: "nil" }; }); break;
      case 0xD620: if (len >= 7) each(b[at], b[at + 1], function (cell) { sides(cell, b[at + 2], docBorder80(b, at + 3)); }); break;
      case 0xD62F: if (len >= 11) each(b[at], b[at + 1], function (cell) { sides(cell, b[at + 2], docBorder97(b, at + 3)); }); break;
      case 0xD634: case 0xD632:
        // itcFirst, itcLim, which sides, unit, width: the space inside the cells
        if (len >= 6 && b[at + 3] === 3) {
          var room = { w: docU16(b, at + 4), type: "dxa" };
          var into = function (to) { ["top", "left", "bottom", "right"].forEach(function (s, k) { if (b[at + 2] & 1 << k) to[s] = room; }); };
          if (code === 0xD634) into(pad); else each(b[at], b[at + 1], function (cell) { into(cell.pad); });
        }
        break;
      case 0xD633: if (len >= 6 && b[at + 3] === 3) out.table.tblCellSpacing = { w: docU16(b, at + 4), type: "dxa" }; break;
      case 0x360D: spot.vertAnchor = ["margin", "page", "text", "text"][b[at] >> 4 & 3]; spot.horzAnchor = ["text", "margin", "page", "text"][b[at] >> 6 & 3]; spot.$set = b[at]; break;
      case 0x940E: n = docI16(b, at); Object.assign(spot, { "-4": { tblpXSpec: "center" }, "-8": { tblpXSpec: "right" }, "-12": { tblpXSpec: "inside" }, "-16": { tblpXSpec: "outside" }, 0: {} }[n] || { tblpX: n }); spot.$x = 1; break;
      case 0x940F: n = docI16(b, at); Object.assign(spot, { "-4": { tblpYSpec: "top" }, "-8": { tblpYSpec: "center" }, "-12": { tblpYSpec: "bottom" }, "-16": { tblpYSpec: "inside" }, "-20": { tblpYSpec: "outside" }, 0: {} }[n] || { tblpY: n }); spot.$x = 1; break;
      case 0x9410: spot.leftFromText = docI16(b, at); break;
      case 0x9411: spot.topFromText = docI16(b, at); break;
      case 0x941E: spot.rightFromText = docI16(b, at); break;
      case 0x941F: spot.bottomFromText = docI16(b, at); break;
    }
  });
  if (rowEdges) {
    out.table.tblBorders = { kids: {} };
    ["top", "left", "bottom", "right", "insideH", "insideV"].forEach(function (s, k) { out.table.tblBorders.kids[s] = rowEdges[k]; });
  }
  if (!pad.left) pad.left = { w: Math.max(0, out.gap), type: "dxa" };
  if (!pad.right) pad.right = { w: Math.max(0, out.gap), type: "dxa" };
  out.table.tblCellMar = { kids: pad };
  if (spot.$x || spot.$set) {
    delete spot.$x;
    delete spot.$set;
    out.table.tblpPr = spot;
  }
  out.cells.forEach(function (cell) {
    cell.props.tcBorders = { kids: cell.lines };
    cell.props.tcMar = { kids: cell.pad };
  });
  return out;
}

/* ------------------------------------------------------------------------------------
 * Styles, fonts, lists
 * ---------------------------------------------------------------------------------- */

/* The font table: { name, family, set, other } for each font number. */
function docFonts(doc) {
  var b = doc.table, entry = doc.at.ffn, fonts = [];
  if (!entry || entry.lcb < 4 || entry.fc + entry.lcb > b.length) return fonts;
  var at = entry.fc, end = entry.fc + entry.lcb, count;
  // A count and the size of what follows each name, after a marker some writers add
  if (docU16(b, at) === 0xFFFF) { count = docU16(b, at + 2); at += 6; }
  else { count = docU16(b, at); at += 4; }
  function name(from, to) {
    var out = "";
    for (; from + 1 < to && docU16(b, from); from += 2) out += String.fromCharCode(docU16(b, from));
    return out;
  }
  for (var i = 0; i < count && at + 2 <= end; i++) {
    var stop = at + b[at] + 1, other = b[at + 5];
    fonts.push({ name: name(at + 40, stop), family: ["auto", "roman", "swiss", "modern", "script", "decorative"][b[at + 1] >> 4 & 7] || "auto", pitch: ["default", "fixed", "variable"][b[at + 1] & 3] || "default",
      set: b[at + 4], other: other ? name(at + 40 + other * 2, stop) : "", panose: [].map.call(b.subarray(at + 6, at + 16), function (v) { return (256 + v).toString(16).slice(1); }).join("").toUpperCase() });
    at = stop;
  }
  return fonts;
}

/*
 * The stylesheet: for each style { id, name, kind, base, next, upx }, upx being where the sprms of
 * its paragraphs, its characters and, for a table's, its rows are.
 */
function docStyles(doc) {
  var b = doc.table, entry = doc.at.stsh, styles = [], ids = {};
  styles.fonts = [0, 0, 0];
  if (!entry || entry.lcb < 4 || entry.fc + entry.lcb > b.length) return styles;
  var head = entry.fc + 2, at = head + docU16(b, entry.fc), end = entry.fc + entry.lcb, count = docU16(b, head), fixed = docU16(b, head + 2), more = head + 20;
  if (head + 18 <= at) styles.fonts = [docU16(b, head + 12), docU16(b, head + 14), docU16(b, head + 16)];
  if (head + 20 <= at) styles.fonts.push(docU16(b, head + 18));
  // What every style starts from, which Word 2007 and later say after a table of no use here
  if (more + 2 <= at) {
    more += 2 + docU16(b, more) * docU16(b, head + 6);
    ["chars", "paras"].forEach(function (name) {
      var size = more + 2 <= at ? docU16(b, more) : 0;
      if (size && more + 2 + size <= at) styles[name] = { at: more + 2, end: more + 2 + size };
      more += 2 + size + (size & 1);
    });
  }
  for (var i = 0; i < count && at + 2 <= end; i++) {
    var size = docU16(b, at), std = at + 2, stop = std + size;
    at = stop;
    if (!size) { styles.push(null); continue; }
    var kind = docU16(b, std + 2) & 15, base = docU16(b, std + 2) >> 4, n = docU16(b, std + 4) & 15, from = std + fixed, chars = docU16(b, from), name = "";
    for (var c = 0; c < chars && from + 4 + c * 2 <= stop; c++) name += String.fromCharCode(docU16(b, from + 2 + c * 2));
    from += 4 + chars * 2;
    var sti = docU16(b, std) & 0xFFF, id = name.split(",")[0].replace(/[^\w\u0080-\uffff]/g, "") || "Style" + i;
    if (sti >= 1 && sti <= 9) name = "heading " + sti + name.replace(/^[^,]*/, "");
    while (ids[id]) id += "x";
    ids[id] = true;
    var style = { id: id, name: name.split(",")[0], kind: kind, sti: sti, base: base === 0xFFF ? null : base, next: docU16(b, std + 4) >> 4, paras: null, chars: null, rows: null };
    for (var u = 0; u < n && from + 2 <= stop; u++) {
      if (from - std & 1) from++;
      var body = from + 2, cb = docU16(b, from), what = kind === 1 ? ["paras", "chars"][u] : kind === 2 ? ["chars"][u] : kind === 3 ? ["rows", "paras", "chars"][u] : ["paras"][u];
      if (what) style[what] = { at: body + (what === "paras" ? 2 : 0), end: Math.min(stop, body + cb) };
      from = body + cb;
    }
    styles.push(style);
  }
  return styles;
}

/* The toggles that are on in a style, those of the styles it is based on among them */
function docStyleToggles(doc, n) {
  var style = doc.styles[n];
  if (!style) return {};
  if (!style.on) {
    style.on = {};
    var on = Object.assign({}, style.base === null ? null : docStyleToggles(doc, style.base));
    if (style.chars) docSprms(doc.table, style.chars.at, style.chars.end, function (code, at, len, b) {
      var name = DOC_TOGGLES[code], v = b[at];
      if (name && v !== 128) on[name] = v === 129 ? !on[name] : !!v;
    });
    style.on = on;
  }
  return style.on;
}

function docRunProps(doc, range, base) {
  var out = {};
  if (range) docSprms(doc.table, range.at, range.end, function (code, at, len, b) { docRunSprm(doc, out, base || {}, code, at, len, b); });
  return out;
}

function docParagraphProps(doc, range) {
  var out = {};
  if (range) docSprms(doc.table, range.at, range.end, function (code, at, len, b) { docParagraphSprm(doc, out, code, at, len, b); });
  return docParagraphDone(out, false);
}

var DOC_CONDITIONS = { 1: "firstRow", 2: "lastRow", 4: "firstCol", 8: "lastCol", 0x10: "band1Vert", 0x20: "band2Vert", 0x40: "band1Horz", 0x80: "band2Horz", 0x100: "neCell", 0x200: "nwCell", 0x400: "seCell", 0x800: "swCell" };

/* A table style's properties, with those it has for a first row, a last column and the rest */
function docTableStyle(doc, style) {
  var t = doc.table, whole = { table: { tblInd: { w: 0, type: "dxa" } }, cell: {} }, parts = {};
  function part(n) { return parts[n] || (parts[n] = { pPr: {}, rPr: {}, table: {}, cell: {} }); }
  function rows(to, code, at, len, b) {
    var side = { 0xD47F: "top", 0xD680: "bottom", 0xD681: "left", 0xD682: "right", 0xD683: "insideH", 0xD684: "insideV", 0xD685: "tl2br", 0xD686: "tr2bl" }[code];
    if (side) {
      if (!to.cell.tcBorders) to.cell.tcBorders = { kids: {} };
      if (len >= 8) to.cell.tcBorders.kids[side] = docBorder97(b, at);
    } else if (code === 0xD687) to.cell.shd = len >= 10 ? docShade(b, at) : null;
    else if (code === 0x347C) to.cell.vAlign = { val: ["top", "center", "bottom"][b[at]] || "top" };
    else if (code === 0xD613 || code === 0xD605) to.table.tblBorders = docRowProps([[code, at, len, b]]).table.tblBorders;
    else if (code === 0xD634) {
      var mar = docRowProps([[code, at, len, b]]).table.tblCellMar.kids;
      if (!to.table.tblCellMar) to.table.tblCellMar = { kids: {} };
      ["top", "left", "bottom", "right"].forEach(function (s, k) { if (b[at + 2] & 1 << k) to.table.tblCellMar.kids[s] = mar[s]; });
    } else if (code === 0x3488) to.table.tblStyleRowBandSize = { val: b[at] };
    else if (code === 0x3489) to.table.tblStyleColBandSize = { val: b[at] };
    else if (code === 0x548A) to.table.jc = { val: ["left", "center", "right"][docU16(b, at)] || "left" };
  }
  if (style.rows) docSprms(t, style.rows.at, style.rows.end, function (code, at, len, b) {
    if (code === 0xD66A) docSprms(b, at + 2, at + len, function (c, a, l) { rows(part(docU16(b, at)), c, a, l, b); });
    else rows(whole, code, at, len, b);
  });
  if (style.paras) docSprms(t, style.paras.at, style.paras.end, function (code, at, len, b) {
    if (code === 0xC666) docSprms(b, at + 2, at + len, function (c, a, l) { docParagraphSprm(doc, part(docU16(b, at)).pPr, c, a, l, b); });
  });
  if (style.chars) docSprms(t, style.chars.at, style.chars.end, function (code, at, len, b) {
    if (code === 0xCA85) docSprms(b, at + 2, at + len, function (c, a, l) { docRunSprm(doc, part(docU16(b, at)).rPr, {}, c, a, l, b); });
  });
  function said(p) {
    return vwWordHolds("tblPr", vwWordProps(p.table)) + vwWordHolds("tcPr", vwWordProps(p.cell));
  }
  return said(whole) + Object.keys(parts).map(function (n) {
    var p = parts[n];
    return DOC_CONDITIONS[n] ? '<w:tblStylePr w:type="' + DOC_CONDITIONS[n] + '">' + vwWordHolds("pPr", vwWordProps(docParagraphDone(p.pPr, false))) + vwWordHolds("rPr", vwWordProps(p.rPr)) + said(p) + "</w:tblStylePr>" : "";
  }).join("");
}

function docStylesPart(doc) {
  var fonts = doc.styles.fonts.map(function (n) { return doc.fontName(n); });
  var own = docRunProps(doc, doc.styles.chars), chars = Object.assign({ sz: { val: 20 } }, own, { rFonts: Object.assign({ ascii: fonts[0], eastAsia: fonts[1], hAnsi: fonts[2], cs: fonts[3] || fonts[0] }, own.rFonts) });
  return "<w:styles" + VW_WORD_SPACES + "><w:docDefaults><w:rPrDefault><w:rPr>" + vwWordProps(chars) + "</w:rPr></w:rPrDefault><w:pPrDefault>" +
    vwWordHolds("pPr", vwWordProps(docParagraphProps(doc, doc.styles.paras))) + "</w:pPrDefault></w:docDefaults>" + doc.styles.map(function (style) {
      if (!style) return "";
      var type = ["", "paragraph", "character", "table", "numbering"][style.kind], base = doc.styles[style.base];
      if (!type) return "";
      return '<w:style w:type="' + type + '" w:styleId="' + vwXmlEscape(style.id) + '"' + (style.sti === 0 || style.sti === 65 || style.sti === 105 || style.sti === 107 ? ' w:default="1"' : "") + '><w:name w:val="' + vwXmlEscape(style.name) + '"/>' +
        (base && base !== style ? '<w:basedOn w:val="' + vwXmlEscape(base.id) + '"/>' : "") +
        vwWordHolds("pPr", vwWordProps(docParagraphProps(doc, style.paras))) + vwWordHolds("rPr", vwWordProps(docRunProps(doc, style.chars, base ? docStyleToggles(doc, style.base) : null))) +
        (style.kind === 3 ? docTableStyle(doc, style) : "") + "</w:style>";
    }).join("") + "</w:styles>";
}

function docFontsPart(doc) {
  return "<w:fonts" + VW_WORD_SPACES + ">" + doc.fonts.map(function (f) {
    return f.name ? '<w:font w:name="' + vwXmlEscape(f.name) + '">' + (f.other ? '<w:altName w:val="' + vwXmlEscape(f.other) + '"/>' : "") + '<w:panose1 w:val="' + f.panose + '"/><w:charset w:val="' + (256 + f.set).toString(16).slice(1).toUpperCase() +
      '"/><w:family w:val="' + f.family + '"/><w:pitch w:val="' + f.pitch + '"/></w:font>' : "";
  }).join("") + "</w:fonts>";
}

/*
 * The lists as numbering.xml has them: for each, its levels, how they number and how they indent, and
 * the overrides that a document's paragraphs actually point at.
 */
function docNumberingPart(doc) {
  var b = doc.table, entry = doc.at.lst, out = "", lists = [], ids = {}, i, l;
  if (!entry || entry.lcb < 2 || entry.fc + entry.lcb > b.length) return null;

  function level(at, n, style) {
    if (at + 28 > b.length) return null;
    var flags = b[at + 5], chars = b[at + 24], paras = b[at + 25], p = at + 28, text = "", kind = b[at + 4];
    var pPr = docParagraphProps(doc, { at: p, end: p + paras });
    p += paras;
    var rPr = docRunProps(doc, { at: p, end: p + chars });
    p += chars;
    var count = docU16(b, p);
    p += 2;
    for (var c = 0; c < count && p + 1 < b.length; c++, p += 2) {
      var code = docU16(b, p);
      text += code < 9 ? "%" + (code + 1) : String.fromCharCode(code);
    }
    return { end: p, xml: '<w:lvl w:ilvl="' + n + '"><w:start w:val="' + docI32(b, at) + '"/><w:numFmt w:val="' + vwWordNumber(kind) + '"/>' +
      (flags & 8 ? '<w:lvlRestart w:val="' + b[at + 26] + '"/>' : "") + (style ? '<w:pStyle w:val="' + vwXmlEscape(style.id) + '"/>' : "") + (flags & 4 ? "<w:isLgl/>" : "") +
      '<w:suff w:val="' + (["tab", "space", "nothing"][b[at + 15]] || "tab") + '"/><w:lvlText w:val="' + vwXmlEscape(kind === 255 ? "" : text) + '"/><w:lvlJc w:val="' + (["left", "center", "right"][flags & 3] || "left") + '"/>' +
      vwWordHolds("pPr", vwWordProps(pPr)) + vwWordHolds("rPr", vwWordProps(rPr)) + "</w:lvl>" };
  }

  var count = docU16(b, entry.fc), at = entry.fc + 2;
  for (i = 0; i < count && at + 28 <= b.length; i++, at += 28) {
    lists.push({ simple: b[at + 26] & 1, styles: [0, 1, 2, 3, 4, 5, 6, 7, 8].map(function (k) { return doc.styles[docU16(b, at + 8 + k * 2)]; }) });
    ids[docI32(b, at)] = i;
  }
  for (i = 0; i < lists.length; i++) {
    out += '<w:abstractNum w:abstractNumId="' + i + '"><w:multiLevelType w:val="' + (lists[i].simple ? "singleLevel" : "multilevel") + '"/>';
    for (l = 0; l < (lists[i].simple ? 1 : 9); l++) {
      var one = level(at, l, lists[i].styles[l]);
      if (!one) break;
      out += one.xml;
      at = one.end;
    }
    out += "</w:abstractNum>";
  }

  entry = doc.at.lfo;
  if (entry && entry.lcb >= 4 && entry.fc + entry.lcb <= b.length) {
    var total = docU32(b, entry.fc), heads = [];
    at = entry.fc + 4;
    for (i = 0; i < total && at + 16 <= b.length; i++, at += 16) heads.push({ list: ids[docI32(b, at)], count: b[at + 12] });
    heads.forEach(function (head, k) {
      var over = "";
      at += 4;   // the CP each override's data opens with, whether or not it replaces any level
      for (var n = 0; n < head.count && at + 8 <= b.length; n++) {
        var start = docI32(b, at), f = docU32(b, at + 4), made = null;
        at += 8;
        if (f & 32) {
          made = level(at, f & 15, null);
          if (!made) break;
          at = made.end;
        }
        // A replaced level says where it starts itself, and the number ahead of it means nothing
        over += '<w:lvlOverride w:ilvl="' + (f & 15) + '">' + (made ? (f & 16 ? '<w:startOverride w:val="' + /w:start w:val="(-?\d+)/.exec(made.xml)[1] + '"/>' : "") + made.xml : f & 16 ? '<w:startOverride w:val="' + start + '"/>' : "") + "</w:lvlOverride>";
      }
      if (head.list !== undefined) out += '<w:num w:numId="' + (k + 1) + '"><w:abstractNumId w:val="' + head.list + '"/>' + over + "</w:num>";
    });
  }
  return "<w:numbering" + VW_WORD_SPACES + ">" + out + "</w:numbering>";
}

/* ------------------------------------------------------------------------------------
 * Drawings
 * ---------------------------------------------------------------------------------- */

/*
 * The drawings: { shapes: by their ids, pictures, anchors }, anchors saying which shape sits at which
 * character of the main text and of the headers.
 */
function docDrawings(doc) {
  var out = { shapes: {}, pictures: [], main: {}, headers: {} }, entry = doc.at.dggInfo, b = doc.table, order = 0;
  if (!entry || entry.lcb < 8 || entry.fc + entry.lcb > b.length) return out;
  var at = entry.fc, end = entry.fc + entry.lcb, first = true;
  // The drawing group's container comes first, holding the pictures, and then each drawing: a byte
  // saying whether it is the main text's or the headers', and the drawing's own container
  while (at + 9 <= end) {
    if (!first) at++;
    var size = 8 + docU32(b, at + 4), node = vwArtRead(b.subarray(at, Math.min(end, at + size)))[0];
    if (!node) break;
    if (first) out.pictures = vwArtPictures(node, doc.main);
    else {
      var all = vwArtKid(node, 0xF003);
      (all ? all.kids : []).forEach(function (shape) {
        var own = vwArtKid(shape.t === 0xF003 ? shape.kids[0] : shape, 0xF00A);
        if (own) out.shapes[docU32(own.d, 0)] = { node: shape, order: ++order };
      });
    }
    first = false;
    at += size;
  }
  [["spaMom", out.main], ["spaHdr", out.headers]].forEach(function (one) {
    var spa = docPlc(doc, doc.at[one[0]], 26);
    for (var i = 0; i < spa.n; i++) {
      var p = spa.at + i * 26;
      one[1][spa.cps[i]] = { id: docU32(b, p), x: docI32(b, p + 4), y: docI32(b, p + 8), w: docI32(b, p + 12) - docI32(b, p + 4), h: docI32(b, p + 16) - docI32(b, p + 8), flags: docU16(b, p + 20) };
    }
  });
  return out;
}

/* The newer form of each shape that has one, opened ahead of the reading, which cannot wait for it */
function docModernShapes(doc) {
  var found = [];
  function look(node) {
    if (node.t === 0xF004) {
      var one = vwArtProps(node)[0x3A9];
      if (one && one.d) found.push(one.d);
    } else (node.kids || []).forEach(look);
  }
  Object.keys(doc.drawings.shapes).forEach(function (id) { look(doc.drawings.shapes[id].node); });
  return vwWordOpenShapes(found).then(function (modern) { doc.modern = modern; });
}

function docWriterFor(doc, part) {
  return vwWordArtWriter(part, doc.modern, {
    colour: function (v) {
      var hex = v >>> 24 & 0x10 ? null : v >>> 24 & 8 ? DOC_INKS[v & 0xFFFF] || "000000" : vwWordHex(v);
      return hex === "auto" ? "000000" : hex;
    },
    blip: function (n) { return doc.drawings.pictures[n - 1]; },
    text: function (node, props) { return docShapeText(doc, part, props); }
  });
}

/* The words in a shape, which are a story of their own */
function docShapeText(doc, part, props) {
  var n = (props[0x80] ? props[0x80].v >>> 16 : 0) - 1, header = part.header, plc = header ? doc.headerBoxes : doc.boxes, words = "";
  if (n >= 0 && n + 1 < plc.cps.length && doc.deep < 4) {
    doc.deep++;
    var base = doc.ccp.text + doc.ccp.ftn + doc.ccp.hdd + doc.ccp.mcr + doc.ccp.atn + doc.ccp.edn + (header ? doc.ccp.txbx : 0);
    words = vwWordClosed(docStory(doc, part, base + plc.cps[n], base + plc.cps[n + 1] - 1, { anchors: {}, base: base }));
    doc.deep--;
  }
  return words;
}

/* The drawing anchored at a character */
function docFloating(doc, part, spa) {
  var one = doc.drawings.shapes[spa.id], f = spa.flags;
  return one ? vwWordFloating(part, one.node, { x: spa.x, y: spa.y, w: spa.w, h: spa.h, acrossFrom: f >> 1 & 3, downFrom: f >> 3 & 3, wrap: f >> 5 & 15, side: f >> 9 & 15, behind: !!(f & 0x4000), order: one.order }, ++doc.drawn) : "";
}

/*
 * A picture in the text: at [fc] in the Data stream is a header with the size the picture is to be
 * drawn at, and after it the shape that shows it, with the picture itself.
 */
function docInline(doc, part, fc) {
  var b = doc.data;
  if (!b || fc + 0x44 > b.length) return "";
  var end = Math.min(b.length, fc + docU32(b, fc)), at = fc + docU16(b, fc + 4), kind = docU16(b, fc + 6);
  if (kind === 0x66) at += 1 + b[at];   // a file name, for a linked picture
  if (kind !== 0x64 && kind !== 0x66) return "";
  var w = docU16(b, fc + 0x1C) * docU16(b, fc + 0x20) / 1000 * 635, h = docU16(b, fc + 0x1E) * docU16(b, fc + 0x22) / 1000 * 635;
  var nodes = vwArtRead(b.subarray(at, end)), shape = nodes.filter(function (n) { return n.t === 0xF004; })[0], picture = null;
  nodes.forEach(function (n) {
    if (!picture && n.t !== 0xF004) picture = vwArtPictures({ kids: [{ t: 0xF001, kids: [n] }] }, doc.main)[0];
  });
  var props = shape ? vwArtProps(shape) : {};
  if (!picture) {
    if (!shape) return "";
    var made = vwWordShape(part.writer.shape(shape, { x: 0, y: 0, w: w, h: h }));
    return made ? vwWordDrawing(made, { w: w, h: h }, ++doc.drawn) : "";
  }
  var cut = [0x102, 0x100, 0x103, 0x101].map(function (id) { return props[id] ? (props[id].v | 0) / 65536 : 0; });
  return vwWordDrawing(vwWordPicture(part.picture("data" + fc, picture), w, h, cut, part.writer.says(props, 0x1FF, 8, false) ? part.writer.line(props, false) : ""), { w: w, h: h }, ++doc.drawn);
}

/* ------------------------------------------------------------------------------------
 * The text
 * ---------------------------------------------------------------------------------- */

/* The sprms a piece adds to everything in it, from the Clx, when it has any. */
function docPiecePrm(doc, piece) {
  return piece.prm & 1 ? doc.prcs[piece.prm >> 1] || null : null;
}

/* The paragraph from [cp] to [end], its mark the last character: { cp, end, props, style, row } */
function docParagraph(doc, cp, end) {
  var piece = docPieceAt(doc, end - 1), runs = docRuns(doc, doc.papBin, piece, "pap"), papx = runs[docRunFrom(runs, end - 1)], props = {}, row = [], held = [];
  if (papx && papx.cp > end - 1) papx = null;
  var style = papx && papx.len >= 2 ? docU16(doc.main, papx.at) : 0;
  function take(code, at, len, b) {
    // A paragraph whose sprms outgrow the page, a table row's usually, keeps them in the Data
    // stream and leaves a pointer to them here: sprmPHugePapx, which MS-DOC numbers 0x6646 and
    // Word 97's own documentation 0x6645. One found in the Data stream is not followed, since a
    // damaged file's could point at itself. sprmPTableProps points so at what later Words say of
    // a row, over what is here for those before them
    if ((code === 0x6646 || code === 0x6645 || code === 0x646B) && doc.data && b !== doc.data) {
      var fc = docU32(b, at);
      if (fc + 2 > doc.data.length) return;
      docSprms(doc.data, fc + 2, Math.min(doc.data.length, fc + 2 + docU16(doc.data, fc)), code !== 0x646B ? take : function (c, a, l, d) {
        if (/^(22074|29706|54803|54831|54834|54835)$/.test(c)) held.push([c, a, l, d]);
      });
      return;
    }
    // What comes before this is how the paragraph was before a change that is tracked. Where it is in a table stays
    if (code === 0x2664) {
      if (b[at]) for (var k in props) if (!/^\$(depth|inTable|rowEnd|innerRowEnd|cellEnd)$/.test(k)) delete props[k];
      return;
    }
    if (code === 0x4600) { style = docU16(b, at); return; }
    if ((code >> 10 & 7) === 5) row.push([code, at, len, b]);
    else docParagraphSprm(doc, props, code, at, len, b);
  }
  if (papx && papx.len > 2) docSprms(doc.main, papx.at + 2, papx.at + papx.len, take);
  var prc = docPiecePrm(doc, piece);
  if (prc) docSprms(doc.table, prc.at, prc.end, take);
  if (!doc.styles[style]) style = 0;
  var styled = doc.styles[style];
  // In a table's own style, whatever the paragraph's says
  return { cp: cp, end: end, props: docParagraphDone(props, styled && docStyleRtl(doc, style)), style: style, row: row.concat(held), depth: props.$depth || (props.$inTable ? 1 : 0) };
}

function docStyleFrame(doc, n) {
  var style = doc.styles[n];
  if (!style || style.framed) return null;
  if (style.frame === undefined) {
    style.framed = true;
    style.frame = Object.assign({}, style.base === null ? null : docStyleFrame(doc, style.base), docParagraphProps(doc, style.paras).framePr);
    if (!Object.keys(style.frame).length) style.frame = null;
    style.framed = false;
  }
  return style.frame;
}

function docStyleRtl(doc, n) {
  for (var i = 0; doc.styles[n] && i < 20; i++, n = doc.styles[n].base) {
    if (doc.styles[n].rtl === undefined) doc.styles[n].rtl = docParagraphProps(doc, doc.styles[n].paras).bidi || null;
    if (doc.styles[n].rtl) return doc.styles[n].rtl.val !== 0;
  }
  return false;
}

/*
 * The runs of [cp, end) that are of one look, each { cp, end, props, xml }, xml being its look written
 * out. A page of the file says one look once for all the runs that have it, so it is written once.
 */
function docLooks(doc, cp, end, style) {
  var out = [];
  while (cp < end) {
    var piece = docPieceAt(doc, cp), stop = Math.min(end, piece.end), runs = docRuns(doc, doc.chpBin, piece, "chp"), prc = docPiecePrm(doc, piece);
    if (stop <= cp) break;
    for (var r = docRunFrom(runs, cp); cp < stop; r++) {
      var run = runs[r], bare = !run || run.cp > cp, to = run ? Math.min(stop, bare ? run.cp : run.end) : stop;
      if (bare && run) r--;
      var key = style + ":" + (bare ? 0 : run.at) + ":" + piece.prm, look = doc.looks[key];
      if (!look) {
        var props = {}, base = docStyleToggles(doc, style);
        var one = function (code, at, len, b) {
          // As docParagraph has it for a paragraph's
          if (code === 0x2A90 && b[at]) for (var k in props) if (!/^\$(deleted|added|author|special|data|object|picture|symbol)$/.test(k)) delete props[k];
          docRunSprm(doc, props, base, code, at, len, b);
          if (code === 0x4A30) base = Object.assign({}, base, docStyleToggles(doc, props.$style));
        };
        if (prc) docSprms(doc.table, prc.at, prc.end, one);
        if (!bare && run.len) docSprms(doc.main, run.at, run.at + run.len, one);
        if (props.$lineInk && props.u) props.u.color = props.$lineInk;
        look = doc.looks[key] = { props: props, xml: vwWordHolds("rPr", vwWordProps(props)) };
      }
      out.push({ cp: cp, end: to, props: look.props, xml: look.xml });
      cp = to;
    }
  }
  return out;
}

/* What a form's field holds, as a .docx says it: at [fc] in the Data stream */
function docFormField(doc, fc) {
  var b = doc.data;
  if (!b || fc + 0x50 > b.length) return "";
  var r = new VwBytes(b, fc + docU16(b, fc + 4));
  if (r.u32() !== 0xFFFFFFFF) return "";
  var bits = r.u16(), kind = bits & 3, result = bits >> 2 & 31, most = r.u16(), size = r.u16();
  function text() { var s = r.chars(r.u16(), true); r.skip(2); return s; }
  var name = text(), out = '<w:name w:val="' + vwXmlEscape(name) + '"/><w:enabled/>', start = kind === 0 ? text() : r.u16();
  if (kind === 0) return "<w:ffData>" + out + "<w:textInput>" + (start ? '<w:default w:val="' + vwXmlEscape(start) + '"/>' : "") + (most ? '<w:maxLength w:val="' + most + '"/>' : "") + "</w:textInput></w:ffData>";
  if (kind === 1) {
    return "<w:ffData>" + out + "<w:checkBox>" + (bits & 0x400 ? '<w:size w:val="' + size + '"/>' : "<w:sizeAuto/>") + '<w:default w:val="' + (start ? 1 : 0) + '"/>' + (result < 25 ? '<w:checked w:val="' + result + '"/>' : "") + "</w:checkBox></w:ffData>";
  }
  for (var k = 0; k < 5; k++) text();
  var list = "";
  if (r.u16() === 0xFFFF) {
    var n = r.u16();
    r.skip(2);
    for (k = 0; k < n && k < 100; k++) list += '<w:listEntry w:val="' + vwXmlEscape(r.chars(r.u16(), true)) + '"/>';
  }
  return "<w:ffData>" + out + "<w:ddList>" + (result < 25 ? '<w:result w:val="' + result + '"/>' : "") + '<w:default w:val="' + start + '"/>' + list + "</w:ddList></w:ffData>";
}

/* Where the field that begins at [cp] has its middle and its end, before [end]; null for one that goes on past it */
function docFieldEnds(text, cp, end) {
  for (var deep = 0, middle = -1, i = cp + 1; i < end; i++) {
    var ch = text.charCodeAt(i);
    if (ch === 0x13) deep++;
    else if (ch === 0x14 && !deep) middle = i;
    else if (ch === 0x15 && !deep--) return { middle: middle, end: i };
  }
  return null;
}

/* The runs of a paragraph, its mark left out. [story] is { anchors, base }: the shapes in it, and the character they count from. */
function docRunsXml(doc, part, para, story) {
  var text = doc.text, out = "", last = para.end, ends = {}, skip = -1;
  var mark = text.charCodeAt(last - 1);
  if (mark === 13 || mark === 7 || mark === 12 && doc.sectionAt[last - 1] !== undefined) last--;
  docLooks(doc, para.cp, last, para.style).forEach(function (run) {
    var props = run.props, buffer = "", inner = "", tag = props.$deleted ? "delText" : "t";
    function flush() {
      if (buffer) inner += vwWordText(buffer, doc.inCode ? "instrText" : tag);
      buffer = "";
    }
    function close() {
      flush();
      if (inner) {
        inner = "<w:r>" + run.xml + inner + "</w:r>";
        if (props.$deleted || props.$added) {
          var how = props.$deleted ? "del" : "ins";
          inner = "<w:" + how + ' w:id="' + ++doc.changes + '" w:author="' + vwXmlEscape(doc.authors[props.$author] || "Author") + '">' + inner + "</w:" + how + ">";
        }
        out += inner;
      }
      inner = "";
    }
    for (var cp = Math.max(run.cp, skip); cp < run.end; cp++) {
      var ch = text.charCodeAt(cp), note = doc.noteAt[cp], named = doc.bookmarks[cp];
      if (named) { close(); out += named; }
      if (ends[cp]) { close(); out += "</w:hyperlink>"; ends[cp] = false; continue; }
      if (note && !(ch === 2 && props.$special)) {
        // One marked by hand is called by the mark's own characters, which are text
        flush();
        inner += "<w:" + note.kind + 'Reference w:customMarkFollows="1" w:id="' + note.id + '"/>';
      }
      if (ch >= 32 && !(props.$special && ch === 40 && props.$symbol)) { buffer += text.charAt(cp); continue; }
      if (ch === 0x13) {
        var field = docFieldEnds(text, cp, last), link = field && field.middle > 0 && /^\s*HYPERLINK\s+(?:"([^"]*)"|([^\s\\"]\S*))?/i.exec(text.slice(cp + 1, field.middle));
        if (link && !doc.inCode) {
          // A link that ends where it began is one in a .docx, and not a field
          var whole = text.slice(cp + 1, field.middle), place = /\\l\s+"([^"]*)"/.exec(whole), target = (link[1] || link[2] || "").replace(/\\\\/g, "\\");
          close();
          out += "<w:hyperlink" + (target ? ' r:id="' + part.rel("hyperlink", target, true) + '"' : "") + (place ? ' w:anchor="' + vwXmlEscape(place[1]) + '"' : "") + ">";
          ends[field.end] = true;
          skip = cp = field.middle;
          if (skip >= run.end) { skip++; break; }
          continue;
        }
        close();
        // What a form's field holds is with a character within it
        var form = "", code = field ? text.slice(cp + 1, field.middle > 0 ? field.middle : field.end) : "";
        if (/^\s*FORM(TEXT|CHECKBOX|DROPDOWN)/.test(code) && code.indexOf("\u0001") >= 0) {
          var at = cp + 1 + code.indexOf("\u0001"), held = docLooks(doc, at, at + 1, para.style)[0];
          if (held && held.props.$picture !== undefined) form = docFormField(doc, held.props.$picture);
        }
        out += "<w:r>" + run.xml + (form ? '<w:fldChar w:fldCharType="begin">' + form + "</w:fldChar>" : '<w:fldChar w:fldCharType="begin"/>') + "</w:r>";
        doc.fields.push(doc.inCode);
        doc.inCode = true;
        continue;
      }
      if (ch === 0x14 || ch === 0x15) {
        close();
        out += "<w:r>" + run.xml + '<w:fldChar w:fldCharType="' + (ch === 0x14 ? "separate" : "end") + '"/></w:r>';
        if (ch === 0x14) doc.inCode = doc.fields.length > 1 && doc.fields[doc.fields.length - 1];
        else doc.inCode = !!doc.fields.pop();
        continue;
      }
      if (doc.inCode) continue;
      flush();
      if (ch === 9) inner += "<w:tab/>";
      else if (ch === 11) inner += "<w:br/>";
      else if (ch === 12) inner += '<w:br w:type="page"/>';
      else if (ch === 14) inner += '<w:br w:type="column"/>';
      else if (ch === 30) inner += "<w:noBreakHyphen/>";
      else if (ch === 31) inner += "<w:softHyphen/>";
      else if (props.$special) {
        if (ch === 40) inner += '<w:sym w:font="' + vwXmlEscape(props.$symbol.font) + '" w:char="' + props.$symbol.char.toString(16).toUpperCase() + '"/>';
        else if (ch === 1 && props.$picture !== undefined && !props.$data) inner += docInline(doc, part, props.$picture);
        else if (ch === 8 && story.anchors[cp - story.base]) inner += docFloating(doc, part, story.anchors[cp - story.base]);
        else if (ch === 2) inner += note ? "<w:" + note.kind + 'Reference w:id="' + note.id + '"/>' : story.note ? "<w:" + story.note + "Ref/>" : "";
      }
    }
    close();
  });
  return out + (doc.bookmarks[last] && last === para.end - 1 ? doc.bookmarks[last] : "");
}

function docParagraphXml(doc, part, para, story) {
  // A place its style sets it in is said of the paragraph too, for the page to see which are set as one
  var props = para.props, held = docStyleFrame(doc, para.style);
  if (held || props.framePr) props.framePr = Object.assign({}, held, props.framePr);
  var mark = docLooks(doc, para.end - 1, para.end, para.style)[0], section = doc.sectionAt[para.end - 1];
  var inner = '<w:pStyle w:val="' + vwXmlEscape((doc.styles[para.style] || { id: "Normal" }).id) + '"/>' + vwWordProps(props);
  if (mark) {
    var more = mark.props.$deleted ? "<w:del/>" : mark.props.$added ? "<w:ins/>" : "", look = mark.xml.slice(7, -8);
    inner += vwWordHolds("rPr", more + look);
  }
  if (section !== undefined && section < doc.sections.n - 1 && para.end <= doc.ccp.text) inner += docSection(doc, section);
  inner = "<w:p><w:pPr>" + inner + "</w:pPr>";
  return inner + docRunsXml(doc, part, para, story) + "</w:p>" + (para.over ? inner.replace(/<w:sectPr>[^]*<\/w:sectPr>/, "") + "</w:p>" : "");
}

/* A story, which is a range of the text with its own paragraphs and tables: the body, a header, a note, the words in a shape */
function docStory(doc, part, from, to, story) {
  var text = doc.text, paras = [], cp = from, fields = doc.fields, code = doc.inCode;
  to = Math.min(to, text.length);
  doc.fields = [];
  doc.inCode = false;
  while (cp < to) {
    var end = cp;
    while (end < to) {
      var ch = text.charCodeAt(end++);
      if (ch === 13 || ch === 7 || ch === 12 && doc.sectionAt[end - 1] !== undefined) break;
    }
    paras.push(docParagraph(doc, cp, end));
    cp = end;
    // What follows a page's end in a paragraph is, for a Word this old, a line of the next even where it is nothing
    var last = paras[paras.length - 1], at = end - 2;
    if (at >= last.cp && text.charCodeAt(at) === 12 && !last.depth && text.charCodeAt(end - 1) === 13) last.over = true;
  }
  var out = docBlocks(doc, part, paras, 0, paras.length, 0, story);
  doc.fields = fields;
  doc.inCode = code;
  return out;
}

/* The paragraphs from [i] to [end] that are in [depth] tables, those deeper as tables */
function docBlocks(doc, part, paras, i, end, depth, story) {
  var out = [];
  while (i < end) {
    if (paras[i].depth <= depth) { out.push(docParagraphXml(doc, part, paras[i++], story)); continue; }
    var to = i;
    while (to < end && paras[to].depth > depth) to++;
    out.push(docTable(doc, part, paras, i, to, depth + 1, story));
    i = to;
  }
  return out.join("");
}

function docTable(doc, part, paras, i, end, depth, story) {
  var rows = [], cells = [], from = i, tables = "", placed = null;
  function done() {
    if (!rows.length) return;
    var first = rows[0].is, props = Object.assign({}, first.table), style = doc.styles[first.style];
    props = Object.assign({ tblStyle: style && style.kind === 3 ? { val: style.id } : null }, props, { tblLayout: { type: first.fits ? "autofit" : "fixed" } });
    if (first.look !== null) props.tblLook = { val: (0x10000 + first.look).toString(16).slice(1).toUpperCase() };
    tables += vwWordTable(rows, props, props.tblCellMar.kids.left.w);
    rows = [];
  }
  function cellTo(to) {
    cells.push(vwWordClosed(docBlocks(doc, part, paras, from, to, depth, story)));
    from = to;
  }
  for (; i < end; i++) {
    var p = paras[i];
    if (p.depth !== depth) continue;
    if (depth === 1 ? p.props.$rowEnd : p.props.$innerRowEnd) {
      if (from < i) cellTo(i);
      from = i + 1;
      var is = docRowProps(p.row), spot = JSON.stringify([is.table.tblpPr, is.style]);
      if (!cells.length) continue;
      // A row set elsewhere on the page is another table's
      if (placed !== null && placed !== spot) done();
      placed = spot;
      while (is.edges.length <= cells.length) is.edges.push((is.edges[is.edges.length - 1] || 0) + 1440);
      rows.push({ is: is, edges: is.edges, props: is.row, cells: cells.map(function (xml, k) { return { xml: xml, props: is.cells[k] ? is.cells[k].props : {}, free: is.fits && is.cells[k] && is.cells[k].wide === 1, across: is.cells[k] && is.cells[k].across }; }) });
      cells = [];
    } else if (depth === 1 ? doc.text.charCodeAt(p.end - 1) === 7 : p.props.$cellEnd) cellTo(i + 1);
  }
  done();
  // One cut short, by damage, still has its words
  if (from < end) tables += docBlocks(doc, part, paras.slice(from, end).map(function (p) { return Object.assign({}, p, { depth: 0 }); }), 0, end - from, 0, story);
  return cells.length ? tables + cells.join("") : tables;
}

/* ------------------------------------------------------------------------------------
 * Sections
 * ---------------------------------------------------------------------------------- */

var DOC_PAGE_PARTS = [["header", "even"], ["header", "default"], ["footer", "even"], ["footer", "default"], ["header", "first"], ["footer", "first"]];

/*
 * A section's properties, with its headers and footers, which are written out here. The header story
 * holds six a section, after six the whole document shares, and one with nothing in it, not even a
 * paragraph, is the section before's, as one a .docx leaves out is.
 */
function docSection(doc, n) {
  var b = doc.main, at = docU32(doc.table, doc.sections.at + n * 12 + 2), out = { pgSz: { w: 12240, h: 15840 }, pgMar: { top: 1440, right: 1800, bottom: 1440, left: 1800, header: 720, footer: 720, gutter: 0 }, type: { val: "nextPage" } };
  var cols = { num: 1, space: 720, equalWidth: null, sep: null }, widths = [], spaces = [], refs = "", number = {}, lines = {}, notes = {}, ends = {}, borders = {}, how = 0;
  if (at !== 0xFFFFFFFF && at + 2 <= b.length) docSprms(b, at + 2, Math.min(b.length, at + 2 + docU16(b, at)), function (code, p, len) {
    var v = docU16(b, p);
    switch (code) {
      case 0x3009: out.type = { val: ["continuous", "nextColumn", "nextPage", "evenPage", "oddPage"][b[p]] || "nextPage" }; break;
      case 0x300A: out.titlePg = b[p] ? {} : null; break;
      case 0xB01F: out.pgSz.w = v; break;
      case 0xB020: out.pgSz.h = v; break;
      case 0x301D: out.pgSz.orient = b[p] === 2 ? "landscape" : null; break;
      case 0xB021: out.pgMar.left = v; break;
      case 0xB022: out.pgMar.right = v; break;
      case 0x9023: out.pgMar.top = docI16(b, p); break;
      case 0x9024: out.pgMar.bottom = docI16(b, p); break;
      case 0xB017: out.pgMar.header = v; break;
      case 0xB018: out.pgMar.footer = v; break;
      case 0xB025: out.pgMar.gutter = v; break;
      case 0x500B: cols.num = v + 1; break;
      case 0x900C: cols.space = v; break;
      case 0x3005: cols.equalWidth = b[p] ? null : 0; break;
      case 0x3019: cols.sep = b[p] ? 1 : null; break;
      case 0xF203: widths[b[p]] = docU16(b, p + 1); break;
      case 0xF204: spaces[b[p]] = docU16(b, p + 1); break;
      case 0x301A: out.vAlign = { val: ["top", "center", "both", "bottom"][b[p]] || "top" }; break;
      case 0x3228: out.bidi = b[p] ? {} : null; break;
      case 0x322A: out.rtlGutter = b[p] ? {} : null; break;
      case 0x300E: number.fmt = vwWordNumber(b[p]); break;
      case 0x3011: number.$again = b[p]; break;
      case 0x501C: number.$start = v; break;
      case 0x7044: number.$start = docU32(b, p); break;
      case 0x5015: if (v) lines.countBy = v; break;
      case 0x3013: lines.restart = ["newPage", "newSection", "continuous"][b[p]] || null; break;
      case 0x9016: if (v) lines.distance = v; break;
      case 0x501B: if (v) lines.start = v; break;
      case 0x702B: case 0x702C: case 0x702D: case 0x702E: borders[DOC_SIDES[code - 0x702B]] = docBorder80(b, p); break;
      case 0xD234: case 0xD235: case 0xD236: case 0xD237: if (len >= 8) borders[DOC_SIDES[code - 0xD234]] = docBorder97(b, p); break;
      case 0x522F: how = v; break;
      case 0x5032: if (v) vwWordPut(out, "docGrid", { type: { 1: "linesAndChars", 2: "lines", 3: "snapToChars" }[v] }); break;
      case 0x9031: vwWordPut(out, "docGrid", { linePitch: v }); break;
      case 0x5033: if (v) out.textDirection = { val: { 1: "tbRl", 3: "btLr", 4: "lrTbV", 5: "tbRlV" }[v] || "tbRl" }; break;
      case 0x303B: notes.pos = { val: ["sectEnd", "pageBottom", "beneathText"][b[p]] || "pageBottom" }; break;
      case 0x5040: notes.numFmt = { val: vwWordNumber(v) }; break;
      case 0x503F: notes.numStart = { val: v }; break;
      case 0x303C: notes.numRestart = { val: ["continuous", "eachSect", "eachPage"][b[p]] || "continuous" }; break;
      case 0x5042: ends.numFmt = { val: vwWordNumber(v) }; break;
      case 0x5041: ends.numStart = { val: v }; break;
      case 0x303E: ends.numRestart = { val: ["continuous", "eachSect"][b[p]] || "continuous" }; break;
    }
  });
  if (number.$again) number.start = number.$start || 0;
  delete number.$again;
  delete number.$start;
  if (Object.keys(number).length) out.pgNumType = number;
  if (lines.countBy) out.lnNumType = lines;
  if (vwWordProps(notes)) out.footnotePr = { kids: notes };
  if (vwWordProps(ends)) out.endnotePr = { kids: ends };
  var sides = Object.keys(borders).filter(function (s) { return borders[s].sz; });
  if (sides.length) {
    var drawn = {};
    ["top", "left", "bottom", "right"].forEach(function (s) { if (sides.indexOf(s) >= 0) drawn[s] = borders[s]; });
    out.pgBorders = '<w:pgBorders w:display="' + (["allPages", "firstPage", "notFirstPage"][how & 7] || "allPages") + '" w:zOrder="' + (how >> 3 & 3 ? "back" : "front") + '" w:offsetFrom="' + (how >> 5 & 7 ? "page" : "text") + '">' + vwWordProps(drawn) + "</w:pgBorders>";
  }
  out.cols = "<w:cols" + vwWordProps({ x: cols }).slice(4, -2) + (cols.equalWidth === 0 && widths.length ? ">" + widths.map(function (w, i) { return '<w:col w:w="' + w + '" w:space="' + (spaces[i] || 0) + '"/>'; }).join("") + "</w:cols>" : "/>");
  var base = doc.ccp.text + doc.ccp.ftn;
  DOC_PAGE_PARTS.forEach(function (which, k) {
    var i = 6 + n * 6 + k, from = doc.headers.cps[i], to = doc.headers.cps[i + 1];
    if (!(to - from > 1)) return;
    // Each ends with a paragraph mark that is not its own
    var part = docPartFor(doc, which[0] + ++doc.pageParts + ".xml", which[0], true);
    part.write("<w:" + (which[0] === "header" ? "hdr" : "ftr") + VW_WORD_SPACES + ">" + vwWordClosed(docStory(doc, part, base + from, base + to - 1, { anchors: doc.drawings.headers, base: base })) + "</w:" + (which[0] === "header" ? "hdr" : "ftr") + ">");
    refs += "<w:" + which[0] + 'Reference w:type="' + which[1] + '" r:id="' + doc.body.rel(which[0], part.name) + '"/>';
  });
  return "<w:sectPr>" + refs + vwWordProps(out) + "</w:sectPr>";
}

function docPartFor(doc, name, type, header) {
  var part = doc.parts.part(name, type);
  part.header = header;
  part.writer = docWriterFor(doc, part);
  return part;
}

/* ------------------------------------------------------------------------------------
 * Opening the file
 * ---------------------------------------------------------------------------------- */

/* The strings of a table of them, whose count and what follows each are said ahead of them */
function docStrings(doc, entry) {
  var b = doc.table, out = [];
  if (!entry || entry.lcb < 6 || entry.fc + entry.lcb > b.length || docU16(b, entry.fc) !== 0xFFFF) return out;
  var r = new VwBytes(b.subarray(0, entry.fc + entry.lcb), entry.fc + 2), n = r.u16(), more = r.u16();
  while (n-- > 0 && r.left() > 1) { out.push(r.chars(r.u16(), true)); r.skip(more); }
  return out;
}

/* The notes of a kind, as the part that holds them, and in doc.noteAt which character calls which */
function docNotes(doc, kind, refs, texts, base) {
  var ref = docPlc(doc, refs, 2), plc = docPlc(doc, texts, 0), i;
  if (!ref.n) return null;
  for (i = 0; i < ref.n; i++) doc.noteAt[ref.cps[i]] = { kind: kind, id: i + 1 };
  return function () {
    var part = docPartFor(doc, kind + "s.xml", kind + "s"), out = "";
    for (var k = 0; k < ref.n && k + 1 < plc.cps.length; k++) {
      out += "<w:" + kind + ' w:id="' + (k + 1) + '">' + vwWordClosed(docStory(doc, part, base + plc.cps[k], base + plc.cps[k + 1], { anchors: {}, base: base, note: kind })) + "</w:" + kind + ">";
    }
    part.write("<w:" + kind + "s" + VW_WORD_SPACES + ">" + out + "</w:" + kind + "s>");
    doc.body.rel(kind + "s", kind + "s.xml");
  };
}

/* The .doc in [buffer] as the bytes of a .docx */
function vwDocAsDocx(buffer) {
  var doc = docOpen(new Uint8Array(buffer)), parts = doc.parts = new VwWordParts();
  if (doc.old) return docOldAsDocx(doc);
  doc.fontName = function (n) { return doc.fonts[n] ? doc.fonts[n].name : null; };
  doc.language = vwWordLanguage;
  doc.fonts = docFonts(doc);
  doc.styles = docStyles(doc);
  doc.chpBin = docBinTable(doc, doc.at.bteChpx);
  doc.papBin = docBinTable(doc, doc.at.btePapx);
  doc.sections = docPlc(doc, doc.at.sed, 12);
  doc.headers = docPlc(doc, doc.at.hdd, 0);
  doc.boxes = docPlc(doc, doc.at.txbxTxt, 22);
  doc.headerBoxes = docPlc(doc, doc.at.hdrTxbxTxt, 22);
  doc.authors = docStrings(doc, doc.at.rmark);
  doc.drawings = docDrawings(doc);
  doc.looks = {};
  doc.noteAt = {};
  doc.bookmarks = {};
  doc.sectionAt = {};
  doc.deep = doc.drawn = doc.changes = doc.pageParts = 0;
  var i, starts = docPlc(doc, doc.at.bkf, 4), ends = docPlc(doc, doc.at.bkl, 0);
  // Which paragraph mark is a section's end
  for (i = 0; i < doc.sections.n; i++) doc.sectionAt[doc.sections.cps[i + 1] - 1] = i;
  docStrings(doc, doc.at.bkmk).forEach(function (name, k) {
    var from = starts.cps[k], to = k < starts.n ? ends.cps[docU16(doc.table, starts.at + k * 4)] : undefined;
    if (to === undefined || from >= doc.ccp.text) return;
    doc.bookmarks[from] = (doc.bookmarks[from] || "") + '<w:bookmarkStart w:id="' + k + '" w:name="' + vwXmlEscape(name) + '"/>';
    doc.bookmarks[to] = (doc.bookmarks[to] || "") + '<w:bookmarkEnd w:id="' + k + '"/>';
  });

  return docModernShapes(doc).then(function () {
    var body = doc.body = docPartFor(doc, "document.xml", ""), c = doc.ccp;
    var notes = [docNotes(doc, "footnote", doc.at.fndRef, doc.at.fndTxt, c.text), docNotes(doc, "endnote", doc.at.endRef, doc.at.endTxt, c.text + c.ftn + c.hdd + c.mcr + c.atn)];
    var words = docStory(doc, body, 0, c.text, { anchors: doc.drawings.main, base: 0 });
    var last = doc.sections.n ? docSection(doc, doc.sections.n - 1) : '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';
    notes.forEach(function (write) { if (write) write(); });
    docWriteRest(doc, { styles: docStylesPart(doc), fontTable: docFontsPart(doc), numbering: docNumberingPart(doc), settings: docSettings(doc) });
    body.write("<w:document" + VW_WORD_SPACES + "><w:body>" + words + last + "</w:body></w:document>");
    parts.types = parts.types.replace("wordprocessingml.+xml", "wordprocessingml.document.main+xml");
    return parts.zip();
  });
}

function docWriteRest(doc, made) {
  Object.keys(made).forEach(function (name) {
    if (!made[name]) return;
    doc.parts.part(name + ".xml", name).write(made[name]);
    doc.body.rel(name, name + ".xml");
  });
}

/* What the document as a whole is set to, from its DOP */
function docSettings(doc) {
  var b = doc.table, at = doc.at.dop && doc.at.dop.lcb >= 0x3A ? doc.at.dop.fc : -1, out = "";
  if (at >= 0) {
    var tab = docU16(b, at + 0x0A), ends = docU16(b, at + 0x36);
    // Word 97 and later say how the notes are numbered further on, in full
    var later = doc.at.dop.lcb >= 0x1F0, notes = [later ? docU16(b, at + 0x1EC) : ends >> 2 & 15, later ? docU16(b, at + 0x1EE) : ends >> 6 & 15];
    if (b[at + 5] & 0x10) out += "<w:autoHyphenation/>";
    if (b[at] & 1) out += "<w:evenAndOddHeaders/>";
    if (tab) out += '<w:defaultTabStop w:val="' + tab + '"/>';
    out += '<w:footnotePr><w:numFmt w:val="' + vwWordNumber(notes[0]) + '"/></w:footnotePr><w:endnotePr><w:pos w:val="' + (ends & 3 ? "docEnd" : "sectEnd") + '"/><w:numFmt w:val="' + vwWordNumber(notes[1]) + '"/></w:endnotePr>';
  }
  return "<w:settings" + VW_WORD_SPACES + ">" + out + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="11"/></w:compat></w:settings>';
}

/*
 * A Word 6 or Word 95 file: its text with its paragraphs, and what its fields show, and nothing else.
 * Those files format their text with a different, one-byte set of codes, and one met every few years
 * is better served by its words than by a second reader.
 */
function docOldAsDocx(doc) {
  var text = doc.text.slice(0, doc.ccp.text), out = "", line = "", fields = [], body = doc.body = doc.parts.part("document.xml", "");
  for (var i = 0; i <= text.length; i++) {
    var ch = i < text.length ? text.charCodeAt(i) : 13;
    if (ch === 13 || ch === 12 || ch === 7) {
      if (i < text.length || line) out += "<w:p>" + (line ? "<w:r>" + line + "</w:r>" : "") + (ch === 12 && i < text.length - 1 ? '<w:r><w:br w:type="page"/></w:r>' : "") + "</w:p>";
      line = "";
    } else if (ch === 0x13) fields.push(true);
    else if (ch === 0x14) fields[fields.length - 1] = false;
    else if (ch === 0x15) fields.pop();
    else if (fields.indexOf(true) < 0) {
      if (ch === 11) line += "<w:br/>";
      else if (ch === 9) line += "<w:tab/>";
      else if (ch >= 32) {
        var from = i;
        while (i + 1 < text.length && text.charCodeAt(i + 1) >= 32) i++;
        line += vwWordText(text.slice(from, i + 1), "t");
      }
    }
  }
  docWriteRest(doc, { styles: "<w:styles" + VW_WORD_SPACES + '><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>' });
  body.write("<w:document" + VW_WORD_SPACES + "><w:body>" + out + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>');
  doc.parts.types = doc.parts.types.replace("wordprocessingml.+xml", "wordprocessingml.document.main+xml");
  return doc.parts.zip();
}
