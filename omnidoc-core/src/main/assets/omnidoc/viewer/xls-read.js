"use strict";

/*
 * What an .xls says beyond its cells, in the records MS-XLS describes: formulas, the exact colours,
 * gradients and theme Excel 2007 and later add for themselves, conditional formats, tables, pivot
 * tables and the formats within a cell's text. xlsx-styles.js reads the rest, and asks for these;
 * each comes out as the .xlsx reader there has it, so that one page draws both.
 */

/* Excel's functions by number, each with how many arguments it takes where that never varies. A number starts a new run. */
var VW_XLS_FUNCTIONS = ("COUNT IF ISNA:1 ISERROR:1 SUM AVERAGE MIN MAX ROW COLUMN NA:0 NPV STDEV DOLLAR FIXED SIN:1 COS:1 TAN:1 ATAN:1 " +
  "PI:0 SQRT:1 EXP:1 LN:1 LOG10:1 ABS:1 INT:1 SIGN:1 ROUND:2 LOOKUP INDEX REPT:2 MID:3 LEN:1 VALUE:1 TRUE:0 FALSE:0 " +
  "AND OR NOT:1 MOD:2 DCOUNT:3 DSUM:3 DAVERAGE:3 DMIN:3 DMAX:3 DSTDEV:3 VAR DVAR:3 TEXT:2 LINEST TREND LOGEST " +
  "GROWTH 56.PV FV NPER PMT RATE MIRR:3 IRR RAND:0 MATCH DATE:3 TIME:3 DAY:1 MONTH:1 YEAR:1 WEEKDAY HOUR:1 MINUTE:1 " +
  "SECOND:1 NOW:0 AREAS:1 ROWS:1 COLUMNS:1 OFFSET 82.SEARCH TRANSPOSE:1 86.TYPE:1 92.SERIESSUM:4 97.ATAN2:2 ASIN:1 " +
  "ACOS:1 CHOOSE HLOOKUP VLOOKUP 105.ISREF:1 109.LOG 111.CHAR:1 LOWER:1 UPPER:1 PROPER:1 LEFT RIGHT EXACT:2 TRIM:1 " +
  "REPLACE:4 SUBSTITUTE CODE:1 124.FIND CELL ISERR:1 ISTEXT:1 ISNUMBER:1 ISBLANK:1 T:1 N:1 140.DATEVALUE:1 " +
  "TIMEVALUE:1 SLN:3 SYD:4 DDB 148.INDIRECT 162.CLEAN:1 MDETERM:1 MINVERSE:1 MMULT:2 167.IPMT PPMT COUNTA " +
  "183.PRODUCT FACT:1 189.DPRODUCT:3 ISNONTEXT:1 193.STDEVP VARP DSTDEVP:3 DVARP:3 TRUNC ISLOGICAL:1 DCOUNTA:3 " +
  "204.USDOLLAR FINDB SEARCHB REPLACEB:4 LEFTB RIGHTB MIDB:3 LENB:1 ROUNDUP:2 ROUNDDOWN:2 ASC:1 DBCS:1 RANK " +
  "219.ADDRESS DAYS360 TODAY:0 VDB 227.MEDIAN SUMPRODUCT SINH:1 COSH:1 TANH:1 ASINH:1 ACOSH:1 ATANH:1 DGET:3 " +
  "244.INFO:1 247.DB 252.FREQUENCY:2 261.ERROR.TYPE:1 269.AVEDEV BETADIST GAMMALN:1 BETAINV BINOMDIST:4 CHIDIST:2 " +
  "CHIINV:2 COMBIN:2 CONFIDENCE:3 CRITBINOM:3 EVEN:1 EXPONDIST:3 FDIST:3 FINV:3 FISHER:1 FISHERINV:1 FLOOR:2 " +
  "GAMMADIST:4 GAMMAINV:3 CEILING:2 HYPGEOMDIST:4 LOGNORMDIST:3 LOGINV:3 NEGBINOMDIST:3 NORMDIST:4 NORMSDIST:1 " +
  "NORMINV:3 NORMSINV:1 STANDARDIZE:3 ODD:1 PERMUT:2 POISSON:3 TDIST:3 WEIBULL:4 SUMXMY2:2 SUMX2MY2:2 SUMX2PY2:2 " +
  "CHITEST:2 CORREL:2 COVAR:2 FORECAST:3 FTEST:2 INTERCEPT:2 PEARSON:2 RSQ:2 STEYX:2 SLOPE:2 TTEST:4 PROB DEVSQ " +
  "GEOMEAN HARMEAN SUMSQ KURT SKEW ZTEST LARGE:2 SMALL:2 QUARTILE:2 PERCENTILE:2 PERCENTRANK MODE TRIMMEAN:2 TINV:2 " +
  "336.CONCATENATE POWER:2 342.RADIANS:1 DEGREES:1 SUBTOTAL SUMIF COUNTIF:2 COUNTBLANK:1 350.ISPMT:4 DATEDIF:3 " +
  "DATESTRING:1 NUMBERSTRING:2 ROMAN 358.GETPIVOTDATA:2 HYPERLINK PHONETIC:1 AVERAGEA MAXA MINA STDEVPA VARPA " +
  "STDEVA VARA BAHTTEXT:1 THAIDAYOFWEEK:1 THAIDIGIT:1 THAIMONTHOFYEAR:1 THAINUMSOUND:1 THAINUMSTRING:1 " +
  "THAISTRINGLENGTH:1 ISTHAIDIGIT:1 ROUNDBAHTDOWN:1 ROUNDBAHTUP:1 THAIYEAR:1 RTD 480.IFERROR:2 COUNTIFS SUMIFS AVERAGEIF AVERAGEIFS").trim();
var vwXlsFunctionList = null;

function vwXlsFunction(n) {
  if (!vwXlsFunctionList) {
    var at = -1;
    vwXlsFunctionList = {};
    VW_XLS_FUNCTIONS.split(" ").forEach(function (one) {
      var m = /^(?:(\d+)\.)?([^:]+)(?::(\d+))?$/.exec(one);
      at = m[1] ? +m[1] : at + 1;
      vwXlsFunctionList[at] = { name: m[2], count: m[3] === undefined ? null : +m[3] };
    });
  }
  return vwXlsFunctionList[n];
}

/* ---------------------------------------------------------------------------------------------
 * Formulas
 * --------------------------------------------------------------------------------------------- */

var VW_XLS_OPS = { 3: "+", 4: "-", 5: "*", 6: "/", 7: "^", 8: "&", 9: "<", 10: "<=", 11: "=", 12: ">=", 13: ">", 14: "<>", 15: " ", 16: ",", 17: ":" };
var VW_XLS_BINDS = { 3: 3, 4: 3, 5: 4, 6: 4, 7: 5, 8: 2, 9: 1, 10: 1, 11: 1, 12: 1, 13: 1, 14: 1, 15: 8, 16: 0, 17: 9 };
var VW_XLS_ERRORS = { 0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A" };

/*
 * A formula's tokens [b], as Excel writes the formula, or null for one with something in it this does
 * not know. [at] is the cell its relative references are counted from, and [book] names its sheets. [wide]
 * says it is an .xlsb's, whose rows and columns run further.
 */
function vwXlsFormula(b, at, book, extra, wide) {
  var r = new VwBytes(b), stack = [], more = extra ? new VwBytes(extra) : null;
  function push(text, binds) { stack.push([text, binds === undefined ? 10 : binds]); }
  function pop() {
    if (!stack.length) throw new Error("formula");
    return stack.pop();
  }
  function cell(row, col, near) {
    var rowFree = col & 0x8000, colFree = col & 0x4000, c = col & 0x3FFF;
    if (near) {
      if (rowFree) row = (row + at.r) & (wide ? 0xFFFFF : 0xFFFF);
      if (colFree) c = wide ? (c + at.c) & 0x3FFF : ((c & 0xFF) + at.c) & 0xFF;
    }
    return (colFree ? "" : "$") + XLSX.utils.encode_col(c) + (rowFree ? "" : "$") + (row + 1);
  }
  function line() { return wide ? r.u32() : r.u16(); }
  function area(near) {
    var r0 = line(), r1 = line(), c0 = r.u16(), c1 = r.u16();
    return cell(r0, c0, near) + ":" + cell(r1, c1, near);
  }
  function call(name, n) {
    var args = [];
    while (n-- > 0) args.unshift(pop()[0]);
    push(name + "(" + args.join(",") + ")");
  }
  try {
    while (r.left() > 0) {
      var op = r.u8(), kind = op > 0x5F ? op - 0x40 : op > 0x3F ? op - 0x20 : op, a, c, n;
      if (VW_XLS_OPS[kind]) {
        c = pop();
        a = pop();
        n = VW_XLS_BINDS[kind];
        push((a[1] < n ? "(" + a[0] + ")" : a[0]) + VW_XLS_OPS[kind] + (c[1] <= n && n < 8 ? "(" + c[0] + ")" : c[0]), n);
      } else if (kind === 0x12 || kind === 0x13) {
        a = pop();
        push((kind === 0x12 ? "+" : "-") + (a[1] < 6 ? "(" + a[0] + ")" : a[0]), 6);
      } else if (kind === 0x14) {
        a = pop();
        push((a[1] < 7 ? "(" + a[0] + ")" : a[0]) + "%", 7);
      } else if (kind === 0x15) push("(" + pop()[0] + ")");
      else if (kind === 0x16) push("");
      else if (kind === 0x17) push('"' + (wide ? r.chars(r.u16(), true) : r.text(1)).replace(/"/g, '""') + '"');
      else if (kind === 0x19) {
        a = r.u8();
        n = r.u16();
        if (a & 4) r.skip(2 * (n + 1));
        else if (a & 0x10) call("SUM", 1);
      } else if (kind === 0x1C) push(VW_XLS_ERRORS[r.u8()] || "#N/A");
      else if (kind === 0x1D) push(r.u8() ? "TRUE" : "FALSE");
      else if (kind === 0x1E) push(String(r.u16()));
      else if (kind === 0x1F) push(String(r.f64()));
      else if (kind === 0x20) {
        if (!more) return null;
        r.skip(7);
        var across = more.u8() + 1, down = more.u16() + 1, rows = [];
        for (var y = 0; y < down; y++) {
          rows.push([]);
          for (var x = 0; x < across; x++) {
            a = more.u8();
            if (a === 1) rows[y].push(String(more.f64()));
            else if (a === 2) rows[y].push('"' + more.marked().replace(/"/g, '""') + '"');
            else {
              n = more.u8();
              more.skip(7);
              rows[y].push(a === 4 ? (n ? "TRUE" : "FALSE") : a === 16 ? VW_XLS_ERRORS[n] || "#N/A" : '""');
            }
          }
        }
        push("{" + rows.map(function (row) { return row.join(","); }).join(";") + "}");
      } else if (kind === 0x21) {
        a = vwXlsFunction(r.u16());
        if (!a || a.count === null) return null;
        call(a.name, a.count);
      } else if (kind === 0x22) {
        n = r.u8() & 0x7F;
        a = r.u16() & 0x7FFF;
        if (a === 255) {
          // A newer function goes by its name, before its arguments
          c = stack.splice(stack.length - n, 1)[0];
          if (!c) return null;
          call(c[0].replace(/^(_xlfn\.|_xlws\.)+/, ""), n - 1);
        } else {
          a = vwXlsFunction(a);
          if (!a) return null;
          call(a.name, n);
        }
      } else if (kind === 0x23) {
        a = book.names[r.u32() - 1];
        if (!a) return null;
        push(a);
      } else if (kind === 0x24) { n = line(); push(cell(n, r.u16())); }
      else if (kind === 0x25) push(area());
      else if (kind === 0x26 || kind === 0x27 || kind === 0x28) r.skip(6);
      else if (kind === 0x29) r.skip(2);
      else if (kind === 0x2A || kind === 0x2B) { r.skip((kind === 0x2A ? 4 : 8) * (wide ? 1.5 : 1)); push("#REF!"); }
      else if (kind === 0x2C) { n = line(); push(cell(n, r.u16(), true)); }
      else if (kind === 0x2D) push(area(true));
      else if (kind === 0x39) {
        r.u16();
        n = r.u32();
        a = book.outside && book.outside[n - 1];
        if (!a) return null;
        push(a);
      } else if (kind === 0x3A || kind === 0x3B) {
        a = book.sheetOf(r.u16());
        if (kind === 0x3A) n = line();
        c = kind === 0x3A ? cell(n, r.u16()) : area();
        if (!a) return null;
        push(a + "!" + c);
      } else if (kind === 0x3C || kind === 0x3D) { r.skip(kind === 0x3C ? wide ? 8 : 6 : wide ? 14 : 10); push("#REF!"); }
      else return null;
    }
    return stack.length === 1 ? stack[0][0] : null;
  } catch (e) {
    return null;
  }
}

/* The names a formula goes by: [listed] the sheets as BOUNDSHEET has them, and the records of links and defined names */
function vwXlsNames(listed, supbooks, externs, names) {
  return {
    names: names,
    outside: names.outside,
    sheetOf: function (i) {
      var x = externs[i];
      if (!x || !supbooks[x[0]] || x[1] < 0 || !listed[x[1]]) return null;
      function said(n) { return listed[n].replace(/'/g, "''"); }
      var name = said(x[1]) + (x[2] !== x[1] && listed[x[2]] ? ":" + said(x[2]) : "");
      return /^[A-Za-z_\u0080-\uffff][\w.\u0080-\uffff]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : "'" + name + "'";
    }
  };
}

/* ---------------------------------------------------------------------------------------------
 * Colours and formats as Excel 2007 and later write them
 * --------------------------------------------------------------------------------------------- */

/* The Office 2007 theme's colours, in a cell's order, which a workbook that says only "the default" means */
var VW_XLS_THEME = ["FFFFFF", "000000", "EEECE1", "1F497D", "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646", "0000FF", "800080"];

/* That theme as a part, for the drawings to go by, with the fills and lines its styles number */
function vwXlsPlainTheme() {
  var names = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"], fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  function shaded(a, b) { return '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr">' + a + '</a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr">' + b + '</a:schemeClr></a:gs></a:gsLst><a:lin ang="16200000" scaled="1"/></a:gradFill>'; }
  var fills = fill + shaded('<a:tint val="50000"/><a:satMod val="300000"/>', '<a:tint val="15000"/><a:satMod val="350000"/>') + shaded('<a:shade val="51000"/><a:satMod val="130000"/>', '<a:shade val="94000"/><a:satMod val="135000"/>');
  return '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:clrScheme name="Office">' + [1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11].map(function (i) {
    return "<a:" + names[i] + '><a:srgbClr val="' + VW_XLS_THEME[i] + '"/></a:' + names[i] + ">";
  }).join("") + '</a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Cambria"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>' + fills +
    "</a:fillStyleLst><a:lnStyleLst>" + [9525, 25400, 38100].map(function (w) { return '<a:ln w="' + w + '">' + fill + '<a:prstDash val="solid"/></a:ln>'; }).join("") +
    "</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>" + fills + "</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>";
}

/* A colour of kind 0 automatic, 1 by number, 2 a value or 3 a theme's, with its tint: a value, null for automatic, undefined for none */
function vwXlsColour(kind, value, tint, book) {
  var hex = kind === 1 ? book.colour(value, null) : kind === 3 ? book.theme[value] || null :
    kind === 2 ? vwXlHex([value & 255, value >>> 8 & 255, value >>> 16 & 255]) : kind === 0 ? null : undefined;
  return hex && tint ? vwTint(hex, tint) : hex;
}

/* What a list of [n] extensions says of a format: { front, back, stops, turn, box, top, bottom, left, right, diagonal, ink } */
function vwXlsExtras(r, n, book) {
  var out = {}, names = { 4: "front", 5: "back", 7: "top", 8: "bottom", 9: "left", 10: "right", 11: "diagonal", 13: "ink" };
  while (n-- > 0 && r.left() >= 4) {
    var type = r.u16(), size = r.u16(), end = r.at + size - 4, kind, tint;
    if (names[type]) {
      kind = r.u16();
      tint = r.i16();
      out[names[type]] = vwXlsColour(kind, r.u32(), tint / 32767, book);
    } else if (type === 6) {
      var box = r.u32();
      out.turn = r.f64();
      out.box = box ? [r.f64(), r.f64(), r.f64(), r.f64()] : null;
      if (!box) r.skip(32);
      out.stops = [];
      for (var k = r.u32(); k > 0 && r.at + 22 <= end; k--) {
        kind = r.u16();
        var value = r.u32(), place = r.f64();
        out.stops.push([vwXlsColour(kind, value, r.f64(), book) || "FFFFFF", place]);
      }
    } else if (type === 15) out.indent = r.u16();
    r.at = end;
  }
  return out;
}

/* A gradient as vwXlFill gives one: its paint, and the mean of its colours */
function vwXlsGradient(extra) {
  var stops = extra.stops;
  return {
    fill: vwXlHex([0, 1, 2].map(function (i) { return stops.reduce(function (sum, s) { return sum + vwRgb(s[0])[i]; }, 0) / stops.length; })),
    paint: ["g", extra.box ? Math.round(extra.box[0] * 100) + "% " + Math.round(extra.box[2] * 100) + "%" : extra.turn || 0]
      .concat(stops.map(function (s) { return s[0] + "@" + s[1]; })).join("|")
  };
}

/* The check Excel puts on a run of records, so that it can tell whether a program that did not know what it added has changed them */
function vwXlsCheck(sum, bytes) {
  if (!vwXlsCheck.table) {
    vwXlsCheck.table = [];
    for (var i = 0; i < 256; i++) {
      var v = i << 24;
      for (var k = 0; k < 8; k++) v = v & 0x80000000 ? v << 1 ^ 0xAF : v << 1;
      vwXlsCheck.table.push(v & 0xFFFF);
    }
  }
  for (var j = 0; j < bytes.length; j++) sum = sum << 8 ^ vwXlsCheck.table[sum >>> 24 ^ bytes[j]];
  return sum | 0;
}

/* The theme an .xls keeps as a zip in its records: { colours, xml }, or null */
function vwXlsTheme(bytes) {
  try {
    var zip = XLSX.CFB.read(bytes, { type: "array" }), at = zip.FullPaths.findIndex(function (p) { return /theme\/theme\d*\.xml$/.test(p); });
    if (at < 0) return null;
    var xml = zip.FileIndex[at].content;
    return { colours: vwXlTheme(vwXmlText(xml)), xml: xml };
  } catch (e) {
    return null;
  }
}

/*
 * A format that sets only some things, as a rule gives one: the fields of a look it sets. [r] stands
 * at the start of it, and is left at its end.
 */
function vwXlsDxf(r, book) {
  var not = r.u32(), more = r.u16(), out = {}, k;
  if (not & 0x2000000) {
    if (more & 1) r.skip(r.u16() - 2);
    else r.skip(2);
  }
  if (not & 0x4000000) {
    var f = new VwBytes(r.b, r.at + 64), height = f.i32(), style = f.u32(), bold = f.u16();
    f.u16();
    var under = f.u8();
    f.skip(3);
    var icv = f.i32();
    f.skip(4);
    var kept = f.u32();
    f.skip(4);
    var noUnder = f.u32(), noBold = f.u32();
    if (icv >= 0) out.ink = book.colour(icv, null) || "000000";
    if (!noBold && bold !== 0xFFFF) out.b = bold >= 700;
    if (!(kept & 2) && style !== 0xFFFFFFFF) out.i = !!(style & 2);
    if (!(kept & 0x80) && style !== 0xFFFFFFFF) out.s = !!(style & 0x80);
    if (!noUnder && under !== 0xFF) out.u = under === 2 || under === 0x22 ? 2 : under ? 1 : 0;
    if (height > 0) out.pt = height / 20;
    r.skip(118);
  }
  if (not & 0x8000000) r.skip(8);
  if (not & 0x10000000) {
    var lines = r.u32(), rest = r.u32();
    var side = function (no, kind, colour) { return not & no ? null : vwBorderLine(VW_XLS_LINES[kind & 15], colour === 64 ? null : book.colour(colour, null)); };
    var b = { l: side(0x400, lines, lines >> 16 & 0x7F), r: side(0x800, lines >> 4, lines >> 23 & 0x7F),
      t: side(0x1000, lines >> 8, rest & 0x7F), b: side(0x2000, lines >> 12, rest >> 7 & 0x7F) };
    if (b.l || b.r || b.t || b.b) out.borders = b;
  }
  if (not & 0x20000000) {
    var kind = r.u16() >> 10, inks = r.u16(), front = not & 0x20000 ? null : book.colour(inks & 0x7F, null), back = not & 0x40000 ? null : book.colour(inks >> 7 & 0x7F, null);
    if (not & 0x10000 || kind === 1) {
      // As in an .xlsx, a rule's plain fill is in what is the colour behind elsewhere
      if (back || front) out.fill = back || front;
    } else if (VW_XL_PATTERN[VW_XLS_PATTERNS[kind]]) out.fill = vwBlend(back || "FFFFFF", front || "000000", VW_XL_PATTERN[VW_XLS_PATTERNS[kind]]);
  }
  if (not & 0x40000000) r.skip(2);
  return out;
}

/* The same as Excel 2007 and later write it, with its length before it and its exact colours after */
function vwXlsDxf12(r, book) {
  var size = r.u32(), end = r.at + size;
  if (!size) {
    r.skip(2);
    return null;
  }
  var out = vwXlsDxf(r, book);
  if (r.at + 8 <= end) {
    r.skip(6);
    vwXlsSetExtras(out, vwXlsExtras(r, r.u16(), book));
  }
  r.at = end;
  return out;
}

function vwXlsSetExtras(out, extra) {
  if (extra.stops && extra.stops.length) out.fill = vwXlsGradient(extra).fill;
  else if (extra.back) out.fill = extra.back;
  else if (extra.front) out.fill = extra.front;
  if (extra.ink) out.ink = extra.ink;
  [["left", "l"], ["right", "r"], ["top", "t"], ["bottom", "b"]].forEach(function (s) {
    if (extra[s[0]] && out.borders && out.borders[s[1]]) out.borders[s[1]].c = extra[s[0]];
  });
}

/* ---------------------------------------------------------------------------------------------
 * Conditional formats
 * --------------------------------------------------------------------------------------------- */

var VW_XLS_COMPARES = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
var VW_XLS_THRESHOLDS = { 1: "num", 2: "min", 3: "max", 4: "percent", 5: "percentile", 7: "formula" };
var VW_XLS_ICONS = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2",
  "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "3Stars", "3Triangles", "5Boxes"];
var VW_XLS_PERIODS = { 15: "today", 16: "tomorrow", 17: "yesterday", 18: "last7Days", 19: "lastMonth", 20: "nextMonth", 21: "thisWeek", 22: "nextWeek", 23: "lastWeek", 24: "thisMonth" };
var VW_XLS_TEXTS = ["containsText", "notContainsText", "beginsWith", "endsWith"];

/* The conditional formats of a sheet: takes each record in turn, and gives the rules once all are in */
function VwXlsRules(book) {
  this.book = book;
  this.rules = [];
  this.groups = {};
  this.group = null;
}

VwXlsRules.prototype.heads = function (r) {
  r.u16();
  var id = r.u16() >> 1, ranges = [];
  r.skip(8);
  for (var n = r.u16(); n > 0 && r.left() >= 8; n--) {
    var top = r.u16(), bottom = r.u16(), left = r.u16();
    ranges.push({ s: { r: top, c: left }, e: { r: bottom, c: r.u16() } });
  }
  this.group = { ranges: ranges, rules: [] };
  if (ranges.length) this.groups[id] = this.group;
};

/* One rule as xlsx-styles.js has it: see vwXlsxRules */
VwXlsRules.prototype.rule = function (kind, compare) {
  var g = this.group, rule = {
    ranges: g.ranges, type: kind === 1 ? "cellIs" : "expression", priority: 1e6 + this.rules.length, operator: VW_XLS_COMPARES[compare] || "", stop: false, look: null,
    rank: 10, percent: false, bottom: false, above: true, equal: false, deviations: 0, text: "", formulas: []
  };
  g.rules.push(rule);
  this.rules.push(rule);
  return rule;
};

VwXlsRules.prototype.formula = function (r, size) {
  var bytes = r.b.subarray(r.at, r.at + size);
  r.skip(size);
  return size ? vwXlsFormula(bytes, this.group.ranges[0].s, this.book) : null;
};

/* What the rule's template adds, which says more than the formula kept for older Excels */
VwXlsRules.prototype.template = function (rule, kind, r) {
  var a = r.u16(), b = r.u16();
  if (kind === 5) {
    // iParam lies after a byte of flags
    rule.type = "top10";
    rule.bottom = !(a & 1);
    rule.percent = !!(a & 2);
    rule.rank = (a >> 8 | (b & 255) << 8) || 10;
  } else if (kind === 7) rule.type = "uniqueValues";
  else if (kind === 27) rule.type = "duplicateValues";
  else if (kind === 25 || kind === 26 || kind === 29 || kind === 30) {
    rule.type = "aboveAverage";
    rule.above = kind === 25 || kind === 29;
    rule.equal = kind > 28;
    rule.deviations = a;
  }
};

VwXlsRules.prototype.threshold = function (r) {
  var type = r.u8(), size = r.u16(), f = size ? this.formula(r, size) : null;
  return { type: VW_XLS_THRESHOLDS[type] || "num", val: f !== null ? f : size || type === 2 || type === 3 ? "" : String(r.f64()), over: false };
};

VwXlsRules.prototype.colour = function (r) {
  var kind = r.u32(), value = r.u32();
  return vwXlsColour(kind, value, r.f64(), this.book) || "000000";
};

VwXlsRules.prototype.take = function (type, d) {
  var r = new VwBytes(d), self = this, rule, kind, compare, n1, n2, f, k, n, flags;
  if (type === 0x01B0) this.heads(r);
  else if (type === 0x0879) this.heads(r.skip(12));
  else if (type === 0x01B1 || type === 0x087A) {
    if (type === 0x087A) r.skip(12);
    if (!this.group || !this.group.ranges.length) return;
    kind = r.u8();
    compare = r.u8();
    n1 = r.u16();
    n2 = r.u16();
    rule = this.rule(kind, compare);
    rule.look = type === 0x087A ? vwXlsDxf12(r, this.book) : vwXlsDxf(r, this.book);
    [n1, n2].forEach(function (size) { f = self.formula(r, size); if (f !== null) rule.formulas.push(f); });
    if (type === 0x01B1) return;
    r.skip(r.u16());
    rule.stop = !!(r.u8() & 2);
    rule.priority = r.u16();
    var template = r.u16(), size = r.u8(), then = r.at + size;
    this.template(rule, template, r);
    r.at = then;
    if (kind === 3) {
      r.skip(3);
      n = r.u8();
      k = r.u8();
      r.skip(1);
      rule.type = "colorScale";
      rule.cfvos = [];
      rule.colours = [];
      while (n-- > 0) { rule.cfvos.push(this.threshold(r)); r.skip(8); }
      while (k-- > 0) { r.skip(8); rule.colours.push(this.colour(r)); }
    } else if (kind === 4) {
      r.skip(3);
      flags = r.u8();
      rule.type = "dataBar";
      rule.lengths = [r.u8(), r.u8()];
      rule.colours = [this.colour(r)];
      rule.cfvos = [this.threshold(r), this.threshold(r)];
      rule.alone = !!(flags & 2);
      rule.bar = { solid: false, edge: null, below: null, belowEdge: null, axis: "none", axisInk: null, left: !!(flags & 1) };
    } else if (kind === 6) {
      r.skip(3);
      n = r.u8();
      k = r.u8();
      flags = r.u8();
      rule.type = "iconSet";
      rule.cfvos = [];
      while (n-- > 0) {
        f = this.threshold(r);
        f.over = !r.u8();
        r.skip(4);
        rule.cfvos.push(f);
      }
      rule.icons = { set: VW_XLS_ICONS[k] || "3TrafficLights1", back: !!(flags & 4), own: null };
      rule.alone = !!(flags & 1);
    }
  } else if (type === 0x087B) {
    // What there is to add to a rule already given: its place among them, and its exact colours
    r.skip(12);
    if (r.u32()) return;
    var group = this.groups[r.u16()];
    rule = group && group.rules[r.u16()];
    if (!rule) return;
    r.u8();
    kind = r.u8();
    rule.priority = r.u16();
    rule.stop = !!(r.u8() & 2);
    if (r.u8()) rule.look = Object.assign(rule.look || {}, vwXlsDxf12(r, this.book));
    r.u8();
    this.group = group;
    this.template(rule, kind, r);
  }
};

VwXlsRules.prototype.done = function () {
  return this.rules.sort(function (x, y) { return x.priority - y.priority; });
};

/* ---------------------------------------------------------------------------------------------
 * Tables and pivot tables
 * --------------------------------------------------------------------------------------------- */

var VW_XLS_PARTS = ["wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn", "firstRowStripe", "secondRowStripe", "firstColumnStripe",
  "secondColumnStripe", "firstHeaderCell", "lastHeaderCell", "firstTotalCell", "lastTotalCell", "firstSubtotalColumn", "secondSubtotalColumn",
  "thirdSubtotalColumn", "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "blankRow", "firstColumnSubheading", "secondColumnSubheading",
  "thirdColumnSubheading", "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading", "pageFieldLabels", "pageFieldValues"];

/* One of the formats the workbook's own table styles are made of, as vwTableElement gives an element */
function vwXlsPart(d, book) {
  var r = new VwBytes(d, 16), n = r.u16(), out = {}, lines = { 6: "linet", 7: "lineb", 8: "linel", 9: "liner", 11: "linev", 12: "lineh" }, front = null, back = null, kind = 1;
  function colour() {
    var flags = r.u8(), icv = r.u8(), tint = r.i16(), value = r.u32(), type = flags >> 1;
    return vwXlsColour(type, type === 2 ? value : icv, tint / 32767, book);
  }
  while (n-- > 0 && r.left() >= 4) {
    var type = r.u16(), end = r.at + r.u16() - 2;
    if (type === 0) kind = r.u8();
    else if (type === 1) front = colour();
    else if (type === 2) back = colour();
    else if (type === 4) { r.u16(); r.f64(); back = back || colour(); }
    else if (type === 5) out.ink = colour();
    else if (lines[type]) {
      var hex = colour(), line = vwBorderLine(VW_XLS_LINES[r.u16()], hex);
      if (line) out[lines[type]] = line;
    } else if (type === 0x19) { if (r.u16() >= 700) out.b = true; }
    else if (type === 0x1C) { if (r.u8()) out.i = true; }
    r.at = end;
  }
  if (back || front) out.fill = kind === 1 || !VW_XL_PATTERN[VW_XLS_PATTERNS[kind]] ? back || front : vwBlend(back || "FFFFFF", front || "000000", VW_XL_PATTERN[VW_XLS_PATTERNS[kind]]);
  if (!out.ink) delete out.ink;
  return out;
}

/* A sheet's tables: takes each record in turn. [styles] are the workbook's own, by name */
function VwXlsTables(book, styles, sheet) {
  this.book = book;
  this.styles = styles;
  this.sheet = sheet;
  this.byId = {};
  this.list = [];
  this.pivot = null;
  this.pivots = [];
}

VwXlsTables.prototype.take = function (type, d) {
  var r = new VwBytes(d), p = this.pivot, k;
  if (type === 0x0872 || type === 0x0878) {
    r.skip(12);
    if (r.u16() !== 5) return;
    r.skip(5);
    var n = r.u16();
    r.skip(6);
    if (!n) return;
    var top = r.u16(), bottom = r.u16(), left = r.u16(), right = r.u16();
    r.skip(8 * (n - 1) + 4);
    var id = r.u32(), header = r.u32();
    this.byId[id] = { part: "table" + this.sheet + "." + id, range: { s: { r: top, c: left }, e: { r: bottom, c: right } }, header: header, totals: r.u32(), made: {} };
  } else if (type === 0x0877) {
    r.skip(12);
    var what = r.u16(), table = this.byId[r.u32()];
    if (what !== 1 || !table) return;
    var flags = r.u16(), name = r.marked();
    table.elements = this.styles[name] || vwBuiltinTable(name, this.book.theme);
    table.firstColumn = !!(flags & 1);
    table.lastColumn = !!(flags & 2);
    table.rowStripes = !!(flags & 4);
    table.columnStripes = !!(flags & 8);
    if (table.elements && this.list.indexOf(table) < 0) this.list.push(table);
  } else if (type === 0x00B0) {
    var g = { s: { r: r.u16(), c: 0 }, e: { r: r.u16(), c: 0 } };
    g.s.c = r.u16();
    g.e.c = r.u16();
    r.u16();
    var body = r.u16(), data = r.u16();
    r.skip(10);
    this.pivot = p = {
      part: "pivot" + this.sheet + "." + this.pivots.length, range: g, made: {}, pivot: true, header: body - g.s.r, names: data - g.s.c,
      across: [r.u16(), r.u16()], rows: null, columns: null, fields: [], places: null, outline: []
    };
    this.pivots.push(p);
  } else if (!p) return;
  else if (type === 0x00B1) p.fields.push({ outline: true });
  else if (type === 0x0100 && p.fields.length) p.fields[p.fields.length - 1].outline = !!(r.u32() & 0x200000);
  else if (type === 0x00B4 && !p.places && p.across[0]) {
    p.places = [];
    for (k = 0; k < p.across[0]; k++) p.places.push(r.i16());
  } else if (type === 0x00B5) {
    // The rows' items first, and then the columns'
    var items = [], size = p.rows ? p.across[1] : p.across[0];
    while (r.left() >= 8 + size * 2 && items.length < 70000) {
      var from = r.u16(), kind = r.u16() & 0x7FFF, deep = r.u16();
      r.skip(2 + size * 2);
      items.push({ kind: kind === 0 ? "data" : kind === 13 ? "grand" : kind === 14 ? "blank" : "sub", from: from, level: Math.max(from, deep - 1) });
    }
    if (p.rows) p.columns = items; else p.rows = items;
  } else if (type === 0x0864) {
    r.skip(4);
    if (r.u8() !== 0 || r.u8() !== 0x1E) return;
    r.skip(6);
    var how = r.u16(), style = r.chars(r.u16(), true);
    p.elements = this.styles[style] || vwBuiltinTable(style, this.book.theme);
    p.lastColumn = !!(how & 2);
    p.rowStripes = !!(how & 4);
    p.columnStripes = !!(how & 8);
    p.firstColumn = !!(how & 16);
    p.headings = !!(how & 32);
  }
};

/* Its tables as formulas name them */
VwXlsTables.prototype.areas = function () { return []; };

VwXlsTables.prototype.done = function () {
  return this.list.concat(this.pivots.filter(function (p) {
    p.rows = p.rows || [];
    p.columns = p.columns || [];
    p.outline = (p.places || []).map(function (f) { return !p.fields[f] || p.fields[f].outline; });
    return !!p.elements;
  }));
};

/* ---------------------------------------------------------------------------------------------
 * Text of more than one look
 * --------------------------------------------------------------------------------------------- */

/*
 * The strings of the workbook's list that change font on the way, by number, each a list of
 * [text, font]; [parts] is its record and those it goes on in. A string may break off at the end of
 * one, and then says again, at the start of the next, how wide its letters are.
 */
function vwXlsRuns(parts) {
  var out = {}, k = 0, at = 8, b = parts[0];
  if (!b || b.length < 8) return out;
  var count = new VwBytes(b, 4).u32();
  function here() {
    while (at >= b.length && k + 1 < parts.length) { at -= b.length; b = parts[++k]; }
    return at < b.length;
  }
  function u8() { here(); return b[at++]; }
  function u16() { var low = u8(); return low | u8() << 8; }
  for (var i = 0; i < count && here(); i++) {
    var n = u16(), flags = u8(), runs = flags & 8 ? u16() : 0, extra = flags & 4 ? u16() + u16() * 0x10000 : 0, wide = flags & 1, text = "";
    while (n > 0) {
      if (at >= b.length) {
        if (k + 1 >= parts.length) return out;
        b = parts[++k];
        wide = b[0] & 1;
        at = 1;
      }
      var some = Math.min(n, Math.floor((b.length - at) / (wide ? 2 : 1)));
      if (some <= 0) return out;
      if (runs) for (var q = 0; q < some; q++) text += String.fromCharCode(wide ? b[at + q * 2] | b[at + q * 2 + 1] << 8 : b[at + q]);
      at += some * (wide ? 2 : 1);
      n -= some;
    }
    if (runs) {
      var list = [], from = 0, font = null;
      for (var j = 0; j < runs; j++) {
        var place = u16(), next = u16();
        if (place > from) list.push([text.slice(from, place), font]);
        from = Math.max(from, place);
        font = next;
      }
      if (from < text.length) list.push([text.slice(from), font]);
      out[i] = list;
    }
    at += extra;
  }
  return out;
}

/* Such a string as an .xlsx has one, its fonts by [fontOf], for the page to draw as it does those */
function vwXlsRich(list, fontOf, colour) {
  return list.map(function (run) {
    var f = run[1] === null ? null : fontOf(run[1]), ink = f && f.ink !== null ? colour(f.ink, null) : null;
    return "<r>" + (f ? "<rPr>" + (f.b ? "<b/>" : "") + (f.i ? "<i/>" : "") + (f.s ? "<strike/>" : "") + (f.u ? '<u val="' + (f.u === 2 ? "double" : "single") + '"/>' : "") +
      (f.va ? '<vertAlign val="' + f.va + '"/>' : "") + '<sz val="' + f.pt + '"/>' + (ink ? '<color rgb="FF' + ink + '"/>' : "") + '<rFont val="' + vwXmlEscape(f.name) + '"/></rPr>' : "") +
      '<t xml:space="preserve">' + vwXmlEscape(run[0]) + "</t></r>";
  }).join("");
}
