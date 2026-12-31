/*
 * A workbook, drawn as Excel draws one: a sheet at a time, on its grid, under its column letters
 * and beside its row numbers, its columns as wide and its rows as tall as the file makes them,
 * its frozen rows and columns kept on screen, with the sheets' tabs at the foot of the screen.
 * A tap on a cell shows all of it in a bar above the tabs, a long text, a formula or a note
 * included, which a narrow column cuts off on the grid. Pinches and double taps zoom the sheet
 * here rather than in the WebView: see the zoom below.
 */

/* As far past its last cell as a sheet is drawn for a chart or a picture that lies there */
var ART_REACH_ROWS = 2000;
var ART_REACH_COLS = 200;

/* The number of the part of a sheet that is its shapes, for a search, and how many shapes in all one reads */
var ART_PART = -2;
var ART_MOST_READ = 500;

/* The extensions of workbooks. A file sent as a sheet with any other, or with none, is a CSV if it is text. */
var WORKBOOK_EXT = /^(xls[xmb]?|xlt[xm]?|ods)$/;

/* A web page or an XML workbook, which some programs save as .csv and SheetJS reads as the table in it */
var MARKUP = /^\s*<(\?xml|!doctype|html|head|meta|body|table)\b/i;

/*
 * SheetJS reads text as Latin-1 unless it starts with a UTF-8 byte order mark, so a file that is
 * valid UTF-8 goes in decoded (issue #37) and anything else goes in as bytes, but for a CSV: see
 * csvText. dense keeps each row's cells in an array, faster past 10,000 rows; bookFiles keeps the
 * parts xlsx-styles.js reads the looks from; cellNF keeps each number's format, for its halves;
 * nodim ignores the size a file declares, which a crafted one can make the largest Excel allows,
 * and measures the cells there are. [guessed] is the code page the app took the file for, or null.
 */
function readWorkbook(bytes, guessed) {
  if (isNoise(bytes)) throw new Error("This spreadsheet is damaged.");
  var text = csvText(bytes, guessed);
  if (text !== null) text = withSeparator(text);
  else {
    try {
      text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch (e) {
      // Not UTF-8
    }
  }
  return text === null
    ? XLSX.read(bytes, { type: "array", cellDates: true, cellNF: true, dense: true, bookFiles: true, nodim: true, dateNF: "m/d/yyyy" })
    : XLSX.read(text, { type: "string", cellDates: true, dense: true, nodim: true });
}

/*
 * Whether [bytes] are neither text nor a workbook, which SheetJS would show as cells of signs. Text
 * has next to none of the signs that move a printer's head, and the binary files SheetJS knows
 * by no name of their own begin with one of a few bytes.
 */
function isNoise(bytes) {
  if (bytes[0] < 0x20 || /^(PK|\xD0\xCF|\xFF\xFE|\xFE\xFF|[\x83\x8B\x8C\x30\x31\x32\xF5\xFB])/.test(String.fromCharCode(bytes[0], bytes[1]))) return false;
  var most = Math.min(bytes.length, 1024), odd = 0;
  for (var i = 0; i < most; i++) if (bytes[i] < 9 || bytes[i] > 13 && bytes[i] < 32 && bytes[i] !== 26 && bytes[i] !== 27) odd++;
  return odd > most / 20;
}

/*
 * A CSV's text, or null for a file that is not one, a workbook named .csv among them: those have a
 * zero byte near their start, which text has only in UTF-16, and UTF-16 says so with its mark.
 * Text that is not UTF-8 is in the code page the app guessed, as in the text viewer, or in Windows'
 * Western one where it had none to give.
 */
function csvText(bytes, guessed) {
  if (WORKBOOK_EXT.test(vwExt)) return null;
  var text, marked = vwEncodingOf(bytes, null);
  if (marked === "utf-8") {
    for (var i = 0; i < bytes.length && i < 1024; i++) if (!bytes[i]) return null;
    try {
      text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch (e) {
      text = vwDecoder(guessed || "windows-1252").decode(bytes);
    }
  } else {
    text = vwDecoder(marked).decode(bytes);
  }
  return MARKUP.test(text) ? null : text;
}

/*
 * A CSV's text with its separator named in a first line, as Excel has one, "sep=;". SheetJS counts
 * for itself without one, and takes 1,5;2,5 to be split at its commas. The line also keeps it from
 * taking the text for another format by its first letters, as it does TABLE_NAME for a DIF file.
 */
function withSeparator(text) {
  var own = /^sep=([^\r\n])(\r\n|\r|\n)/i.exec(text.slice(0, 7));
  return "sep=" + (own ? own[1] : separatorOf(text)) + "\n" + (own ? text.slice(own[0].length) : text);
}

/* How much of a CSV its separator is told from */
var SEPARATOR_CHARS = 65536;
var SEPARATOR_LINES = 100;

/*
 * The character a CSV's fields are split at: the one on the most of its first lines, and there the
 * same number of times. A comma, unless another does as well and is a tab, or the commas are all
 * decimal ones.
 */
function separatorOf(text) {
  var sample = text.slice(0, SEPARATOR_CHARS), best = ",", most = 0;
  ["\t", ",", ";", "|"].forEach(function (sep) {
    var lines = 0, counts = {}, n = 0, any = false, start = true, quoted = false, decimal = sep === ",";
    // A quote opens a field only at its start, as SheetJS reads one
    for (var i = 0, opened = false; i <= sample.length && lines < SEPARATOR_LINES; i++) {
      var ch = sample.charAt(i);
      if (start) opened = ch === '"';
      start = false;
      if (ch === '"' && opened) quoted = !quoted;
      else if (quoted && ch) any = true;
      else if (ch === sep && ch) {
        n++;
        start = true;
        if (decimal && !/^\d,\d$/.test(sample.slice(i - 1, i + 2))) decimal = false;
      } else if (ch === "\n" || ch === "\r" || !ch) {
        // The last line may be cut short by the end of the sample, unless the text ends there
        if ((any || n) && (ch || !lines || sample.length === text.length)) {
          lines++;
          if (n) counts[n] = (counts[n] || 0) + 1;
        }
        n = 0;
        any = false;
        start = true;
      } else any = true;
    }
    var having = 0, alike = 0;
    for (var k in counts) {
      having += counts[k];
      alike = Math.max(alike, counts[k]);
    }
    var score = decimal ? 0 : (having + alike) / Math.max(1, lines);
    if (score > most) {
      most = score;
      best = sep;
    }
  });
  return best;
}

/*
 * A large sheet is drawn a piece of about PIECE_CELLS cells at a time, since one table of
 * 100,000 rows took 17 s to appear. Pieces past the first stand as empty blocks of their height
 * until they come within a screen. A piece grows to hold a merged range begun in it, up to
 * PIECE_ROWS_MERGED rows; a taller one goes on in the next piece, its text in its first part.
 */
var PIECE_CELLS = 5000;

/* Rows in a piece, whatever the width of the sheet */
var PIECE_ROWS_MIN = 20;
var PIECE_ROWS_MAX = 500;
var PIECE_ROWS_MERGED = 4 * PIECE_ROWS_MAX;

/* The column letters' row, in px, and the row numbers' column at its narrowest and per digit */
var HEAD_HEIGHT = 20;
var HEAD_WIDTH_MIN = 26;
var HEAD_DIGIT = 8;

/*
 * A CSV, which says nothing of its columns' widths, has them fitted to its text from this many of
 * its first rows, no narrower than Excel's default and no wider than FIT_WIDEST. Excel opens one at
 * its default widths, which cut off any text longer than a short word; fitted, a CSV reads as a
 * table straight away.
 */
var FIT_ROWS = 500;
var FIT_WIDEST = 400;

/* How much of the screen frozen rows or columns may take, past which they scroll like the rest */
var FROZEN_MOST = 0.5;

/*
 * The empty grid drawn past a sheet's last cell to fill the screen, at most this many rows, and no
 * more cells than a piece: a sheet 16,385 columns wide was given 40 empty rows of them, 688,128 cells.
 */
var SPARE_ROWS_MOST = 200;

/*
 * The most a cell holds and the tallest a row grows, as Excel has them: 32,767 characters, and 409
 * points. One of Apache POI's test files holds a million characters in a cell, which took the page
 * seconds to lay out, and Excel would not have opened it.
 */
var CELL_MOST_CHARS = 32767;
var ROW_MOST_PX = 545;

/* How far past a sheet's last cell a merged range draws the sheet */
var MERGE_REACH = 200;

/* The most cells a CSV's widths are fitted from, however wide it is */
var FIT_CELLS = 20000;

/*
 * The zoom, in times Excel's 100%, opening at the phone's text size. The page zooms itself with
 * CSS zoom, because a WebView pinch leaves sticky rows and columns behind as the reader scrolls.
 * While the fingers move, the sheet is scaled as a picture and laid out at the end.
 */
var ZOOM_LEAST = 0.25;
var ZOOM_MOST = 4;

/*
 * How far past its cell a number may run on over empty cells, as a share of the cell. Excel runs none
 * on, but its font is not the phone's, and a number that fitted there by a hair should still show
 * here rather than turn to ###.
 */
var NUMBER_RUN_ON = 0.25;

/* A double tap: twice the sheet's own size about the place tapped, and back, as a PDF's goes */
var DOUBLE_TAP_ZOOM = 2;
var DOUBLE_TAP_MS = 250;
var DOUBLE_TAP_GAP_MS = 300;
var DOUBLE_TAP_SLOP = 40;
var TAP_SLOP = 12;
/*
 * A tap's click comes a few ms after its finger lets go, near where it let go (touch adjustment can
 * move it a little); a click later or further than this had no finger
 */
var CLICK_AFTER_UP_MS = 500;
var CLICK_AFTER_UP_SLOP = 40;

/* A column's letters from its number, 0 being A */
function columnName(c) {
  var s = "";
  for (c += 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + (c - 1) % 26) + s;
  return s;
}

/* [v] as Excel's General format writes it to [places] significant digits: 1234.5, 0.0012, 1.2E+12,
   as a power of ten wherever [power] says */
function generalNumber(v, places, power) {
  if (v === 0) return "0";
  v = vwOffTie(v, places - 1 - vwPowerOf(v));
  var big = power || Math.abs(v) >= 1e11 || Math.abs(v) < 1e-9;
  if (!big) {
    var fixed = Number(v.toPrecision(places));
    var text = String(fixed);
    if (!/e/i.test(text)) return text;
  }
  var e = v.toExponential(Math.max(0, places - 1)).split("e");
  var mantissa = e[0].indexOf(".") >= 0 ? e[0].replace(/0+$/, "").replace(/\.$/, "") : e[0];
  var exp = +e[1];
  return mantissa + "E" + (exp < 0 ? "-" : "+") + (Math.abs(exp) < 10 ? "0" : "") + Math.abs(exp);
}

/*
 * A date's value as Excel's formula bar gives one, from SheetJS's date in UTC: the day, its time
 * where it has one, and a time alone for a value under a day, which Excel counts from 1899.
 */
function dateValue(date) {
  // A number past Excel's last day, 9999-12-31, under a date's format, which SheetJS gives as no date
  if (isNaN(date.getTime())) return "";
  var iso = date.toISOString();
  var day = iso.slice(0, 10), time = iso.slice(11, 19);
  if (day === "1899-12-30" || day === "1899-12-31") return time;
  return time === "00:00:00" ? day : day + " " + time;
}

/* The first index in sorted [list] whose value is at least [v] */
function firstAtLeast(list, v) {
  var lo = 0, hi = list.length;
  while (lo < hi) {
    var mid = (lo + hi) >> 1;
    if (list[mid] < v) lo = mid + 1; else hi = mid;
  }
  return lo;
}

/*
 * The widest a character of text is, in ems, for whether text surely fits its cell without measuring
 * it: wider than nearly any letter or digit, and than a full-width character. A cell is clipped only
 * where its text is measured too wide for it, so text judged to fit by this must fit.
 */
var WIDEST_CHAR = 1.25;

/* The width of text in a font, for whether it spills out of its cell, measured off the page */
var measure = (function () {
  var context = null;
  var font = "";
  return function (text, cssFont) {
    if (!context) context = document.createElement("canvas").getContext("2d");
    if (cssFont !== font) context.font = font = cssFont;
    return context.measureText(text).width;
  };
})();

/*
 * The colour a number format gives a value, as [Red] in "#,##0;[Red](#,##0)", or null. SheetJS
 * writes the number and drops the colour, which is how a sheet shows its losses.
 */
var FORMAT_COLOURS = {
  black: "000000", blue: "0000FF", cyan: "00FFFF", green: "00FF00", magenta: "FF00FF",
  red: "FF0000", white: "FFFFFF", yellow: "FFFF00"
};

/* A number format's sections, split at the semicolons that are not quoted or escaped */
function formatSections(z) {
  var sections = [], part = "", quoted = false;
  for (var i = 0; i < z.length; i++) {
    var ch = z.charAt(i);
    if (ch === '"') quoted = !quoted;
    if (ch === "\\" && !quoted) { part += ch + z.charAt(++i); continue; }
    if (ch === ";" && !quoted) { sections.push(part); part = ""; continue; }
    part += ch;
  }
  sections.push(part);
  return sections;
}

/* Whether the number [v] meets the condition of a format's section, as [<50], or null for a section with none */
function formatHolds(section, v) {
  var m = /\[(<=|>=|<>|<|>|=)(-?\d+(?:\.\d*)?)\]/.exec(section), n = m && +m[2];
  if (!m) return null;
  return m[1] === "<" ? v < n : m[1] === ">" ? v > n : m[1] === "<=" ? v <= n : m[1] === ">=" ? v >= n :
    m[1] === "=" ? v === n : v !== n;
}

/*
 * The section of format [z] that writes the number [v], as SheetJS picks it: positive, negative and
 * nought in turn, unless either of the first two has a condition, and then the first whose own holds,
 * or else the third, or the second where only one has a condition.
 */
function formatSection(z, v) {
  var sections = formatSections(z);
  // A last section with @ in it writes text
  if (sections.length > 1 && sections.length < 4 && sections[sections.length - 1].indexOf("@") >= 0) sections.pop();
  var first = sections[0], second = sections.length > 1 ? sections[1] : first, third = sections.length > 2 ? sections[2] : first;
  var may = z.indexOf("[") >= 0, one = may ? formatHolds(first, v) : null, two = may ? formatHolds(second, v) : null;
  if (one === null && two === null) return v < 0 ? second : v === 0 ? third : first;
  return one ? first : two ? second : one !== null && two !== null ? third : second;
}

function formatColour(z, v) {
  if (typeof z !== "string" || z.indexOf("[") < 0 || typeof v !== "number") return null;
  var m = /\[(black|blue|cyan|green|magenta|red|white|yellow|colou?r\s*(\d+))\]/i.exec(formatSection(z, v));
  if (!m) return null;
  if (m[2]) {
    var n = +m[2];
    return n >= 1 && n <= 56 ? VW_XL_PALETTE[7 + n] : null;
  }
  return FORMAT_COLOURS[m[1].toLowerCase()];
}

/*
 * How many decimals of [v] itself format [z] shows, so two more under a %, and fewer than none
 * where it writes thousands: or null for a format that rounds to no decimal place, as a date's.
 */
function formatDecimals(z, v) {
  var bare = formatSection(z, v).replace(/"[^"]*"|\\.|[_*].|\[[^\]]*\]/g, "");
  var power = /E[+-]/i.test(bare);
  if (/general|[dmyhs@\/]/i.test(bare) || (!power && /e/i.test(bare)) || !/[0#?]/.test(bare)) return null;
  if (power) bare = bare.slice(0, bare.search(/E[+-]/i));
  var point = bare.indexOf(".");
  var decimals = point < 0 ? 0 : bare.slice(point).replace(/[^0#?]/g, "").length;
  if (power) return decimals - vwPowerOf(v);
  var thousands = /,+(?=\.|[^0#?]*$)/.exec(bare);
  return decimals + 2 * (bare.split("%").length - 1) - (thousands ? 3 * thousands[0].length : 0);
}

/*
 * A number's text with its halves rounded as Excel rounds them, away from nought: SheetJS writes
 * 2.675 to two places as 2.67, the double being a hair under it, and -2.5 to none as -2. Only text
 * SheetJS wrote is written again, not what an .ods file holds as LibreOffice wrote it.
 */
function halfRounded(cell, text) {
  if (cell.t !== "n" || typeof cell.v !== "number" || !isFinite(cell.v) || typeof cell.z !== "string") return text;
  var decimals = formatDecimals(cell.z, cell.v);
  if (decimals === null) return text;
  var v = vwOffTie(cell.v, decimals);
  if (v === cell.v) return text;
  try {
    return XLSX.SSF.format(cell.z, cell.v) === text ? XLSX.SSF.format(cell.z, v) : text;
  } catch (e) {
    return text;
  }
}

/* A General number under a ten-thousandth, as Excel has one: written out if nine decimals hold it all */
function tinyNumber(v, places) {
  var plain = v.toFixed(9);
  return +plain === v ? plain.replace(/0+$/, "") : generalNumber(v, places, true);
}

/*
 * The text of a number SheetJS writes otherwise than Excel does, or null for one it writes alike: a
 * date in the reader's own long form, a figure too small or too large to be written out.
 */
function ownText(cell, sheet) {
  if ((cell.t !== "n" && cell.t !== "d") || cell.v === undefined) return null;
  var z = typeof cell.z === "string" ? cell.z : "General", v = cell.v;
  if (/^\[\$-F[48]00\]/i.test(z)) {
    var n = vwRuleValue(cell, sheet);
    return typeof n === "number" && n >= 0 ? XLSX.SSF.format(/^\[\$-F8/i.test(z) ? "dddd, mmmm d, yyyy" : "h:mm:ss AM/PM", n, { date1904: sheet.from1904 }) : null;
  }
  if (typeof v !== "number" || !isFinite(v)) return null;
  // A fraction of nothing, which SheetJS leaves blank
  if (/[#?]\s*\/\s*[#?\d]/.test(z) && typeof cell.w === "string" && cell.w && !cell.w.trim()) return "0" + cell.w;
  if (!v) return null;
  if (z === "General") return Math.abs(v) < 1e-4 ? tinyNumber(v, 6) : null;
  // A number with its digits set apart, as a telephone's 000-00-0000: all its digits, however many, and its minus
  if (/^[0-]*0-+0[0-]*$/.test(z)) {
    var all = String(Math.round(Math.abs(v))), put = "";
    if (/e/.test(all)) return null;
    for (var k = z.length - 1; k >= 0; k--) {
      put = (z.charAt(k) === "0" ? all.slice(-1) || "0" : "-") + put;
      if (z.charAt(k) === "0") all = all.slice(0, -1);
    }
    return (v < 0 ? "-" : "") + all + put;
  }
  if (Math.abs(v) >= 1e21 && /[0#]/.test(z) && !/E[+-]|[%\/@]|,(?![#0?])/i.test(z)) {
    // Fifteen digits, as Excel keeps, and noughts for the rest
    var e = Math.abs(v).toExponential(14).split("e"), digits = e[0].replace(".", "") + "0".repeat(Math.max(0, +e[1] - 14));
    var small = XLSX.SSF.format(z, v < 0 ? -1 : 1);
    return small.replace("1", /,/.test(z) ? digits.replace(/\B(?=(\d{3})+$)/g, ",") : digits);
  }
  return null;
}

/*
 * A number's text in two, where its format has a character repeated to fill the cell, as an
 * accountant's has, whose currency stands at the left of the cell and whose figure at the right:
 * { left, right, fill }; or null for a format with none. [z] is written again with a mark there.
 */
function starred(cell, sheet) {
  var z = cell.z, v = vwRuleValue(cell, sheet), fill = null;
  if (typeof z !== "string" || z.indexOf("*") < 0 || (typeof v !== "number" && typeof v !== "string")) return null;
  var marked = z.replace(/"[^"]*"|\\.|_.|\*(.)/g, function (m, repeated) { return repeated === undefined ? m : '"\uE000' + repeated + '"'; });
  try {
    if (typeof v === "number") {
      var decimals = formatDecimals(z, v);
      if (decimals !== null) v = vwOffTie(v, decimals);
    }
    var text = XLSX.SSF.format(marked, v, { date1904: sheet.from1904 }), at = text.indexOf("\uE000");
    if (at < 0) return null;
    fill = text.charAt(at + 1);
    return { left: text.slice(0, at), right: text.slice(at + 2).replace(/\uE000./g, ""), fill: fill };
  } catch (e) {
    return null;
  }
}

/*
 * One sheet, laid out for drawing once it is first shown or searched.
 *
 * rows and cols are its visible rows and columns in order, the hidden ones left out, as Excel
 * leaves them out. heads are the frozen rows, kept on screen under the column letters, and the
 * rest are cut into pieces. lefts are the frozen columns, which with the row numbers stay at the
 * left while the rest scroll under them, and rights the rest. Each piece is two tables side by
 * side, the left one held with position: sticky: one held block per piece, where a held cell per
 * row cost the page about five times the work on each frame of a fling.
 */
function Sheet(wb, index, styles) {
  this.index = index;
  this.name = wb.SheetNames[index];
  this.ws = wb.Sheets[this.name];
  this.style = styles.sheet(index);
  // SheetJS gives a sheet that is all chart its chart's values as cells
  this.data = this.style.chart ? [] : this.ws["!data"] || [];
  this.looks = styles.looks;
  this.normal = styles.normal;
  this.styles = styles;
  // A CSV, or any format whose cells are what was written: only a workbook's reader sets wb.Workbook
  this.written = !wb.Workbook;
  this.from1904 = !!(wb.Workbook && wb.Workbook.WBProps && wb.Workbook.WBProps.date1904);
  this.laid = false;
}

Sheet.prototype.cell = function (r, c) {
  var row = this.data[r];
  return row ? row[c] : undefined;
};

/* Whether a cell holds nothing, which text from beside it can run over: a formula giving "" holds one */
Sheet.prototype.empty = function (r, c) {
  var cell = this.cell(r, c);
  return !cell || cell.t === "z" || cell.v === undefined || cell.v === null || (cell.v === "" && !cell.f);
};

/* What a cell shows, as text */
Sheet.prototype.text = function (cell) {
  if (!cell || cell.t === "z") return "";
  var text;
  var own = this.written ? null : ownText(cell, this);
  if (own !== null) {
    text = own;
  } else if (cell.w !== undefined) {
    text = halfRounded(cell, String(cell.w));
    // SheetJS writes no date below nought, which a workbook that counts from 1904 has with a minus sign
    if (!text && this.from1904 && cell.v instanceof Date) text = this.belowNought(cell);
  } else {
    try {
      text = String(XLSX.utils.format_cell(cell));
    } catch (e) {
      text = cell.v === undefined || cell.v === null ? "" : String(cell.v);
    }
  }
  return text.length > CELL_MOST_CHARS ? text.slice(0, CELL_MOST_CHARS) : text;
};

/* A date or time below nought in a workbook that counts from 1904, as Excel writes one: -36:00 */
Sheet.prototype.belowNought = function (cell) {
  var v = vwSerial(cell.v, true);
  try {
    return v < 0 ? "-" + XLSX.SSF.format(cell.z, -v, { date1904: true }) : "";
  } catch (e) {
    return "";
  }
};

/*
 * The rows, columns, merges and pieces, worked out once. [room] is the screen in the sheet's own px
 * at the zoom it opens at, which the empty grid past the last cell fills, and which frozen panes
 * may take half of.
 */
Sheet.prototype.lay = function (room) {
  if (this.laid) return;
  this.laid = true;
  var style = this.style, ws = this.ws;
  this.drawn = this.styles.art(this.index);
  var ref = ws["!ref"] && !style.chart ? XLSX.utils.decode_range(ws["!ref"]) : null;
  var lastRow = ref ? ref.e.r : -1, lastCol = ref ? ref.e.c : -1;
  var merges = (ws["!merges"] || []).filter(function (m) {
    return m && m.s && m.e && m.e.r >= m.s.r && m.e.c >= m.s.c && (m.e.r > m.s.r || m.e.c > m.s.c);
  });
  // A merge past the last cell draws the sheet that far, but a merge of a whole column, which would
  // be a million rows, no further than MERGE_REACH past it
  var cellRow = lastRow, cellCol = lastCol;
  merges.forEach(function (m) {
    if (m.e.r > lastRow) lastRow = Math.min(m.e.r, Math.max(cellRow, m.s.r) + MERGE_REACH);
    if (m.e.c > lastCol) lastCol = Math.min(m.e.c, Math.max(cellCol, m.s.c) + MERGE_REACH);
  });
  // So does a chart or a picture beyond the cells, which has the grid run on under it
  this.drawn.forEach(function (item) {
    if (!item.from || style.chart) return;
    var to = item.to || { r: item.from.r + Math.ceil(item.size.h / style.height), c: item.from.c + Math.ceil(item.size.w / style.width) };
    if (to.r > lastRow) lastRow = Math.min(to.r, cellRow + ART_REACH_ROWS);
    if (to.c > lastCol) lastCol = Math.min(to.c, cellCol + ART_REACH_COLS);
  });
  // And the small charts in cells, and cells left blank but filled or bordered, as a form's are
  var self0 = this, mostRow = cellRow + ART_REACH_ROWS, mostCol = cellCol + ART_REACH_COLS;
  style.sparks.forEach(function (group) {
    group.cells.forEach(function (one) {
      lastRow = Math.max(lastRow, Math.min(one.r, mostRow));
      lastCol = Math.max(lastCol, Math.min(one.c, mostCol));
    });
  });
  if (!style.chart) {
    style.cells.forEach(function (row, r) {
      if (!row || r > mostRow) return;
      for (var c = Math.min(row.length - 1, mostCol); c >= 0 && (c > lastCol || r > lastRow); c--) {
        var look = row[c] && self0.looks.list[row[c]];
        if (!look || !(look.fill && look.fill !== "FFFFFF" || look.borders)) continue;
        lastRow = Math.max(lastRow, r);
        lastCol = Math.max(lastCol, c);
        break;
      }
    });
  }

  // Panes frozen while the sheet was scrolled keep all before them out of reach, as in Excel. Too tall
  // or too wide to freeze here, they scroll like the rest, and what is before them with them.
  var frozen = style.frozen;
  function held(from, count, last, most, sizeOf) {
    var sum = 0;
    if (from > last) from = 0;
    for (var k = from; k < from + count && sum <= most; k++) sum += sizeOf(k);
    return sum > most ? { first: 0, end: 0 } : { first: from, end: from + count };
  }
  var heldRows = held(frozen.top, frozen.rows, lastRow, room.height * FROZEN_MOST, function (r) {
    var row = style.rows[r];
    return row ? (row.hidden ? 0 : row.h) : style.height;
  });
  var heldCols = held(frozen.left, frozen.columns, lastCol, room.width * FROZEN_MOST, function (c) {
    var info = style.cols[c];
    return info && info.hidden ? 0 : info && info.w > 0 ? info.w : style.width;
  });

  // Columns: every one to the last cell, then empty ones to the edge of the screen
  var fitted = style.widths ? null : this.fit(lastCol);
  this.width = [];
  this.cols = [];
  var across = 0, c;
  for (c = heldCols.first; c <= lastCol + VW_SPARE_COLUMNS; c++) {
    var info = style.cols[c];
    if (info && info.hidden) continue;
    var w = fitted && fitted[c] ? fitted[c] : info && info.w > 0 ? info.w : style.width;
    // Past the last cell, only as many as fit, so a short sheet does not scroll for nothing
    if (c > lastCol && across + w > room.width) break;
    this.width[c] = w;
    this.cols.push(c);
    across += w;
  }

  // Rows the same way, to the bottom of the screen
  this.height = [];
  this.rows = [];
  var down = 0, r;
  var spare = Math.min(SPARE_ROWS_MOST, Math.floor(PIECE_CELLS / Math.max(1, this.cols.length)));
  for (r = heldRows.first; r <= lastRow + spare; r++) {
    var row = style.rows[r];
    if (row && row.hidden) continue;
    var h = row ? row.h : style.height;
    // A row's slack left, for text that wraps and grows its row once it is laid out
    if (r > lastRow && down + h > room.height - style.height) break;
    this.height[r] = h;
    this.rows.push(r);
    down += h;
  }
  this.lastRow = this.rows.length ? this.rows[this.rows.length - 1] : -1;
  this.lastCol = this.cols.length ? this.cols[this.cols.length - 1] : -1;
  this.after = [];
  for (var n = 0; n < this.cols.length; n++) this.after[this.cols[n]] = n + 1 < this.cols.length ? this.cols[n + 1] : -1;

  // Frozen panes, but for those too big: see held()
  var self = this;
  var frozenRows = this.rows.filter(function (r) { return r < heldRows.end; });
  var frozenCols = this.cols.filter(function (c) { return c < heldCols.end; });
  this.heads = frozenRows;
  this.body = this.rows.slice(frozenRows.length);
  this.lefts = frozenCols;
  this.rights = this.cols.slice(frozenCols.length);
  this.showHeads = style.heads;
  this.headWidth = style.heads
    ? Math.max(HEAD_WIDTH_MIN, String(this.lastRow + 1).length * HEAD_DIGIT + 10) : 0;

  // Each merge's first visible row and column, which hold its text, and the merges on each row
  this.rowMerges = {};
  for (var k = 0; k < merges.length; k++) {
    var m = merges[k];
    var i = firstAtLeast(this.rows, m.s.r), j = firstAtLeast(this.cols, m.s.c);
    m.top = this.rows[i] !== undefined && this.rows[i] <= m.e.r ? this.rows[i] : -1;
    m.left = this.cols[j] !== undefined && this.cols[j] <= m.e.c ? this.cols[j] : -1;
    if (m.top < 0 || m.left < 0) continue;
    for (r = m.s.r; r <= Math.min(m.e.r, this.lastRow); r++) (this.rowMerges[r] || (this.rowMerges[r] = [])).push(m);
  }

  this.pieces = this.cut();
  this.fullWidth = this.headWidth + this.cols.reduce(function (sum, c) { return sum + self.width[c]; }, 0);

  // The small charts, by the cell each is in: see drawnSpark
  this.sparks = {};
  style.sparks.forEach(function (group) {
    group.cells.forEach(function (one) { self.sparks[one.r + "," + one.c] = { group: group, from: one.from }; });
  });

  // Conditional formatting, worked out once for the cells drawn: see xlsx-rules.js
  this.cf = null;
  try {
    if (typeof vwConditional === "function") this.cf = vwConditional(this);
  } catch (e) {
    this.cf = null;
  }
};

/* The small chart in a cell, [w] by [h] px, or "" for one with none */
Sheet.prototype.drawnSpark = function (r, c, w, h) {
  var spark = this.sparks[r + "," + c], self = this;
  if (!spark) return "";
  function read(from) {
    return self.valuesOf(from, self.index).map(function (x) { return typeof x.v === "number" ? x.v : null; });
  }
  var group = spark.group, ends = [group.least, group.most];
  if (ends.indexOf("group") >= 0) {
    if (!group.ends) {
      group.ends = group.cells.reduce(function (at, one) {
        return read(one.from).reduce(function (e, v) { return v === null ? e : [Math.min(e[0], v), Math.max(e[1], v)]; }, at);
      }, [Infinity, -Infinity]);
    }
    ends = ends.map(function (e, k) { return e === "group" ? group.ends[k] : e; });
  }
  return vwSpark(read(spark.from), group, w, h, ends[0], ends[1]);
};

/* What conditional formatting gives a cell, or undefined */
Sheet.prototype.ruled = function (r, c) {
  var row = this.cf && this.cf[r];
  return row ? row[c] : undefined;
};

/* Widths for a sheet whose file gives none, fitted to the text of its first rows */
Sheet.prototype.fit = function (lastCol) {
  var widths = [], font = this.normal.px + "px " + this.normal.stack;
  var rows = Math.min(this.data.length, FIT_ROWS, Math.ceil(FIT_CELLS / Math.max(1, lastCol + 1)));
  for (var r = 0; r < rows; r++) {
    var row = this.data[r];
    if (!row) continue;
    for (var c = 0; c <= lastCol && c < row.length; c++) {
      var text = this.text(row[c]);
      if (!text) continue;
      var w = Math.ceil(measure(text.replace(/\n.*/g, ""), font)) + 2 * VW_CELL_PAD + 3;
      if (!(widths[c] >= w)) widths[c] = w;
    }
  }
  for (var k = 0; k < widths.length; k++) {
    if (widths[k]) widths[k] = Math.min(FIT_WIDEST, Math.max(this.style.width, widths[k]));
  }
  return widths;
};

/* The body's rows in pieces of about PIECE_CELLS cells, none of them ending inside a merged range */
Sheet.prototype.cut = function () {
  var body = this.body, n = body.length;
  if (!n) return [];
  var step = Math.max(PIECE_ROWS_MIN, Math.min(PIECE_ROWS_MAX, Math.floor(PIECE_CELLS / Math.max(1, this.cols.length))));
  var pieces = [];
  for (var i = 0; i < n;) {
    var end = Math.min(i + step, n) - 1;
    var most = Math.min(i + PIECE_ROWS_MERGED, n) - 1;
    // Stretched to the foot of every merge in it, as far as most
    for (var grew = true; grew;) {
      grew = false;
      for (var k = i; k <= end; k++) {
        var list = this.rowMerges[body[k]];
        if (!list) continue;
        for (var q = 0; q < list.length; q++) {
          if (list[q].e.r > body[end] && end < most) {
            end = Math.min(firstAtLeast(body, list[q].e.r + 1) - 1, most);
            grew = true;
          }
        }
      }
    }
    pieces.push({ from: i, to: end, rows: body.slice(i, end + 1) });
    i = end + 1;
  }
  return pieces;
};

/* The next visible column after [c], or -1 */
Sheet.prototype.nextCol = function (c) {
  if (this.after[c] !== undefined) return this.after[c];
  var i = firstAtLeast(this.cols, c + 1);
  return i < this.cols.length ? this.cols[i] : -1;
};

Sheet.prototype.nextRow = function (r) {
  var i = firstAtLeast(this.rows, r + 1);
  return i < this.rows.length ? this.rows[i] : -1;
};

/*
 * A cell's look as it is drawn: its own, over what its table gives it where its own gives nothing,
 * as Excel lays a table's style under a cell's formatting, and under its conditional formatting.
 */
Sheet.prototype.lookAt = function (r, c) {
  var look = this.style.at(r, c);
  var table = this.style.tables.length ? this.style.tableAt(r, c) : null;
  if (table) look = this.looks.under(look, table);
  var ruled = this.ruled(r, c);
  return ruled ? this.looks.mix(look, ruled) : look;
};

/* The look of a cell's own borders, as its look gives them */
Sheet.prototype.borders = function (r, c) {
  if (r < 0 || c < 0) return null;
  var look = this.looks.list[this.lookAt(r, c)];
  return look ? look.borders : null;
};

Sheet.prototype.filled = function (r, c) {
  if (r < 0 || c < 0) return false;
  var look = this.looks.list[this.lookAt(r, c)];
  return !!(look && look.fill);
};

/*
 * The cells of row [r] over the columns [cols] of one part, in a section whose rows are [rows]: one
 * for each td, as [column, columns spanned, rows spanned, merge or null]. A cell under a merge that
 * begins above or to its left in the same section and part has no td of its own. A merge cut by the
 * frozen panes is drawn in each pane it crosses, its text in the first, and where the frozen columns
 * cut it in both: see joinHtml.
 */
Sheet.prototype.cellsOf = function (r, cols, rows) {
  var out = [], list = this.rowMerges[r];
  for (var i = 0; i < cols.length; i++) {
    var c = cols[i], merge = list ? this.mergeAt(r, c) : null;
    if (!merge) {
      out.push([c, 1, 1, null]);
      continue;
    }
    var top = rows[firstAtLeast(rows, merge.s.r)];
    if (top !== r) continue;
    if (i > 0 && cols[i - 1] >= merge.s.c) continue;
    var across = 0, down = 0;
    for (var j = i; j < cols.length && cols[j] <= merge.e.c; j++) across++;
    for (var k = firstAtLeast(rows, r); k < rows.length && rows[k] <= merge.e.r; k++) down++;
    out.push([c, across, down, merge]);
  }
  return out;
};

/*
 * A section's rows as rows of its two tables, the left's and the right's, written in one pass, so
 * that text in a frozen column can run on into the columns that scroll, as in Excel. [letters] puts
 * the column letters first.
 */
Sheet.prototype.sectionHtml = function (rows, letters) {
  var left = [], right = [], style = this.style;
  this.growing = false;
  if (letters) {
    left.push(this.lettersHtml(this.lefts, true));
    right.push(this.lettersHtml(this.rights, false));
  }
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i], h = this.height[r];
    var info = style.rows[r];
    var open = '<tr data-r="' + r + '"' + (h !== style.height ? ' style="height:' + h + 'px"' : "") + ">";
    left.push(open);
    right.push(open);
    if (this.showHeads) {
      var before = this.rows[firstAtLeast(this.rows, r) - 1];
      left.push('<th class="vw-rh' + ((before === undefined ? r > 0 : before !== r - 1) ? " vw-gap" : "") +
        '" data-n="' + (r + 1) + '"></th>');
    }
    var self = this;
    var below = i + 1 < rows.length ? rows[i + 1] : this.nextRow(r);
    var lefts = this.cellsOf(r, this.lefts, rows).map(function (spec) { return self.describe(r, spec, info, below); });
    var rights = this.cellsOf(r, this.rights, rows).map(function (spec) { return self.describe(r, spec, info, below); });
    var all = lefts.concat(rights);
    if (!this.growing) {
      for (var g = 0; g < all.length; g++) if (this.grows(all[g])) { this.growing = true; break; }
    }
    if (lefts.length && rights.length) this.join(lefts[lefts.length - 1], rights[0]);
    this.spill(all, lefts.length);
    for (var j = 0; j < all.length; j++) (j < lefts.length ? left : right).push(this.cellHtml(all[j]));
    left.push("</tr>");
    right.push("</tr>");
  }
  this.looks.flush();
  return [left.join(""), right.join("")];
};

/* Has a merge the frozen columns cut, [a] in them and [b] past them, laid out as wide as all of it */
Sheet.prototype.join = function (a, b) {
  if (!a.merge || a.merge !== b.merge || !a.text || slanted(a.lookOf.rot)) return;
  b.joined = { of: a, before: a.width };
  a.joined = { of: a, before: 0 };
  a.width += b.width;
  b.look = a.look;
};

/* The text of such a merge in either of its parts, each of which shows its own part of the whole */
Sheet.prototype.joinHtml = function (d, content) {
  var a = d.joined.of, pad = VW_CELL_PAD + (a.lookOf.indent || 0) * VW_INDENT_PX, right = a.align === "right";
  return '<div class="vw-join' + (d === a ? "" : " vw-carried") + '" style="width:' + (a.width - 1) + "px;margin-inline-start:" + -d.joined.before + "px;padding:0 " + (right ? pad : VW_CELL_PAD) + "px 0 " + (right ? VW_CELL_PAD : pad) + 'px">' + content + "</div>";
};

/*
 * Whether a cell's text can make its row taller than the file says, in which case the section's two
 * tables have their rows evened out once they are laid out: text that wraps or turns, rich text,
 * which can be larger than its cell's font, and a font too big for its row.
 */
Sheet.prototype.grows = function (d) {
  if (!d.text) return false;
  var lookOf = d.lookOf;
  if (d.wrap || lookOf.rot) return true;
  if (d.cell && d.cell.h && /<span|<b>|<i>|<u>|<s>/.test(d.cell.h)) return true;
  return (lookOf.px || this.normal.px) * 1.2 + 1 > d.height + 0.5;
};

/* One cell's look, edges and text, before it is written */
Sheet.prototype.describe = function (r, spec, rowInfo, nextBelow) {
  var c = spec[0], merge = spec[3];
  var looks = this.looks, style = this.style;
  var look = this.lookAt(r, c), ruled = this.ruled(r, c);
  var lookOf = looks.list[look] || {};
  var lastC = c, lastR = r, k;
  if (merge) {
    lastC = merge.e.c;
    lastR = merge.e.r;
  }
  var holdsText = !merge || (r === merge.top && c === merge.left);
  // A merge's value is in its first cell, which may be in a hidden row or column
  var cell = holdsText ? (merge ? this.cell(merge.s.r, merge.s.c) : this.cell(r, c)) : undefined;
  // Noughts a sheet hides are shown even so by a format with a part of its own for them, an accountant's dash
  var text = !style.zeros && cell && (cell.t === "n" || cell.t === "d") && vwRuleValue(cell, this) === 0 && formatSections(cell.z).length < 3 ? "" : this.text(cell);
  var width = this.width[c], height = this.height[r];
  if (spec[1] > 1) {
    width = 0;
    for (k = 0; k < spec[1]; k++) width += this.width[this.cols[firstAtLeast(this.cols, c) + k]];
  }
  if (spec[2] > 1) {
    height = 0;
    for (k = 0; k < spec[2]; k++) height += this.height[this.rows[firstAtLeast(this.rows, r) + k]];
  }

  var star = text && cell && cell.z && !(ruled && ruled.alone) ? starred(cell, this) : null;
  if (star) text = star.left + star.right;
  if (ruled && ruled.alone) text = "";
  var under = (ruled && ruled.bar && holdsText ? vwBar(ruled.bar) : "") + (ruled && ruled.icon && holdsText ? vwIcon(ruled.icon[0], ruled.icon[1]) : "") +
    (holdsText ? this.drawnSpark(r, c, width, height) : "");

  // The edges this cell draws: its right and its bottom, each the heavier of its own border and the
  // one the cell beyond gives that side, and its left and top where no visible cell lies that way
  // A cell that leans draws its own sides and top, and its neighbours none for it: see slopeHtml
  var sloped = this.slopes(lookOf) && !merge;
  var own = lookOf.borders, right = this.nextCol(lastC), below = merge ? this.nextRow(lastR) : nextBelow;
  var ownRight = merge ? this.borders(r, lastC) : own, ownBottom = merge ? this.borders(lastR, c) : own;
  var beyondRight = right >= 0 ? this.borders(r, right) : null;
  var beyondBelow = below >= 0 ? this.borders(below, c) : null;
  if (sloped) {
    ownRight = beyondRight = null;
    own = { b: own.b };
  } else if (beyondRight && this.slopes(looks.list[this.lookAt(r, right)])) beyondRight = null;
  if (beyondBelow && this.slopes(looks.list[this.lookAt(below, c)])) beyondBelow = null;
  var edge = looks.edge(
    vwHeavier(ownRight && ownRight.r, beyondRight && beyondRight.l),
    vwHeavier(ownBottom && ownBottom.b, beyondBelow && beyondBelow.t),
    c === this.cols[0] && own ? own.l : null,
    r === this.rows[0] && own ? own.t : null
  );

  var type = cell ? cell.t : "z", number = type === "n" || type === "d";
  var align = lookOf.h || (lookOf.rot === 255 ? "center" : type === "n" || type === "d" ? "right" : type === "b" || type === "e" ? "center" : "left");
  return {
    sloped: sloped, r: r, c: c, across: spec[1], down: spec[2], merge: merge, cell: cell, text: text,
    look: look, lookOf: lookOf, edge: edge, type: type, align: align, width: width, height: height,
    custom: !!(rowInfo && rowInfo.custom), number: number,
    // A number stays on one line in a cell set to wrap, but for a line break its format puts in it
    wrap: !!lookOf.wrap && !(number && text.indexOf("\n") < 0),
    // A filled cell covers the gridlines round it, as in Excel, and so does one beside it
    noRight: !!lookOf.fill || (right >= 0 && this.filled(r, right)),
    noBottom: !!lookOf.fill || (below >= 0 && this.filled(below, c)),
    under: under, star: star, ticked: !!lookOf.check && type === "b" ? { on: !!cell.v } : null,
    spill: null
  };
};

/* The font a cell's text is drawn in, as canvas measures it */
Sheet.prototype.fontOf = function (lookOf) {
  return (lookOf.i ? "italic " : "") + (lookOf.b ? "700 " : "") + (lookOf.px || this.normal.px) + "px " +
    (lookOf.font || this.normal.stack);
};

/*
 * Text too long for its cell runs on over the empty cells beside it, as in Excel: to the right of
 * text set to the left, to the left of text set to the right, both ways from centred text, and is
 * cut off at the first cell that holds something. Text that wraps, turns, fills or sits in a
 * merged range stays in its cell. A number does not run on, as in Excel, but by a hair: see
 * NUMBER_RUN_ON. Nor is it ever cut or broken, wherever it sits, since what is left reads as
 * another. Each cell whose text is too wide for it and runs on nowhere is clipped.
 */
Sheet.prototype.spill = function (cells, boundary) {
  for (var i = 0; i < cells.length; i++) {
    var d = cells[i];
    if (!d.text) continue;
    var lookOf = d.lookOf, px = lookOf.px || this.normal.px;
    // A font too tall for a row set by hand, which keeps its height, is cut off at the row's foot
    if (d.custom && px * 1.2 + 1 > d.height + 0.5) d.clip = true;
    if (lookOf.rot) {
      if (d.custom && !slanted(lookOf.rot)) d.clip = true;
      continue;
    }
    if (d.wrap || d.ticked) continue;
    // A number may come closer to its cell's edges than text does, by a px either side, before it does not fit
    var room = d.width - (d.number ? VW_CELL_PAD + 1 : 2 * VW_CELL_PAD) - (lookOf.indent || 0) * VW_INDENT_PX;
    if (lookOf.va) px *= 0.68;
    var text = d.text.replace(/\s*\n\s*/g, " "), runs = !d.number && d.cell && d.cell.r ? this.runsWide(d.cell, lookOf) : null;
    if (d.align === "fill" && !d.number) {
      // As many times over as it fits
      var times = Math.floor(room / Math.max(1, measure(text, this.fontOf(lookOf))));
      if (times > 1) d.text = text.repeat(Math.min(times, 500));
      if (times > 1) continue;
    }
    // Most text is short enough to fit by its length alone, without measuring it
    if (runs === null && text.length * px * WIDEST_CHAR <= room) continue;
    var font = this.fontOf(lookOf);
    var wide = runs !== null ? runs : (d.number ? this.numberWide(text, font) : measure(text, font)) * (lookOf.va ? 0.68 : 1);
    var need = wide - room;
    if (need <= 0.5) continue;
    if (lookOf.shrink) {
      d.small = Math.max(0.1, room / wide);
      continue;
    }
    if (!d.number && (d.merge || d.align === "fill")) {
      d.clip = true;
      continue;
    }
    d.over = true;
    var toLeft = d.align === "right" ? need : d.align === "center" || d.align === "centerContinuous" ? need / 2 : 0;
    var toRight = d.align === "left" ? need : d.align === "right" ? 0 : need / 2;
    // Text runs on rightwards out of the frozen columns into the rest, but never back into them
    var leftmost = i >= boundary ? boundary : 0;
    var gotRight = 0, gotLeft = 0, j;
    for (j = i + 1; toRight > gotRight && j < cells.length && this.free(cells[j]); j++) gotRight += cells[j].width;
    for (j = i - 1; toLeft > gotLeft && j >= leftmost && this.free(cells[j]); j--) gotLeft += cells[j].width;
    if (d.number && (gotLeft < toLeft || gotRight < toRight || need > room * NUMBER_RUN_ON)) {
      // Excel never runs a number on: it shows a General one to fewer places, and any other as ###
      d.text = this.shorter(d.cell, d.lookOf, room, font) || "#".repeat(Math.max(1, Math.floor(room / measure("#", font))));
      d.cut = true;
      continue;
    }
    // The gridlines the text runs over go, as in Excel, and the one it is cut off at stays
    var still = toRight, across = d.width;
    for (j = i + 1; still > 0 && j < cells.length && this.free(cells[j]); j++) {
      cells[j - 1].noRight = true;
      if (j === boundary) {
        // Carried on past the freeze line, in the first column that scrolls: from where the text
        // begins, so that it lines up with the frozen part of it until the columns scroll
        var start = d.align === "left" ? VW_CELL_PAD + (d.lookOf.indent || 0) * VW_INDENT_PX : (d.width - wide) / 2;
        cells[j].carry = { html: this.contentHtml(d, false), before: across - start, after: Math.min(still, this.freeAfter(cells, j)) };
      }
      across += cells[j].width;
      still -= cells[j].width;
    }
    still = toLeft;
    for (j = i - 1; still > 0 && j >= leftmost && this.free(cells[j]); j--) {
      cells[j].noRight = true;
      still -= cells[j].width;
    }
    gotRight = Math.min(toRight, gotRight);
    gotLeft = Math.min(toLeft, gotLeft);
    if (d.align === "left" && !gotRight) {
      // Text set to the left with no room beside it is cut off at its own edge
      d.clip = true;
      continue;
    }
    if (d.align === "center" || d.align === "centerContinuous") {
      // Centred on its own cell, so it runs on as far each way, and is cut off where either side is
      d.spill = { left: gotLeft, right: gotRight, centre: need / 2 };
    } else {
      d.spill = { left: gotLeft, right: gotRight };
    }
  }
};

/*
 * Words found in text that runs on past the freeze line, [range], as they are drawn again in the
 * first column that scrolls, or null for any others: see spill().
 */
function vwCarriedRange(range) {
  var td = range.startContainer.parentNode.closest("td"), left = td && td.closest(".vw-tl");
  var right = left && left.parentNode.vwRight, row = right && right.rows[td.parentNode.rowIndex];
  var copy = row && row.querySelector(".vw-carried");
  if (!copy || copy.textContent !== td.textContent) return null;
  function twin(node) {
    var from = document.createTreeWalker(td, NodeFilter.SHOW_TEXT), to = document.createTreeWalker(copy, NodeFilter.SHOW_TEXT), at;
    do at = to.nextNode(); while (from.nextNode() !== node && at);
    return at;
  }
  var start = twin(range.startContainer), end = twin(range.endContainer);
  if (!start || !end) return null;
  var out = document.createRange();
  out.setStart(start, range.startOffset);
  out.setEnd(end, range.endOffset);
  return out;
}

/* The width of the empty cells from cells[j] on, which text carried into them can run over */
Sheet.prototype.freeAfter = function (cells, j) {
  var room = 0;
  for (var k = j; k < cells.length && this.free(cells[k]); k++) room += cells[k].width;
  return room;
};

/*
 * A number in the General format to as few places as fit [room], as Excel shows one in a column too
 * narrow for all of it, or null for a number in any other format, one that will not fit at all, or one
 * a CSV writes otherwise than SheetJS read it, as 1,5, which it takes for 15.
 */
Sheet.prototype.shorter = function (cell, lookOf, room, font) {
  if (!cell || cell.t !== "n" || typeof cell.v !== "number" || lookOf.nf) return null;
  if (this.written && cell.w !== undefined && Number(cell.w) !== cell.v) return null;
  for (var places = Math.abs(cell.v) < 1e-4 ? 0 : 10, text; places >= 1; places--) {
    text = generalNumber(cell.v, places);
    if (this.numberWide(text, font) <= room + 0.5) return text;
  }
  // Digits that still do not fit are written as a power of ten, as Excel writes 123456789 in a
  // narrow column as 1.23E+08, with as many as fit
  for (places = 6; places >= 1; places--) {
    text = generalNumber(cell.v, places, true);
    if (this.numberWide(text, font) <= room + 0.5) return text;
  }
  // As a whole number, where that is all there is room for: 0 for 0.3
  text = cell.v.toFixed(0);
  return Math.abs(cell.v) < 1e4 && this.numberWide(text, font) <= room + 0.5 ? text : null;
};

/*
 * How wide Excel takes a number for: its digits in the workbook's own font are a whole number of px
 * each, a little under what the page draws them at, so that nine fill a column nine digits wide.
 */
Sheet.prototype.numberWide = function (text, font) {
  if (this.digitShare === undefined) {
    var drawn = measure("0", this.normal.px + "px " + this.normal.stack);
    this.digitShare = drawn > 0 ? Math.max(0.9, Math.min(1, this.normal.digit / drawn)) : 1;
  }
  return measure(text, font) * this.digitShare;
};

/* Whether text turned by [rot] is slanted, neither upright nor on its side nor stacked */
function slanted(rot) {
  return !!rot && Math.abs(rot) !== 90 && rot !== 255;
}

/*
 * Slanted text, which stands at the foot of its cell, or where its look puts it, and runs over the
 * cells beside: against its cell's leaning side, for one that leans: see slopes. A row whose height the file gives none for is made
 * tall enough for it.
 */
Sheet.prototype.slantHtml = function (d, content) {
  var look = d.lookOf, px = look.px || this.normal.px, wide = measure(d.text.replace(/\s*\n\s*/g, " "), this.fontOf(look)), tall = px * 1.2;
  var turn = Math.abs(look.rot) * Math.PI / 180, sin = Math.sin(turn), cos = Math.cos(turn), up = wide * sin + tall * cos, high = d.custom ? d.height : Math.max(d.height, up + 2);
  // Text rising to the right, as text falling to the right is in a mirror: how far its lowest corner is from the cell's left
  var pad = VW_CELL_PAD + (look.indent || 0) * VW_INDENT_PX, near = d.sloped ? tall / sin : pad + tall * sin, far = d.sloped ? d.width : d.width - wide * cos - pad;
  var x = d.align === "right" ? far : d.align === "center" ? (near + (d.sloped ? d.width : d.width - wide * cos)) / 2 : near;
  var lift = look.v === "top" ? Math.max(0, high - up - 2) : look.v === "center" ? Math.max(0, (high - up) / 2) : 1;
  if (d.sloped) x += lift * cos / sin;
  var middle = x + wide / 2 * cos - tall / 2 * sin, above = lift + wide / 2 * sin + tall / 2 * cos;
  if (look.rot < 0 && (d.sloped || d.align !== "left")) middle = d.width - middle;
  else if (look.rot < 0) middle = pad + (wide * cos + tall * sin) / 2;
  return '<div style="height:' + (d.custom ? 1 : Math.min(ROW_MOST_PX, up)) + 'px"></div><div class="vw-slant" style="width:' + (wide + 1) + "px;left:" + (middle - wide / 2) + "px;bottom:" +
    (above - tall / 2) + "px;transform:rotate(" + -look.rot + 'deg)">' + content + "</div>";
};

/* Whether a cell's sides lean with its slanted text, as Excel leans those of one with a border */
Sheet.prototype.slopes = function (look) {
  return !!look && slanted(look.rot) && !!look.borders && !!(look.borders.l || look.borders.r || look.borders.t);
};

/* The ground and the sides of a cell that leans: its foot where it is, and its top moved along by the slant */
Sheet.prototype.slopeHtml = function (d) {
  var look = d.lookOf, w = d.width, h = d.height, along = h / Math.tan(look.rot * Math.PI / 180), e = look.borders, svg = "", looks = this.looks;
  function line(side, x0, y0, x1, y1) {
    if (!side) return;
    svg += '<line class="' + looks.strokeClass(side.c || "000000") + '" x1="' + x0 + '" y1="' + y0 + '" x2="' + x1 + '" y2="' + y1 + '" stroke-width="' + (side.st === "double" ? 1 : side.w) + '"' +
      (side.st === "dashed" ? ' stroke-dasharray="6 3"' : side.st === "dotted" ? ' stroke-dasharray="1 2"' : "") + "/>";
  }
  if (look.fill) svg += '<path class="' + this.looks.strokeClass(look.fill) + ' vw-ground" d="M0 ' + h + "L" + along + " 0H" + (w + along) + "L" + w + " " + h + 'Z"/>';
  line(e.t, along, 0, w + along, 0);
  line(e.l, 0, h, along, 0);
  line(e.r, w, h, w + along, 0);
  return '<svg class="vw-slope" width="' + w + '" height="' + h + '" aria-hidden="true">' + svg + "</svg>";
};

/*
 * Text spread down its cell, the first line at its top and the last at its foot, for a cell set to
 * justify or distribute its lines: or null for one with a line alone, or in a row that fits its text.
 */
Sheet.prototype.spreadHtml = function (d) {
  var look = d.lookOf, room = d.width - 2 * VW_CELL_PAD, font = this.fontOf(look), lines = [];
  if (!/^(justify|distributed)$/.test(look.v || "") || look.rot || d.number || d.text.length > 2000) return null;
  d.text.split("\n").forEach(function (part) {
    var line = "";
    part.split(/ +/).forEach(function (word) {
      var longer = line ? line + " " + word : word;
      if (line && measure(longer, font) > room) { lines.push(line); line = word; } else line = longer;
    });
    lines.push(line);
  });
  if (lines.length < 2 || lines.length * (look.px || this.normal.px) * 1.2 > d.height) return null;
  return '<div class="vw-spread" style="height:' + (d.height - 2) + 'px">' + lines.map(function (line) { return "<div>" + (vwEscape(line) || "&nbsp;") + "</div>"; }).join("") + "</div>";
};

/* Whether text from beside a cell can run over it */
Sheet.prototype.free = function (d) {
  return !d.merge && !d.text && this.empty(d.r, d.c);
};

Sheet.prototype.cellHtml = function (d) {
  if (d.joined && d.joined.of !== d && !d.copy) return this.cellHtml(Object.assign({}, d.joined.of, { copy: true, joined: d.joined, edge: d.edge, noRight: d.noRight, noBottom: d.noBottom, under: "", across: d.across, down: d.down }));
  var looks = this.looks, lookOf = d.lookOf;
  var classes = looks.classes[d.look] || "";
  if (!lookOf.h && d.align !== "left") classes += d.align === "right" ? " vw-n" : " vw-m";
  if (d.edge) classes += " " + d.edge;
  if (d.noRight) classes += " vw-nr";
  if (d.noBottom) classes += " vw-nb";
  if (d.cell && d.cell.c && d.cell.c.length) classes += " vw-cm";
  var colour = d.cell && d.cell.t === "n" ? formatColour(lookOf.nf, d.cell.v) : null;
  if (colour) classes += " " + looks.inkClass(colour);
  if (d.under || d.sloped || slanted(lookOf.rot) && d.text) classes += " vw-on";
  if (d.sloped) classes += " vw-leans";
  if (d.under && lookOf.v) classes += lookOf.v === "center" ? " vw-mid" : lookOf.v === "top" ? " vw-high" : "";
  var wrap = d.wrap, spread = null;
  if (lookOf.wrap && !wrap) classes += " vw-one";
  var content = this.contentHtml(d, wrap);
  if (d.small) content = '<span style="font-size:' + Math.floor(d.small * 1000) / 10 + '%">' + content + "</span>";
  if (lookOf.va && content) content = '<span class="' + (lookOf.va === "subscript" ? "vw-low" : "vw-sup") + '">' + content + "</span>";
  if (d.ticked) content = '<span class="vw-check" role="checkbox" aria-checked="' + d.ticked.on + '">' + (d.ticked.on ? "\u2713" : "") + "</span>";
  if (d.star && !d.cut) {
    content = '<div class="vw-star"><span>' + vwEscape(d.star.left) + "</span>" + (d.star.fill === " " ? "" : "<i>" + vwEscape(d.star.fill).repeat(200) + "</i>") +
      "<span>" + vwEscape(d.star.right) + "</span></div>";
  }
  if (d.clip) classes += " vw-cut";
  if (d.carry) {
    classes += " vw-sx";
    content = '<div class="vw-sp vw-carried" style="width:' + (d.carry.before + d.carry.after) + "px;margin-left:" +
      -d.carry.before + 'px;justify-content:flex-start">' + d.carry.html + "</div>";
  } else if (d.spill || (d.over && !d.cut && d.align !== "left")) {
    classes += " vw-sx";
    content = this.spillHtml(d, content);
  } else if (slanted(lookOf.rot) && content) {
    content = this.slantHtml(d, content);
  } else if (lookOf.rot === 255 && content) {
    var high = d.custom ? "height:" + Math.max(1, d.height - 1) + "px;" : "", at = { left: "flex-start", right: "flex-end" }[d.align] || "center";
    content = '<div class="vw-pile" style="' + high + "align-items:" + at + ";justify-content:" + (lookOf.v === "top" ? "flex-start" : lookOf.v === "center" ? "center" : "flex-end") +
      '"><div class="vw-stack">' + content + "</div></div>";
  } else if (lookOf.rot) {
    content = '<div class="' + (lookOf.rot === 90 ? "vw-up" : lookOf.rot === -90 ? "vw-down" : "vw-stack") + '">' + content + "</div>";
  } else if (d.text && !d.merge && (spread = this.spreadHtml(d))) {
    content = spread;
  } else if (wrap && d.custom) {
    // A row given its height by hand keeps it, and cuts its text off there, as Excel does
    content = '<div class="vw-clip" style="max-height:' + Math.max(1, d.height - 1) + 'px">' + content + "</div>";
  } else if (wrap && d.text.length > 200) {
    content = '<div class="vw-clip" style="max-height:' + ROW_MOST_PX + 'px">' + content + "</div>";
  }
  if (d.joined && content) {
    classes += " vw-sx vw-part";
    content = this.joinHtml(d, content);
  }
  // So too where its text is turned or too tall for it: a row grows to what its cells hold, and a
  // cell's own overflow cannot stop it. Cut only below, so that text running on still does.
  if (d.clip && d.custom && !(wrap && !lookOf.rot && !d.carry && !d.spill)) {
    content = '<div class="vw-cap" style="max-height:' + Math.max(1, d.height - 1) + 'px">' + content + "</div>";
  }
  var attrs = classes ? ' class="' + classes.replace(/^ /, "") + '"' : "";
  if (d.across > 1) attrs += ' colspan="' + d.across + '"';
  if (d.down > 1) attrs += ' rowspan="' + d.down + '"';
  return "<td" + attrs + ">" + (d.sloped ? this.slopeHtml(d) : "") + d.under + content + "</td>";
};

/* A cell's text as HTML: SheetJS's rich text where it has it, and a link as a link */
Sheet.prototype.contentHtml = function (d, wrap) {
  var cell = d.cell;
  if (!cell || !d.text) return "";
  var rich = !d.cut && cell.h && cell.h.length <= CELL_MOST_CHARS * 2 && /<span|<b>|<i>|<u>|<s>/.test(cell.h);
  var html = rich ? this.runsHtml(cell, d.lookOf) || richHtml(String(cell.h)) : vwEscape(d.text);
  html = wrap ? html.replace(/\n/g, "<br>") : html.replace(/<br\s*\/?>/gi, " ").replace(/\s*\n\s*/g, " ");
  var target = cell.l && cell.l.Target;
  if (target && String(target).charAt(0) !== "#") html = '<a href="' + vwEscape(target) + '">' + html + "</a>";
  return html;
};

/* How wide a cell's formatted runs are together, or null for text all of one kind */
Sheet.prototype.runsWide = function (cell, look) {
  var self = this;
  if (!this.styles.font || !/<(?:\w+:)?rPr/.test(cell.r)) return null;
  return vwXmlAll(String(cell.r), "r").reduce(function (sum, run) {
    var t = vwXmlFirst(run[1], "t"), pr = vwXmlFirst(run[1], "rPr"), font = pr ? self.styles.font(pr[1]) : null;
    if (!t) return sum;
    return sum + measure(vwXmlUnescape(t[1]).replace(/\s*\n\s*/g, " "), font ? self.fontOf({
      b: font.b, i: font.i, px: (font.pt || self.normal.pt) * VW_PT, font: font.name ? vwFontStack(font.name) : null
    }) : self.fontOf(look)) * (font && font.va ? 0.68 : 1);
  }, 0);
};

/* A cell's formatted runs as an .xlsx keeps them, each in its own font and colour, or null for one with none */
Sheet.prototype.runsHtml = function (cell, look) {
  var self = this, runs = cell.r && this.styles.font && /<(?:\w+:)?r[>\s]/.test(cell.r) ? vwXmlAll(String(cell.r).replace(/<(?:\w+:)?rPh[\s>][^]*?<\/(?:\w+:)?rPh>/g, ""), "r") : [];
  if (!runs.length) return null;
  return runs.map(function (run) {
    var t = vwXmlFirst(run[1], "t"), pr = vwXmlFirst(run[1], "rPr"), text = t ? vwEscape(vwXmlUnescape(t[1])) : "";
    if (!pr || !text) return text;
    var font = self.styles.font(pr[1]), css = ["font-weight:" + (font.b ? 700 : 400), "font-style:" + (font.i ? "italic" : "normal")], name = "";
    if (font.u || font.s) css.push("text-decoration:" + (font.u ? "underline" + (font.u > 1 ? " double" : "") : "") + (font.s ? " line-through" : ""));
    if (font.pt > 0 && font.pt <= 409) css.push("font-size:" + Math.round(font.pt * VW_PT * (font.va ? 0.68 : 1) * 100) / 100 + "px");
    if (font.name && font.name !== (look.font || self.normal.name)) css.push("font-family:" + vwFontStack(font.name).replace(/"/g, "'"));
    // The page's black is the night's white, which a run in black should have like any text
    if (font.ink && (font.ink !== "000000" || look.ink)) name = self.looks.runClass(font.ink);
    if (font.va) name += (name ? " " : "") + (font.va === "subscript" ? "vw-low" : "vw-sup");
    return "<span" + (name ? ' class="' + name + '"' : "") + ' style="' + css.join(";") + '">' + text + "</span>";
  }).join("");
};

/* SheetJS's HTML for formatted runs, rebuilt from the tags it writes. It writes a run's text
   unescaped and its size into a style attribute as the file gives it, so the HTML is read in an
   inert template and only these tags, an underline and a size that is a number come out. */
var RICH_TAGS = { SPAN: 1, B: 1, I: 1, U: 1, S: 1, SUP: 1, SUB: 1 };
function richHtml(h) {
  var box = document.createElement("template");
  box.innerHTML = h;
  return (function rebuild(node) {
    var html = "";
    for (var c = node.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) html += c.nodeType === 3 ? vwEscape(c.data) : "";
      else if (c.tagName === "BR") html += "<br>";
      else if (!RICH_TAGS[c.tagName]) html += vwEscape(c.textContent);
      else {
        var tag = c.tagName.toLowerCase(), style = "", css = c.getAttribute("style") || "";
        var size = /(?:^|;)\s*font-size:\s*(\d+(?:\.\d+)?)pt\s*;/.exec(css);
        if (size && +size[1] > 0 && +size[1] <= 409) style += "font-size:" + +size[1] + "pt;";
        if (/(?:^|;)\s*text-decoration:\s*underline\s*;/.test(css)) style += "text-decoration:underline;";
        html += "<" + tag + (style ? ' style="' + style + '"' : "") + ">" + rebuild(c) + "</" + tag + ">";
      }
    }
    return html;
  })(box.content);
}

/* A cell's text in a box as wide as the cells it runs over, cut off at their edges */
Sheet.prototype.spillHtml = function (d, content) {
  var s = d.spill || { left: 0, right: 0 };
  var pad = VW_CELL_PAD + (d.lookOf.indent || 0) * VW_INDENT_PX;
  var style = "width:" + Math.max(0, d.width - 1 + s.left + s.right) + "px";
  if (s.left) style += ";margin-left:" + -s.left + "px";
  var justify = d.align === "right" ? "flex-end" : d.align === "left" ? "flex-start" : "center";
  style += ";justify-content:" + justify + (justify === "center" ? ";padding:0 " + pad + "px"
    : ";padding-" + (d.align === "right" ? "right" : "left") + ":" + pad + "px");
  if (s.centre !== undefined && s.left !== s.right) {
    // Cut off on the side it cannot run on to, still centred on its own cell
    var reach = s.centre;
    var inner = "width:" + (d.width - 1 + 2 * reach) + "px;margin-left:" + (s.left - reach) + "px";
    return '<div class="vw-sp" style="' + style + ';justify-content:flex-start;padding:0">' +
      '<div class="vw-sp" style="' + inner + ';justify-content:center">' + content + "</div></div>";
  }
  return '<div class="vw-sp" style="' + style + '">' + content + "</div>";
};

/* A colgroup for a part's columns, the row numbers' first in the left part */
Sheet.prototype.colgroup = function (cols, left) {
  var html = "<colgroup>", total = 0;
  if (left && this.showHeads) {
    html += '<col style="width:' + this.headWidth + 'px">';
    total += this.headWidth;
  }
  for (var i = 0; i < cols.length; i++) {
    html += '<col style="width:' + this.width[cols[i]] + 'px">';
    total += this.width[cols[i]];
  }
  return { html: html + "</colgroup>", width: total };
};

/* The row of column letters over a part's columns */
Sheet.prototype.lettersHtml = function (cols, left) {
  var html = '<tr class="vw-letters">';
  if (left && this.showHeads) html += '<th class="vw-corner"></th>';
  for (var i = 0; i < cols.length; i++) {
    var c = cols[i], before = i > 0 ? cols[i - 1] : left ? -1 : this.lefts.length ? this.lefts[this.lefts.length - 1] : -1;
    html += '<th class="vw-ch' + (c !== before + 1 ? " vw-gap" : "") + '" data-n="' + columnName(c) + '"></th>';
  }
  return html + "</tr>";
};

/* A table for one part of a section from its rows' HTML, or null for a part with no columns */
Sheet.prototype.table = function (cols, left, rowsHtml) {
  if (!cols.length && !(left && this.showHeads)) return null;
  var group = this.colgroup(cols, left);
  var t = document.createElement("table");
  t.className = "vw-t" + (left ? " vw-tl" + (this.lefts.length ? " vw-freeze" : "") : " vw-tr");
  t.style.width = group.width + "px";
  t.innerHTML = group.html + rowsHtml;
  vwDisarmLinks(t);
  return t;
};

/* A block of a section's two tables side by side */
Sheet.prototype.blockOf = function (rows, letters, className) {
  var html = this.sectionHtml(rows, letters);
  var block = document.createElement("div");
  block.className = className;
  var left = this.table(this.lefts, true, html[0]);
  var right = this.table(this.rights, false, html[1]);
  if (left) block.appendChild(left);
  if (right) block.appendChild(right);
  block.vwLeft = left;
  block.vwRight = right;
  block.vwGrows = this.growing;
  return block;
};

/* The frozen rows, under the column letters, held at the top of the screen; null where there are neither */
Sheet.prototype.headBlock = function () {
  if (this.head !== undefined) return this.head;
  if (!this.heads.length && !this.showHeads) return (this.head = null);
  return (this.head = this.blockOf(this.heads, this.showHeads, "vw-head" + (this.heads.length ? " vw-freeze" : "")));
};

/* Piece [k], made the first time it is asked for, on the page or not: the search reads pieces off the page */
Sheet.prototype.block = function (k) {
  var piece = this.pieces[k];
  if (piece.block) return piece.block;
  var block = this.blockOf(piece.rows, false, "vw-p");
  block.vwPiece = k;
  block.style.containIntrinsicSize = this.fullWidth + "px " + this.piecePx(piece) + "px";
  piece.block = block;
  return block;
};

Sheet.prototype.piecePx = function (piece) {
  var sum = 0;
  for (var i = 0; i < piece.rows.length; i++) sum += this.height[piece.rows[i]];
  return sum;
};

/*
 * Where a column's left edge and a row's top lie in the grid, in its own px: past the row numbers
 * and the column letters, hidden ones taking no room, and past the last drawn at the sheet's own
 * width and height.
 */
Sheet.prototype.xOf = function (c) {
  if (!this.colLefts) {
    this.colLefts = [0];
    for (var i = 0; i < this.cols.length; i++) this.colLefts.push(this.colLefts[i] + this.width[this.cols[i]]);
  }
  var k = firstAtLeast(this.cols, c);
  var past = c > this.lastCol ? (c - this.lastCol - 1) * this.style.width : 0;
  return this.headWidth + this.colLefts[k] + past;
};

Sheet.prototype.yOf = function (r) {
  if (!this.rowTops) {
    this.rowTops = [0];
    for (var i = 0; i < this.rows.length; i++) this.rowTops.push(this.rowTops[i] + this.height[this.rows[i]]);
  }
  var k = firstAtLeast(this.rows, r);
  var past = r > this.lastRow ? (r - this.lastRow - 1) * this.style.height : 0;
  return (this.showHeads ? HEAD_HEIGHT : 0) + this.rowTops[k] + past;
};

/*
 * What lies over the sheet's cells, where the workbook anchors it, or null for a sheet with nothing
 * there: above the cells, and under the letters and frozen rows, which it scrolls under as they do.
 * Each is a box, drawn as it nears the screen, and marked where it cannot be: see vwDrawOver.
 */
Sheet.prototype.artBlock = function () {
  if (this.art !== undefined) return this.art;
  if (!this.drawn.length) return (this.art = null);
  var layer = document.createElement("div");
  layer.className = "vw-art";
  var self = this;
  var near = window.IntersectionObserver ? new IntersectionObserver(function (entries) {
    entries.forEach(function (e) {
      if (!e.isIntersecting) return;
      near.unobserve(e.target);
      e.target.vwNear = true;
      vwDrawOver(e.target, self);
    });
  }, { rootMargin: "100%" }) : null;
  this.drawn.forEach(function (item) {
    var left = item.at ? self.headWidth + item.at.x : self.xOf(item.from.c) + item.from.x;
    var width = item.to ? self.xOf(item.to.c) + item.to.x - left : item.size.w;
    var down = self.artDown(item, function (r) { return self.yOf(r); });
    // A line may be as flat as it likes
    if (!(width >= 0 && down.height >= 0 && width + down.height >= 2)) return;
    var el = document.createElement("div");
    // Not inset-inline-start, which Chromium has only from 87, and the sheet has no floor
    el.style[self.style.rtl ? "right" : "left"] = left + "px";
    el.style.top = down.top + "px";
    el.style.width = width + "px";
    el.style.height = down.height + "px";
    el.vwItem = item;
    el.vwSize = [width, down.height];
    layer.appendChild(el);
    if (near) near.observe(el);
    else el.vwNear = true;
  });
  return (this.art = layer.childNodes.length ? layer : null);
};

/* Loads what draws over a sheet, once: the drawings of Word and PowerPoint, and xlsx-draw.js */
var vwDrawingReady = null;
function vwLoadDrawing() {
  return vwDrawingReady || (vwDrawingReady = Promise.all(["symbol-fonts", "docx-lines", "docx-math", "drawml", "drawml-shapes", "drawml-chart",
    "drawml-text", "drawml-wordart", "drawml-smart", "pptx-read", "pptx-draw", "xlsx-draw"].map(function (name) {
    return new Promise(function (done, failed) {
      var js = document.createElement("script");
      js.src = name + ".js";
      // Run in the order they are asked for
      js.async = false;
      js.onload = done;
      js.onerror = failed;
      document.head.appendChild(js);
    });
  })));
}

/* Draws what box [el] of [sheet] stands for, again where the box has changed size since */
function vwDrawOver(el, sheet) {
  var item = el.vwItem, size = el.vwSize, key = size.map(Math.round).join("x"), styles = sheet.styles;
  if (!el.vwNear || el.vwDrawnAs === key) return;
  el.vwDrawnAs = key;
  if (item.kind === "control" && !item.image) {
    vwDrawControl(el, item);
    return;
  }
  return el.vwDrawing = vwLoadDrawing().then(function () {
    if (el.vwDrawnAs !== key) return null;
    styles.deck = styles.deck || vwSheetDeck(styles.pack, styles.theme, sheet.valuesOf);
    el.textContent = "";
    if (item.image) return vwDrawKept(styles.deck, item.image, el);
    return vwDrawAnchored(styles.deck, item.path, item.n, el, size[0] * 0.75, size[1] * 0.75);
  }).then(function () {
    vwDisarmLinks(el);
  }).catch(function (e) {
    console.warn("xlsx: " + item.kind, e);
    vwArtMissing(el, item);
  });
}

/* A button, a check box or another control Excel lays over a sheet, as it stands: nothing here works one */
function vwDrawControl(el, item) {
  el.className = "vw-control vw-control-" + item.type.toLowerCase();
  if (/^(Checkbox|Radio)$/.test(item.type)) {
    var mark = document.createElement("i");
    mark.textContent = item.checked ? (item.type === "Radio" ? "\u25CF" : "\u2713") : "";
    el.appendChild(mark);
  }
  var words = document.createElement("span");
  words.textContent = item.text;
  el.appendChild(words);
}

/* How far down the grid a drawn item begins and how tall it is, [yOf] giving where each row begins */
Sheet.prototype.artDown = function (item, yOf) {
  var top = item.at ? (this.showHeads ? HEAD_HEIGHT : 0) + item.at.y : yOf(item.from.r) + item.from.y;
  return { top: top, height: item.to ? yOf(item.to.r) + item.to.y - top : item.size.h };
};

/* Marks box [el] as one whose chart or picture the page cannot show, with its title */
function vwArtMissing(el, item) {
  el.textContent = "";
  el.className = "vw-art-missing";
  var name = document.createElement("b"), why = document.createElement("span"), what = { chart: "Chart", picture: "Picture" }[item.kind] || "Shape";
  name.textContent = item.title || what;
  why.textContent = what + " that cannot be shown here";
  el.appendChild(name);
  el.appendChild(why);
}

/* The column of the td at [index] among row [r]'s cells in a part, as cellsOf numbers them */
Sheet.prototype.columnAt = function (r, cols, rows, index) {
  var cells = this.cellsOf(r, cols, rows);
  return cells[index] ? cells[index][0] : -1;
};

/* The merged range a cell is in, or null */
Sheet.prototype.mergeAt = function (r, c) {
  var list = this.rowMerges[r];
  if (!list) return null;
  for (var q = 0; q < list.length; q++) if (c >= list[q].s.c && c <= list[q].e.c) return list[q];
  return null;
};

/* As many cells as are read for one of a chart's series, or a line of small charts */
var RANGE_MOST = 20000;

/*
 * Reads the cells a chart names in a formula, such as 'My Sheet'!$B$2:$B$9, one after another, as
 * { v, z }, the value and its format, null for a blank; none for a formula that names no cells.
 */
function vwRangeReader(wb, sheets) {
  return function read(ref, home, deep) {
    ref = String(ref || "").trim().replace(/^=/, "");
    // Several ranges as one: (Sheet1!$A$1,Sheet1!$C$1)
    var out = [], several = /^\((.*)\)$/.exec(ref), rest = several ? several[1] : ref, m;
    var one = /\s*(?:(?:'((?:[^']|'')+)'|([^'!,()]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::(?:[^!,]*!)?\$?([A-Za-z]{1,3})\$?(\d+))?\s*(?:,|$)/y;
    while ((m = one.exec(rest))) {
      var name = m[1] ? m[1].replace(/''/g, "'") : m[2], k = name === undefined ? home : wb.SheetNames.indexOf(name.replace(/^\[\d*\]/, ""));
      var sheet = sheets[k];
      if (!sheet) return [];
      var c0 = vwColumnOf(m[3].toUpperCase()), r0 = +m[4] - 1, c1 = m[5] ? vwColumnOf(m[5].toUpperCase()) : c0, r1 = m[6] ? +m[6] - 1 : r0;
      for (var r = r0; r <= r1; r++) {
        for (var c = c0; c <= c1 && out.length < RANGE_MOST; c++) {
          var cell = sheet.cell(r, c), v = vwRuleValue(cell, sheet);
          out.push({ v: vwIsError(v) ? null : v, z: cell && cell.z });
        }
      }
      if (one.lastIndex >= rest.length) return out;
    }
    // A name the workbook gives a range
    var names = (wb.Workbook && wb.Workbook.Names) || [], called = ref.replace(/^.*!/, "").toLowerCase();
    for (var i = 0; !deep && i < names.length; i++) {
      if (String(names[i].Name).toLowerCase() === called) return read(names[i].Ref, home, true);
    }
    return [];
  };
}

/*
 * Night mode, as the app has it: from the address when the sheet opens, and over the port when
 * the reader turns it on or off. Taken before the sheet is drawn, since the port can come first.
 */
if (vwParams.get("night") === "1") document.documentElement.classList.add("vw-night");
document.documentElement.classList.add("vw-begun");

function vwSheetCommand(msg) {
  var verb = msg.charAt(0), host = window.vwSheetHost;
  if (verb === "i") document.documentElement.classList.toggle("vw-night", msg.charAt(1) === "1");
  // A sheet to go to, counted from one, or by its entry in the contents, and "z" with a zoom or "f" to fit the sheet's width
  else if (host && verb === "g") host.go(Number(msg.slice(1)));
  else if (host && verb === "e") host.go(Number(msg.slice(1)) + 1);
  else if (host && verb === "z") host.zoomTo(msg.slice(1));
  // A bookmark: a sheet and how far down it
  else if (host && verb === "w") host.goDown(Number(msg.slice(1).split(".")[0]), Number(msg.split(".")[1]) || 0);
}
window.vwPageCommand = vwSheetCommand;

/* The file with no password on it, asking the reader for the one it has: see office-crypt.js */
function unlocked(bytes) {
  var open = vwOfficeLock(bytes);
  return open ? vwAskToOpen(open, VW_BUILT_IN_PASSWORD, "This file has a password") : bytes;
}

/* Whether a zip begins as an OpenDocument file's does, with the name of its kind, or is called one */
function vwOdsLike(bytes) {
  return vwExt === "ods" || String.fromCharCode.apply(null, bytes.subarray(30, 38)) === "mimetype";
}

var guessed = null;
vwFetchDoc("buffer", WORKBOOK_EXT.test(vwExt) ? null : function (label) { guessed = label; })
  .then(function (buf) { return unlocked(new Uint8Array(buf)); })
  .then(function (bytes) {
    // An OpenDocument one is made an .xlsx first. Where that cannot be, SheetJS still has its values.
    if (!(bytes[0] === 0x50 ? vwOdsLike(bytes) : /^ods$/.test(vwExt))) return bytes;
    return vwLoadScripts(["odf-parts.js", "odf-chart.js", "ods-read.js"]).then(function () {
      if (!vwIsOds(bytes)) return bytes;
      try {
        return vwOdsAsXlsx(bytes) || bytes;
      } catch (e) {
        if (/password/.test(e.message)) throw e;
        console.warn("ods", e);
        return bytes;
      }
    });
  })
  .then(function (bytes) {
    var wb = readWorkbook(bytes, guessed), dir = wb.Directory;
    // Binary sheets, whose looks need a reader of their own
    return dir && dir.workbooks && /\.bin$/i.test(dir.workbooks[0] || "") ? vwLoadScripts(["xlsb-read.js"]).then(function () {
      vwXlsbAsXlsx(wb);
      return wb;
    }) : wb;
  })
  .then(function (wb) {
    if (!wb.SheetNames.length) throw new Error("This workbook has no sheets.");
    var root = document.documentElement;
    var tabs = document.getElementById("tabs");
    var sheetDiv = document.getElementById("sheet");
    var grid = document.getElementById("grid");
    var bar = document.getElementById("cellbar");
    var styles = vwWorkbookStyles(wb);
    var probe = document.createElement("div");
    probe.className = "vw-probe";
    grid.appendChild(probe);
    var sheets = wb.SheetNames.map(function (sn, i) { return new Sheet(wb, i, styles); });
    try {
      vwCalculate(wb, sheets);
    } catch (e) {
      console.warn("xlsx: formulas", e);
    }
    var valuesOf = vwRangeReader(wb, sheets);
    sheets.forEach(function (sheet) { sheet.valuesOf = valuesOf; });
    var csv = !wb.Workbook || vwExt === "csv";

    // Sheets the workbook hides have no tab, as in Excel, unless it hides every one
    var hiddenSheets = (wb.Workbook && wb.Workbook.Sheets) || [];
    var shown = sheets.filter(function (s, i) { return !(hiddenSheets[i] && hiddenSheets[i].Hidden); });
    if (!shown.length) shown = sheets;
    var opening = shown[0];
    if (styles.active !== null && sheets[styles.active] && shown.indexOf(sheets[styles.active]) >= 0) {
      opening = sheets[styles.active];
    }
    /*
     * Where the workbook was left (issue #92): the sheet, from one in the order of the tabs, and
     * how far down it the screen was, in the sheet's own px. Nought and nought is the sheet the
     * workbook opens at, at its top. See vwSpot.
     */
    var spotAsked = vwSpot.asked && shown[vwSpot.asked.part - 1] ? vwSpot.asked : null;
    var spotMoved = null;
    var firstSheet = opening;
    if (spotAsked) opening = shown[spotAsked.part - 1];

    grid.style.fontFamily = styles.normal.stack;
    grid.style.fontSize = styles.normal.px + "px";
    // The colour of the workbook's own text, which a cell set in no colour of its own draws in
    if (styles.normal.ink && styles.normal.ink !== "000000") {
      styles.looks.rules.push(".vw-t td { color: #" + styles.normal.ink + " }\n" +
        "html.vw-night .vw-t td { color: #" + vwSheetNight(styles.normal.ink) + " }");
      styles.looks.flush();
    }

    /* The phone's own text size, which a sheet opens zoomed by: see ZOOM_LEAST */
    var phone = Math.min(2, Math.max(0.85, (Number(vwParams.get("type")) || 100) / 100));
    root.style.setProperty("--vw-type", phone);
    var zoom = phone;

    var current = null;

    function setZoom(z) {
      zoom = Math.min(ZOOM_MOST, Math.max(ZOOM_LEAST, z));
      grid.style.zoom = zoom;
      root.style.setProperty("--vw-z", zoom);
      held();
    }

    /* The room the bars at the foot of the screen take, which the sheet scrolls clear of */
    function bottomRoom() {
      // Heights as drawn, not rounded as offsetHeight has them, or a hairline of sheet shows between the bars
      // The tabs take the room the phone's navigation bar needs themselves, issue #90
      var under = tabs.hidden ? vwFootPx : tabs.getBoundingClientRect().height;
      bar.style.bottom = under + "px";
      var room = under + (bar.hidden ? 0 : bar.getBoundingClientRect().height);
      document.body.style.paddingBottom = room + "px";
      // A cell the arrows or Find bring into view is brought clear of the bar as it opens and closes
      root.style.scrollPaddingBottom = room + "px";
      return room;
    }

    /*
     * What the held rows and columns cover, for a search to bring what it found out from under
     * them rather than leave it there: scroll-padding is what scrollIntoView keeps clear.
     */
    function held() {
      if (!current) return;
      var top = vwTopPx || 0, left = 0;
      if (current.head) top += seen(current.head).height;
      var piece = current.pieces.length && current.pieces[0].block;
      if (piece && piece.vwLeft) left = seen(piece.vwLeft).width;
      root.style.scrollPaddingTop = top + "px";
      // On the frozen columns' side, the right for a sheet right to left
      root.style.scrollPaddingInlineStart = left + "px";
      bottomRoom();
    }

    /*
     * An element of the sheet's size on the screen, in the page's px. Measured against a block of
     * known height, since what a size inside CSS zoom reads as changed in Chromium 128: before, the
     * zoom's own px; since, the page's.
     */
    function seen(el) {
      var unit = probe.getBoundingClientRect().height / 100 || 1;
      var box = el.getBoundingClientRect();
      return { width: box.width / unit * zoom, height: box.height / unit * zoom };
    }

    /*
     * The screen in the sheet's own px at the zoom a sheet opens at, whatever it is zoomed to now, so
     * that how a sheet is laid out never hangs on when it was first shown
     */
    function room() {
      var top = vwTopPx || 0;
      return {
        width: Math.max(1, innerWidth / phone),
        height: Math.max(1, (innerHeight - top - bottomRoom()) / phone - (HEAD_HEIGHT + 2))
      };
    }

    /*
     * The rows of a section's two tables kept the same heights. Each row is as tall as the file
     * makes it, but text that wraps grows one, and then only in the table it is in. A measure of a
     * known height first, since what a row's size reads as under CSS zoom has changed between
     * versions of Chromium.
     */
    function level(block) {
      var left = block.vwLeft, right = block.vwRight;
      if (!left || !right || !block.parentNode) return;
      var unit = probe.getBoundingClientRect().height / 100;
      if (!(unit > 0)) return;
      var lr = left.rows, rr = right.rows, n = Math.min(lr.length, rr.length);
      var heights = [];
      for (var i = 0; i < n; i++) {
        var a = lr[i].getBoundingClientRect().height, b = rr[i].getBoundingClientRect().height;
        heights.push(Math.abs(a - b) > 0.5 ? Math.max(a, b) / unit : 0);
      }
      for (var j = 0; j < n; j++) {
        if (!heights[j]) continue;
        lr[j].style.height = rr[j].style.height = heights[j] + "px";
      }
      if (block.vwPiece !== undefined) {
        block.vwPx = block.getBoundingClientRect().height / unit;
        block.style.containIntrinsicSize = current.fullWidth + "px " + block.vwPx + "px";
      }
    }

    /*
     * Where row [r] begins in the grid as it is drawn, in the sheet's own px, [unit] to one of the page's:
     * text that wraps grows rows past the heights yOf() adds up. One not drawn yet is as far down the
     * block standing for its piece as the file makes it.
     */
    function drawnY(r, unit) {
      var sheet = current, i = firstAtLeast(sheet.rows, r);
      if (i >= sheet.rows.length) return sheet.yOf(r) + (grid.getBoundingClientRect().height / unit - sheet.yOf(sheet.lastRow + 1));
      r = sheet.rows[i];
      var held = i < sheet.heads.length, k = 0;
      if (!held) while (sheet.pieces[k].to < i - sheet.heads.length) k++;
      var piece = held ? { rows: sheet.heads, block: sheet.head } : sheet.pieces[k];
      var block = piece.block && piece.block.parentNode === grid ? piece.block : piece.stand;
      // The frozen rows move as the page scrolls, but begin where the grid does
      var top = held ? 0 : (block.getBoundingClientRect().top - grid.getBoundingClientRect().top) / unit;
      var row = block === piece.block && block.querySelector('tr[data-r="' + r + '"]');
      if (row) return top + (row.getBoundingClientRect().top - block.getBoundingClientRect().top) / unit;
      return top + sheet.yOf(r) - sheet.yOf(piece.rows[0]);
    }

    /* The pictures and charts put back on the rows they are anchored to, once those have grown */
    function settleArt() {
      var unit = probe.getBoundingClientRect().height / 100;
      if (!current.art || current.art.parentNode !== grid || !(unit > 0)) return;
      var items = [].slice.call(current.art.children);
      var downs = items.map(function (el) {
        return current.artDown(el.vwItem, function (r) { return drawnY(r, unit); });
      });
      items.forEach(function (el, i) {
        el.style.top = downs[i].top + "px";
        el.style.height = downs[i].height + "px";
        el.vwSize = [el.vwSize[0], downs[i].height];
        vwDrawOver(el, current);
      });
    }

    /*
     * A table that changes size, as one does when it is zoomed and its text wraps anew, has its rows
     * evened out in the next frame. Done in the observer's own call, the heights it sets would change
     * the size again before the frame is drawn, a loop Chromium cuts short and reports.
     */
    var uneven = [], evening = false;
    var levelled = window.ResizeObserver ? new ResizeObserver(function (entries) {
      for (var i = 0; i < entries.length; i++) {
        var block = entries[i].target.parentNode;
        if (block && uneven.indexOf(block) < 0) uneven.push(block);
      }
      if (evening) return;
      evening = true;
      requestAnimationFrame(function () {
        evening = false;
        var blocks = uneven;
        uneven = [];
        for (var k = 0; k < blocks.length; k++) level(blocks[k]);
        settleArt();
      });
    }) : null;

    /*
     * A block whose rows nothing can grow keeps them as the file sizes them, the same in both its
     * tables, and is not measured: measuring has the WebView lay a block out before it is drawn,
     * at a cost a block with a million cells showed, seconds.
     */
    function watchLevel(block) {
      if (!block.vwGrows) return;
      level(block);
      settleArt();
      if (levelled && block.vwRight && (block.vwLeft || current.art)) levelled.observe(block.vwRight);
    }

    /* Piece [k] of the sheet on the page, put there in place of the block standing for it */
    function place(k) {
      var sheet = current;
      var piece = sheet.pieces[k];
      var block = sheet.block(k);
      if (block.parentNode === grid) return block;
      if (piece.stand && piece.stand.parentNode === grid) {
        watcher.unobserve(piece.stand);
        grid.replaceChild(block, piece.stand);
        watchLevel(block);
        var picked = cells.selected();
        if (picked && picked.sheet === sheet) cells.mark(true);
      }
      return block;
    }

    /*
     * Below Chromium 105 the app searches with Chromium's own find, which reads only what is on
     * the page (searchesInPage in WebViewFloor.kt), and an engine that old has no Highlight API,
     * which is how the page knows. There every piece goes onto the page, one at a time once the
     * first is up, so that search reaches every row, as it did when a sheet was drawn whole.
     */
    var fillAll = !(window.CSS && CSS.highlights);

    /* How many times a sheet has been shown, so a fill for one shown before stops */
    var shows = 0;

    function fill(sheet, run) {
      var pieces = sheet.pieces;
      var k = 1;
      (function next() {
        if (run !== shows) return;
        while (k < pieces.length && pieces[k].block && pieces[k].block.parentNode === grid) k++;
        if (k >= pieces.length) return;
        place(k++);
        setTimeout(next, 0);
      })();
    }

    /* A screen's height either side of the screen: a piece is drawn before it scrolls into view */
    var watcher = new IntersectionObserver(function (entries) {
      for (var i = 0; i < entries.length; i++) {
        if (entries[i].isIntersecting) place(entries[i].target.vwPiece);
      }
    }, { rootMargin: "100% 0px" });

    function sayShown() { vwTellApp("page " + (shown.indexOf(current) + 1) + " " + shown.length); }

    function show(sheet) {
      if (current === sheet) return;
      cells.clearSelection();
      current = sheet;
      cells.showing(sheet);
      shows++;
      sheet.lay(room());
      watcher.disconnect();
      if (levelled) levelled.disconnect();
      while (grid.lastChild && grid.lastChild !== probe) grid.removeChild(grid.lastChild);
      grid.className = sheet.style.grid ? "" : "vw-nogrid";
      grid.style.setProperty("--vw-rh", sheet.style.height + "px");
      root.dir = sheet.style.rtl ? "rtl" : "";
      var art = sheet.artBlock();
      var head = sheet.headBlock();
      if (head) {
        grid.appendChild(head);
        watchLevel(head);
      }
      sheet.pieces.forEach(function (piece, k) {
        if (k === 0) {
          grid.appendChild(sheet.block(0));
          watchLevel(piece.block);
          return;
        }
        // A stand-in, though the piece was drawn when the sheet was shown before or built off the page
        // for Find: put back, each would be levelled at once, the whole sheet laid out in one go. As
        // tall as the piece was last drawn, so that the page is as long as it was.
        var stand = document.createElement("div");
        stand.className = "vw-later";
        stand.style.height = (piece.block && piece.block.vwPx || sheet.piecePx(piece)) + "px";
        stand.style.width = sheet.fullWidth + "px";
        stand.vwPiece = k;
        piece.stand = stand;
        grid.appendChild(stand);
        watcher.observe(stand);
      });
      if (art) grid.appendChild(art);
      settleArt();
      if (fillAll && sheet.pieces.length > 1) fill(sheet, shows);
      var buttons = tabs.querySelectorAll("button");
      for (var i = 0; i < buttons.length; i++) {
        var on = buttons[i].vwSheet === sheet;
        buttons[i].classList.toggle("active", on);
        buttons[i].setAttribute("aria-selected", on ? "true" : "false");
        if (on && buttons[i].scrollIntoView) buttons[i].scrollIntoView({ block: "nearest", inline: "nearest" });
      }
      // The start of the sheet, which for one that runs right to left is at the right
      window.scrollTo(0, 0);
      held();
      if (spotMoved) spotMoved();
      sayShown();
      vwView.soon();
    }

    shown.forEach(function (sheet) {
      var b = document.createElement("button");
      b.textContent = sheet.name;
      b.setAttribute("role", "tab");
      b.vwSheet = sheet;
      if (sheet.style.tab) {
        b.style.setProperty("--vw-tab", "#" + sheet.style.tab);
        b.classList.add("vw-coloured");
      }
      b.onclick = function () { show(sheet); };
      tabs.appendChild(b);
    });
    // A CSV has the one sheet, named after nothing in the file
    tabs.hidden = csv && shown.length < 2;
    setZoom(zoom);
    /* The cell tapped, and the bar that shows it: see xlsx-cells.js */
    var cells = vwSheetCells(grid, bar, {
      zoom: function () { return zoom; },
      probe: probe,
      bottomRoom: bottomRoom,
      place: place,
      zoomedAt: function () { return zoomer.zoomedAt(); }
    });

    show(opening);

    /* ---------------------------------------------------------------------------------------
     * Zoom: see ZOOM_LEAST, and xlsx-zoom.js
     * ------------------------------------------------------------------------------------- */

    var zoomer = vwSheetZoomer(sheetDiv, {
      zoom: function () { return zoom; },
      setZoom: setZoom,
      phone: phone,
      rtl: function () { return !!(current && current.style.rtl); },
      fullWidth: function () { return current ? current.fullWidth : 0; },
      selected: cells.selected,
      putBack: cells.putBack
    });
    var under = zoomer.under, zoomTo = zoomer.zoomTo;

    /* For the tests, and for a device test, which can only say what the page says */
    window.vwSheetZoom = function (z, x, y) {
      if (z === undefined) return zoom;
      zoomTo(z, x === undefined ? innerWidth / 2 : x, y === undefined ? innerHeight / 2 : y, 0);
      return zoom;
    };
    window.vwSheetPlace = function (x, y) {
      var at = under(x, y);
      return [at.x, at.y];
    };

    addEventListener("resize", held);
    // The phone's navigation buttons hidden or shown again under the tabs
    addEventListener("vw-foot", bottomRoom);

    /*
     * Find reaches every row of every shown sheet, not only those drawn: see find.js. A sheet's
     * frozen rows are a part of their own, and each of its pieces another, read off the page until
     * it is put there.
     */
    var parts = null;

    /*
     * Draws every sheet's shapes and charts for the search to read, a few at a time: those of a sheet
     * not on the page in a box out of sight, since text is only laid out on the page. The search is
     * run again once they are there.
     */
    var artReading = false;
    function readArt() {
      var left = [];
      shown.forEach(function (sheet) {
        var layer = sheet.artBlock();
        if (layer) [].slice.call(layer.children).forEach(function (el) { if (!el.vwNear && left.length < ART_MOST_READ) left.push([el, sheet]); });
      });
      if (!left.length) return;
      artReading = true;
      var aside = document.createElement("div");
      aside.className = "vw-aside";
      document.body.appendChild(aside);
      (function next() {
        var some = left.splice(0, 8);
        if (!some.length) {
          aside.remove();
          artReading = false;
          vwFind.reread();
          return;
        }
        Promise.all(some.map(function (one) {
          var layer = one[0].parentNode;
          if (layer && !layer.parentNode) aside.appendChild(layer);
          one[0].vwNear = true;
          return vwDrawOver(one[0], one[1]);
        })).then(function () { setTimeout(next, 0); });
      })();
    }

    /* Every shown sheet laid out, the first time a search asks, which reads each one's styles */
    function partsOf() {
      if (parts) return parts;
      parts = [];
      shown.forEach(function (sheet) {
        sheet.lay(room());
        sheet.firstPart = parts.length;
        if (sheet.heads.length) parts.push({ sheet: sheet, piece: -1 });
        sheet.pieces.forEach(function (piece, k) { parts.push({ sheet: sheet, piece: k }); });
        // The words in what lies over the cells, after those in them
        if (sheet.artBlock()) parts.push({ sheet: sheet, piece: ART_PART });
      });
      readArt();
      return parts;
    }
    window.vwFindParts = {
      count: function () { return partsOf().length; },
      root: function (i) {
        var p = partsOf()[i];
        return p.piece === ART_PART ? p.sheet.artBlock() : p.piece < 0 ? p.sheet.headBlock() : p.sheet.block(p.piece);
      },
      show: function (i) {
        var p = partsOf()[i];
        if (p.sheet !== current) show(p.sheet);
        return p.piece === ART_PART ? current.artBlock() : p.piece < 0 ? current.headBlock() : place(p.piece);
      },
      busy: function () { return artReading; },
      shown: function () { partsOf(); return current.firstPart; },
      echo: vwCarriedRange,
      /* The sheet a part is of, for the list of what a search found */
      where: function (i) { var sheet = partsOf()[i].sheet; return { place: shown.indexOf(sheet) + 1, label: sheet.name || "" }; },
      drawn: function (i) {
        var p = partsOf()[i];
        if (p.sheet !== current) return false;
        var block = p.piece === ART_PART ? p.sheet.art : p.piece < 0 ? p.sheet.head : p.sheet.pieces[p.piece].block;
        return !!block && block.parentNode === grid;
      }
    };
    window.vwSheetHost = {
      go: function (n) { if (shown[n - 1]) show(shown[n - 1]); },
      goDown: function (n, past) {
        if (!shown[n - 1]) return;
        show(shown[n - 1]);
        var down = function () { window.scrollBy(0, sheetDiv.getBoundingClientRect().top + past * zoom - vwSpot.edge()); };
        down();
        // The rows on the way are drawn as they come on screen, and may be taller than was thought
        setTimeout(down, 120);
      },
      here: function () {
        var n = shown.indexOf(current) + 1, down = Math.max(0, Math.round(under(0, vwSpot.edge()).y));
        var words = [], block = document.elementFromPoint(innerWidth / 2, vwSpot.edge() + 60), row = block && block.closest("tr");
        if (row) [].some.call(row.cells, function (cell) { var t = cell.textContent.trim(); if (t) words.push(t); return words.length > 3; });
        return { place: n, down: down, text: words.join(" · ").slice(0, 120), label: current.name || "" };
      },
      /* In times the size a sheet opens at, which the app calls a hundred */
      zoom: function () { return zoom / phone; },
      zoomTo: function (to) {
        var wide = current.fullWidth * phone, z = to === "f" ? Math.min(1, innerWidth / Math.max(1, wide)) : Number(to) / 100;
        // About the first cell on screen, which stays where it is
        if (z > 0) zoomTo(z * phone, 0, 0, 0);
        vwView.soon();
      }
    };
    vwTellApp(vwContents(shown.map(function (sheet, i) { return { depth: 0, place: i + 1, title: sheet.name || "Sheet " + (i + 1) }; })).message);
    sayShown();
    vwStatusDone();
    held();

    if (spotAsked && spotAsked.past > 0 && !vwSpot.touched()) {
      // Pieces are drawn as they come on screen, and each may come out a little taller or
      // shorter than the stand-in it replaces, so the place is held while they settle
      var goTo = function () {
        if (current !== opening) return;
        var box = sheetDiv.getBoundingClientRect();
        window.scrollBy(0, box.top + spotAsked.past * zoom - vwSpot.edge());
      };
      goTo();
      vwSpot.hold(goTo, grid);
    }
    spotMoved = vwSpot.follow(function () {
      var down = Math.max(0, Math.round(under(0, vwSpot.edge()).y));
      if (current === firstSheet && down === 0) return [0, 0];
      return [shown.indexOf(current) + 1, down];
    });
  })
  .catch(function (e) { vwOpenFailed("This spreadsheet could not be opened", String(e && e.message || e)); });
