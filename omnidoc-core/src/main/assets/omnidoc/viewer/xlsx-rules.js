/*
 * Conditional formatting, which Excel works out from a sheet's values each time it opens one: a
 * cell highlighted for being over a limit, a scale of colours down a column, a bar the length of
 * its number, the top ten, duplicates, text containing a word, and a rule given as a formula, such as
 * =$D2="Done". Rules are read by xlsx-styles.js and applied here to the cells xlsx.js draws.
 *
 * A formula rule is worked out by a small evaluator of its own, for the comparisons, arithmetic and
 * functions such rules are written with; those that take ranges are in xlsx-calc.js, which works out
 * a workbook's own formulas with it too. A formula it does not know leaves its rule off the cells
 * rather than guessing.
 */

/* Excel's day nought, for a date compared with a number, and that of a workbook that counts from 1904 */
var VW_EPOCH = Date.UTC(1899, 11, 30);
var VW_EPOCH_1904 = Date.UTC(1904, 0, 1);

/*
 * The number Excel holds for a date SheetJS made of one. Excel counts a 29 February 1900 there never
 * was, and SheetJS makes up for it by giving anything before it, a time of day above all, a day later.
 */
function vwSerial(date, from1904) {
  if (from1904) return (date.getTime() - VW_EPOCH_1904) / 86400000;
  var days = (date.getTime() - VW_EPOCH) / 86400000;
  return days < 61 ? days - 1 : days;
}

/* A cell's value as a rule compares it: null for blank, a number for a date, an error as an object.
   The empty text a formula gives, as =IF(B2="","",B2*C2) does, is text, as Excel has it, not blank. */
function vwRuleValue(cell, sheet) {
  if (!cell || cell.t === "z" || cell.v === undefined || cell.v === null || (cell.v === "" && !cell.f)) return null;
  if (cell.t === "d" && cell.v instanceof Date) return vwSerial(cell.v, sheet.from1904);
  if (cell.t === "e") return { error: cell.w || "#N/A" };
  return cell.v;
}

/* The power of ten [v] is written with: 2 for 285, -1 for 0.285 */
function vwPowerOf(v) {
  return +v.toExponential(14).split("e")[1];
}

/*
 * [v], or a hair further from nought where it is a half at [decimals] places by the 15 digits Excel
 * keeps, for JavaScript and SheetJS to round it as Excel does: away from nought.
 */
function vwOffTie(v, decimals) {
  if (!v || !isFinite(v)) return v;
  var parts = v.toExponential(14).split("e"), digits = parts[0].replace(/\D/g, "");
  var kept = +parts[1] + 1 + decimals;
  if (!(kept >= 0) || !/^50*$/.test(digits.slice(kept))) return v;
  return Number(parts[0] + "5e" + parts[1]);
}

/* Excel's ROUND, to [decimals] places, which may be fewer than none */
function vwRound(v, decimals) {
  var f = Math.pow(10, Math.abs(decimals)), at = Math.abs(vwOffTie(v, decimals));
  var whole = Math.round(decimals < 0 ? at / f : at * f);
  if (!isFinite(whole)) return v;
  return (v < 0 ? -1 : 1) * (decimals < 0 ? whole * f : whole / f);
}

/* ---------------------------------------------------------------------------------------------
 * Formulas
 * --------------------------------------------------------------------------------------------- */

/* A formula's next token, read where the last left off; made when first asked for, for an engine too
   old for a sticky expression, which then draws no formula rule */
var VW_TOKEN = null;

/* A formula as a tree, or null for one the evaluator does not read */
function vwParseFormula(text) {
  text = String(text || "").replace(/^\s*=/, "");
  var tokens = [], at = 0;
  if (!VW_TOKEN) {
    try {
      var sheetName = "(?:(?:'((?:[^']|'')+)'|([A-Za-z_\\u00C0-\\uFFFF][\\w.\\u00C0-\\uFFFF]*))!)?", part = "\\$?[A-Za-z]{1,3}\\$?\\d+", word = "[A-Za-z_\\\\\\u00C0-\\uFFFF][\\w.\\\\\\u00C0-\\uFFFF]*";
      VW_TOKEN = new RegExp("\\s*(?:(\\d+(?:\\.\\d*)?(?:[eE][+-]?\\d+)?|\\.\\d+)(?![\\d:])|(\"(?:[^\"]|\"\")*\")|" +
        sheetName + "(?:(" + part + "(?::" + part + ")?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?\\d+:\\$?\\d+)(?![\\w(\\[!.])|(?:_xlfn\\.|_xlws\\.)*(" + word + ")\\s*\\(|" +
        "(TRUE|FALSE)\\b(?!\\()|(#(?:N/A|REF!|VALUE!|DIV/0!|NAME\\?|NUM!|NULL!))|(" + word + ")?\\[((?:[^\\[\\]']|'.|\\[(?:[^\\[\\]']|'.)*\\])*)\\]|(" + word + "))|(<=|>=|<>|[-+*\\/^&=<>(),%{};]))", "y");
    } catch (e) {
      return null;
    }
  }
  while (at < text.length) {
    if (/^\s+$/.test(text.slice(at))) break;
    VW_TOKEN.lastIndex = at;
    var m = VW_TOKEN.exec(text);
    if (!m) return null;
    at = VW_TOKEN.lastIndex;
    var on = m[3] !== undefined ? m[3].replace(/''/g, "'") : m[4];
    if (m[1]) tokens.push({ k: "num", v: parseFloat(m[1]) });
    else if (m[2]) tokens.push({ k: "str", v: m[2].slice(1, -1).replace(/""/g, '"') });
    else if (m[5]) tokens.push({ k: "ref", v: m[5], on: on });
    else if (m[6]) tokens.push({ k: "fn", v: m[6].toUpperCase() });
    else if (m[7]) tokens.push({ k: "bool", v: m[7].toUpperCase() === "TRUE" });
    else if (m[8]) tokens.push({ k: "err", v: { error: m[8] } });
    else if (m[10] !== undefined) tokens.push({ k: "part", name: m[9], v: m[10] });
    else if (m[11]) tokens.push({ k: "name", v: m[11], on: on });
    else tokens.push({ k: "op", v: m[12] });
  }
  var i = 0;
  function peek(v) { return tokens[i] && tokens[i].k === "op" && tokens[i].v === v; }
  function expect(v) {
    if (!peek(v)) throw new Error("expected " + v);
    i++;
  }
  function comparison() {
    var a = concat();
    while (tokens[i] && tokens[i].k === "op" && /^(=|<>|<|<=|>|>=)$/.test(tokens[i].v)) {
      var op = tokens[i++].v;
      a = { k: "op", op: op, a: a, b: concat() };
    }
    return a;
  }
  function concat() {
    var a = additive();
    while (peek("&")) { i++; a = { k: "op", op: "&", a: a, b: additive() }; }
    return a;
  }
  function additive() {
    var a = term();
    while (peek("+") || peek("-")) { var op = tokens[i++].v; a = { k: "op", op: op, a: a, b: term() }; }
    return a;
  }
  function term() {
    var a = power();
    while (peek("*") || peek("/")) { var op = tokens[i++].v; a = { k: "op", op: op, a: a, b: power() }; }
    return a;
  }
  function power() {
    var a = unary();
    while (peek("^")) { i++; a = { k: "op", op: "^", a: a, b: unary() }; }
    return a;
  }
  function unary() {
    if (peek("-")) { i++; return { k: "neg", a: unary() }; }
    if (peek("+")) { i++; return unary(); }
    var a = primary();
    while (peek("%")) { i++; a = { k: "op", op: "/", a: a, b: { k: "num", v: 100 } }; }
    return a;
  }
  function corner(text) {
    var m = /^(\$?)([A-Za-z]{0,3})(\$?)(\d*)$/.exec(text);
    // A whole row's column is under a $ that is the row's
    return { c: m[2] ? vwColumnOf(m[2].toUpperCase()) : null, r: m[4] ? +m[4] - 1 : null, absC: !!m[1], absR: !!m[3] || !m[2] && !!m[1] };
  }
  function primary() {
    var t = tokens[i++];
    if (!t) throw new Error("ends early");
    if (t.k !== "ref" && t.k !== "fn" && t.k !== "op") return t;
    if (t.k === "ref") {
      var ends = t.v.split(":").map(corner);
      if (ends[1]) return { k: "range", from: ends[0], to: ends[1], on: t.on };
      ends[0].k = "ref";
      ends[0].on = t.on;
      return ends[0];
    }
    if (t.k === "fn") {
      var args = [];
      if (!peek(")")) {
        // One left out, as in IF(A1,,2), is a blank
        var next = function () { return peek(",") || peek(")") ? { k: "blank", v: null } : comparison(); };
        args.push(next());
        while (peek(",")) { i++; args.push(next()); }
      }
      expect(")");
      return { k: "fn", name: t.v, args: args };
    }
    if (t.k === "op" && t.v === "{") {
      var rows = [[]];
      for (;;) {
        var part = unary();
        if (part.k === "neg" && part.a.k === "num") part = { k: "num", v: -part.a.v };
        if (part.v === undefined || part.k === "ref" || part.k === "name") throw new Error("not a constant");
        rows[rows.length - 1].push(part.v);
        if (peek(";")) rows.push([]);
        else if (!peek(",")) break;
        i++;
      }
      expect("}");
      return { k: "array", v: new VwArray(rows) };
    }
    if (t.k === "op" && t.v === "(") {
      var e = comparison();
      expect(")");
      return e;
    }
    throw new Error("unexpected " + t.v);
  }
  try {
    var tree = comparison();
    return i === tokens.length ? tree : null;
  } catch (e) {
    return null;
  }
}

/* Excel's order of types when two values of different kinds are compared */
function vwRuleKind(v) {
  return v === null ? 0 : typeof v === "number" ? 1 : typeof v === "string" ? 2 : typeof v === "boolean" ? 3 : 4;
}

/* -1, 0 or 1, as Excel compares two values: text without regard to case, a blank as 0 or "" */
function vwRuleCompare(a, b) {
  if (a === null && typeof b === "string") a = "";
  if (b === null && typeof a === "string") b = "";
  if (a === null && typeof b === "number") a = 0;
  if (b === null && typeof a === "number") b = 0;
  if (a === null && typeof b === "boolean") a = false;
  if (b === null && typeof a === "boolean") b = false;
  var ka = vwRuleKind(a), kb = vwRuleKind(b);
  if (ka !== kb) return ka < kb ? -1 : 1;
  if (typeof a === "string") {
    a = a.toLowerCase();
    b = b.toLowerCase();
  }
  // By the fifteen digits Excel keeps: 0.1 + 0.2 is 0.3
  if (typeof a === "number" && Math.abs(a - b) <= Math.abs(a) * 1e-15 * 4) return 0;
  return a < b ? -1 : a > b ? 1 : 0;
}

function vwRuleNumber(v) {
  if (v === null || v === false) return 0;
  if (v === true) return 1;
  if (typeof v === "number") return v;
  if (typeof v === "string" && /^\s*-?\d+(\.\d+)?\s*$/.test(v)) return parseFloat(v);
  throw new Error("not a number");
}

function vwRuleText(v) {
  if (v === null) return "";
  if (v === true) return "TRUE";
  if (v === false) return "FALSE";
  if (typeof v === "object") return v.error;
  return String(v);
}

/* A formula, or a part of one, OmniDoc does not work out: its rule is left off, not taken for an error */
function VwUnknown(what) { this.what = what; }

/* An error an argument gave, carried out of its function as the function's value, as Excel carries one */
function VwCarried(error) { this.error = error; }

function vwIsError(v) {
  return typeof v === "object" && v !== null && v.error !== undefined;
}

function vwTruthy(v) {
  if (typeof v === "boolean") return v;
  if (typeof v === "number") return v !== 0;
  return false;
}

/*
 * A formula's value at row [r] and column [c] of [sheet], where the rule it belongs to begins at
 * [origin], which its relative references count from, as Excel counts them.
 */
function vwEvaluate(node, sheet, r, c, origin) {
  function value(n) { return vwEvaluate(n, sheet, r, c, origin); }
  // A range where one value is wanted is its cell in line with the formula's, but in an array formula every one in turn
  function one(v) {
    return vwIsMany(v) ? vwMeeting(v, r, c) : v;
  }
  var many = sheet.book && sheet.book.array;
  switch (node.k) {
    case "num": case "str": case "bool": case "err": case "blank": case "array": return node.v;
    case "neg": var x = value(node.a);
      if (many && vwIsMany(x)) return vwEachOf(sheet, [x], function (v) { return vwIsError(v[0]) ? v[0] : typeof v[0] === "string" ? { error: "#VALUE!" } : -vwRuleNumber(v[0]); });
      x = one(x); return vwIsError(x) ? x : -vwRuleNumber(x);
    case "ref": {
      var row = node.absR ? node.r : node.r + r - origin.r, col = node.absC ? node.c : node.c + c - origin.c;
      if (row < 0 || col < 0) throw new Error("off the sheet");
      return vwCellValue(vwSheetNamed(node.on, sheet), row, col);
    }
    case "range": {
      var a0 = node.from, b0 = node.to, on = vwSheetNamed(node.on, sheet), down = r - origin.r, along = c - origin.c;
      var r0 = a0.r === null ? 0 : a0.absR ? a0.r : a0.r + down, r1 = b0.r === null ? 1048575 : b0.absR ? b0.r : b0.r + down;
      var c0 = a0.c === null ? 0 : a0.absC ? a0.c : a0.c + along, c1 = b0.c === null ? 16383 : b0.absC ? b0.c : b0.c + along;
      if (r0 < 0 || r1 < 0 || c0 < 0 || c1 < 0) throw new Error("off the sheet");
      return new VwRange(on, r0, c0, r1, c1);
    }
    case "name": return vwNamed(node.v, vwSheetNamed(node.on, sheet), r, c);
    case "part": return vwTablePart(node.name, node.v, sheet, r, c);
    case "op": {
      var a = value(node.a), b = value(node.b);
      if (many && (vwIsMany(a) || vwIsMany(b))) {
        return vwEachOf(sheet, [a, b], function (v) {
          try {
            return vwEvaluate({ k: "op", op: node.op, a: { k: "num", v: v[0] }, b: { k: "num", v: v[1] } }, sheet, r, c, origin);
          } catch (e) {
            if (e instanceof VwUnknown) throw e;
            return { error: "#VALUE!" };
          }
        });
      }
      a = one(a);
      b = one(b);
      if (typeof a === "object" && a !== null) return a;
      if (typeof b === "object" && b !== null) return b;
      switch (node.op) {
        case "=": return vwRuleCompare(a, b) === 0;
        case "<>": return vwRuleCompare(a, b) !== 0;
        case "<": return vwRuleCompare(a, b) < 0;
        case "<=": return vwRuleCompare(a, b) <= 0;
        case ">": return vwRuleCompare(a, b) > 0;
        case ">=": return vwRuleCompare(a, b) >= 0;
        case "&": return vwRuleText(a) + vwRuleText(b);
        case "+": return vwRuleNumber(a) + vwRuleNumber(b);
        case "-": return vwRuleNumber(a) - vwRuleNumber(b);
        case "*": return vwRuleNumber(a) * vwRuleNumber(b);
        case "/": return vwRuleNumber(b) === 0 ? { error: "#DIV/0!" } : vwRuleNumber(a) / vwRuleNumber(b);
        case "^": return Math.pow(vwRuleNumber(a), vwRuleNumber(b));
      }
      throw new VwUnknown("operator");
    }
    case "fn":
      if (/^(SUMPRODUCT|MMULT)$/.test(node.name) && sheet.book && !many) {
        // Its arguments are arrays whatever the formula is
        sheet.book.array = true;
        try {
          return vwFunction(node, value, one, r, c, origin, sheet);
        } finally {
          sheet.book.array = false;
        }
      }
      var each = many && (VW_OF_ONE.test(node.name) || node.name === "COUNTIF" || node.name === "SUMIF") || /^(LARGE|SMALL)$/.test(node.name);
      if (each) {
        // The range COUNTIF looks through is a range still; what it looks for may be several
        var keep = /^(COUNTIF|SUMIF|LARGE|SMALL)$/.test(node.name) ? 1 : -1, got = node.args.map(function (a, k) { return keep < 0 || k === keep ? value(a) : null; });
        if (got.some(vwIsMany)) {
          return vwEachOf(sheet, got, function (v) {
            var args = node.args.map(function (a, k) { return keep < 0 || k === keep ? { k: "num", v: v[k] } : a; });
            try {
              return one(vwFunction({ k: "fn", name: node.name, args: args }, value, one, r, c, origin, sheet));
            } catch (e) {
              if (e instanceof VwUnknown) throw e;
              return { error: "#VALUE!" };
            }
          });
        }
      }
      return vwFunction(node, value, one, r, c, origin, sheet);
  }
  throw new VwUnknown("node");
}

/* The functions rules are written with */
function vwFunction(node, value, one, r, c, origin, sheet) {
  var args = node.args, n = args.length, many = sheet.book && sheet.book.array, epoch = sheet.from1904 ? VW_EPOCH_1904 : VW_EPOCH;
  // An error an argument gives is the function's value, as in Excel, but for the IS functions, which ask
  function arg(k) {
    var v = value(args[k]);
    // Several values where one is wanted, in a function not worked out for each: better left than guessed at
    if ((v instanceof VwArray || many && v instanceof VwRange) && v.rows * v.columns > 1) throw new VwUnknown("array");
    v = one(v); if (vwIsError(v)) throw new VwCarried(v); return v; }
  function asked(k) {
    try {
      return one(value(args[k]));
    } catch (err) {
      if (err instanceof VwUnknown) throw err;
      return { error: "#VALUE!" };
    }
  }
  function truths(any) {
    var found = !any;
    args.forEach(function (a) {
      var v = value(a);
      (vwIsMany(v) ? v.list().map(function (e) { return e[0]; }) : [v]).forEach(function (q) {
        if (vwIsError(q)) throw new VwCarried(q);
        if (typeof q !== "string" && vwTruthy(q) === any) found = any;
      });
    });
    return n > 0 && found;
  }
  function text(k) { return vwRuleText(arg(k)); }
  function num(k) { return vwRuleNumber(arg(k)); }
  var today = Math.floor((Date.now() - new Date().getTimezoneOffset() * 60000 - epoch) / 86400000);
  try {
    switch (node.name) {
      // Every argument worked out, as Excel does, so that an error in any is the answer
      case "AND": case "OR": return truths(node.name === "OR");
      case "NOT": return !vwTruthy(arg(0));
      case "IF": return vwTruthy(arg(0)) ? (n > 1 ? arg(1) : true) : (n > 2 ? arg(2) : false);
      case "ISBLANK": return asked(0) === null;
      case "ISNUMBER": return typeof asked(0) === "number";
      case "ISTEXT": return typeof asked(0) === "string";
      case "ISERROR": return vwIsError(asked(0));
      case "ISERR": var er = asked(0); return vwIsError(er) && er.error !== "#N/A";
      case "ISNA": var na = asked(0); return vwIsError(na) && na.error === "#N/A";
      case "ISEVEN": return Math.floor(Math.abs(num(0))) % 2 === 0;
      case "ISODD": return Math.floor(Math.abs(num(0))) % 2 === 1;
      case "MOD": var d = num(1); return d === 0 ? { error: "#DIV/0!" } : num(0) - d * Math.floor(num(0) / d);
      case "ROW": var inRow = n && args[0].k !== "ref" ? value(args[0]) : null; if (inRow instanceof VwRange && many && inRow.rows > 1) return new VwArray(Array.from({ length: Math.min(inRow.rows, 20000) }, function (q, k) { return [inRow.r0 + k + 1]; })); if (inRow instanceof VwRange) return inRow.r0 + 1; return n && args[0].k === "ref" ? (args[0].absR ? args[0].r : args[0].r + r - origin.r) + 1 : r + 1;
      case "COLUMN": var inColumn = n && args[0].k !== "ref" ? value(args[0]) : null; if (inColumn instanceof VwRange && many && inColumn.columns > 1) return new VwArray([Array.from({ length: inColumn.columns }, function (q, k) { return inColumn.c0 + k + 1; })]); if (inColumn instanceof VwRange) return inColumn.c0 + 1; return n && args[0].k === "ref" ? (args[0].absC ? args[0].c : args[0].c + c - origin.c) + 1 : c + 1;
      case "ABS": return Math.abs(num(0));
      case "INT": return Math.floor(num(0));
      case "ROUND": return vwRound(num(0), n > 1 ? Math.trunc(num(1)) : 0);
      case "LEN": return text(0).length;
      case "LEFT": return text(0).slice(0, n > 1 ? num(1) : 1);
      case "RIGHT": var t = text(0), k = n > 1 ? num(1) : 1; return k > 0 ? t.slice(-k) : "";
      case "MID": return text(0).substr(num(1) - 1, num(2));
      case "UPPER": return text(0).toUpperCase();
      case "LOWER": return text(0).toLowerCase();
      case "TRIM": return text(0).replace(/\s+/g, " ").replace(/^ | $/g, "");
      case "EXACT": return text(0) === text(1);
      case "SEARCH": case "FIND": {
        var within = text(1), sought = text(0), from = n > 2 ? num(2) - 1 : 0;
        var where = node.name === "SEARCH" ? within.toLowerCase().indexOf(sought.toLowerCase(), from) : within.indexOf(sought, from);
        return where < 0 ? { error: "#VALUE!" } : where + 1;
      }
      case "TODAY": return today;
      case "NOW": return (Date.now() - new Date().getTimezoneOffset() * 60000 - epoch) / 86400000;
      case "DATE": return (Date.UTC(num(0), num(1) - 1, num(2)) - epoch) / 86400000;
      case "YEAR": return new Date(epoch + num(0) * 86400000).getUTCFullYear();
      case "MONTH": return new Date(epoch + num(0) * 86400000).getUTCMonth() + 1;
      case "DAY": return new Date(epoch + num(0) * 86400000).getUTCDate();
      case "WEEKDAY": {
        // Its second argument says which day is the first, and 3 counts Monday as nought
        var kind = n > 1 ? Math.trunc(num(1)) : 1, day = new Date(epoch + num(0) * 86400000).getUTCDay();
        if (kind === 3) return (day + 6) % 7;
        if (!(kind === 1 || kind === 2 || (kind >= 11 && kind <= 17))) return { error: "#NUM!" };
        return (day + 7 - (kind > 10 ? kind - 10 : kind - 1) % 7) % 7 + 1;
      }
    }
    return vwCalcFunction(node.name, n, function (k) { return value(args[k]); }, arg, asked, num, text, sheet, r, c, epoch);
  } catch (err) {
    if (err instanceof VwCarried) return err.error;
    throw err;
  }
}

/* ---------------------------------------------------------------------------------------------
 * Rules
 * --------------------------------------------------------------------------------------------- */

/* PERCENTILE.INC of sorted [values] at [p] from 0 to 1 */
function vwPercentile(values, p) {
  if (!values.length) return 0;
  var at = (values.length - 1) * Math.min(1, Math.max(0, p)), lo = Math.floor(at);
  return lo + 1 < values.length ? values[lo] + (values[lo + 1] - values[lo]) * (at - lo) : values[lo];
}

/* A colour scale's or a data bar's threshold, over the rule's numbers, sorted */
function vwThreshold(cfvo, values, sheet, origin) {
  var low = values[0], high = values[values.length - 1], v = /^\s*-?[\d.]+(e[+-]?\d+)?\s*$/i.test(cfvo.val) ? parseFloat(cfvo.val) : NaN;
  switch (cfvo.type) {
    case "min": return low;
    case "max": return high;
    // Excel 2010's automatic ends: a bar starts at nought, unless a value is below it
    case "autoMin": return Math.min(0, low);
    case "autoMax": return Math.max(0, high);
    case "num": return isNaN(v) ? vwFormulaConstant(cfvo.val, sheet, origin) : v;
    case "percent": return low + (high - low) * (isNaN(v) ? cfvo.val ? vwFormulaConstant(cfvo.val, sheet, origin) : 0 : v) / 100;
    case "percentile": return vwPercentile(values, (isNaN(v) ? 50 : v) / 100);
    case "formula": return vwFormulaConstant(cfvo.val, sheet, origin);
  }
  return low;
}

function vwFormulaConstant(text, sheet, origin) {
  var tree = vwParseFormula(text);
  if (!tree) throw new Error("formula");
  return vwRuleNumber(vwEvaluate(tree, sheet, origin.r, origin.c, origin));
}

/* The colour at [v] between a colour scale's thresholds */
function vwScaleColour(v, stops, colours) {
  if (v <= stops[0]) return colours[0];
  for (var k = 1; k < stops.length; k++) {
    if (v <= stops[k]) {
      var span = stops[k] - stops[k - 1];
      return vwBlend(colours[k - 1], colours[k], span > 0 ? (v - stops[k - 1]) / span : 1);
    }
  }
  return colours[colours.length - 1];
}

/* A value as the key duplicates are counted by: text without regard to case */
function vwRuleKey(v) {
  return typeof v === "string" ? "s" + v.toLowerCase() : typeof v + String(v);
}

/* How many parts a formula has, as a measure of the work of working it out */
function vwNodes(node) {
  if (!node) return 0;
  var n = 1 + vwNodes(node.a) + vwNodes(node.b);
  for (var k = 0; node.args && k < node.args.length; k++) n += vwNodes(node.args[k]);
  return n;
}

/* Each cell of [ranges] that is drawn, for [fn], row by row */
function vwEachCell(ranges, sheet, fn) {
  for (var q = 0; q < ranges.length; q++) {
    var g = ranges[q];
    for (var r = g.s.r; r <= Math.min(g.e.r, sheet.lastRow); r++) {
      for (var c = g.s.c; c <= Math.min(g.e.c, sheet.lastCol); c++) fn(r, c);
    }
  }
}

/*
 * For a rule, a test of a cell: true where its look applies, an object of what it gives where it
 * gives the cell something of its own, a colour or a bar, and false where it does not apply. Null
 * for a rule OmniDoc does not draw. The test's size is the parts of formula it works out a cell.
 */
function vwRuleTest(rule, sheet) {
  var test = vwRuleTestOf(rule, sheet);
  if (test && !test.size) test.size = 1;
  return test;
}

function vwRuleTestOf(rule, sheet) {
  // The top left of all its ranges together, whichever of them the file names first
  var origin = rule.ranges.reduce(function (at, range) {
    return { r: Math.min(at.r, range.s.r), c: Math.min(at.c, range.s.c) };
  }, rule.ranges[0].s);
  function numbers() {
    var out = [];
    vwEachCell(rule.ranges, sheet, function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      if (typeof v === "number") out.push(v);
    });
    return out.sort(function (x, y) { return x - y; });
  }
  var type = rule.type, text = (rule.text || "").toLowerCase();
  if (type === "cellIs") {
    var trees = rule.formulas.map(vwParseFormula);
    if (!trees.length || trees.some(function (t) { return !t; })) return null;
    var compared = function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      if (typeof v === "object" && v !== null) return false;
      var a = vwEvaluate(trees[0], sheet, r, c, origin), b = trees[1] ? vwEvaluate(trees[1], sheet, r, c, origin) : null;
      if (vwIsError(a) || vwIsError(b)) return false;
      switch (rule.operator) {
        case "between": case "notBetween":
          var lo = vwRuleCompare(a, b) <= 0 ? a : b, hi = lo === a ? b : a;
          var inside = vwRuleCompare(v, lo) >= 0 && vwRuleCompare(v, hi) <= 0;
          return rule.operator === "between" ? inside : !inside;
        case "equal": return vwRuleCompare(v, a) === 0;
        case "notEqual": return vwRuleCompare(v, a) !== 0;
        case "greaterThan": return vwRuleCompare(v, a) > 0;
        case "lessThan": return vwRuleCompare(v, a) < 0;
        case "greaterThanOrEqual": return vwRuleCompare(v, a) >= 0;
        case "lessThanOrEqual": return vwRuleCompare(v, a) <= 0;
      }
      return false;
    };
    compared.size = trees.reduce(function (sum, t) { return sum + vwNodes(t); }, 1);
    return compared;
  }
  if (type === "expression") {
    var tree = vwParseFormula(rule.formulas[0]);
    if (!tree) return null;
    var worked = function (r, c) { return vwTruthy(vwEvaluate(tree, sheet, r, c, origin)); };
    worked.size = vwNodes(tree);
    return worked;
  }
  if (type === "colorScale" || type === "dataBar") {
    var values = numbers();
    if (!values.length || !rule.cfvos || rule.cfvos.length < 2 || !rule.colours || !rule.colours.length) return null;
    var stops = rule.cfvos.map(function (cfvo) { return vwThreshold(cfvo, values, sheet, origin); });
    if (type === "colorScale") {
      // Nor one with a colour the file does not make out, automatic or past the end of its theme
      if (rule.colours.length !== stops.length || rule.colours.indexOf(null) >= 0) return null;
      return function (r, c) {
        var v = vwRuleValue(sheet.cell(r, c), sheet);
        return typeof v === "number" ? { fill: vwScaleColour(v, stops, rule.colours) } : false;
      };
    }
    var low = stops[0], high = stops[stops.length - 1], lengths = rule.lengths || [10, 90], look = rule.bar;
    // Where bars start: with values either side of nought, there, or in the middle, as the rule says
    var axis = look.axis === "none" || (low >= 0 && look.axis !== "middle") ? null : look.axis === "middle" ? 50 : high <= 0 ? 100 : Math.round(-low / (high - low) * 100);
    return function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      if (typeof v !== "number") return false;
      var under = axis !== null && v < 0, held = Math.min(high, Math.max(low, v)), from = 0, to;
      if (axis === null) {
        // Excel 2007's bars run from a tenth of the cell to nine tenths; newer ones say, often all of it
        to = Math.round(lengths[0] + (lengths[1] - lengths[0]) * (high > low ? (held - low) / (high - low) : 1));
      } else {
        from = axis;
        to = Math.round(under ? axis - axis * (low < 0 ? held / low : 0) : axis + (100 - axis) * (high > 0 ? held / high : 0));
      }
      return {
        bar: { colour: under && look.below || rule.colours[0], from: from, to: to, solid: look.solid, edge: under ? look.belowEdge : look.edge, axis: axis, axisInk: look.axisInk, left: look.left },
        alone: rule.alone, key: "b" + [from, to, under].join()
      };
    };
  }
  if (type === "iconSet") {
    var sorted0 = numbers(), set = rule.icons, count0 = rule.cfvos.length;
    if (!sorted0.length || !count0) return null;
    var marks = rule.cfvos.map(function (cfvo) { return vwThreshold(cfvo, sorted0, sheet, origin); });
    return function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet), at = 0;
      if (typeof v !== "number") return false;
      for (var i = 1; i < count0; i++) if (rule.cfvos[i].over ? v > marks[i] : v >= marks[i]) at = i;
      if (set.back) at = count0 - 1 - at;
      return { icon: set.own && set.own[at] ? set.own[at] : [set.set, at], alone: rule.alone, key: "i" + at };
    };
  }
  if (type === "top10") {
    var sorted = numbers();
    if (!sorted.length) return null;
    var count = rule.percent ? Math.max(1, Math.floor(sorted.length * rule.rank / 100)) : Math.min(rule.rank, sorted.length);
    var edge = rule.bottom ? sorted[count - 1] : sorted[sorted.length - count];
    return function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      return typeof v === "number" && (rule.bottom ? v <= edge : v >= edge);
    };
  }
  if (type === "aboveAverage") {
    var all = numbers();
    if (!all.length) return null;
    var mean = all.reduce(function (s, v) { return s + v; }, 0) / all.length;
    var sd = Math.sqrt(all.reduce(function (s, v) { return s + (v - mean) * (v - mean); }, 0) / Math.max(1, all.length - 1));
    var limit = mean + (rule.above ? 1 : -1) * rule.deviations * sd;
    return function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      if (typeof v !== "number") return false;
      return rule.above ? (rule.equal ? v >= limit : v > limit) : (rule.equal ? v <= limit : v < limit);
    };
  }
  if (type === "duplicateValues" || type === "uniqueValues") {
    var seen = {};
    vwEachCell(rule.ranges, sheet, function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      // A formula's empty text is not counted, as blanks are not
      if (v === null || v === "") return;
      var key = vwRuleKey(v);
      seen[key] = (seen[key] || 0) + 1;
    });
    return function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      if (v === null || v === "") return false;
      return type === "duplicateValues" ? seen[vwRuleKey(v)] > 1 : seen[vwRuleKey(v)] === 1;
    };
  }
  if (type === "containsText" || type === "notContainsText" || type === "beginsWith" || type === "endsWith") {
    return function (r, c) {
      var v = vwRuleText(vwRuleValue(sheet.cell(r, c), sheet)).toLowerCase();
      if (type === "containsText") return v.indexOf(text) >= 0;
      if (type === "notContainsText") return v.indexOf(text) < 0;
      if (type === "beginsWith") return v.slice(0, text.length) === text;
      return text.length <= v.length && v.slice(v.length - text.length) === text;
    };
  }
  if (type === "containsBlanks" || type === "notContainsBlanks") {
    return function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      var blank = v === null || (typeof v === "string" && !v.trim());
      return type === "containsBlanks" ? blank : !blank;
    };
  }
  if (type === "containsErrors" || type === "notContainsErrors") {
    return function (r, c) {
      var v = vwRuleValue(sheet.cell(r, c), sheet);
      var error = typeof v === "object" && v !== null;
      return type === "containsErrors" ? error : !error;
    };
  }
  return null;
}

/* How much formula work a sheet's rules may take, in parts of formulas worked out over its cells.
   Past it a rule is left off: one long formula over a long sheet took minutes. */
var VW_RULE_WORK = 1e7;

/*
 * What a sheet's conditional formatting gives each of its cells, by row and then column, as
 * { fill, ink, b, i, u, s, borders, bar, icon, alone }, alone where its value is not to show: the
 * first rule, by Excel's priority, to set a thing for a cell sets it, and a rule that stops when it is true stops the rest after it for that cell. Null for a sheet
 * with none. Only the cells drawn are looked at: a rule over whole columns is a million rows long.
 * Cells a rule gives the same, and nothing else, share one object, so that a rule over a sheet of a
 * million cells costs a reference a cell.
 */
function vwConditional(sheet) {
  var rules = sheet.style.rules;
  if (!rules || !rules.length) return null;
  var rows = [], any = false, work = 0;
  if (sheet.book) sheet.book.work = 0;
  for (var k = 0; k < rules.length; k++) {
    var rule = rules[k], count = 0;
    vwEachRange(rule.ranges, sheet, function (cells) { count += cells; });
    // A rule's test may read every cell it covers before it is applied, as a colour scale's does
    if (!count || work + count > VW_RULE_WORK) continue;
    var test;
    try {
      test = vwRuleTest(rule, sheet);
    } catch (e) {
      test = null;
    }
    if (!test || work + count * test.size > VW_RULE_WORK) continue;
    work += count * test.size;
    if (vwRuleApply(rule, test, sheet, rows)) any = true;
  }
  return any ? rows : null;
}

/* The number of drawn cells in each of [ranges], for [fn] */
function vwEachRange(ranges, sheet, fn) {
  for (var q = 0; q < ranges.length; q++) {
    var g = ranges[q];
    var down = Math.min(g.e.r, sheet.lastRow) - g.s.r + 1, across = Math.min(g.e.c, sheet.lastCol) - g.s.c + 1;
    if (down > 0 && across > 0) fn(down * across);
  }
}

/* [rule], whose test is [test], laid over what the rules before it gave each cell in [rows]: whether it gave any */
function vwRuleApply(rule, test, sheet, rows) {
  var made = {}, gave = false;
  vwEachCell(rule.ranges, sheet, function (r, c) {
    var row = rows[r], state = row && row[c];
    if (state && state.stopped) return;
    var result;
    try {
      result = test(r, c);
    } catch (e) {
      result = false;
    }
    if (!result) return;
    gave = true;
    if (!state) {
      var key = result === true ? "" : result.key || "f" + result.fill;
      (row || (rows[r] = []))[c] = made[key] || (made[key] = vwRuleAdd({ shared: true }, rule, result));
      return;
    }
    // Shared with other cells, so copied before this rule adds to it
    if (state.shared) {
      var own = {};
      for (var field in state) if (state.hasOwnProperty(field) && field !== "shared") own[field] = state[field];
      state = row[c] = own;
    }
    vwRuleAdd(state, rule, result);
  });
  return gave;
}

/* [state] with what [result] of [rule] gives a cell that no rule before it has */
function vwRuleAdd(state, rule, result) {
  if (result === true) {
    var look = rule.look || {};
    for (var field in look) {
      if (look.hasOwnProperty(field) && state[field] === undefined) state[field] = look[field];
    }
  } else if (result.fill && state.fill === undefined) {
    state.fill = result.fill;
  } else {
    if (result.bar && state.bar === undefined) state.bar = result.bar;
    if (result.icon && state.icon === undefined) state.icon = result.icon;
    if (result.alone) state.alone = true;
  }
  if (rule.stop) state.stopped = true;
  return state;
}
