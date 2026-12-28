/*
 * Formulas worked out from other cells. Excel saves each formula's last result beside it, and that is
 * what is shown; but a workbook a program wrote, a report from a website among them, often has none,
 * or a nought in its place, and would show empty totals. Those are worked out here, with the same
 * reader and evaluator as conditional formatting's rules: see xlsx-rules.js. A formula with anything
 * in it that is not known here is left as the file has it, never guessed at.
 */

/* How much there is time for, in cells read and formulas worked out, on opening a workbook */
var VW_CALC_MOST = 3e6;
var VW_CALC_MS = 2500;

/* How far one formula may lead to another in one go: a column that adds to the row above it is long */
var VW_CALC_DEEP = 200;

/* A range of cells of a sheet, cut off at the last cell the sheet has */
function VwRange(sheet, r0, c0, r1, c1) {
  this.sheet = sheet;
  this.r0 = Math.min(r0, r1);
  this.c0 = Math.min(c0, c1);
  this.r1 = Math.max(r0, r1);
  this.c1 = Math.max(c0, c1);
  this.rows = this.r1 - this.r0 + 1;
  this.columns = this.c1 - this.c0 + 1;
}

/* The value at a place in the range, worked out first where the file has none for it */
VwRange.prototype.at = function (r, c) {
  return r < this.rows && c < this.columns ? vwCellValue(this.sheet, this.r0 + r, this.c0 + c) : null;
};

/* Its values that are not blank, as [value, row, column], kept for the next formula that asks for them */
VwRange.prototype.list = function () {
  var kept = this.sheet.book.ranges, key = [this.sheet.index, this.r0, this.c0, this.r1, this.c1].join();
  if (kept[key]) return kept[key];
  var out = [], data = this.sheet.data, book = this.sheet.book;
  for (var r = this.r0; r <= this.r1 && r < data.length; r++) {
    var row = data[r];
    if (!row) continue;
    for (var c = this.c0; c <= this.c1 && c < row.length; c++) {
      if (!row[c]) continue;
      if (++book.work > VW_CALC_MOST) throw new VwUnknown("too much");
      var v = vwCellValue(this.sheet, r, c);
      if (v !== null) out.push([v, r - this.r0, c - this.c0]);
    }
  }
  return kept[key] = out;
};

/* Values worked out over a range, or written in the formula as {1,2;3,4}, that stand as a range does: a list of rows */
function VwArray(rows) {
  this.grid = rows;
  this.rows = rows.length;
  this.columns = rows.length ? rows[0].length : 0;
  this.r0 = this.c0 = 0;
  this.sheet = { data: rows };
}
VwArray.prototype.at = function (r, c) {
  return r < this.rows && c < this.columns ? this.grid[r][c] : null;
};
VwArray.prototype.list = function () {
  var out = [];
  this.grid.forEach(function (row, r) { row.forEach(function (v, c) { if (v !== null) out.push([v, r, c]); }); });
  return out;
};

function vwIsMany(v) {
  return v instanceof VwRange || v instanceof VwArray;
}

/* [fn] of each set of values at the same place in [sides], one value or one row or column serving for all */
function vwEachOf(sheet, sides, fn) {
  var rows = 1, columns = 1, book = sheet.book;
  sides.forEach(function (v) {
    if (!vwIsMany(v)) return;
    // Whole columns are read no further than their sheet goes
    rows = Math.max(rows, Math.min(v.rows, Math.max(1, v.sheet.data.length - v.r0)));
    columns = Math.max(columns, v.columns > 1000 ? 1000 : v.columns);
  });
  var out = [];
  for (var r = 0; r < rows; r++) {
    out.push([]);
    for (var c = 0; c < columns; c++) {
      if (book && (book.work += sides.length) > VW_CALC_MOST) throw new VwUnknown("too much");
      out[r].push(fn(sides.map(function (v) {
        if (!vwIsMany(v)) return v;
        if ((v.rows > 1 && r >= v.rows) || (v.columns > 1 && c >= v.columns)) return { error: "#N/A" };
        return v.at(v.rows > 1 ? r : 0, v.columns > 1 ? c : 0);
      })));
    }
  }
  return new VwArray(out);
}

/* The functions of one value, which in an array formula are worked out for each value of a range they are given */
var VW_OF_ONE = /^(IF|IFERROR|IFNA|NOT|IS[A-Z]+|MOD|ABS|INT|ROUND|ROUNDUP|ROUNDDOWN|TRUNC|CEILING|FLOOR|MROUND|SQRT|POWER|QUOTIENT|EXP|LN|LOG|LOG10|SIGN|SIN|COS|TAN|LEN|LEFT|RIGHT|MID|UPPER|LOWER|TRIM|EXACT|SEARCH|FIND|SUBSTITUTE|REPLACE|REPT|PROPER|CHAR|TEXT|VALUE|YEAR|MONTH|DAY|WEEKDAY|HOUR|MINUTE|SECOND|DATE|TIME|EDATE|EOMONTH|DAYS|DATEDIF)$/;

/* A cell's value for a formula, which is a formula's own worked out first where it is still to be */
function vwCellValue(sheet, r, c) {
  var waiting = sheet.waiting && sheet.waiting[r + "," + c];
  // A cell of an array formula's is worked out with the first of them, which has the formula
  if (waiting && waiting.of) vwWorkOut(sheet, waiting.of.r, waiting.of.c, sheet.waiting[waiting.of.r + "," + waiting.of.c]);
  else if (waiting) vwWorkOut(sheet, r, c, waiting);
  return vwRuleValue(sheet.cell(r, c), sheet);
}

/* The sheet a formula names, or the one it is in */
function vwSheetNamed(name, sheet) {
  if (name === undefined) return sheet;
  var found = sheet.book && sheet.book.byName[String(name).toLowerCase()];
  if (!found) throw new VwUnknown("sheet");
  return found;
}

/* The range a name such as Rate or a table's name gives, or the value */
function vwNamed(name, sheet, r, c) {
  var book = sheet.book, key = name.toLowerCase(), found = book && (book.names[sheet.index + "!" + key] || book.names["!" + key]);
  if (found) {
    if (found.tree === undefined) found.tree = vwParseFormula(found.text);
    if (!found.tree || found.busy) throw new VwUnknown("name");
    found.busy = true;
    try {
      return vwEvaluate(found.tree, sheet, r, c, { r: r, c: c });
    } finally {
      found.busy = false;
    }
  }
  return vwTablePart(name, "", sheet, r, c);
}

/* A part of a table, as Orders[Price], [@Price] or Orders[[#Totals],[Price]] names one */
function vwTablePart(name, inside, sheet, r, c) {
  var all = sheet.book ? sheet.book.tables : [], key = name && name.toLowerCase();
  var table = all.filter(function (t) {
    return name ? t.name.toLowerCase() === key : t.sheet === sheet && r >= t.range.s.r && r <= t.range.e.r && c >= t.range.s.c && c <= t.range.e.c;
  })[0];
  if (!table) throw new VwUnknown("table");
  var g = table.range, from = g.s.r + table.header, to = g.e.r - table.totals, columns = [], text = inside.trim();
  var here = text.charAt(0) === "@";
  if (here) text = text.slice(1);
  var parts = /\[/.test(text) ? text.match(/\[(?:[^\[\]']|'.)*\]|:/g).map(function (p) { return p === ":" ? p : p.slice(1, -1); }) : text ? [text] : [];
  parts.forEach(function (part) {
    if (part === ":") return;
    if (/^#/.test(part)) {
      if (/^#this row$/i.test(part)) here = true;
      else if (/^#all$/i.test(part)) { from = g.s.r; to = g.e.r; }
      else if (/^#headers$/i.test(part)) { from = g.s.r; to = g.s.r; }
      else if (/^#totals$/i.test(part)) { from = g.e.r; to = g.e.r; }
      else if (!/^#data$/i.test(part)) throw new VwUnknown("table");
      return;
    }
    var i = table.columns.indexOf(part.replace(/'(.)/g, "$1").trim().toLowerCase());
    if (i < 0) throw new VwUnknown("column");
    columns.push(g.s.c + i);
  });
  if (here) {
    if (r < from || r > to) return { error: "#VALUE!" };
    from = to = r;
  }
  if (!columns.length) columns = [g.s.c, g.e.c];
  return new VwRange(table.sheet, from, Math.min.apply(0, columns), to, Math.max.apply(0, columns));
}

/* Whether a value answers what COUNTIF and its kind ask for: 5, ">=5", "<>done", "a*" */
function vwCriterion(asked) {
  if (typeof asked !== "string") return function (v) { return asked === null ? v === 0 : v !== null && vwRuleKind(v) === vwRuleKind(asked) && vwRuleCompare(v, asked) === 0; };
  var m = /^(<=|>=|<>|=|<|>)?([^]*)$/.exec(asked), op = m[1] || "=", text = m[2], n = /^\s*-?[\d,]*\.?\d+(?:e[+-]?\d+)?%?\s*$/i.test(text) ? parseFloat(text.replace(/,/g, "")) / (/%/.test(text) ? 100 : 1) : null;
  if (/^(true|false)$/i.test(text)) n = /^t/i.test(text);
  if (op === "=" || op === "<>") {
    var like = n === null ? new RegExp("^" + text.replace(/~([*?~])|([*?])|[.+^${}()|[\]\\]/g, function (all, plain, wild) {
      return plain ? "\\" + plain : wild === "*" ? "[^]*" : wild === "?" ? "[^]" : "\\" + all;
    }) + "$", "i") : null;
    var same = function (v) {
      if (n !== null) return v === n || (typeof v === "string" && v.trim() !== "" && +v === n);
      return text === "" ? v === null || (v === "" && m[1] === undefined) : typeof v === "string" && like.test(v);
    };
    return op === "=" ? same : function (v) { return !same(v); };
  }
  return function (v) {
    var other = n === null ? text : n;
    if (v === null || vwRuleKind(v) !== vwRuleKind(other)) return false;
    var d = vwRuleCompare(v, other);
    return op === "<" ? d < 0 : op === ">" ? d > 0 : op === "<=" ? d <= 0 : d >= 0;
  };
}

/* The functions that take ranges, and those rules have little use for. [arg] and the rest are vwFunction's own. */
function vwCalcFunction(name, n, value, arg, asked, num, text, sheet, r, c, epoch) {
  function range(k, cells) {
    var v = value(k);
    if (vwIsError(v)) throw new VwCarried(v);
    if (!(cells ? v instanceof VwRange : vwIsMany(v))) throw new VwUnknown("range");
    return v;
  }
  /* Each argument's values: a range's as they lie, text and all; one given by itself marked as such */
  function each(from, fn) {
    for (var k = from; k < n; k++) {
      var v = value(k);
      if (vwIsMany(v)) v.list().forEach(function (e) { fn(e[0], false); });
      else if (v !== undefined) fn(v, true);
    }
  }
  function numbers(from) {
    var out = [];
    each(from, function (v, own) {
      if (vwIsError(v)) throw new VwCarried(v);
      if (typeof v === "number") out.push(v);
      else if (own && v !== null) out.push(vwRuleNumber(v));
    });
    return out;
  }
  function sum(list) { return list.reduce(function (a, b) { return a + b; }, 0); }
  function spread(list, whole) {
    if (list.length < (whole ? 1 : 2)) return { error: "#DIV/0!" };
    var mean = sum(list) / list.length;
    return list.reduce(function (a, b) { return a + (b - mean) * (b - mean); }, 0) / (list.length - (whole ? 0 : 1));
  }
  function root(v) { return vwIsError(v) ? v : Math.sqrt(v); }
  function mean(list) { return list.length ? sum(list) / list.length : { error: "#DIV/0!" }; }
  function ordered(list) { return list.sort(function (a, b) { return a - b; }); }
  function median(list) { ordered(list); var h = list.length >> 1; return !list.length ? { error: "#NUM!" } : list.length % 2 ? list[h] : (list[h - 1] + list[h]) / 2; }
  /* The numbers of [of] where each of the ranges and what is asked of it, from argument [from], agree */
  function chosen(of, from) {
    var pairs = [];
    for (var k = from; k + 1 < n; k += 2) pairs.push([range(k, true), vwCriterion(arg(k + 1))]);
    var first = pairs[0][0], out = [], down = Math.min(first.rows, Math.max(1, pairs.reduce(function (most, p) { return Math.max(most, p[0].sheet.data.length - p[0].r0); }, of ? of.sheet.data.length - of.r0 : 0)));
    if (pairs.length === 1 && !pairs[0][1](null)) {
      first.list().forEach(function (e) { if (pairs[0][1](e[0])) out.push(of ? vwCellValue(of.sheet, of.r0 + e[1], of.c0 + e[2]) : 1); });
      return out;
    }
    for (var y = 0; y < down; y++) {
      for (var x = 0; x < first.columns; x++) {
        if (++sheet.book.work > VW_CALC_MOST) throw new VwUnknown("too much");
        if (pairs.every(function (p) { return p[1](p[0].at(y, x)); })) out.push(of ? of.at(y, x) : 1);
      }
    }
    return out;
  }
  function figures(list) { return list.filter(function (v) { return typeof v === "number"; }); }
  function blockOf(k) { var v = range(k, true); return new VwRange(v.sheet, v.r0, v.c0, v.r1, v.c1); }
  /* Where [sought] is in [count] values [at] gives: kind 0 the same, 1 the last no greater, -1 the last no less */
  function place(sought, count, at, kind) {
    var last = -1, same = typeof sought === "string" && /[*?]/.test(sought) ? vwCriterion("=" + sought) : null;
    for (var k = 0; k < count; k++) {
      var v = at(k);
      if (v === null || vwIsError(v) || vwRuleKind(v) !== vwRuleKind(sought)) continue;
      if (kind === 0) {
        if (same ? same(v) : vwRuleCompare(v, sought) === 0) return k;
      } else if (vwRuleCompare(v, sought) * kind <= 0) last = k;
      else return last;
    }
    return last;
  }
  function day(k) { return new Date(epoch + Math.floor(num(k)) * 86400000); }
  function serial(ms) { return (ms - epoch) / 86400000; }
  function monthsOn(k, months, end) {
    var d = day(k), y = d.getUTCFullYear(), m = d.getUTCMonth() + months, last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
    return serial(Date.UTC(y, m, end ? last : Math.min(last, d.getUTCDate())));
  }
  function places(k, how) { var p = Math.pow(10, n > k ? Math.trunc(num(k)) : 0), v = num(0) * p; return how(vwOffTie(v, 9) === v ? v : +v.toPrecision(15)) / p; }
  function clock(k) { var s = Math.round((num(k) - Math.floor(num(k))) * 86400) % 86400; return [Math.floor(s / 3600), Math.floor(s / 60) % 60, s % 60]; }
  /* A loan's: what is paid each time, on [p] owed over [count] times at [rate] each, leaving [left], paid at the start or not */
  function payment(rate, count, p, left, early) {
    if (!rate) return -(p + left) / count;
    var grown = Math.pow(1 + rate, count);
    return -(p * grown + left) * rate / ((1 + rate * early) * (grown - 1));
  }
  function given(k, otherwise) { return n > k ? num(k) : otherwise; }
  var list, v, at;
  switch (name) {
    case "SUM": return sum(numbers(0));
    case "AVERAGE": return mean(numbers(0));
    case "COUNT": list = 0; each(0, function (q, own) { if (typeof q === "number" || (own && typeof q === "boolean")) list++; }); return list;
    case "COUNTA": list = 0; each(0, function () { list++; }); return list;
    case "COUNTBLANK": at = range(0); return at.rows * at.columns - at.list().filter(function (e) { return e[0] !== ""; }).length;
    case "MIN": list = numbers(0); return list.reduce(function (a, b) { return Math.min(a, b); }, list.length ? Infinity : 0);
    case "MAX": list = numbers(0); return list.reduce(function (a, b) { return Math.max(a, b); }, list.length ? -Infinity : 0);
    case "PRODUCT": list = numbers(0); return list.length ? list.reduce(function (a, b) { return a * b; }, 1) : 0;
    case "SUMSQ": return sum(numbers(0).map(function (q) { return q * q; }));
    case "MEDIAN": return median(numbers(0));
    case "STDEV": case "STDEV.S": return root(spread(numbers(0)));
    case "STDEVP": case "STDEV.P": return root(spread(numbers(0), true));
    case "VAR": case "VAR.S": return spread(numbers(0));
    case "VARP": case "VAR.P": return spread(numbers(0), true);
    case "LARGE": case "SMALL":
      list = ordered(figures(range(0).list().map(function (e) { return e[0]; })));
      at = Math.ceil(num(1));
      return at < 1 || at > list.length ? { error: "#NUM!" } : list[name === "SMALL" ? at - 1 : list.length - at];
    case "RANK": case "RANK.EQ":
      v = num(0);
      list = figures(range(1).list().map(function (e) { return e[0]; }));
      if (list.indexOf(v) < 0) return { error: "#N/A" };
      at = given(2, 0);
      return 1 + list.filter(function (q) { return at ? q < v : q > v; }).length;
    case "COUNTIF": case "COUNTIFS": return chosen(null, 0).length;
    case "SUMIF": return sum(figures(chosen(n > 2 ? blockOf(2) : blockOf(0), 0)));
    case "AVERAGEIF": return mean(figures(chosen(n > 2 ? blockOf(2) : blockOf(0), 0)));
    case "SUMIFS": return sum(figures(chosen(blockOf(0), 1)));
    case "AVERAGEIFS": return mean(figures(chosen(blockOf(0), 1)));
    case "SUBTOTAL": {
      var kind = num(0) % 100, hidden = num(0) > 100, all = [];
      for (var k = 1; k < n; k++) {
        var part = range(k, true), rowsOf = part.sheet.style.rows, lines = part.sheet.data;
        part.list().forEach(function (e) {
          var cell = lines[part.r0 + e[1]][part.c0 + e[2]], row = rowsOf[part.r0 + e[1]];
          // Not other subtotals, nor rows put out of sight by hand where it is asked to pass them over
          if (hidden && row && row.hidden || cell.f && /\bSUBTOTAL\(/i.test(cell.f)) return;
          if (vwIsError(e[0]) && kind !== 2 && kind !== 3) throw new VwCarried(e[0]);
          all.push(e[0]);
        });
      }
      list = figures(all);
      switch (kind) {
        case 1: return mean(list);
        case 2: return list.length;
        case 3: return all.length;
        case 4: return list.length ? list.reduce(function (a, b) { return Math.max(a, b); }) : 0;
        case 5: return list.length ? list.reduce(function (a, b) { return Math.min(a, b); }) : 0;
        case 6: return list.length ? list.reduce(function (a, b) { return a * b; }) : 0;
        case 7: return root(spread(list));
        case 8: return root(spread(list, true));
        case 9: return sum(list);
        case 10: return spread(list);
        case 11: return spread(list, true);
      }
      return { error: "#VALUE!" };
    }
    case "SUMPRODUCT": {
      var sides = [], total = 0;
      for (var s = 0; s < n; s++) sides.push(range(s));
      if (sides.some(function (q) { return q.rows !== sides[0].rows || q.columns !== sides[0].columns; })) return { error: "#VALUE!" };
      sides[0].list().forEach(function (e) {
        total += sides.reduce(function (product, q) {
          var f = q.at(e[1], e[2]);
          if (vwIsError(f)) throw new VwCarried(f);
          return product * (typeof f === "number" ? f : 0);
        }, 1);
      });
      return total;
    }
    case "VLOOKUP": case "HLOOKUP": {
      var sought = arg(0), across = name === "HLOOKUP", kth = Math.floor(num(2)) - 1, near = n > 3 ? vwRuleNumber(arg(3)) !== 0 : true;
      at = range(1);
      if (kth < 0) return { error: "#VALUE!" };
      if (kth >= (across ? at.rows : at.columns)) return { error: "#REF!" };
      v = place(sought, across ? at.columns : Math.min(at.rows, at.sheet.data.length - at.r0), function (i) { return across ? at.at(0, i) : at.at(i, 0); }, near ? 1 : 0);
      return v < 0 ? { error: "#N/A" } : across ? at.at(kth, v) : at.at(v, kth);
    }
    case "MATCH":
      at = range(1);
      v = place(arg(0), at.rows > 1 ? Math.min(at.rows, at.sheet.data.length - at.r0) : at.columns, function (i) { return at.rows > 1 ? at.at(i, 0) : at.at(0, i); }, n > 2 ? Math.sign(num(2)) : 1);
      return v < 0 ? { error: "#N/A" } : v + 1;
    case "XLOOKUP": {
      if (n > 4 && num(4) !== 0) throw new VwUnknown("match");
      var where = range(1), from = range(2);
      v = place(arg(0), where.rows > 1 ? Math.min(where.rows, where.sheet.data.length - where.r0) : where.columns, function (i) { return where.rows > 1 ? where.at(i, 0) : where.at(0, i); }, 0);
      return v < 0 ? n > 3 ? arg(3) : { error: "#N/A" } : where.rows > 1 ? from.at(v, 0) : from.at(0, v);
    }
    case "TRANSPOSE":
      at = range(0);
      if (at.rows > 1000 || at.columns > 1000) break;
      list = [];
      for (v = 0; v < at.columns; v++) { list.push([]); for (var q = 0; q < at.rows; q++) list[v].push(at.at(q, v)); }
      return new VwArray(list);
    case "INDEX": {
      at = range(0);
      var down = Math.floor(num(1)), over = given(2, at.rows === 1 ? down : 1);
      if (n < 3 && at.rows === 1) down = 1;
      if (at instanceof VwArray) {
        if (!down || !over) throw new VwUnknown("array");
        return down > at.rows || over > at.columns ? { error: "#REF!" } : at.at(down - 1, over - 1);
      }
      if (!down || !over) return new VwRange(at.sheet, at.r0 + (down ? down - 1 : 0), at.c0 + (over ? over - 1 : 0), down ? at.r0 + down - 1 : at.r1, over ? at.c0 + over - 1 : at.c1);
      return down > at.rows || over > at.columns ? { error: "#REF!" } : new VwRange(at.sheet, at.r0 + down - 1, at.c0 + over - 1, at.r0 + down - 1, at.c0 + over - 1);
    }
    case "ROWS": return range(0).rows;
    case "COLUMNS": return range(0).columns;
    case "IFERROR": v = asked(0); return vwIsError(v) ? arg(1) : v;
    case "IFNA": v = value(0); return vwIsError(v) && v.error === "#N/A" ? arg(1) : v;
    case "IFS": for (at = 0; at + 1 < n; at += 2) if (vwTruthy(arg(at))) return arg(at + 1); return { error: "#N/A" };
    case "SWITCH":
      v = arg(0);
      for (at = 1; at + 1 < n; at += 2) if (vwRuleCompare(v, arg(at)) === 0) return arg(at + 1);
      return at < n ? arg(at) : { error: "#N/A" };
    case "CHOOSE": at = Math.floor(num(0)); return at < 1 || at >= n ? { error: "#VALUE!" } : value(at);
    case "TRUE": return true;
    case "FALSE": return false;
    case "NA": return { error: "#N/A" };
    case "XOR": return numbers(0).filter(Boolean).length % 2 === 1;
    case "ROUNDUP": return places(1, function (q) { return q < 0 ? Math.floor(q) : Math.ceil(q); });
    case "ROUNDDOWN": case "TRUNC": return places(1, Math.trunc);
    case "CEILING": case "FLOOR": case "MROUND":
      at = given(1, 1);
      v = at ? +(num(0) / at).toPrecision(15) : 0;
      return +((name === "FLOOR" ? Math.floor(v) : name === "CEILING" ? Math.ceil(v) : Math.round(v)) * at).toPrecision(15);
    case "SQRT": return num(0) < 0 ? { error: "#NUM!" } : Math.sqrt(num(0));
    case "POWER": return Math.pow(num(0), num(1));
    case "QUOTIENT": return num(1) ? Math.trunc(num(0) / num(1)) : { error: "#DIV/0!" };
    case "EXP": return Math.exp(num(0));
    case "LN": case "LOG10": return num(0) <= 0 ? { error: "#NUM!" } : name === "LN" ? Math.log(num(0)) : Math.log10(num(0));
    case "LOG": return num(0) <= 0 ? { error: "#NUM!" } : +(Math.log(num(0)) / Math.log(given(1, 10))).toPrecision(15);
    case "SIGN": return Math.sign(num(0));
    case "PI": return Math.PI;
    case "SIN": return Math.sin(num(0));
    case "COS": return Math.cos(num(0));
    case "TAN": return Math.tan(num(0));
    case "RADIANS": return num(0) * Math.PI / 180;
    case "DEGREES": return num(0) * 180 / Math.PI;
    case "CONCATENATE": case "CONCAT": list = ""; each(0, function (q) { if (vwIsError(q)) throw new VwCarried(q); list += vwRuleText(q); }); return list;
    case "TEXTJOIN":
      list = [];
      at = vwTruthy(arg(1));
      if (!at) throw new VwUnknown("blanks");
      each(2, function (q) { if (vwIsError(q)) throw new VwCarried(q); if (vwRuleText(q) !== "") list.push(vwRuleText(q)); });
      return list.join(text(0));
    case "TEXT": v = arg(0); return XLSX.SSF.format(text(1), v === null ? 0 : v, { date1904: epoch === VW_EPOCH_1904 });
    case "VALUE": return vwRuleNumber(typeof arg(0) === "string" ? text(0).replace(/[$,\s]/g, "") : arg(0));
    case "SUBSTITUTE":
      if (n > 3) throw new VwUnknown("which");
      return text(1) ? text(0).split(text(1)).join(text(2)) : text(0);
    case "REPLACE": v = text(0); at = num(1) - 1; return v.slice(0, at) + text(3) + v.slice(at + num(2));
    case "REPT": at = Math.floor(num(1)); return at < 0 || at * text(0).length > 32767 ? { error: "#VALUE!" } : text(0).repeat(at);
    case "PROPER": return text(0).toLowerCase().replace(/[a-z\u00DF-\uFFFF]+/g, function (w) { return w.charAt(0).toUpperCase() + w.slice(1); });
    case "CHAR": case "UNICHAR": return String.fromCodePoint(num(0));
    case "T": v = arg(0); return typeof v === "string" ? v : "";
    case "N": v = arg(0); return typeof v === "number" ? v : v === true ? 1 : 0;
    case "HOUR": return clock(0)[0];
    case "MINUTE": return clock(0)[1];
    case "SECOND": return clock(0)[2];
    case "TIME": return ((num(0) * 3600 + num(1) * 60 + num(2)) % 86400) / 86400;
    case "EDATE": return monthsOn(0, Math.trunc(num(1)), false);
    case "EOMONTH": return monthsOn(0, Math.trunc(num(1)), true);
    case "DAYS": return Math.floor(num(0)) - Math.floor(num(1));
    case "DATEDIF": {
      var a = day(0), b = day(1), unit = text(2).toUpperCase(), months = (b.getUTCFullYear() - a.getUTCFullYear()) * 12 + b.getUTCMonth() - a.getUTCMonth() - (b.getUTCDate() < a.getUTCDate() ? 1 : 0);
      if (b < a) return { error: "#NUM!" };
      if (unit === "D") return Math.round((b - a) / 86400000);
      if (unit === "M") return months;
      if (unit === "Y") return Math.floor(months / 12);
      if (unit === "YM") return months % 12;
      break;
    }
    case "NETWORKDAYS": {
      if (n > 2) break;
      var first = Math.floor(num(0)), last = Math.floor(num(1)), working = 0;
      if (Math.abs(last - first) > 40000) break;
      for (var d = Math.min(first, last); d <= Math.max(first, last); d++) if (new Date(epoch + d * 86400000).getUTCDay() % 6) working++;
      return last < first ? -working : working;
    }
    case "PMT": return payment(num(0), num(1), num(2), given(3, 0), given(4, 0) ? 1 : 0);
    case "PV": case "FV": {
      var rate = num(0), times = num(1), paid = num(2), other = given(3, 0), early = given(4, 0) ? 1 : 0, grown = Math.pow(1 + rate, times);
      var runs = rate ? paid * (1 + rate * early) * (grown - 1) / rate : paid * times;
      return name === "FV" ? -(other * grown + runs) : -(other + runs) / grown;
    }
  }
  throw new VwUnknown("function " + name);
}

/* Works out the formula [text] waiting at a cell, and puts what it gives in the cell */
function vwWorkOut(sheet, r, c, text) {
  var book = sheet.book, key = r + "," + c, v;
  // A formula that leads round to itself, or one chain too long to follow at a go
  if (book.busy[sheet.index + "!" + key]) throw new VwUnknown("circle");
  if (book.deep >= VW_CALC_DEEP) { book.again = true; throw new VwUnknown("deep"); }
  if (++book.work > VW_CALC_MOST || Date.now() > book.until) throw new VwUnknown("too much");
  book.busy[sheet.index + "!" + key] = true;
  book.deep++;
  try {
    var area = text.area, before = book.array;
    if (area) text = text.f;
    var tree = vwParseFormula(text);
    if (!tree) throw new VwUnknown("formula");
    book.array = !!area;
    try {
      v = vwEvaluate(tree, sheet, r, c, { r: r, c: c });
    } finally {
      book.array = before;
    }
    if (vwIsMany(v) && !area) v = vwMeeting(v, r, c);
  } catch (e) {
    if (e instanceof VwUnknown) {
      if (e.what !== "deep") {
        delete sheet.waiting[key];
        vwEachIn(area, function (y, x) { delete sheet.waiting[y + "," + x]; });
      }
      throw e;
    }
    v = { error: "#VALUE!" };
  } finally {
    book.deep--;
    delete book.busy[sheet.index + "!" + key];
  }
  delete sheet.waiting[key];
  if (area) {
    vwEachIn(area, function (y, x) {
      var one = v;
      if (vwIsMany(v)) {
        var down = v.rows > 1 ? y - area.s.r : 0, across = v.columns > 1 ? x - area.s.c : 0;
        one = down < v.rows && across < v.columns ? v.at(down, across) : { error: "#N/A" };
      }
      delete sheet.waiting[y + "," + x];
      vwPutValue(sheet, y, x, text, one === null ? 0 : one);
    });
    return;
  }
  vwPutValue(sheet, r, c, text, v === null ? 0 : v);
}

/* Each cell of an array formula's range, no more than are likely to be meant */
function vwEachIn(area, fn) {
  if (!area) return;
  for (var r = area.s.r; r <= Math.min(area.e.r, area.s.r + 5000); r++) for (var c = area.s.c; c <= Math.min(area.e.c, area.s.c + 200); c++) fn(r, c);
}

/* The one value of a range that a formula in row [r] and column [c] means: where they cross it, as Excel has it */
function vwMeeting(v, r, c) {
  if (v.rows === 1 && v.columns === 1) return v.at(0, 0);
  if (v instanceof VwArray) return v.at(0, 0);
  if (v.columns === 1 && r >= v.r0 && r <= v.r1) return v.at(r - v.r0, 0);
  if (v.rows === 1 && c >= v.c0 && c <= v.c1) return v.at(0, c - v.c0);
  return { error: "#VALUE!" };
}

/*
 * The formulas whose results change with the day, as { sheet, r, c, f }: those that ask for it, and
 * those that go by them. Excel works these out each time a workbook opens, so the saved ones are old.
 */
var VW_BY_DAY = /\b(TODAY|NOW)\s*\(/i;
function vwByDay(sheets) {
  var known = {}, out = [], deep = 0, any = sheets.some(function (sheet) {
    return sheet.data.some(function (row) { return row && row.some(function (cell) { return cell && cell.f && VW_BY_DAY.test(cell.f); }); });
  });
  var names = sheets[0].book.names, until = Date.now() + VW_CALC_MS / 2;
  for (var name in names) if (VW_BY_DAY.test(names[name].text)) any = true;
  if (!any) return out;
  function turns(sheet, r, c) {
    var cell = sheet.cell(r, c), key = sheet.index + "!" + r + "," + c;
    if (!cell || !cell.f) return false;
    if (known[key] !== undefined) return known[key];
    if (deep > 400 || Date.now() > until) return false;
    known[key] = false;
    deep++;
    var is = VW_BY_DAY.test(cell.f);
    try {
      is = is || goes(vwParseFormula(cell.f), sheet, r, c);
    } catch (e) {
      // One this cannot read cannot be worked out either
    }
    deep--;
    return (known[key] = is);
  }
  function goes(node, sheet, r, c) {
    if (!node) return false;
    if (node.k === "fn") return VW_BY_DAY.test(node.name + "(") || node.args.some(function (a) { return goes(a, sheet, r, c); });
    if (node.k === "op") return goes(node.a, sheet, r, c) || goes(node.b, sheet, r, c);
    if (node.k === "neg") return goes(node.a, sheet, r, c);
    if (node.k === "ref") return turns(vwSheetNamed(node.on, sheet), node.r, node.c);
    if (node.k === "name") {
      var found = names[sheet.index + "!" + node.v.toLowerCase()] || names["!" + node.v.toLowerCase()];
      return !!found && (VW_BY_DAY.test(found.text) || goes(vwParseFormula(found.text), sheet, r, c));
    }
    if (node.k !== "range" && node.k !== "part") return false;
    var g = vwEvaluate(node, sheet, r, c, { r: r, c: c });
    if (!(g instanceof VwRange)) return false;
    for (var y = g.r0; y <= g.r1 && y < g.sheet.data.length; y++) {
      var row = g.sheet.data[y];
      for (var x = g.c0; row && x <= g.c1 && x < row.length; x++) if (row[x] && row[x].f && turns(g.sheet, y, x)) return true;
    }
    return false;
  }
  sheets.forEach(function (sheet) {
    sheet.data.forEach(function (row, r) {
      if (row) row.forEach(function (cell, c) { if (cell && cell.f && !cell.F && turns(sheet, r, c)) out.push({ sheet: sheet, r: r, c: c, f: cell.f }); });
    });
  });
  return out;
}

function vwPutValue(sheet, r, c, text, v) {
  var row = sheet.data[r] || (sheet.data[r] = []), cell = row[c], look = sheet.looks.list[sheet.style.at(r, c)];
  if (!cell) cell = row[c] = { z: look && look.nf || "General" };
  cell.f = text;
  if (typeof v === "number" && !isFinite(v)) v = { error: "#NUM!" };
  cell.t = vwIsError(v) ? "e" : typeof v === "number" ? "n" : typeof v === "boolean" ? "b" : "s";
  // Fifteen digits, as Excel shows and compares by, so that 0.1 + 0.2 is 0.3
  cell.v = vwIsError(v) ? 15 : typeof v === "number" ? +v.toPrecision(15) : v;
  delete cell.h;
  delete cell.r;
  if (vwIsError(v)) cell.w = v.error;
  else if (typeof v === "boolean") cell.w = v ? "TRUE" : "FALSE";
  else {
    try {
      cell.w = XLSX.SSF.format(cell.z === "m/d/yy" ? "m/d/yyyy" : cell.z || "General", cell.v, { date1904: sheet.from1904 });
    } catch (e) {
      cell.w = String(cell.v);
    }
  }
}

/*
 * Makes a workbook's sheets known to each other's formulas, and works out those the file has no
 * result for, or a nought that whatever wrote it means Excel to put right on opening.
 */
function vwCalculate(wb, sheets) {
  var book = { sheets: sheets, byName: {}, names: {}, tables: [], ranges: {}, busy: {}, deep: 0, work: 0, until: Date.now() + VW_CALC_MS }, any = [];
  sheets.forEach(function (sheet) {
    sheet.book = book;
    book.byName[sheet.name.toLowerCase()] = sheet;
    (sheet.style.areas || []).forEach(function (area) {
      book.tables.push({ sheet: sheet, name: area.name, range: area.range, header: area.header, totals: area.totals, columns: area.columns });
    });
  });
  ((wb.Workbook && wb.Workbook.Names) || []).forEach(function (name) {
    book.names[(name.Sheet === undefined || name.Sheet === null ? "" : name.Sheet) + "!" + String(name.Name).toLowerCase()] = { text: String(name.Ref || "") };
  });
  var today = vwByDay(sheets);
  sheets.forEach(function (sheet) {
    var waiting = {}, end = null, found = false;
    /* An array formula waits at the first cell of its range, and the others wait for that one */
    function array(f, r, c, ref) {
      var area = XLSX.utils.decode_range(ref);
      if (area.s.r !== r || area.s.c !== c) return;
      vwEachIn(area, function (y, x) { waiting[y + "," + x] = { of: { r: r, c: c } }; });
      waiting[r + "," + c] = { f: f, area: area };
      found = true;
    }
    today.forEach(function (one) {
      if (one.sheet !== sheet) return;
      waiting[one.r + "," + one.c] = one.f;
      found = true;
    });
    (sheet.style.unsaved || []).forEach(function (one) {
      if (one.area) array(one.f, one.r, one.c, one.area);
      else waiting[one.r + "," + one.c] = one.f;
      found = true;
      end = end ? { r: Math.max(end.r, one.r), c: Math.max(end.c, one.c) } : { r: one.r, c: one.c };
    });
    if (sheet.styles.recount) {
      sheet.data.forEach(function (row, r) {
        if (row) row.forEach(function (cell, c) {
          if (cell && cell.f && cell.F && (cell.v === 0 || cell.v === undefined || cell.v === "")) array(cell.f, r, c, cell.F);
          else if (cell && cell.f && !cell.F && (cell.v === 0 || cell.v === undefined || cell.v === "")) { waiting[r + "," + c] = cell.f; found = true; }
        });
      });
    }
    if (!found) return;
    sheet.waiting = waiting;
    any.push(sheet);
    if (end) {
      var ref = sheet.ws["!ref"] ? XLSX.utils.decode_range(sheet.ws["!ref"]) : { s: { r: end.r, c: end.c }, e: end };
      sheet.ws["!ref"] = XLSX.utils.encode_range({ s: ref.s, e: { r: Math.max(ref.e.r, end.r), c: Math.max(ref.e.c, end.c) } });
    }
  });
  // Again while a chain was too long to follow at once: each time over, its first links are done
  for (var pass = 0; pass < 20 && any.length; pass++) {
    book.again = false;
    any.forEach(function (sheet) {
      Object.keys(sheet.waiting).forEach(function (key) {
        var at = key.split(","), text = sheet.waiting[key];
        if (text === undefined || text.of || Date.now() > book.until) return;
        try {
          vwWorkOut(sheet, +at[0], +at[1], text);
        } catch (e) {
          // Left as the file has it
        }
      });
    });
    if (!book.again) break;
  }
  sheets.forEach(function (sheet) { sheet.waiting = null; });
  book.ranges = {};
  book.work = 0;
}
