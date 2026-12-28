"use strict";

/*
 * Tables on slides. A cell's look is its table style's parts laid one over another, the whole table,
 * its bands, its edges and its heading, with the cell's own settings over them. Rows are as tall as
 * the file says or as their text needs, so the text is measured before the table is drawn.
 */

/*
 * PowerPoint's own style for a new table and its kin, which a file made by another program names
 * without writing out: Medium Style 2, plain and in each accent, and the two with no style.
 */
var VW_TABLE_STYLES = {
  "073A0DAA-6AF3-43AB-8588-CEC1D06C72B9": "dk1", "5C22544A-7EE6-4342-B048-85BDC9FD1C3A": "accent1", "21E4AEA4-8DFA-4A89-87EB-49C32662AFE0": "accent2",
  "F5AB1C69-6EDB-4FF4-983F-18BD219EF322": "accent3", "00A15C55-8517-42AA-B614-E9B94910E393": "accent4", "7DF18680-E054-41AD-8BC1-D1AEF772440D": "accent5",
  "93296810-A885-4BE3-A3E7-6D5BEEA58F35": "accent6", "5940675A-B579-460E-94D1-54222C63F5DA": "grid"
};

function vwBuiltTable(id) {
  var color = VW_TABLE_STYLES[id.replace(/[{}]/g, "").toUpperCase()], lines = ["left", "right", "top", "bottom", "insideH", "insideV"];
  if (!color) return null;
  function fill(name, tint) { return "<a:solidFill><a:schemeClr val=\"" + name + "\">" + (tint ? "<a:tint val=\"" + tint + "\"/>" : "") + "</a:schemeClr></a:solidFill>"; }
  function part(name, back, ink, bold, edges, width) {
    return "<a:" + name + "><a:tcTxStyle" + (bold ? " b=\"on\"" : "") + "><a:schemeClr val=\"" + ink + "\"/></a:tcTxStyle><a:tcStyle><a:tcBdr>" + edges.map(function (e) {
      return "<a:" + e + "><a:ln w=\"" + width + "\">" + fill(color === "grid" ? "tx1" : "lt1") + "</a:ln></a:" + e + ">";
    }).join("") + "</a:tcBdr>" + (back ? "<a:fill>" + back + "</a:fill>" : "") + "</a:tcStyle></a:" + name + ">";
  }
  var parts = part("wholeTbl", color === "grid" ? "" : fill(color, 20000), color === "grid" ? "tx1" : "dk1", false, lines, 12700);
  if (color !== "grid") {
    parts += part("band1H", fill(color, 40000), "dk1", false, [], 0) + part("band1V", fill(color, 40000), "dk1", false, [], 0) +
      part("lastCol", fill(color), "lt1", true, [], 0) + part("firstCol", fill(color), "lt1", true, [], 0) +
      part("lastRow", fill(color), "lt1", true, ["top"], 38100) + part("firstRow", fill(color), "lt1", true, ["bottom"], 38100);
  }
  return new DOMParser().parseFromString("<a:tblStyle xmlns:a=\"" + VW_DRAWING + "\">" + parts + "</a:tblStyle>", "application/xml").documentElement;
}

/* The parts of a style a cell takes, the strongest last */
function vwTableParts(on, r, c, down, across, rows, cols) {
  var parts = ["wholeTbl"], row = r - (on("firstRow") ? 1 : 0), col = c - (on("firstCol") ? 1 : 0);
  if (on("bandCol") && col >= 0 && !(on("lastCol") && c === cols - 1)) parts.push(col % 2 ? "band2V" : "band1V");
  if (on("bandRow") && row >= 0 && !(on("lastRow") && r === rows - 1)) parts.push(row % 2 ? "band2H" : "band1H");
  if (on("lastCol") && c + across === cols) parts.push("lastCol");
  if (on("firstCol") && !c) parts.push("firstCol");
  if (on("lastRow") && r + down === rows) parts.push("lastRow");
  if (on("firstRow") && !r) parts.push("firstRow");
  return parts;
}

/* A cell: where it is, and its fill, text colour, weight and lines */
function vwTableCell(tc, style, parts, r, c, rows, cols, ctx) {
  var props = vwAt(tc, "tcPr"), across = vwNum(tc, "gridSpan", 1), down = vwNum(tc, "rowSpan", 1);
  var cell = { tc: tc, props: props, r: r, c: c, across: across, down: down, fill: vwFillOf(props), ph: null, ink: null, bold: false, italic: false, lines: {} };
  var own = cell.fill;
  parts.forEach(function (name) {
    var part = vwAt(style, name), look = vwAt(part, "tcStyle"), text = vwAt(part, "tcTxStyle"), edges = vwAt(look, "tcBdr");
    if (!part) return;
    var fill = vwFillOf(vwAt(look, "fill")), ref = vwAt(look, "fillRef");
    if (!own && fill) { cell.fill = fill; cell.ph = null; }
    else if (!own && ref) { cell.fill = ctx.theme.fills[vwNum(ref, "idx", 1) - 1]; cell.ph = vwColor(ref, ctx.theme, null); }
    if (text) {
      cell.ink = vwColor(text, ctx.theme, null) || cell.ink;
      if (text.getAttribute("b")) cell.bold = text.getAttribute("b") === "on";
      if (text.getAttribute("i")) cell.italic = text.getAttribute("i") === "on";
    }
    /* The part's outer lines are for the cells at its edge, those within it for the rest */
    var tall = /Col$|V$/.test(name), flat = /Row$|H$/.test(name);
    var at = { left: c === 0 || tall, right: c + across === cols || tall, top: r === 0 || flat, bottom: r + down === rows || flat };
    for (var side in at) {
      var edge = vwAt(edges, at[side] ? side : /left|right/.test(side) ? "insideV" : "insideH");
      if (edge) cell.lines[side] = { ln: vwAt(edge, "ln"), ref: vwAt(edge, "lnRef") };
    }
  });
  [["lnL", "left"], ["lnR", "right"], ["lnT", "top"], ["lnB", "bottom"]].forEach(function (s) {
    var ln = vwAt(props, s[0]);
    if (ln && vwFillOf(ln)) cell.lines[s[1]] = { ln: ln };
  });
  return cell;
}

/* The text of a cell, with its table's colour and weight for it, as a text box has it */
function vwCellText(cell, ctx) {
  var from = vwAt(cell.tc, "txBody");
  if (!from) return null;
  var body = from.cloneNode(true), doc = body.ownerDocument, set = vwAt(body, "bodyPr") || body.insertBefore(doc.createElementNS(VW_DRAWING, "a:bodyPr"), body.firstChild);
  [["lIns", "marL"], ["rIns", "marR"], ["tIns", "marT"], ["bIns", "marB"], ["anchor", "anchor"], ["anchorCtr", "anchorCtr"], ["vert", "vert"]].forEach(function (p) {
    if (cell.props && cell.props.hasAttribute(p[1])) set.setAttribute(p[0], cell.props.getAttribute(p[1]));
  });
  var levels = vwLevels(doc, [ctx.deck.text, vwAt(body, "lstStyle")]);
  for (var i = 1; i < 10; i++) {
    var level = vwAt(levels, "lvl" + i + "pPr"), run = vwAt(level, "defRPr") || level.appendChild(doc.createElementNS(VW_DRAWING, "a:defRPr"));
    if (cell.bold) run.setAttribute("b", "1");
    if (cell.italic) run.setAttribute("i", "1");
    if (cell.ink) {
      if (vwFillOf(run)) vwFillOf(run).remove();
      run.appendChild(doc.createElementNS(VW_DRAWING, "a:solidFill")).appendChild(doc.createElementNS(VW_DRAWING, "a:srgbClr")).setAttribute("val", vwHex(cell.ink).slice(1));
    }
  }
  vwSetLevels(body, levels);
  return body;
}

function vwDrawTable(tbl, box, ctx) {
  var props = vwAt(tbl, "tblPr"), named = vwAt(props, "tableStyleId"), id = named ? named.textContent.trim() : "", style = vwAt(props, "tableStyle") || ctx.deck.tables[id] || vwBuiltTable(id);
  var cols = vwAll(vwAt(tbl, "tblGrid"), "gridCol").map(function (g) { return vwNum(g, "w", 0) / VW_EMU; }), rows = vwAll(tbl, "tr"), highs = [], cells = [];
  function on(name) { return !!props && vwYes(props.getAttribute(name)); }
  function sum(list, from, to) { return list.slice(from, to).reduce(function (a, b) { return a + b; }, 0); }
  rows.forEach(function (tr, r) {
    highs[r] = vwNum(tr, "h", 0) / VW_EMU;
    vwAll(tr, "tc").forEach(function (tc, c) {
      if (vwYes(tc.getAttribute("hMerge")) || vwYes(tc.getAttribute("vMerge"))) return;
      cells.push(vwTableCell(tc, style, vwTableParts(on, r, c, vwNum(tc, "rowSpan", 1), vwNum(tc, "gridSpan", 1), rows.length, cols.length), r, c, rows.length, cols.length, ctx));
    });
  });

  /* As tall as the text needs, of a cell over several rows after the rest, at its last row's cost */
  var bench = vwPart("position:absolute;visibility:hidden;left:0;top:0", document.getElementById("result")), how = vwHow(ctx, null);
  cells.forEach(function (cell) {
    cell.wide = sum(cols, cell.c, cell.c + cell.across);
    cell.body = vwCellText(cell, ctx);
    var words = cell.body && vwDrawText(cell.body, null, cell.wide, 10, how), set = vwAt(cell.body, "bodyPr");
    if (!words || (set.getAttribute("vert") || "horz") !== "horz") return;
    bench.appendChild(words);
    cell.need = words;
  });
  cells.forEach(function (cell) {
    if (!cell.need) return;
    var set = vwAt(cell.body, "bodyPr");
    cell.need = cell.need.firstChild.getBoundingClientRect().height * 0.75 / ctx.zoom + (vwNum(set, "tIns", 45720) + vwNum(set, "bIns", 45720)) / VW_EMU;
    if (cell.down === 1) highs[cell.r] = Math.max(highs[cell.r], cell.need);
  });
  cells.forEach(function (cell) {
    var have = sum(highs, cell.r, cell.r + cell.down);
    if (cell.down > 1 && cell.need > have) highs[Math.min(rows.length, cell.r + cell.down) - 1] += cell.need - have;
  });
  bench.remove();

  var w = sum(cols, 0), h = sum(highs, 0), svg = vwSvg("svg", { viewBox: "0 0 " + vwR(w) + " " + vwR(h) }, box), defs = vwSvg("defs", {}, svg), edges = [];
  svg.style.cssText = "position:absolute;left:0;top:0;overflow:visible;width:" + vwR(w) + "pt;height:" + vwR(h) + "pt";
  function paint(fill, ph, x, y, w, h) {
    var p = fill && w > 0 && h > 0 && vwPaint(fill, defs, Object.assign({}, how, { w: w, h: h, ph: ph }));
    if (p) vwSvg("rect", { width: vwR(w), height: vwR(h), transform: "translate(" + vwR(x) + " " + vwR(y) + ")", fill: p.paint, "fill-opacity": p.alpha < 1 ? p.alpha : null, "shape-rendering": "crispEdges" }, svg);
  }
  var back = vwAt(style, "tblBg"), backRef = vwAt(back, "fillRef");
  paint(vwFillOf(props) || (backRef ? ctx.theme.fills[vwNum(backRef, "idx", 1) - 1] : vwFillOf(vwAt(back, "fill"))), vwColor(backRef, ctx.theme, null), 0, 0, w, h);
  cells.forEach(function (cell) {
    var x = sum(cols, 0, cell.c), y = sum(highs, 0, cell.r), high = sum(highs, cell.r, cell.r + cell.down), r = x + cell.wide, b = y + high;
    paint(cell.fill, cell.ph, x, y, cell.wide, high);
    [["left", x, y, x, b], ["right", r, y, r, b], ["top", x, y, r, y], ["bottom", x, b, r, b]].forEach(function (s) { if (cell.lines[s[0]]) edges.push([cell.lines[s[0]], s]); });
    [["lnTlToBr", x, y, r, b], ["lnBlToTr", x, b, r, y]].forEach(function (s) { var ln = vwAt(cell.props, s[0]); if (ln) edges.push([{ ln: ln }, s]); });
    var words = cell.body && vwDrawText(cell.body, null, cell.wide, high, how);
    if (words) vwPart("position:absolute;left:" + vwR(x) + "pt;top:" + vwR(y) + "pt;width:" + vwR(cell.wide) + "pt;height:" + vwR(high) + "pt", box).appendChild(words);
  });
  edges.forEach(function (e) {
    var line = e[0], s = e[1], ref = line.ref;
    var stroke = vwStroke(line.ln, ref && ctx.theme.lines[vwNum(ref, "idx", 1) - 1], defs, Object.assign({}, how, { ph: ref && vwColor(ref, ctx.theme, null), w: w, h: h }));
    if (stroke) vwSvg("line", Object.assign({ x1: vwR(s[1]), y1: vwR(s[2]), x2: vwR(s[3]), y2: vwR(s[4]) }, stroke), svg);
  });
}
