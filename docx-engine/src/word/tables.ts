/*
 * Tables as Word sets them: each cell's lines from its style, its table and itself, a table's indent, shading in a pattern, and text that turns white on a dark ground.
 */
import { vwBorderDash, vwBorderLines } from "./borders";
import { vwAddClass, vwIsOn, vwKids, vwR, vwVal } from "./xml";

/* The parts of a table style, each laid over the one before, and the cells each is for */
export let VW_STYLE_PARTS = [
  ["wholeTable", function () { return true; }],
  ["band1Vert", function (c) { return c.col === "odd-col"; }], ["band2Vert", function (c) { return c.col === "even-col"; }],
  ["band1Horz", function (c) { return c.row === "odd-row"; }], ["band2Horz", function (c) { return c.row === "even-row"; }],
  ["lastCol", function (c) { return c.col === "last-col"; }], ["firstCol", function (c) { return c.col === "first-col"; }],
  ["lastRow", function (c) { return c.row === "last-row"; }], ["firstRow", function (c) { return c.row === "first-row"; }],
  ["neCell", function (c) { return c.row === "first-row" && c.col === "last-col"; }], ["nwCell", function (c) { return c.row === "first-row" && c.col === "first-col"; }],
  ["seCell", function (c) { return c.row === "last-row" && c.col === "last-col"; }], ["swCell", function (c) { return c.row === "last-row" && c.col === "first-col"; }]
];

/* The table styles of the document by id, and whether it is of a Word that hangs a table's cell margin out into the page's */
export let vwTableSet = { styles: {}, plain: null, hangs: false };

export function vwReadTableStyles(doc: any) {
  var root = doc.stylesPart && doc.stylesPart._xmlDocument, settings = doc.settingsPart && doc.settingsPart._xmlDocument, mode = 12;
  vwTableSet = { styles: {}, plain: null, hangs: false };
  var compat = settings && settings.documentElement && vwKids(settings.documentElement, "compat")[0];
  if (compat) vwKids(compat, "compatSetting").forEach(function (set) {
    if (set.getAttribute("w:name") === "compatibilityMode") mode = Number(vwVal(set)) || mode;
  });
  vwTableSet.hangs = mode < 15;
  if (!root || !root.documentElement) return;
  vwKids(root.documentElement, "style").forEach(function (el) {
    if (el.getAttribute("w:type") !== "table") return;
    var id = el.getAttribute("w:styleId"), base = vwKids(el, "basedOn")[0], parts = {}, table = vwKids(el, "tblPr")[0];
    function add(name, from) {
      ["tblPr", "tcPr"].forEach(function (props) {
        var set = vwKids(from, props)[0], lines = set && vwKids(set, props === "tblPr" ? "tblBorders" : "tcBorders")[0];
        if (lines) parts[name] = Object.assign(parts[name] || {}, vwReadLines(lines));
      });
    }
    add("wholeTable", el);
    vwKids(el, "tblStylePr").forEach(function (part) { add(part.getAttribute("w:type"), part); });
    vwTableSet.styles[id] = { base: base ? vwVal(base) : null, parts: parts, indent: vwTableIndent(table), margin: vwCellMargin(table), room: { left: vwCellMargin(table), right: vwCellMargin(table, "right") } };
    if (/^(1|true|on)$/.test(el.getAttribute("w:default") || "")) vwTableSet.plain = id;
  });
}

/* [read] of a style, or else of the nearest it is based on that has any */
export function vwFromStyle(id: any, read: any) {
  for (var s = vwTableSet.styles[id], n = 0; s && n < 20; s = vwTableSet.styles[s.base], n++) {
    var v = read(s);
    if (v !== null && v !== undefined) return v;
  }
  return null;
}

export function vwStyleLines(id: any, part: any) {
  var chain = [], out = {};
  for (var s = vwTableSet.styles[id], n = 0; s && n < 20; s = vwTableSet.styles[s.base], n++) chain.unshift(s);
  chain.forEach(function (s) { Object.assign(out, s.parts[part]); });
  return out;
}

/* A width in twentieths, in points; null where it is left out or is not a plain length */
export function vwTwentieths(el: any) {
  var type = el && el.getAttribute("w:type"), w = el ? parseFloat(el.getAttribute("w:w")) : NaN;
  return isFinite(w) && (!type || type === "dxa") ? w / 20 : null;
}

export function vwTableIndent(props: any) { return props ? vwTwentieths(vwKids(props, "tblInd")[0]) : null; }

export function vwCellMargin(props: any, side = "left") {
  var set = props && vwKids(props, "tblCellMar")[0];
  return set ? vwTwentieths(vwKids(set, side)[0] || vwKids(set, side === "left" ? "start" : "end")[0]) : null;
}

/* top, left, bottom, right, insideH and insideV, as the stylesheet writes them */
export function vwReadLines(el: any) {
  var out = {};
  for (var c = el.firstElementChild; c; c = c.nextElementSibling) {
    out[{ start: "left", end: "right" }[c.localName] || c.localName] = vwLineCss(c);
  }
  return out;
}

export function vwLineCss(el: any) {
  var type = vwVal(el) || "nil", size = (parseFloat(el.getAttribute("w:sz")) || 4) / 8;
  if (/^(nil|none)$/.test(type)) return "none";
  var lines = vwBorderLines(type, size), colour = el.getAttribute("w:color"), theme = el.getAttribute("w:themeColor");
  var wide = lines.reduce(function (sum, l) { return sum + l[0] + l[1]; }, 0);
  colour = colour && /^[0-9a-f]{6}$/i.test(colour) ? "#" + colour : theme && !colour ? "var(--docx-" + theme + "-color)" : "black";
  return vwR(wide) + "pt " + (lines.length > 1 ? "double" : vwBorderDash(type)) + " " + colour;
}

/* Every cell's lines, set on the cell, where nothing in the stylesheet goes over them */
export function vwSetTableLines(table: any) {
  if (table.vwLined) return;
  table.vwLined = true;
  var rows = (table.children || []).filter(function (row) { return row.type === "row"; }), grid = [];
  rows.forEach(function (row, r) {
    var at = row.gridBefore || 0;
    grid[r] = [];
    (row.children || []).forEach(function (cell) {
      if (cell.type !== "cell") return;
      var one = { cell: cell, r: r, at: at, row: row.className || "", col: cell.className || "", own: cell.vwLines || {}, ex: row.vwLines };
      for (var n = cell.span || 1; n > 0; n--) grid[r][at++] = one;
    });
  });
  var layers: any[] = VW_STYLE_PARTS.map(function (part) { return { of: part[1], lines: vwStyleLines(table.styleName, part[0]) }; });
  layers.splice(1, 0, { of: layers[0].of, lines: table.vwLines || {} }, { of: function (c) { return !!c.ex; }, ex: true });
  layers = layers.filter(function (l) { return l.ex || Object.keys(l.lines).length; });

  function line(one, side, near) {
    var out = null, inner = side === "top" || side === "bottom" ? "insideH" : "insideV";
    layers.forEach(function (layer) {
      if (!layer.of(one)) return;
      var lines = layer.ex ? one.ex : layer.lines, v = lines[table.vwSpaced || near && layer.of(near) ? inner : side];
      if (v !== undefined) out = v;
    });
    return one.own[side] !== undefined ? one.own[side] : out;
  }
  grid.forEach(function (cells, r) {
    cells.forEach(function (one, c) {
      if (cells[c - 1] === one) return;
      var span = one.cell.span || 1, last = one, foot = r;
      /* A merged cell ends where the last of the cells in it does */
      if (one.cell.verticalMerge === "restart") {
        while (grid[foot + 1] && grid[foot + 1][c] && grid[foot + 1][c].cell.verticalMerge === "continue") last = grid[++foot][c];
      }
      var css = one.cell.cssStyle || (one.cell.cssStyle = {}), below = grid[foot + 1], above = grid[r - 1];
      var near = { top: above && (above[c] || above[0]), bottom: below && (below[c] || below[0]), left: cells[c - 1], right: cells[c + span] };
      ["top", "bottom", "left", "right"].forEach(function (side) {
        var from = side === "bottom" ? last : one;
        css["border-" + side] = line(from, side, near[side]) || "none";
      });
      if (table.vwRtl) vwSwapSides(css, "border-");
      one.cell.vwOwnLines = table.vwSpaced;
      /* Word measures a cell's margins from the middle of its lines, and a browser from their inner edges */
      if (!table.vwSpaced) ["left", "right"].forEach(function (side) {
        var name = "padding-" + side, pad = css[name] || (table.cellStyle || {})[name], wide = vwLineWidth(css["border-" + side]) / 2;
        if (!pad) {
          var room = vwFromStyle(table.styleName, function (s) { return s.room[side]; });
          pad = room === null ? "" : room + "pt";
        }
        if (wide && /^[\d.]+pt$/.test(pad)) css[name] = vwR(Math.max(0, parseFloat(pad) - wide)) + "pt";
      });
    });
  });
  if (table.cellStyle) ["top", "bottom", "left", "right"].forEach(function (side) { delete table.cellStyle["border-" + side]; });
  if (table.vwSpaced) {
    var outer = Object.assign({}, vwStyleLines(table.styleName, "wholeTable"), table.vwLines);
    ["top", "bottom", "left", "right"].forEach(function (side) { if (outer[side]) table.cssStyle["border-" + side] = outer[side]; });
  }
}

export function vwSwapSides(css: any, kind: any) {
  var left = css[kind + "left"], right = css[kind + "right"];
  if (left === right) return;
  delete css[kind + "left"];
  delete css[kind + "right"];
  if (left !== undefined) css[kind + "right"] = left;
  if (right !== undefined) css[kind + "left"] = right;
}

/* Where a table stands: its indent, from the side it runs from. Before Word 2013 its text, not its edge, stood there. */
export function vwPlaceTable(table: any) {
  if (table.vwPlaced) return;
  table.vwPlaced = true;
  var css = table.cssStyle || (table.cssStyle = {}), at = table.vwAt || "", start = table.vwRtl ? "margin-right" : "margin-left", end = table.vwRtl ? "margin-left" : "margin-right";
  if (table.vwFloats) return;
  if (at !== "center" && table.vwRtl) {
    css[start] = /^(right|end)$/.test(at) ? "auto" : "0";
    css[end] = /^(right|end)$/.test(at) ? "0" : "auto";
  }
  if (/^(center|right|end)$/.test(at)) return;
  var indent = table.vwIndent !== null ? table.vwIndent : vwFromStyle(table.styleName, function (s) { return s.indent; }) || 0;
  if (vwTableSet.hangs && !table.vwNested) {
    var margin = table.vwMargin !== null ? table.vwMargin : vwFromStyle(table.styleName, function (s) { return s.margin; });
    indent -= margin === null ? 0 : margin;
  }
  delete css["margin-inline-start"];
  if (indent) css[start] = vwR(indent) + "pt";
}

/* How much of a pattern is its own colour */
export function vwPatternShare(name: any) {
  var m = /^pct(\d+)$/.exec(name);
  if (m) return ({ 12: 12.5, 37: 37.5, 62: 62.5, 87: 87.5 }[m[1]] || Number(m[1])) / 100;
  if (name === "solid") return 1;
  if (/^thin.*Cross$/.test(name)) return 0.44;
  if (/^thin/.test(name)) return 0.25;
  if (/Cross$/.test(name)) return 0.75;
  return /Stripe$/.test(name) ? 0.5 : 0;
}

/* The one colour a shading comes to, or null for none */
export function vwShade(el: any) {
  var fill = el.getAttribute("w:fill"), ink = el.getAttribute("w:color"), share = vwPatternShare(vwVal(el) || "");
  var paper = /^[0-9a-f]{6}$/i.test(fill || "") ? fill : null;
  if (!share) return paper && "#" + paper;
  ink = /^[0-9a-f]{6}$/i.test(ink || "") ? ink : "000000";
  paper = paper || "ffffff";
  return "#" + [0, 2, 4].map(function (i) {
    var v = parseInt(ink.substr(i, 2), 16) * share + parseInt(paper.substr(i, 2), 16) * (1 - share);
    return ("0" + Math.round(v).toString(16)).slice(-2);
  }).join("");
}

/* Whether Word writes in white on this: its brightness is 60 of 255 or less */
export function vwIsDark(hex: any) {
  function part(i) { return parseInt(hex.substr(i, 2), 16); }
  return 0.299 * part(1) + 0.587 * part(3) + 0.114 * part(5) <= 60;
}

/* Shading, and the colour of text on it that has none of its own. The two inks are in docx.html, which turns them over at night */
export function vwShadedValues(el: any, values: any) {
  var shade = vwKids(el, "shd")[0], colour = vwKids(el, "color")[0], hex = shade && vwShade(shade);
  if (hex) {
    values["background-color"] = hex;
    values["--vw-auto"] = vwIsDark(hex) ? "var(--vw-on-dark)" : "var(--vw-on-light)";
    if (el.localName === "tcPr" || el.localName === "tblPr" || (vwIsDark(hex) && !colour)) values.color = "var(--vw-auto)";
  }
  if (colour && vwVal(colour) === "auto") values.color = "var(--vw-auto, var(--vw-on-light))";
}

/*
 * A browser draws a line in whole dots of the screen, and a row grows or shrinks by what that
 * rounds off: Word's usual half a point came out as three quarters, and a page held fewer rows.
 * Each cell takes its share of it back (docx.html), from a property for each width of line in the
 * file, set anew whenever the page's zoom is.
 */
export let vwThinLines = {};

export function vwThinName(width: any) {
  vwThinLines[width] = true;
  return "var(--vw-thin-" + String(width).replace(".", "-") + ", 0px)";
}

export function vwLineWidth(border: any) {
  return /^[\d.]+pt (?!none)/.test(border || "") ? parseFloat(border) : 0;
}

/* What Word says of a table beyond what docx-preview keeps, once its rows are read */
export function vwReadTable(el: any, table: any) {
  var props = vwKids(el, "tblPr")[0];
  function get(name) { return props && vwKids(props, name)[0]; }
  var jc = get("jc"), rtl = get("bidiVisual"), space = get("tblCellSpacing"), gap = space && vwTwentieths(space);
  table.vwLines = get("tblBorders") ? vwReadLines(get("tblBorders")) : null;
  table.vwAt = jc ? vwVal(jc) : "";
  table.vwRtl = !!rtl && vwIsOn(rtl);
  table.vwIndent = vwTableIndent(props);
  table.vwMargin = vwCellMargin(props);
  table.vwFloats = !!get("tblpPr");
  table.vwNested = !!(el.parentNode && el.parentNode.closest && el.parentNode.closest("tc, w\\:tc"));
  if (table.vwRtl) {
    vwAddClass(table, "vw-rtl");
    if (table.cellStyle) vwSwapSides(table.cellStyle, "padding-");
    (table.children || []).forEach(function (row) {
      (row.children || []).forEach(function (cell) { if (cell.cssStyle) vwSwapSides(cell.cssStyle, "padding-"); });
    });
  }
  /* Columns kept as wide as they are written; docx-preview looks for this under another name */
  var layout = get("tblLayout"), wide = 0;
  if (layout && layout.getAttribute("w:type") === "fixed") {
    (table.columns || []).forEach(function (col) { wide += parseFloat(col.width) || 0; });
    if (wide && !/^[\d.]+(pt|%)$/.test(table.cssStyle.width || "")) table.cssStyle.width = vwR(wide) + "pt";
    if (wide) table.cssStyle["table-layout"] = "fixed";
  }
  /* With no width said of the table or any cell, its columns are as wide as what is in them. What is written is how that came out where it was saved */
  else if (/^(|auto)$/.test(table.cssStyle.width || "") && (table.children || []).length && table.children.every(function (row) {
    return (row.children || []).every(function (cell) { return /^(|auto)$/.test(cell.cssStyle && cell.cssStyle.width || ""); });
  })) table.columns = null;
  /* Each cell has the space on every side of it */
  if (gap) {
    table.vwSpaced = true;
    table.cssStyle["border-collapse"] = "separate";
    table.cssStyle["border-spacing"] = vwR(gap * 2) + "pt";
  }
}

/* A cell as drawn: how far its lines stand out, its text's colour, and the blank line it must end with */
export function vwFinishCell(el: any, cell: any) {
  var css = cell.cssStyle, last = el.lastElementChild;
  var above = css && vwLineWidth(css["border-top"]), below = css && vwLineWidth(css["border-bottom"]);
  if (above || below) {
    var parts = [above, below].filter(Boolean).map(vwThinName);
    el.classList.add("vw-lined");
    /* Cells that touch share a line between them */
    el.style.setProperty("--vw-thin", above === below && !cell.vwOwnLines ? parts[0] : "calc((" + parts.join(" + ") + ")" + (cell.vwOwnLines ? "" : " / 2") + ")");
  }
  if (css && css["--vw-auto"]) el.style.setProperty("--vw-auto", css["--vw-auto"]);
  /* The blank line a cell must end with takes no room under a table */
  if (last && last.tagName === "P" && last.previousElementSibling && last.previousElementSibling.tagName === "TABLE" && !last.textContent && !last.querySelector("img, svg, .vw-draw, br")) {
    last.classList.add("vw-shut");
  }
}
