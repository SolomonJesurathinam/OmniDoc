/*
 * What is drawn inside a cell, under its text: the bars and icons conditional formatting gives one,
 * the small charts Excel calls sparklines, and the patterns and diagonal lines of a cell's own look.
 * Each is a string of SVG or CSS, for xlsx.js and xlsx-styles.js to put in the page.
 */

/* ---------------------------------------------------------------------------------------------
 * Icons
 * --------------------------------------------------------------------------------------------- */

var VW_ICON = { red: "#D65532", yellow: "#EAC282", green: "#68A490", black: "#505050", grey: "#B1B1B1", dark: "#747474", pink: "#EDB3A8", blue: "#4A7EBB" };

/* Each set's icons from the lowest value up, by what vwIcon draws and its colour */
var VW_ICON_SETS = {
  "3Arrows": ["down red", "side yellow", "up green"], "3ArrowsGray": ["down dark", "side dark", "up dark"],
  "3Flags": ["flag red", "flag yellow", "flag green"], "3TrafficLights1": ["disc red", "disc yellow", "disc green"],
  "3TrafficLights2": ["light red", "light yellow", "light green"], "3Signs": ["diamond red", "triangle yellow", "disc green"],
  "3Symbols": ["ring-cross red", "ring-mark yellow", "ring-tick green"], "3Symbols2": ["cross red", "mark yellow", "tick green"],
  "4Arrows": ["down red", "falling yellow", "rising yellow", "up green"], "4ArrowsGray": ["down dark", "falling dark", "rising dark", "up dark"],
  "4RedToBlack": ["disc black", "disc grey", "disc pink", "disc red"], "4Rating": ["bars 1", "bars 2", "bars 3", "bars 4"],
  "4TrafficLights": ["disc black", "disc red", "disc yellow", "disc green"],
  "5Arrows": ["down red", "falling yellow", "side yellow", "rising yellow", "up green"],
  "5ArrowsGray": ["down dark", "falling dark", "side dark", "rising dark", "up dark"],
  "5Rating": ["bars 0", "bars 1", "bars 2", "bars 3", "bars 4"], "5Quarters": ["quarter 0", "quarter 1", "quarter 2", "quarter 3", "quarter 4"],
  "3Stars": ["star 0", "star 1", "star 2"], "3Triangles": ["down-point red", "dash yellow", "up-point green"],
  "5Boxes": ["boxes 0", "boxes 1", "boxes 2", "boxes 3", "boxes 4"]
};

/* Icon [i] of [set] as SVG 16 px square, or "" for one there is none of */
function vwIcon(set, i) {
  var name = (VW_ICON_SETS[set] || [])[i];
  if (!name) return "";
  var parts = name.split(" "), kind = parts[0], n = +parts[1], colour = VW_ICON[parts[1]], turn = { side: 90, down: 180, rising: 45, falling: 135 }[kind], body = "";
  function path(d, fill, more) { return '<path d="' + d + '" fill="' + fill + '"' + (more || "") + "/>"; }
  function disc(fill, r) { return '<circle cx="8" cy="8" r="' + r + '" fill="' + fill + '"/>'; }
  function stroke(d, ink, wide) { return path(d, "none", ' stroke="' + ink + '" stroke-width="' + wide + '"'); }
  var inks = { cross: "M4 4 12 12M12 4 4 12", tick: "M3 8.5 6.5 12 13 4.5", mark: "M8 2.5V10M8 11.5V13.5" };
  if (kind === "up" || turn) {
    body = path("M8 2 13.5 8 11.5 10 9.5 8V14H6.5V8L4.5 10 2.5 8Z", colour, turn ? ' transform="rotate(' + turn + ' 8 8)"' : "");
  } else if (kind === "flag") body = path("M3 2H4.5V14.5H3Z", VW_ICON.dark) + path("M4.5 2.5 13 6 4.5 9.5Z", colour);
  else if (kind === "disc") body = disc(colour, 6);
  else if (kind === "light") body = '<rect x="2" y="2" width="12" height="12" rx="1.5" fill="' + VW_ICON.black + '"/>' + disc(colour, 4.2);
  else if (kind === "diamond") body = path("M8 1.5 14.5 8 8 14.5 1.5 8Z", colour);
  else if (kind === "triangle") body = path("M8 2.5 14.5 13.5H1.5Z", colour);
  else if (inks[kind]) body = stroke(inks[kind], colour, 2.6);
  else if (/^ring-/.test(kind)) body = disc(colour, 6.5) + '<g transform="translate(8 8) scale(.68) translate(-8 -8)">' + stroke(inks[kind.slice(5)], "#fff", 2.4) + "</g>";
  else if (kind === "bars") for (var b = 0; b < 4; b++) body += '<rect x="' + (1.5 + b * 3.4) + '" y="' + (10.5 - b * 2.8) + '" width="2.8" height="' + (4 + b * 2.8) + '" fill="' + (b < n ? VW_ICON.blue : VW_ICON.grey) + '"/>';
  else if (kind === "quarter") {
    body = '<circle cx="8" cy="8" r="6" fill="#fff" stroke="' + VW_ICON.black + '" stroke-width="1"/>' +
      (n === 4 ? disc(VW_ICON.black, 6) : n ? path("M8 8V2A6 6 0 " + (n > 2 ? 1 : 0) + " 1 " + ["", "14 8", "8 14", "2 8"][n] + "Z", VW_ICON.black) : "");
  } else if (kind === "star") {
    var star = "M8 1.5 9.9 6 14.7 6.4 11 9.5 12.2 14.2 8 11.6 3.8 14.2 5 9.5 1.3 6.4 6.1 6Z";
    body = path(star, n === 2 ? VW_ICON.yellow : "#fff", ' stroke="#C79A4B" stroke-width=".8"') + (n === 1 ? path("M8 1.5V11.6L3.8 14.2 5 9.5 1.3 6.4 6.1 6Z", VW_ICON.yellow) : "");
  } else if (kind === "up-point") body = path("M8 4.5 14 11.5H2Z", colour);
  else if (kind === "down-point") body = path("M8 11.5 14 4.5H2Z", colour);
  else if (kind === "dash") body = '<rect x="2" y="6.5" width="12" height="3" fill="' + colour + '"/>';
  else if (kind === "boxes") {
    for (var q = 0; q < 4; q++) body += '<rect x="' + (q % 2 ? 8.5 : 2) + '" y="' + (q < 2 ? 8.5 : 2) + '" width="5.5" height="5.5" fill="' + (q < n ? VW_ICON.blue : VW_ICON.grey) + '"/>';
  }
  return '<svg class="vw-icon" viewBox="0 0 16 16" aria-hidden="true">' + body + "</svg>";
}

/* ---------------------------------------------------------------------------------------------
 * Data bars
 * --------------------------------------------------------------------------------------------- */

/*
 * A data bar, [from] and [to] being the shares of the cell it lies between, in hundredths from the
 * side bars start at, the other side where it runs to the [left]; and [axis] where nought is, or null.
 */
function vwBar(bar) {
  var x = Math.min(bar.from, bar.to), wide = Math.abs(bar.to - bar.from), css = "", edge = bar.left ? "right:" : "left:";
  var back = bar.to < bar.from !== !!bar.left, pale = "#" + vwBlend(bar.colour, "FFFFFF", 0.8);
  if (wide > 0.2) {
    css = '<i class="vw-bar" style="' + edge + x + "%;width:" + wide + "%;background:" +
      (bar.solid ? "#" + bar.colour : "linear-gradient(" + (back ? 270 : 90) + "deg,#" + bar.colour + "," + pale + ")") +
      (bar.edge ? ";border:1px solid #" + bar.edge : "") + '"></i>';
  }
  return css + (bar.axis !== null && bar.axis !== undefined ? '<i class="vw-axis" style="' + edge + bar.axis + "%;border-color:#" + (bar.axisInk || "000000") + '"></i>' : "");
}

/* ---------------------------------------------------------------------------------------------
 * Sparklines
 * --------------------------------------------------------------------------------------------- */

/*
 * A line of [values], null for a blank, as a small chart [w] by [h] px: [g] is its group, as
 * vwXlsxSparks reads one, and [least] and [most] the ends of its scale, null for the values' own.
 */
function vwSpark(values, g, w, h, least, most) {
  if (g.rtl) values = values.slice().reverse();
  if (g.blanks === "zero") values = values.map(function (v) { return v === null ? 0 : v; });
  var there = values.filter(function (v) { return v !== null; });
  if (!there.length || w < 4 || h < 4) return "";
  var low = Math.min.apply(0, there), high = Math.max.apply(0, there), n = values.length, body = "";
  var lo = least === null ? low : least, hi = most === null ? high : most, wins = g.type === "stacked", line = g.type === "line";
  if (wins) { lo = -1; hi = 1; }
  if (!line && !wins) { hi = Math.max(hi, 0); if (hi <= 0) lo = Math.min(lo, 0); }
  if (!(hi > lo)) { hi = lo + 1; lo -= line ? 1 : 0; }
  var pad = line ? Math.max(3, g.weight * 2) : 2.5, room = h - 2 * pad, across = w - 2 * 3;
  function r(v) { return Math.round(v * 100) / 100; }
  function y(v) { return pad + room * (1 - (Math.min(hi, Math.max(lo, v)) - lo) / (hi - lo)); }
  function x(i) { return line ? 3 + (n > 1 ? across * i / (n - 1) : across / 2) : 3 + across * (i + 0.5) / n; }
  function ink(i, otherwise) {
    var v = values[i], first = values.findIndex(function (q) { return q !== null; }), last = n - 1;
    while (values[last] === null) last--;
    return g.high && v === high ? g.inks.High : g.low && v === low ? g.inks.Low : g.first && i === first ? g.inks.First :
      g.last && i === last ? g.inks.Last : g.negative && v < 0 ? g.inks.Negative : otherwise;
  }
  if (line) {
    var d = "", on = false;
    values.forEach(function (v, i) {
      if (v === null) { if (g.blanks !== "span") on = false; return; }
      d += (on ? "L" : "M") + r(x(i)) + " " + r(y(v));
      on = true;
    });
    body = '<path d="' + d + '" fill="none" stroke="#' + g.inks.Series + '" stroke-width="' + r(g.weight * 4 / 3) + '" stroke-linejoin="round"/>';
    values.forEach(function (v, i) {
      var spot = v !== null && ink(i, g.markers ? g.inks.Markers : null);
      if (spot) body += '<circle cx="' + r(x(i)) + '" cy="' + r(y(v)) + '" r="' + r(Math.max(1.6, g.weight * 1.6)) + '" fill="#' + spot + '"/>';
    });
  } else {
    var each = across / n, wide = Math.max(1, each * 0.72), base = wins ? h / 2 : y(Math.max(lo, 0));
    values.forEach(function (v, i) {
      if (v === null || (!v && (wins || lo <= 0))) return;
      var top = wins ? (v > 0 ? h / 2 - room / 2 : h / 2 + 0.5) : Math.min(base, y(v)), tall = wins ? room / 2 - 0.5 : Math.max(1, Math.abs(y(v) - base));
      if (!wins && v > 0 && tall === 1) top = base - 1;
      body += '<rect x="' + r(x(i) - wide / 2) + '" y="' + r(top) + '" width="' + r(wide) + '" height="' + r(tall) + '" fill="#' + ink(i, g.inks.Series) + '"/>';
    });
  }
  if (g.axis && lo <= 0 && hi >= 0) body += '<path d="M2 ' + r(y(0)) + "H" + r(w - 2) + '" stroke="#' + g.inks.Axis + '" stroke-width="1"/>';
  return '<svg class="vw-spark" viewBox="0 0 ' + r(w) + " " + r(h) + '" preserveAspectRatio="none" aria-hidden="true">' + body + "</svg>";
}

/* ---------------------------------------------------------------------------------------------
 * A cell's own ground
 * --------------------------------------------------------------------------------------------- */

/* Whether a pattern's own colour is at a pixel of its tile, 8 px square */
var VW_PATTERN_AT = {
  darkGray: function (x, y) { return y % 2 ? x % 4 !== (y % 4 === 1 ? 0 : 2) : true; },
  mediumGray: function (x, y) { return (x + y) % 2 === 0; },
  lightGray: function (x, y) { return x % 2 === 0 && y % 2 === 0; },
  gray125: function (x, y) { return y % 2 === 0 && x % 4 === (y % 4 ? 2 : 0); },
  gray0625: function (x, y) { return y % 4 === 0 && x % 4 === (y % 8 ? 2 : 0); },
  darkHorizontal: function (x, y) { return y % 4 < 2; }, lightHorizontal: function (x, y) { return y % 4 === 0; },
  darkVertical: function (x) { return x % 4 < 2; }, lightVertical: function (x) { return x % 4 === 0; },
  darkDown: function (x, y) { return (x - y + 8) % 4 < 2; }, lightDown: function (x, y) { return (x - y + 8) % 4 === 0; },
  darkUp: function (x, y) { return (x + y) % 4 < 2; }, lightUp: function (x, y) { return (x + y) % 4 === 0; },
  darkGrid: function (x, y) { return (x % 4 < 2) === (y % 4 < 2); }, lightGrid: function (x, y) { return x % 4 === 0 || y % 4 === 0; },
  darkTrellis: function (x, y) { return y % 2 === 0 || (x + (y % 4 === 1 ? 0 : 2)) % 4 < 2; },
  lightTrellis: function (x, y) { return (x + y) % 4 === 0 || (x - y + 8) % 4 === 0; }
};

function vwSvgUrl(svg) { return 'url("data:image/svg+xml,' + encodeURIComponent(svg).replace(/'/g, "%27") + '")'; }

/*
 * A look's [paint], as vwXlFill gives one, as a CSS background: "p" a pattern of a kind and its two
 * colours, or "g" a gradient, its angle or the place it spreads from, and its stops. [ink] turns a
 * colour over for the night.
 */
function vwPaintCss(paint, ink) {
  var parts = paint.split("|");
  if (parts[0] === "g") {
    var stops = parts.slice(2).map(function (s) { var at = s.split("@"); return "#" + ink(at[0]) + " " + Math.round(at[1] * 1000) / 10 + "%"; }).join(",");
    return /^-?[\d.]+$/.test(parts[1]) ? "linear-gradient(" + (+parts[1] + 90) + "deg," + stops + ")" : "radial-gradient(farthest-corner at " + parts[1] + "," + stops + ")";
  }
  var on = VW_PATTERN_AT[parts[1]], d = "";
  for (var y = 0; y < 8; y++) for (var x = 0; x < 8; x++) if (on(x, y)) d += "M" + x + " " + y + "h1v1h-1z";
  return vwSvgUrl('<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8" shape-rendering="crispEdges"><path fill="#' + ink(parts[2]) + '" d="' + d + '"/></svg>') + " 0 0 / 8px 8px";
}

/* The lines across a cell from corner to corner, [d] being { up, down, line }, as a CSS background */
function vwDiagonalCss(d, ink) {
  var e = d.line, dash = e.st === "dashed" ? ' stroke-dasharray="6 3"' : e.st === "dotted" ? ' stroke-dasharray="1 2"' : "";
  var path = (d.down ? "M0 0 100 100" : "") + (d.up ? "M0 100 100 0" : "");
  return vwSvgUrl('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none" width="100%" height="100%"><path fill="none" vector-effect="non-scaling-stroke" stroke="#' +
    ink(e.c || "000000") + '" stroke-width="' + (e.st === "double" ? 1 : e.w) + '"' + dash + ' d="' + path + '"/></svg>') + " 0 0 / 100% 100% no-repeat";
}
