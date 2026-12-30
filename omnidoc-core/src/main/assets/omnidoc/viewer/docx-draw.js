"use strict";

/*
 * Word's drawings: shapes, text boxes, groups, charts, SmartArt, and pictures set apart from the text.
 * docx-preview reads only a picture, and of anything newer the crude copy Word saves beside it
 * for Word 2007, so the drawing itself is read here (vwReadDrawing), drawn by drawml.js and
 * its companions, and placed where Word places it (vwDrawAnchored and vwSettleDrawings).
 */
var VW_DRAWN = { wsp: 1, wgp: 1, wpc: 1, chart: 1, relIds: 1 };
var vwDocTheme = null;
/* By run settings, the stops of the colours its letters run through */
var vwInkStops = new WeakMap();

/* Word writes a newer drawing beside its older copy; this is the one that can be drawn whole, or null */
function vwNewerDrawing(el) {
  if (el.localName !== "AlternateContent") return null;
  var choice = vwAll(el, "Choice").filter(function (c) {
    var kind = vwGraphic(vwAt(c, "drawing"));
    return kind && (VW_DRAWN[kind.localName] || kind.localName === "pic");
  })[0];
  return choice ? vwAt(choice, "drawing") : null;
}

function vwGraphic(drawing) {
  var data = drawing && (vwAt(drawing, "anchor/graphic/graphicData") || vwAt(drawing, "inline/graphic/graphicData"));
  return data && data.firstElementChild;
}

/* ---- Reading ---- */

function vwReadDrawing(parser, el) {
  var frame = vwAt(el, "anchor") || vwAt(el, "inline"), what = vwGraphic(el), inline = frame && frame.localName === "inline";
  /* A picture in the line of text stays docx-preview's */
  if (!what || !(VW_DRAWN[what.localName] || (what.localName === "pic" && !inline))) return null;
  var node = { type: "drawing", children: [], cssStyle: {} }, size = vwAt(frame, "extent"), effect = vwAt(frame, "effectExtent");
  function pt(from, name) { return vwNum(from, name, 0) / VW_EMU; }
  var draw = node.vwDraw = {
    w: pt(size, "cx"), h: pt(size, "cy"), inline: inline,
    effect: ["l", "t", "r", "b"].map(function (k) { return pt(effect, k); }),
    root: vwReadPart(parser, what, node)
  };
  if (!draw.root) return null;
  if (vwYes((vwAt(frame, "docPr") || frame).getAttribute("hidden"))) draw.hidden = true;
  if (!inline) {
    draw.dist = ["distT", "distR", "distB", "distL"].map(function (k) { return pt(frame, k); });
    draw.behind = vwYes(frame.getAttribute("behindDoc"));
    draw.order = vwNum(frame, "relativeHeight", 0);
    draw.inCell = !/^(0|false)$/.test(frame.getAttribute("layoutInCell") || "");
    draw.x = vwReadPosition(vwAt(frame, "positionH"), "column");
    draw.y = vwReadPosition(vwAt(frame, "positionV"), "paragraph");
    var simple = vwYes(frame.getAttribute("simplePos")) && vwAt(frame, "simplePos");
    if (simple) { draw.x = { from: "page", at: pt(simple, "x") }; draw.y = { from: "page", at: pt(simple, "y") }; }
    draw.wrap = null;
    for (var c = frame.firstElementChild; c; c = c.nextElementSibling) {
      if (/^wrap(Square|Tight|Through|TopAndBottom)$/.test(c.localName)) {
        draw.wrap = c.localName === "wrapTopAndBottom" ? "across" : "beside";
        draw.side = c.getAttribute("wrapText") || "bothSides";
        /* The outline the words follow, in shares of the drawing's size */
        var outline = /^wrap(Tight|Through)$/.test(c.localName) && vwAt(c, "wrapPolygon");
        if (outline) {
          draw.outline = [].map.call(outline.children, function (at) { return [vwNum(at, "x", 0) / 21600, vwNum(at, "y", 0) / 21600]; });
        }
      }
    }
  }
  return node;
}

function vwReadPosition(el, from) {
  var out = { from: (el && el.getAttribute("relativeFrom")) || from, at: 0 };
  var align = vwAt(el, "align"), offset = vwAt(el, "posOffset"), pct = vwAt(el, "pctPosHOffset") || vwAt(el, "pctPosVOffset");
  if (align) out.align = align.textContent.trim();
  else if (pct) out.share = parseFloat(pct.textContent) / 1e5;
  else if (offset) out.at = (parseFloat(offset.textContent) || 0) / VW_EMU;
  return out;
}

/* A copy of a piece of the file's XML, which does not hold the rest of the document with it */
function vwKeep(el) {
  if (!el) return null;
  var doc = document.implementation.createDocument(null, null, null);
  return doc.importNode(el, true);
}

/* Colours the letters Word fills or outlines as WordArt, before anything is drawn */
function vwInkText() {
  docx.word.vwTakeInks().forEach(function (ink) {
    var values = ink.values, solid = vwAt(ink.el, "solidFill"), color = solid && vwColor(solid, vwDocTheme, null);
    if (ink.el.localName === "textOutline") {
      var wide = vwNum(ink.el, "w", 0) / VW_EMU;
      if (color && wide > 0) values["-webkit-text-stroke"] = vwR(wide) + "pt " + vwRgba(color);
      return;
    }
    if (color) values.color = vwRgba(color);
    if (vwAt(ink.el, "noFill")) values["-webkit-text-fill-color"] = "transparent";
    var stops = vwAll(vwAt(ink.el, "gradFill/gsLst"), "gs").map(function (gs) {
      return { at: vwNum(gs, "pos", 0) / 1e5, color: vwColor(gs, vwDocTheme, null) };
    }).filter(function (s) { return s.color; }).sort(function (a, b) { return a.at - b.at; });
    if (stops.length < 2) return;
    var turn = vwNum(vwAt(ink.el, "gradFill/lin"), "ang", 0) / 60000;
    vwInkStops.set(values, { stops: stops, turn: turn });
    values.color = vwRgba(stops[0].color);
    values["background-image"] = "linear-gradient(" + (turn + 90) + "deg," + stops.map(function (s) {
      return vwRgba(s.color) + " " + vwR(s.at * 100) + "%";
    }).join(",") + ")";
    values["-webkit-background-clip"] = "text";
    values["-webkit-text-fill-color"] = "transparent";
  });
}

function vwReadPart(parser, el, node) {
  var spec = { kind: el.localName };
  function frame(x) {
    if (!x) return;
    var off = vwAt(x, "off"), ext = vwAt(x, "ext"), cho = vwAt(x, "chOff"), che = vwAt(x, "chExt");
    spec.box = [vwNum(off, "x", 0), vwNum(off, "y", 0), vwNum(ext, "cx", 0), vwNum(ext, "cy", 0)];
    spec.rot = vwNum(x, "rot", 0) / 60000;
    spec.flipH = vwYes(x.getAttribute("flipH"));
    spec.flipV = vwYes(x.getAttribute("flipV"));
    if (che) spec.inner = [vwNum(cho, "x", 0), vwNum(cho, "y", 0), vwNum(che, "cx", 0), vwNum(che, "cy", 0)];
  }
  switch (el.localName) {
    case "wsp":
      frame(vwAt(el, "spPr/xfrm"));
      spec.props = vwKeep(vwAt(el, "spPr"));
      spec.style = vwKeep(vwAt(el, "style"));
      spec.body = vwKeep(vwAt(el, "bodyPr"));
      var content = vwAt(el, "txbx/txbxContent");
      if (content) node.children.push(spec.text = { type: "vwText", children: parser.parseBodyElements(content) });
      return spec;
    case "wgp": case "grpSp": case "wpc":
      frame(vwAt(el, "grpSpPr/xfrm"));
      spec.kind = "group";
      spec.fill = vwKeep(vwFillOf(vwAt(el, "grpSpPr") || vwAt(el, "bg")));
      spec.kids = [];
      for (var c = el.firstElementChild; c; c = c.nextElementSibling) {
        var kid = /^(wsp|wgp|grpSp|pic|graphicFrame)$/.test(c.localName) && vwReadPart(parser, c, node);
        if (kid) spec.kids.push(kid);
      }
      return spec;
    case "graphicFrame":
      frame(vwAt(el, "xfrm"));
      el = vwAt(el, "graphic/graphicData/chart") || vwAt(el, "graphic/graphicData/relIds");
      if (!el) return null;
      if (el.localName === "relIds") return vwReadSmart(el, spec);
      spec.kind = "chart";
      /* falls through */
    case "chart":
      for (var i = 0; i < el.attributes.length; i++) if (el.attributes[i].localName === "id") spec.id = el.attributes[i].value;
      return spec.id ? spec : null;
    case "relIds": return vwReadSmart(el, spec);
    case "pic":
      frame(vwAt(el, "spPr/xfrm"));
      spec.props = vwKeep(vwAt(el, "spPr"));
      spec.blip = vwKeep(vwAt(el, "blipFill/blip"));
      var crop = vwAt(el, "blipFill/srcRect");
      spec.crop = ["l", "t", "r", "b"].map(function (k) { return vwNum(crop, k, 0) / 1e5; });
      return spec;
  }
  return null;
}

/* A diagram: where its data and its layout are */
function vwReadSmart(el, spec) {
  spec.kind = "smart";
  for (var i = 0; i < el.attributes.length; i++) {
    if (el.attributes[i].localName === "dm") spec.data = el.attributes[i].value;
    if (el.attributes[i].localName === "lo") spec.layout = el.attributes[i].value;
  }
  return spec.data ? spec : null;
}

/* ---- Old shapes ---- */

var VW_OLD_SHAPES = {
  rect: "rect", roundrect: "roundRect", oval: "ellipse", line: "line",
  1: "rect", 2: "roundRect", 3: "ellipse", 4: "diamond", 5: "triangle", 6: "rtTriangle", 7: "parallelogram", 8: "trapezoid", 9: "hexagon",
  10: "octagon", 11: "plus", 12: "star5", 13: "rightArrow", 15: "homePlate", 16: "cube", 20: "line", 22: "can", 23: "donut", 32: "line",
  55: "chevron", 56: "pentagon", 61: "wedgeRectCallout", 62: "wedgeRoundRectCallout", 63: "wedgeEllipseCallout", 65: "foldedCorner",
  66: "leftArrow", 67: "downArrow", 68: "upArrow", 69: "leftRightArrow", 70: "upDownArrow", 74: "heart", 109: "flowChartProcess",
  110: "flowChartDecision", 202: "rect"
};

function vwOldLength(v, otherwise) {
  var m = /^\s*(-?[\d.]+)\s*(pt|in|cm|mm|px|pc|emu)?/.exec(v || "");
  if (!m) return otherwise;
  return m[1] * ({ "in": 72, cm: 72 / 2.54, mm: 72 / 25.4, px: 0.75, pc: 12, emu: 1 / VW_EMU }[m[2]] || 1);
}

/*
 * A shape in VML, which Word 2007 and before wrote and Word still writes for WordArt and
 * watermarks. One picture or a group is left to docx-preview.
 */
function vwReadOldShape(parser, pict) {
  var type = vwAt(pict, "shapetype"), el = null;
  for (var c = pict.firstElementChild; c; c = c.nextElementSibling) {
    if (/^(shape|rect|roundrect|oval|line)$/.test(c.localName)) { if (el) return null; el = c; } else if (c.localName === "group") return null;
  }
  if (!el || vwAt(el, "imagedata")) return null;
  var style = {}, at = null;
  (el.getAttribute("style") || "").split(";").forEach(function (s) {
    var i = s.indexOf(":");
    if (i > 0) style[s.slice(0, i).trim().toLowerCase()] = s.slice(i + 1).trim();
  });
  var spt = /_t(\d+)$/.exec(el.getAttribute("type") || "") || /_t(\d+)$/.exec((type && type.getAttribute("id")) || "");
  var path = vwAt(el, "textpath"), name = VW_OLD_SHAPES[el.localName === "shape" ? spt && spt[1] : el.localName];
  if (!path && !name) return null;
  var draw = {
    w: vwOldLength(style.width, 0), h: vwOldLength(style.height, 0), inline: style.position !== "absolute", effect: [0, 0, 0, 0], dist: [0, 9, 0, 9],
    x: { from: { page: "page", margin: "margin" }[style["mso-position-horizontal-relative"]] || "column", at: vwOldLength(style["margin-left"], 0) },
    y: { from: { page: "page", margin: "margin" }[style["mso-position-vertical-relative"]] || "paragraph", at: vwOldLength(style["margin-top"], 0) },
    order: parseFloat(style["z-index"]) || 0, inCell: true, wrap: null, side: "bothSides"
  };
  ["x", "y"].forEach(function (k) {
    var a = style[k === "x" ? "mso-position-horizontal" : "mso-position-vertical"];
    if (/^(left|center|right|top|bottom|inside|outside)$/.test(a || "")) draw[k].align = a;
  });
  draw.behind = draw.order < 0;
  if (draw.behind) draw.order += 2147483648;
  var wrap = vwAt(el, "wrap"), how = wrap && wrap.getAttribute("type");
  if (/^(square|tight|through)$/.test(how || "")) draw.wrap = "beside"; else if (how === "topAndBottom") draw.wrap = "across";
  var spec = { kind: "old", name: name, rot: parseFloat(style.rotation) || 0, flipH: /x/.test(style.flip || ""), flipV: /y/.test(style.flip || "") };
  if (/fd$/.test(style.rotation || "")) spec.rot /= 65536;
  if (el.localName === "line") {
    var a = (el.getAttribute("from") || "0,0").split(","), b = (el.getAttribute("to") || "0,0").split(",");
    a = a.map(function (v) { return vwOldLength(v, 0); }); b = b.map(function (v) { return vwOldLength(v, 0); });
    draw.w = Math.abs(b[0] - a[0]); draw.h = Math.abs(b[1] - a[1]);
    draw.x.at += Math.min(a[0], b[0]); draw.y.at += Math.min(a[1], b[1]);
    spec.flipV = (b[0] - a[0]) * (b[1] - a[1]) < 0;
  }
  function on(attr, child) {
    var v = el.getAttribute(attr) || (child && child.getAttribute("on")) || (type && type.getAttribute(attr));
    return !/^(f|false|0)$/.test(v || "");
  }
  function color(v, otherwise) { return ((v || "").split(" ")[0] || otherwise).replace(/^window$/i, "white").replace(/^windowText$/i, "black"); }
  var fill = vwAt(el, "fill"), line = vwAt(el, "stroke");
  spec.fill = on("filled", fill) && name !== "line" ? color(el.getAttribute("fillcolor"), "white") : "none";
  spec.fade = fill && fill.getAttribute("opacity");
  spec.fade = /f$/.test(spec.fade || "") ? parseFloat(spec.fade) / 65536 : /%$/.test(spec.fade || "") ? parseFloat(spec.fade) / 100 : spec.fade ? parseFloat(spec.fade) : 1;
  spec.stroke = on("stroked", line) ? color(el.getAttribute("strokecolor"), "black") : "none";
  spec.weight = vwOldLength(el.getAttribute("strokeweight"), 0.75);
  if (line && line.getAttribute("dashstyle") && line.getAttribute("dashstyle") !== "solid") spec.dash = /dot/i.test(line.getAttribute("dashstyle")) ? "1 2" : "4 3";
  if (path) {
    spec.words = path.getAttribute("string") || "";
    var font = {};
    (path.getAttribute("style") || "").split(";").forEach(function (s) { var i = s.indexOf(":"); if (i > 0) font[s.slice(0, i).trim()] = s.slice(i + 1).trim(); });
    spec.font = font;
    if (!spec.words) return null;
  }
  var node = { type: "drawing", children: [], cssStyle: {}, vwDraw: draw }, box = vwAt(el, "textbox"), content = vwAt(box, "txbxContent");
  draw.root = spec;
  if (content) {
    node.children.push(spec.text = { type: "vwText", children: parser.parseBodyElements(content) });
    spec.inset = (box.getAttribute("inset") || "").split(",").map(function (v, i) { return vwOldLength(v, i % 2 ? 3.6 : 7.2); });
    while (spec.inset.length < 4) spec.inset.push(spec.inset.length % 2 ? 3.6 : 7.2);
    spec.anchor = { middle: "ctr", bottom: "b" }[style["v-text-anchor"]] || "t";
  }
  /* A shape set in the line but floated by position:relative and the like is left in the line */
  return draw.w > 0 || draw.h > 0 ? node : at;
}

/* ---- Drawing ---- */

/* Installed from the h hook in docx.js */
function vwDrawDrawings(renderer) {
  var createPageElement = renderer.createPageElement;
  renderer.createPageElement = function (className, props) {
    this.vwSection = props;
    return createPageElement.apply(this, arguments);
  };
  var createSectionContent = renderer.createSectionContent;
  renderer.createSectionContent = function (props) {
    this.vwSection = props;
    return createSectionContent.apply(this, arguments);
  };
  var renderHeaderFooter = renderer.renderHeaderFooter;
  renderer.renderHeaderFooter = function () {
    this.vwInMargin = true;
    try { return renderHeaderFooter.apply(this, arguments); } finally { this.vwInMargin = false; }
  };
  var renderDrawing = renderer.renderDrawing;
  renderer.renderDrawing = function (node) {
    if (!node.vwDraw) return renderDrawing.call(this, node);
    try {
      return vwPlaceDrawing(this, node);
    } catch (e) {
      console.warn("docx-draw: drawing not drawn", e);
      return null;
    }
  };
  /* What is anchored to a paragraph is placed from its first line, wherever in it the anchor sits */
  var renderParagraph = renderer.renderParagraph;
  renderer.renderParagraph = function (para) {
    var el = renderParagraph.call(this, para);
    if (el && el.querySelector) {
      var held = [].filter.call(el.querySelectorAll(".vw-anchor"), function (a) { return a.closest("p") === el; });
      for (var i = held.length - 1; i >= 0; i--) el.insertBefore(held[i], el.firstChild);
    }
    return el;
  };
}

function vwDiv(css, parent) {
  var el = document.createElement("div");
  el.style.cssText = css;
  if (parent) parent.appendChild(el);
  return el;
}

function vwPt(n) { return vwR(n) + "pt"; }

function vwPlaceDrawing(renderer, node) {
  var draw = node.vwDraw, w = draw.w, h = draw.h, out = document.createElement("div");
  if (draw.hidden) return null;
  /* Nothing has to go round what is all in the page's margin */
  if (draw.wrap && !draw.inline && !renderer.vwInMargin && draw.y.from === "page" && !draw.y.align) {
    var sheet = vwPaper(renderer.vwSection);
    if (draw.y.at >= sheet.h - sheet.b || draw.y.at + h <= sheet.t) draw = Object.assign({}, draw, { wrap: null });
  }
  out.className = "vw-draw";
  var css = "width:" + vwPt(w) + ";height:" + vwPt(h) + ";text-indent:0;";
  if (draw.inline) {
    var e = draw.effect;
    out.style.cssText = css + "display:inline-block;position:relative;margin:" + [e[1], e[2], e[3], e[0]].map(vwPt).join(" ");
  } else {
    out.className += " vw-anchor";
    /* Office stacks what is behind the text and before it each by its own order. A header's lie under the page's. */
    var rank = Math.min(5e8, Math.round(draw.order / 4));
    var z = renderer.vwInMargin ? (draw.behind ? -2000000000 : -1400000000) + rank : draw.behind ? -700000000 + rank : 1 + rank;
    var inCell = false;
    for (var p = node.parent; p; p = p.parent) if (p.type === "cell") inCell = true;
    out.vwPlace = { draw: Object.assign({}, draw), page: renderer.vwSection, inCell: inCell && draw.inCell, margin: renderer.vwInMargin };
    /* A float is not positioned itself: in columns Chrome paints a positioned one in the wrong place */
    out.style.cssText = css + (draw.wrap ? "float:left" : "display:inline-block;position:absolute;z-index:" + z);
    vwAimDrawing(out);
  }
  var part = vwDrawPart(renderer, draw.root, 0, 0, w, h, null);
  if (draw.wrap) part.style.position = "relative";
  out.appendChild(part);
  return out;
}

/* The page of [props] in points */
function vwPaper(props) {
  var size = (props && props.pageSize) || {}, m = (props && props.pageMargins) || {};
  function n(v, otherwise) { v = parseFloat(v); return isFinite(v) ? v : otherwise; }
  return { w: n(size.width, 612), h: n(size.height, 792), l: n(m.left, 72), r: n(m.right, 72), t: Math.abs(n(m.top, 72)), b: Math.abs(n(m.bottom, 72)) };
}

/* Where a position puts something [size] long, from the page's edge, or from what it is measured from where that is not the page's */
function vwAlong(pos, size, page, across) {
  var from = pos.from, a = 0, b = across ? page.w : page.h, start = across ? page.l : page.t, end = b - (across ? page.r : page.b);
  if (/^(margin|column|character|paragraph|line)$/.test(from)) { a = start; b = end; }
  else if (from === "leftMargin" || from === "insideMargin" || from === "topMargin") b = start;
  else if (from === "rightMargin" || from === "outsideMargin" || from === "bottomMargin") a = end;
  if (pos.share !== undefined) return a + pos.share * (b - a);
  switch (pos.align) {
    case "center": return (a + b - size) / 2;
    case "right": case "bottom": case "outside": return b - size;
    case "left": case "top": case "inside": return a;
  }
  return a + pos.at;
}

/* As much of a drawing's place as is known before the page is laid out; vwSettleDrawings sees to the rest */
function vwAimDrawing(el) {
  var place = el.vwPlace, draw = place.draw, page = vwPaper(place.page);
  if (draw.wrap) return;
  el.style.left = vwPt(vwAlong(draw.x, draw.w, page, true));
  if (/^(paragraph|line)$/.test(draw.y.from) && !draw.y.align) el.style.marginTop = vwPt(draw.y.at);
  else el.style.top = vwPt(vwAlong(draw.y, draw.h, page, false));
}

/*
 * The places that wait on the page's layout: drawings in a table's cell or in columns, which are
 * measured from those, and drawings text wraps round, which float. A float is set at its
 * paragraph's side, as far down as Word has it, with the lines above it left their full width
 * by shape-outside. One that belongs above its paragraph moves into the paragraph it is beside.
 */
function vwSettleDrawings(ratio) {
  [].forEach.call(document.querySelectorAll(".docx-wrapper .vw-hole"), function (el) { el.remove(); });
  if (/Android/.test(navigator.userAgent)) vwFitWords();
  /* One no text wraps round moves nothing else, so many are measured before any of them is moved: a page can hold thousands */
  var moves = [];
  function move() {
    moves.forEach(function (to) { to[0].style[to[1]] = to[2]; });
    moves = [];
  }
  [].forEach.call(document.querySelectorAll(".docx-wrapper .vw-anchor"), function (el) {
    var place = el.vwPlace;
    if (!place || el.parentNode.closest(".vw-draw")) return;
    /* From its own paragraph each time, though a float can have been moved to one above it */
    var home = el.vwHome && el.vwHome.isConnected ? el.vwHome : (el.vwHome = el.closest("p"));
    var draw = place.draw, p = home, sheet = el.closest("section.docx");
    if (!p || !sheet) return;
    if (draw.wrap) move();
    vwFitDrawing(el, draw, ratio);
    /* A paragraph starts, for Word, above the space before it */
    if (!draw.wrap && /^(paragraph|line)$/.test(draw.y.from) && !draw.y.align) {
      moves.push([el, "marginTop", vwPt(draw.y.at - (parseFloat(getComputedStyle(p).marginTop) || 0) * ratio)]);
    }
    var cell = place.inCell && el.closest("td"), page = vwPaper(place.page), columned = p.closest(".vw-col");
    var s = sheet.getBoundingClientRect(), room;
    if (cell) {
      var style = getComputedStyle(cell), box = cell.getBoundingClientRect();
      room = { l: box.left + parseFloat(style.paddingLeft), r: box.right - parseFloat(style.paddingRight), t: box.top };
    } else if (columned) {
      var cs = getComputedStyle(columned), cb = columned.getBoundingClientRect();
      room = { l: cb.left + parseFloat(cs.paddingLeft) + parseFloat(cs.borderLeftWidth), r: cb.right, t: s.top };
    } else {
      room = { l: s.left + page.l / ratio, r: s.right - page.r / ratio, t: s.top };
    }
    var local = Object.assign({}, page), byRoom = cell || (columned && /^(column|character)$/.test(draw.x.from));
    if (byRoom) { local.w = (room.r - room.l) * ratio; local.l = local.r = 0; }
    /* From the left edge of what the text is set in, or of the page */
    var x = vwAlong(cell ? Object.assign({}, draw.x, { from: "column" }) : draw.x, draw.w, local, true), left = byRoom ? room.l + x / ratio : s.left + x / ratio;
    if (!draw.wrap) {
      if (byRoom) moves.push([el, "left", vwPt((left - s.left) * ratio)]);
      if (cell && !/^(paragraph|line)$/.test(draw.y.from) && !draw.y.align) moves.push([el, "top", vwPt((room.t - s.top) * ratio + draw.y.at)]);
      return;
    }
    var least = 20 / ratio, align = getComputedStyle(p).textAlign;
    if (!cell && draw.wrap === "beside" && draw.side === "bothSides" && !/^(right|end|center)$/.test(align) &&
        left - room.l >= least && room.r - left - draw.w / ratio >= least) {
      vwAround(el, draw, page, p, left, s, ratio);
    } else {
      el.style.position = "";
      el.style.left = el.style.top = "";
      vwFloatDrawing(el, p, draw, page, room, left, s, ratio, !!cell);
    }
  });
  move();
}

/* A text box that is as high as its text: Word sets its height anew, whatever the file says */
function vwFitDrawing(el, draw, ratio) {
  var spec = draw.root, geom = vwAt(spec.props, "prstGeom"), holder = el.querySelector(".vw-words");
  if (spec.kind !== "wsp" || !holder || spec.rot || !vwAt(spec.body, "spAutoFit") || !geom || geom.getAttribute("prst") !== "rect") return;
  if (/^(vert|eaVert|vert270|wordArtVert)/.test(spec.body.getAttribute("vert") || "")) return;
  var part = el.firstElementChild, svg = part.querySelector("svg"), pad = (vwNum(spec.body, "tIns", 45720) + vwNum(spec.body, "bIns", 45720)) / VW_EMU;
  var need = holder.firstElementChild.getBoundingClientRect().height * ratio + pad;
  /* Less than half a line is only the difference between two ways of measuring */
  if (Math.abs(need - draw.h) < 6) return;
  draw.h = need;
  el.style.height = part.style.height = svg.style.height = vwPt(need);
  holder.style.height = vwPt(need - pad);
}

/*
 * Words on both sides of a drawing, which a float cannot have. The drawing is set on the page by
 * itself, and each line beside it is given a gap as wide as it where the words reach it, so a line
 * reads on past the drawing as Word's does. [hole] is in pixels, with the drawing's outline if the
 * words follow that.
 */
function vwAround(el, draw, page, p, left, s, ratio) {
  var style = getComputedStyle(p), byPara = /^(paragraph|line)$/.test(draw.y.from) && !draw.y.align, css = el.style;
  var top = p.getBoundingClientRect().top - (byPara ? parseFloat(style.marginTop) || 0 : 0);
  /* Before the pages are cut, how far down its page a paragraph sits is not known */
  if (byPara) top += draw.y.at / ratio;
  else if (vwPages.settled) top = s.top + vwAlong(draw.y, draw.h, page, false) / ratio;
  css.cssFloat = "none";
  css.shapeOutside = "none";
  css.position = "absolute";
  css.margin = "0";
  css.left = vwPt((left - s.left) * ratio);
  css.top = vwPt((top - s.top) * ratio);
  var w = draw.w / ratio, h = draw.h / ratio, dist = draw.dist.map(function (d) { return d / ratio; });
  var hole = { l: left - dist[3], r: left + w + dist[1], t: top - dist[0], b: top + h + dist[2] };
  if (!draw.outline) {
    /* Its shadow or the thickness of its line counts as the drawing */
    hole.l -= draw.effect[0] / ratio;
    hole.t -= draw.effect[1] / ratio;
    hole.r += draw.effect[2] / ratio;
    hole.b += draw.effect[3] / ratio;
  } else {
    hole.outline = draw.outline.map(function (at) { return [left + at[0] * w, top + at[1] * h]; });
    hole.dist = dist;
  }
  while (p.previousElementSibling && p.previousElementSibling.getBoundingClientRect().bottom > hole.t + 1) p = p.previousElementSibling;
  for (; p; p = p.nextElementSibling) {
    var box = p.getBoundingClientRect();
    if (box.top >= hole.b) break;
    if (p.tagName === "P" && box.height > 0) vwOpenLines(p, hole, ratio);
  }
}

/* From where to where a drawing keeps the words of a line between [top] and [bottom] off it, or null */
function vwHoleAt(hole, top, bottom) {
  if (bottom <= hole.t + 1 || top >= hole.b - 1) return null;
  if (!hole.outline) return [hole.l, hole.r];
  var l = Infinity, r = -Infinity, pts = hole.outline;
  function take(x) { l = Math.min(l, x); r = Math.max(r, x); }
  for (var i = 0; i < pts.length; i++) {
    var a = pts[i], b = pts[(i + 1) % pts.length];
    if (Math.max(a[1], b[1]) < top || Math.min(a[1], b[1]) > bottom) continue;
    [top, bottom].forEach(function (y) {
      if ((a[1] - y) * (b[1] - y) < 0) take(a[0] + (b[0] - a[0]) * (y - a[1]) / (b[1] - a[1]));
    });
    if (a[1] >= top && a[1] <= bottom) take(a[0]);
    if (b[1] >= top && b[1] <= bottom) take(b[0]);
  }
  return l < r ? [l - hole.dist[3], r + hole.dist[1]] : null;
}

function vwOpenLines(p, hole, ratio) {
  var range = vwSpareRange(3), align = p.style.textAlign, slack = 1.5;
  /* The next word from [at], with its place, or null at the paragraph's end */
  function word(at) {
    for (var node = at.node, o = at.o; node; node = next(node), o = 0) {
      var m = /\S+/.exec(node.nodeValue.slice(o));
      if (!m) continue;
      range.setStart(node, o + m.index);
      range.setEnd(node, o + m.index + m[0].length);
      var rect = range.getClientRects()[0];
      if (rect && rect.height > 0) return { node: node, o: o + m.index, end: o + m.index + m[0].length, rect: rect };
    }
    return null;
  }
  function next(node) {
    var walker = vwOwnWalker(p, NodeFilter.SHOW_TEXT);
    walker.currentNode = node;
    return walker.nextNode();
  }
  function past(w) { return word({ node: w.node, o: w.end }); }
  function below(w, rect) { return w.rect.top >= (rect.top + rect.bottom) / 2; }
  /* Puts [el] before a word, whose text is cut in two there */
  function before(w, el) {
    var node = w.node;
    if (w.o > 0) node = vwCutText(node, w.o);
    node.parentNode.insertBefore(el, node);
    return word({ node: node, o: 0 });
  }
  var first = vwOwnWalker(p, NodeFilter.SHOW_TEXT).nextNode(), w = first && word({ node: first, o: 0 });
  p.style.textAlign = "left";
  for (var guard = 0; w && guard < 400; guard++) {
    var line = w.rect, gap = vwHoleAt(hole, line.top, line.bottom), spacer = null;
    if (line.top >= hole.b) break;
    while (w && !below(w, line) && !(gap && !spacer && w.rect.right > gap[0])) w = past(w);
    if (!w || !gap || below(w, line)) continue;
    /* The line has reached the drawing: on from its other side */
    if (w.rect.left >= gap[1]) { while (w && !below(w, line)) w = past(w); continue; }
    spacer = document.createElement("span");
    spacer.className = "vw-hole";
    spacer.style.width = vwPt((gap[1] - w.rect.left) * ratio);
    w = before(w, spacer);
    while (w && !below(w, line)) w = past(w);
    if (!w) break;
    /* Ended for good, so that neither justifying nor the page's zoom moves a word across the gap */
    var end = document.createElement("br");
    end.className = "vw-hole";
    w = before(w, end);
    spacer.style.width = vwPt((gap[1] - spacer.getBoundingClientRect().left - slack) * ratio);
  }
  p.style.textAlign = align;
}

/* Cuts a piece of text in two, each still knowing where in the document it is from. Returns the second. */
function vwCutText(node, o) {
  var tail = node.splitText(o);
  tail.vwT = node.vwT;
  tail.vwO = (node.vwO || 0) + o;
  return tail;
}

function vwFloatDrawing(el, p, draw, page, room, left, s, ratio, inCell) {
  var down, byPara = /^(paragraph|line)$/.test(draw.y.from);
  function top(block) {
    var style = getComputedStyle(block), box = block.getBoundingClientRect();
    return box.top + (parseFloat(style.paddingTop) || 0) + (parseFloat(style.borderTopWidth) || 0);
  }
  /* Before the pages are cut, how far down its page a paragraph sits is not known */
  if (byPara) down = draw.y.at / ratio - (parseFloat(getComputedStyle(p).marginTop) || 0);
  else if (inCell) down = draw.y.at / ratio;
  else down = vwPages.settled ? s.top + vwAlong(draw.y, draw.h, page, false) / ratio - top(p) : 0;
  while (down < -0.5 && p.previousElementSibling && p.previousElementSibling.tagName === "P") {
    var before = p.previousElementSibling;
    down += top(p) - top(before);
    p = before;
  }
  if (p !== el.closest("p")) p.insertBefore(el, p.firstChild);
  var style = getComputedStyle(p), box = p.getBoundingClientRect(), dist = draw.dist;
  var pl = box.left + parseFloat(style.paddingLeft) + parseFloat(style.borderLeftWidth), pr = box.right - parseFloat(style.paddingRight) - parseFloat(style.borderRightWidth);
  var wide = draw.w / ratio, right = left + wide, before2 = left - room.l, after = room.r - right;
  var least = 40 / ratio;
  var across = draw.wrap === "across" || (before2 < least && after < least);
  var onRight = !across && (draw.side === "left" || draw.side !== "right" && before2 > after);
  var css = el.style, m = { t: down, r: dist[1] / ratio, b: dist[2] / ratio, l: 0 };
  if (across) {
    css.cssFloat = "left";
    m.l = left - pl;
    m.r = pr - right;
  } else if (onRight) {
    css.cssFloat = "right";
    m.r = pr - right;
    m.l = dist[3] / ratio;
  } else {
    css.cssFloat = "left";
    m.l = left - pl;
  }
  css.margin = [m.t, m.r, m.b, m.l].map(function (v) { return vwPt(v * ratio); }).join(" ");
  css.shapeOutside = down > 0 ? "inset(" + vwPt(Math.max(0, down * ratio - dist[0])) + " 0 0 0)" : "none";
  /* Below one before it that leaves it no room at its side it starts from that one's end, not from the paragraph */
  if (!across || down <= 0) return;
  var low = el.getBoundingClientRect().top - top(p) - down;
  if (low < 0.5) return;
  var gap = Math.max(0, down - low), after2 = el.nextElementSibling, next = after2 && after2.vwPlace && after2.vwPlace.draw;
  /* One set in the middle of the page and not free to be there is in the middle of what is free */
  if (draw.y.align === "center" && next && next.y.from === "page" && !next.y.align) {
    var free = next.y.at / ratio - (el.getBoundingClientRect().top - s.top - down) - draw.h / ratio;
    if (free > 0 && gap > free) gap = free / 2;
  }
  css.marginTop = vwPt(gap * ratio);
  css.shapeOutside = "none";
}

/* A shape, group, picture or chart in a box of its own. [fill] is the group's, for a shape that takes it */
function vwDrawPart(renderer, spec, x, y, w, h, fill) {
  var turn = (spec.rot ? "rotate(" + vwR(spec.rot) + "deg)" : "");
  var box = vwDiv("position:absolute;left:" + vwPt(x) + ";top:" + vwPt(y) + ";width:" + vwPt(w) + ";height:" + vwPt(h) + (turn ? ";transform:" + turn : ""));
  var flip = spec.flipH || spec.flipV ? "scale(" + (spec.flipH ? -1 : 1) + "," + (spec.flipV ? -1 : 1) + ")" : "";
  var theme = vwDocTheme || (vwDocTheme = vwTheme(null)), part = renderer.currentPart;
  var how = { theme: theme, group: fill, picture: function (blip, image, tiled) { vwLoadBlip(renderer, part, blip, image, tiled); } };
  if (spec.kind === "group") {
    var inner = spec.inner && spec.inner[2] && spec.inner[3] ? spec.inner : [0, 0, w * VW_EMU, h * VW_EMU];
    if (flip) box.style.transform = (turn + " " + flip).trim();
    spec.kids.forEach(function (kid) {
      var b = kid.box || [0, 0, 0, 0], kx = w / inner[2], ky = h / inner[3];
      box.appendChild(vwDrawPart(renderer, kid, (b[0] - inner[0]) * kx, (b[1] - inner[1]) * ky, b[2] * kx, b[3] * ky, spec.fill && spec.fill.localName !== "grpFill" ? spec.fill : fill));
    });
    return box;
  }
  if (spec.kind === "chart") {
    var doc = renderer.document, path = doc.getPathById(part || doc.documentPart, spec.id);
    if (path) {
      renderer.tasks.push(doc._package.load(path).then(function (text) {
        var svg = vwDrawChart(new DOMParser().parseFromString(text.replace(/^\uFEFF/, ""), "application/xml"), w, h, theme);
        if (svg) box.appendChild(svg);
      }).catch(function (e) { console.warn("docx-draw: chart not drawn", e); }));
    }
    return box;
  }
  if (spec.kind === "smart") {
    renderer.tasks.push(vwDrawDiagram(renderer, spec, part || renderer.document.documentPart, box, w, h, theme).catch(function (e) {
      console.warn("docx-draw: SmartArt not drawn", e);
    }));
    return box;
  }
  if (spec.kind === "pic") {
    vwDrawPicture(renderer, part, spec, box, w, h, how, flip);
    return box;
  }
  if (spec.kind === "old") {
    vwDrawOldShape(renderer, spec, box, w, h, flip);
    return box;
  }
  var drawn = vwDrawShape(spec.props, spec.style, w, h, how);
  if (flip) drawn.svg.style.transform = flip;
  box.appendChild(drawn.svg);
  if (spec.text) vwDrawWords(renderer, spec, box, drawn.text, w, h, theme);
  return box;
}

/*
 * SmartArt, from the drawing Word saved of it: the data names it, by its place among the files of
 * the part the diagram is in. Without one it is laid out by vwLaySmart. Pictures in it are files
 * of the drawing's, and are waited for with it.
 */
function vwDrawDiagram(renderer, spec, part, box, w, h, theme) {
  var doc = renderer.document, files = doc._package;
  function read(path) {
    return path ? files.load(path).then(function (text) {
      return text ? new DOMParser().parseFromString(text.replace(/^\uFEFF/, ""), "application/xml") : null;
    }) : Promise.resolve(null);
  }
  var dataPath = doc.getPathById(part, spec.data);
  return read(dataPath).then(function (data) {
    if (!data) return;
    data = data.documentElement;
    var saved = [].filter.call(data.getElementsByTagNameNS("*", "dataModelExt"), function (e) { return e.getAttribute("relId"); })[0];
    var path = saved && doc.getPathById(part, saved.getAttribute("relId"));
    if (!path && /data\d*\.xml$/.test(dataPath)) path = dataPath.replace(/data(\d*\.xml)$/, "drawing$1");
    var back = vwFillOf(vwAt(data, "bg")), edge = vwAt(data, "whole/ln"), how = { theme: theme, group: null };
    if (back || edge) {
      var plate = new DOMParser().parseFromString("<p><prstGeom prst=\"rect\"/></p>", "application/xml").documentElement;
      plate.appendChild(back ? plate.ownerDocument.importNode(back, true) : plate.ownerDocument.createElement("noFill"));
      if (edge) plate.appendChild(plate.ownerDocument.importNode(edge, true));
      how.picture = function () {};
      box.appendChild(vwDrawShape(plate, null, w, h, how).svg);
    }
    return Promise.all([read(path), path && files.loadRelationships(path)]).then(function (got) {
      var own = { path: path, rels: got[1] || [] }, waits = { document: doc, tasks: [] };
      how.picture = function (blip, image, tiled) { vwLoadBlip(waits, own, blip, image, tiled); };
      if (got[0] && got[0].getElementsByTagNameNS("*", "sp").length) {
        vwDrawSmart(got[0], box, how);
        return Promise.all(waits.tasks);
      }
      return read(spec.layout && doc.getPathById(part, spec.layout)).then(function (layout) {
        var laid = vwLaySmart(data, layout && layout.documentElement, w, h, theme);
        if (laid) vwDrawSmart(laid, box, how);
      });
    });
  });
}

function vwDrawWords(renderer, spec, box, rect, w, h, theme) {
  var body = spec.body, warp = vwAt(body, "prstTxWarp"), kind = warp && warp.getAttribute("prst");
  function inset(name, otherwise) { return vwNum(body, name, otherwise) / VW_EMU; }
  var color = vwColor(vwAt(spec.style, "fontRef"), theme, null);
  if (kind && kind !== "textNoShape" && vwWarpWords(vwWordsOf(renderer, spec.text), box, kind, warp, color && vwHex(color), {
    l: rect[0] + inset("lIns", 91440), t: rect[1] + inset("tIns", 45720), r: rect[2] - inset("rIns", 91440), b: rect[3] - inset("bIns", 45720)
  })) return;
  vwTextBox(renderer, spec.text, box, {
    l: rect[0] + inset("lIns", 91440), t: rect[1] + inset("tIns", 45720), r: w - rect[2] + inset("rIns", 91440), b: h - rect[3] + inset("bIns", 45720)
  }, (body && body.getAttribute("anchor")) || "t", (body && body.getAttribute("vert")) || "horz", color && vwHex(color), body && body.getAttribute("wrap") === "none", w, h);
}

/* Text as a text box sets it: from the top, middle or foot, along or down, and past the foot where there is more than fits */
function vwTextBox(renderer, text, box, pad, anchor, vert, color, unwrapped, w, h) {
  var css = "position:absolute;display:flex;flex-direction:column;box-sizing:border-box;left:" + vwPt(pad.l) + ";top:" + vwPt(pad.t) +
    ";width:" + vwPt(Math.max(1, w - pad.l - pad.r)) + ";height:" + vwPt(Math.max(1, h - pad.t - pad.b)) + ";text-align:left;text-indent:0;letter-spacing:normal;font-weight:normal;font-style:normal";
  var holder = vwDiv(css, box), inner = vwDiv(unwrapped ? "width:max-content;min-width:100%" : "width:100%", holder);
  holder.className = "vw-words";
  /* By margins, which give way where there is more text than room: Word then starts it at the top */
  if (anchor === "ctr" || anchor === "b") inner.style.marginBlockStart = "auto";
  if (anchor === "ctr") inner.style.marginBlockEnd = "auto";
  if (color) holder.style.color = color;
  if (/^(vert|eaVert|vert270|wordArtVert)/.test(vert)) {
    /* Lines run down the box, so its blocks stack across it */
    holder.style.writingMode = "vertical-rl";
    inner.style.width = "auto";
    inner.style.height = "100%";
    if (vert === "vert270") holder.style.transform = "rotate(180deg)";
  }
  renderer.renderElements(text.children, inner);
}

/* The words of a text box by paragraph, each run with its look: its own, else its paragraph style's, else the document's */
function vwWordsOf(renderer, text) {
  var byId = {}, list = (renderer.document.stylesPart && renderer.document.stylesPart.styles) || [];
  list.forEach(function (s) { if (s.id) byId[s.id] = s; });
  function styled(style, name, left) {
    if (!style || !left) return null;
    var found = null;
    (style.styles || []).forEach(function (s) { if (s.values && s.values[name]) found = s.values[name]; });
    return found || styled(byId[style.basedOn], name, left - 1);
  }
  return vwAllOf(text, "paragraph").map(function (para) {
    var plain = byId[para.styleName] || list.filter(function (s) { return s.isDefault && s.target === "p"; })[0];
    var line = vwAllOf(para, "run").map(function (run) {
      var css = run.cssStyle || {};
      function get(name, otherwise) { return css[name] || styled(plain, name, 20) || otherwise; }
      return {
        text: vwAllOf(run, "text").map(function (t) { return t.text; }).join(""), stops: vwInkStops.get(css),
        color: css.color && css.color !== "auto" ? css.color : null, size: parseFloat(get("font-size", "11")) || 11, face: get("font-family", "sans-serif"),
        bold: /bold|[6-9]00/.test(get("font-weight", "")), italic: /italic/.test(get("font-style", "")),
        gap: parseFloat(css["letter-spacing"]) || 0, stroke: css["-webkit-text-stroke"]
      };
    }).filter(function (run) { return run.text; });
    line.align = (para.cssStyle && para.cssStyle["text-align"]) || styled(plain, "text-align", 20);
    return line;
  }).filter(function (line) { return line.length; });
}

function vwAllOf(node, type) {
  var out = [];
  (node.children || []).forEach(function (c) {
    if (c.type === type) out.push(c); else out = out.concat(vwAllOf(c, type));
  });
  return out;
}

function vwLoadBlip(renderer, part, blip, image, tiled) {
  var id = null;
  for (var i = 0; i < blip.attributes.length; i++) if (blip.attributes[i].localName === "embed") id = blip.attributes[i].value;
  if (!id) return;
  renderer.tasks.push(renderer.document.loadDocumentImage(id, part, !!tiled).then(function (url) {
    if (!url) return;
    if (image.tagName === "IMG") image.src = url; else image.setAttribute("href", url);
    if (!tiled) return;
    return new Promise(function (done) {
      var probe = new Image();
      probe.onload = function () { tiled(probe.naturalWidth, probe.naturalHeight); done(); };
      probe.onerror = done;
      probe.src = url;
    });
  }));
}

/* A picture cropped as the file says, in the outline it is given, with its border over it */
function vwDrawPicture(renderer, part, spec, box, w, h, how, flip) {
  var c = spec.crop, sx = 1 - c[0] - c[2], sy = 1 - c[1] - c[3], holder = vwDiv("position:absolute;left:0;top:0;width:100%;height:100%;overflow:hidden", box);
  var geom = vwAt(spec.props, "prstGeom"), shaped = vwAt(spec.props, "custGeom") || (geom && geom.getAttribute("prst") !== "rect");
  if (flip) holder.style.transform = flip;
  if (sx <= 0 || sy <= 0) { sx = sy = 1; c = [0, 0, 0, 0]; }
  if (spec.blip) {
    var img = document.createElement("img");
    img.style.cssText = "position:absolute;max-width:none;width:" + vwPt(w / sx) + ";height:" + vwPt(h / sy) + ";left:" + vwPt(-c[0] * w / sx) + ";top:" + vwPt(-c[1] * h / sy);
    var fade = vwAt(spec.blip, "alphaModFix"), filters = vwAt(spec.blip, "grayscl") ? "grayscale(1)" : "";
    if (fade) img.style.opacity = vwNum(fade, "amt", 1e5) / 1e5;
    if (filters) img.style.filter = filters;
    holder.appendChild(img);
    vwLoadBlip(renderer, part, spec.blip, img, null);
  }
  if (shaped) {
    /* clip-path reads its lengths in pixels */
    var px = vwGeometry(spec.props, w / 0.75, h / 0.75).paths[0];
    holder.style.clipPath = "path(\"" + px.d + "\")";
  }
  if (vwAt(spec.props, "ln") || vwAt(spec.props, "effectLst")) {
    var over = vwDrawShape(spec.props, null, w, h, Object.assign({}, how, { group: null, solid: true }));
    [].forEach.call(over.svg.querySelectorAll(":scope > path"), function (path) { path.setAttribute("fill", "none"); });
    if (over.shadow) {
      var under = over.svg.cloneNode(false);
      under.appendChild(over.shadow);
      box.insertBefore(under, holder);
    }
    if (over.stroke) box.appendChild(over.svg);
  }
}

function vwDrawOldShape(renderer, spec, box, w, h, flip) {
  var svg = vwSvg("svg", { viewBox: "0 0 " + vwR(Math.max(w, 0.01)) + " " + vwR(Math.max(h, 0.01)), preserveAspectRatio: "none" }, box);
  svg.style.cssText = "position:absolute;left:0;top:0;overflow:visible;width:" + vwPt(Math.max(w, 0.01)) + ";height:" + vwPt(Math.max(h, 0.01)) + (flip ? ";transform:" + flip : "");
  var look = { fill: spec.fill, "fill-opacity": spec.fade < 1 ? spec.fade : null, stroke: spec.stroke, "stroke-width": spec.stroke === "none" ? null : spec.weight, "stroke-dasharray": spec.dash };
  if (spec.words) {
    /* WordArt fills its box: the words are drawn at a size that can be measured, then stretched to it */
    var face = (spec.font["font-family"] || "Arial").replace(/["']/g, ""), bold = /bold/.test(spec.font["font-weight"] || ""), italic = /italic/.test(spec.font["font-style"] || "");
    var pen = document.createElement("canvas").getContext("2d");
    pen.font = (italic ? "italic " : "") + (bold ? "bold " : "") + "100px \"" + face + "\", sans-serif";
    var m = pen.measureText(spec.words), up = m.actualBoundingBoxAscent || 75, down = m.actualBoundingBoxDescent || 5;
    var from = m.actualBoundingBoxLeft || 0, kx = w / (from + (m.actualBoundingBoxRight || m.width) || 1), ky = h / (up + down || 1);
    var text = vwSvg("text", Object.assign({}, look, {
      transform: "scale(" + kx.toFixed(5) + " " + ky.toFixed(5) + ")", x: from, y: up, "font-size": 100, "stroke-width": look.stroke === "none" ? null : vwR(spec.weight / Math.sqrt(kx * ky)),
      "font-weight": bold ? "bold" : null, "font-style": italic ? "italic" : null
    }), svg);
    text.style.fontFamily = "\"" + face + "\", sans-serif";
    text.textContent = spec.words;
    return;
  }
  var none = function (name, otherwise) { return otherwise; }, geo = vwPreset(spec.name, w, h, none, none);
  geo.paths.forEach(function (path) {
    var attrs = Object.assign({ d: path.d }, look);
    if (path.fill === "none") attrs.fill = "none";
    if (!path.stroke) attrs.stroke = "none";
    vwSvg("path", attrs, svg);
  });
  if (spec.text) {
    var i = spec.inset;
    vwTextBox(renderer, spec.text, box, { l: i[0], t: i[1], r: i[2], b: i[3] }, spec.anchor, "horz", null, false, w, h);
  }
}

/* Text nodes and elements in order, without what drawings hold, for what is read of a
   paragraph's own lines. Each drawing passed over is handed to [passed]. */
function vwOwnWalker(p, what, passed) {
  return document.createTreeWalker(p, what | NodeFilter.SHOW_ELEMENT, {
    acceptNode: function (node) {
      if (node.nodeType !== 1) return NodeFilter.FILTER_ACCEPT;
      if (node.classList.contains("vw-draw")) {
        if (passed) passed(node);
        return NodeFilter.FILTER_REJECT;
      }
      return what & NodeFilter.SHOW_ELEMENT ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
    }
  });
}
