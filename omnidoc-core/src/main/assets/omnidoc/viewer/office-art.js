"use strict";

/*
 * The drawings of Office before 2007, which .xls, .ppt and .doc files all keep in one binary form
 * that MS-ODRAW describes, written out as the DrawingML of the formats after them, for the code that
 * draws those to draw. A shape Office 2007 or later saved holds its DrawingML too, and gives that.
 */

/* The preset shapes by their number in a file, those that are the same in both by the same name */
var VW_ART_SHAPES = ("|rect|roundRect|ellipse|diamond|triangle|rtTriangle|parallelogram|trapezoid|hexagon|octagon|plus|star5|rightArrow|rightArrow|" +
  "homePlate|cube|wedgeRoundRectCallout|star16|arc|line|plaque|can|donut|rect|rect|rect|rect|rect|rect|rect|rect|straightConnector1|" +
  "bentConnector2|bentConnector3|bentConnector4|bentConnector5|curvedConnector2|curvedConnector3|curvedConnector4|curvedConnector5|" +
  "callout1|callout2|callout3|accentCallout1|accentCallout2|accentCallout3|borderCallout1|borderCallout2|borderCallout3|" +
  "accentBorderCallout1|accentBorderCallout2|accentBorderCallout3|ribbon|ribbon2|chevron|pentagon|noSmoking|star8|star16|star32|" +
  "wedgeRectCallout|wedgeRoundRectCallout|wedgeEllipseCallout|wave|foldedCorner|leftArrow|downArrow|upArrow|leftRightArrow|" +
  "upDownArrow|irregularSeal1|irregularSeal2|lightningBolt|heart|rect|quadArrow|leftArrowCallout|rightArrowCallout|upArrowCallout|" +
  "downArrowCallout|leftRightArrowCallout|upDownArrowCallout|quadArrowCallout|bevel|leftBracket|rightBracket|leftBrace|rightBrace|" +
  "leftUpArrow|bentUpArrow|bentArrow|star24|stripedRightArrow|notchedRightArrow|blockArc|smileyFace|verticalScroll|horizontalScroll|" +
  "circularArrow|circularArrow|uturnArrow|curvedRightArrow|curvedLeftArrow|curvedUpArrow|curvedDownArrow|cloudCallout|ellipseRibbon|" +
  "ellipseRibbon2|flowChartProcess|flowChartDecision|flowChartInputOutput|flowChartPredefinedProcess|flowChartInternalStorage|" +
  "flowChartDocument|flowChartMultidocument|flowChartTerminator|flowChartPreparation|flowChartManualInput|flowChartManualOperation|" +
  "flowChartConnector|flowChartPunchedCard|flowChartPunchedTape|flowChartSummingJunction|flowChartOr|flowChartCollate|flowChartSort|" +
  "flowChartExtract|flowChartMerge|flowChartOfflineStorage|flowChartOnlineStorage|flowChartMagneticTape|flowChartMagneticDisk|" +
  "flowChartMagneticDrum|flowChartDisplay|flowChartDelay|textPlain|textStop|textTriangle|textTriangleInverted|textChevron|" +
  "textChevronInverted|textRingInside|textRingOutside|textArchUp|textArchDown|textCircle|textButton|textArchUpPour|textArchDownPour|" +
  "textCirclePour|textButtonPour|textCurveUp|textCurveDown|textCascadeUp|textCascadeDown|textWave1|textWave2|textDoubleWave1|textWave4|" +
  "textInflate|textDeflate|textInflateBottom|textDeflateBottom|textInflateTop|textDeflateTop|textDeflateInflate|" +
  "textDeflateInflateDeflate|textFadeRight|textFadeLeft|textFadeUp|textFadeDown|textSlantUp|textSlantDown|textCanUp|textCanDown|" +
  "flowChartAlternateProcess|flowChartOffpageConnector|callout1|accentCallout1|borderCallout1|accentBorderCallout1|leftRightUpArrow|sun|" +
  "moon|bracketPair|bracePair|star4|doubleWave|actionButtonBlank|actionButtonHome|actionButtonHelp|actionButtonInformation|" +
  "actionButtonForwardNext|actionButtonBackPrevious|actionButtonEnd|actionButtonBeginning|actionButtonReturn|actionButtonDocument|" +
  "actionButtonSound|actionButtonMovie|rect|rect").split("|");

/* A list of records, each { t: its type, n: its instance, d: its bytes, kids: those in it } */
function vwArtRead(b) {
  var out = [], at = 0;
  while (at + 8 <= b.length) {
    var head = b[at] | b[at + 1] << 8, type = b[at + 2] | b[at + 3] << 8, size = (b[at + 4] | b[at + 5] << 8 | b[at + 6] << 16 | b[at + 7] << 24) >>> 0;
    if (type < 0xF000) break;
    var d = b.subarray(at + 8, Math.min(b.length, at + 8 + size));
    out.push({ t: type, n: head >> 4, d: d, kids: (head & 15) === 15 ? vwArtRead(d) : null });
    at += 8 + size;
  }
  return out;
}

function vwArtKid(node, type) {
  return node && node.kids && node.kids.filter(function (k) { return k.t === type; })[0] || null;
}

/* A shape's properties, by number: { v, d }, d being the bytes of one that has them */
function vwArtProps(node) {
  if (node.props) return node.props;   // one put together from a file that names them
  var out = {};
  (node.kids || [node]).forEach(function (kid) {
    if (kid.t !== 0xF00B && kid.t !== 0xF121 && kid.t !== 0xF122) return;
    var r = new VwBytes(kid.d), more = kid.n * 6;
    for (var k = 0; k < kid.n && r.left() >= 6; k++) {
      var id = r.u16(), v = r.u32(), one = { v: v, d: null };
      if (id & 0x8000) {
        // A list is said without its own head, where its size leaves that out
        var size = v;
        if (vwArtIsList(id & 0x3FFF) && v && kid.d.length >= more + 6) {
          var each = kid.d[more + 4] | kid.d[more + 5] << 8, many = kid.d[more] | kid.d[more + 1] << 8;
          if (v === many * (each === 0xFFF0 ? 4 : each)) size += 6;
        }
        one.d = kid.d.subarray(more, more + size);
        more += size;
      }
      // Several answers in one, which another list can say more of
      if ((id & 0x3F) === 0x3F && out[id & 0x3FFF]) {
        var had = out[id & 0x3FFF].v, says = v >>> 16;
        one.v = (((had >>> 16 | says) << 16 | (had & 0xFFFF & ~says) | v & says) >>> 0);
      }
      out[id & 0x3FFF] = one;
    }
  });
  return out;
}

function vwArtIsList(id) {
  return id === 0x145 || id === 0x146 || id === 0x151 || id === 0x152 || id === 0x156 || id === 0x157 || id === 0x197 || id === 0x1CF;
}

/* The items of such a list, each its bytes to read */
function vwArtList(prop) {
  if (!prop || !prop.d || prop.d.length < 6) return [];
  var r = new VwBytes(prop.d), n = r.u16(), size = (r.u16(), r.u16()), out = [];
  if (size === 0xFFF0) size = 4;
  for (var k = 0; k < n && 6 + (k + 1) * size <= prop.d.length; k++) out.push(new VwBytes(prop.d.subarray(6 + k * size, 6 + (k + 1) * size)));
  out.size = size;
  return out;
}

/* ---------------------------------------------------------------------------------------------
 * Pictures
 * --------------------------------------------------------------------------------------------- */

/* The pictures a file keeps, by their place in its list from one: { name, content }, or null for one it cannot give */
function vwArtPictures(group, apart) {
  var store = vwArtKid(group, 0xF001);
  return (store ? store.kids : []).map(function (kid) {
    var d = kid.d;
    if (kid.t !== 0xF007) return vwArtBlip(kid);
    if (d.length < 36) return null;
    var at = 36 + d[33], far = new VwBytes(d, 28).u32(), one = d.length > at + 8 ? vwArtRead(d.subarray(at))[0] : apart ? vwArtRead(apart.subarray(far))[0] : null;
    return one ? vwArtBlip(one) : null;
  });
}

function vwArtBlip(one) {
  var kinds = { 0xF01A: "emf", 0xF01B: "wmf", 0xF01D: "jpeg", 0xF01E: "png", 0xF01F: "bmp", 0xF029: "tiff", 0xF02A: "jpeg" };
  var kind = kinds[one.t], b = one.d, at = one.n & 1 ? 32 : 16;
  if (!kind) return null;
  // Its instance is odd where it has two identities before it, but for a JPEG's in other inks
  if (kind === "emf" || kind === "wmf") {
    var r = new VwBytes(b, at + 4), l = r.i32(), t = r.i32(), right = r.i32(), bottom = r.i32(), w = r.i32(), h = r.i32();
    r.skip(4);
    var plain = r.u8() === 0xFE, body = b.subarray(at + 34);
    return { name: kind, content: function () { return (plain ? Promise.resolve(body) : vwArtInflate(body)).then(function (out) { return kind === "wmf" ? vwArtPlaced(out, l, t, right, bottom, w, h) : out; }); } };
  }
  b = b.subarray(at + 1);
  return { name: kind, content: kind === "bmp" ? vwArtBitmap(b) : b };
}

function vwArtInflate(b) {
  if (typeof DecompressionStream !== "function") return Promise.reject(new Error("squeezed picture"));
  return new Response(new Blob([b]).stream().pipeThrough(new DecompressionStream("deflate"))).arrayBuffer().then(function (out) { return new Uint8Array(out); });
}

/* A Windows metafile with the head that says how large it is, as a file of one has */
function vwArtPlaced(b, l, t, r, bottom, w, h) {
  if (b[0] === 0xD7 && b[1] === 0xCD) return b;
  var out = new Uint8Array(b.length + 22), v = new DataView(out.buffer), scale = Math.max(1, Math.abs(r - l) / 30000, Math.abs(bottom - t) / 30000), sum = 0;
  v.setUint32(0, 0x9AC6CDD7, true);
  [l, t, r, bottom].forEach(function (n, i) { v.setInt16(6 + i * 2, Math.max(-32768, Math.min(32767, n / scale)), true); });
  v.setUint16(14, Math.max(1, Math.min(65535, Math.round(Math.abs(r - l) / scale / Math.max(1e-6, w / 914400)))), true);
  for (var i = 0; i < 20; i += 2) sum ^= v.getUint16(i, true);
  v.setUint16(20, sum, true);
  out.set(b, 22);
  return out;
}

/* A bitmap as a file of one, with the head a file has */
function vwArtBitmap(b) {
  var r = new VwBytes(b), head = r.u32(), bits, packed, used = 0;
  if (head === 12) bits = b[10] | b[11] << 8;
  else { bits = b[14] | b[15] << 8; packed = b[16]; used = new VwBytes(b, 32).u32(); }
  var inks = bits <= 8 ? (used || 1 << bits) * (head === 12 ? 3 : 4) : used * 4 + (packed === 3 && head === 40 ? 12 : 0);
  var out = new Uint8Array(b.length + 14), v = new DataView(out.buffer);
  out[0] = 0x42;
  out[1] = 0x4D;
  v.setUint32(2, out.length, true);
  v.setUint32(10, 14 + head + inks, true);
  out.set(b, 14);
  return out;
}

/* ---------------------------------------------------------------------------------------------
 * Shapes
 * --------------------------------------------------------------------------------------------- */

/*
 * Writes shapes as DrawingML. [host] is what the file they are in says of them:
 *   ns          the prefix of its drawings' own elements
 *   colour(v)   the element of a colour given as the file numbers them, or null
 *   blip(n)     the relationship of its nth picture, or null
 *   keep(name, bytes)  the same of a picture a shape brings with it
 *   text(node, props, shape)  a shape's words as txBody, or nothing
 *   special(node, props, box) what is drawn otherwise, as a chart is: its element, or "" to leave it out, or null
 *   modern(bytes, frame, props)  a shape from the DrawingML it holds, where the host reads that itself
 *   click(node)  where tapping a shape leads, as a hlinkClick, or nothing; may be left out
 *   inks(node)  what is to become of the colours of a picture, as the elements of its blip; may be left out
 *   plain       that the DrawingML a shape holds is not to be used
 */
function VwArtWriter(host) {
  this.host = host;
  this.count = 1;
}

/* Whether a property of several answers says yes to that of [bit]; [other] where it says nothing of it */
VwArtWriter.prototype.says = function (props, id, bit, other) {
  var p = props[id];
  return p && p.v / 65536 & bit ? !!(p.v & bit) : other;
};

/* A colour's element, darkened, lightened or let through as the file has it; [self] is what "the same as" means */
VwArtWriter.prototype.colour = function (v, props, alpha) {
  var inner = "", el;
  if (v >>> 24 & 0x10) {
    // One of the shape's own other colours, changed
    var which = v & 0xFF, change = v >>> 8 & 0xF, by = v >>> 16 & 0xFF, from = { 0xF0: 0x181, 0xF1: 0x1C0, 0xF2: 0x1C0, 0xF3: 0x201, 0xF4: 0x181, 0xF5: 0x183, 0xF6: 0x1C2, 0xF7: 0x181 }[which];
    if (!from) return "";
    var base = props[from] && !(props[from].v >>> 24 & 0x10) ? props[from].v : from === 0x1C0 ? 0 : 0xFFFFFF;
    if (change === 1) inner = '<a:shade val="' + Math.round(by / 255 * 1e5) + '"/>';
    else if (change === 2) inner = '<a:tint val="' + Math.round(by / 255 * 1e5) + '"/>';
    v = base;
  }
  el = this.host.colour(v);
  if (!el) return "";
  if (alpha !== undefined && alpha < 65536) inner += '<a:alpha val="' + Math.round(alpha / 65536 * 1e5) + '"/>';
  return inner ? el.replace(/\/>$/, ">" + inner + "</" + /^<([\w:]+)/.exec(el)[1] + ">") : el;
};

function vwArtNum(props, id, other) {
  return props[id] ? props[id].v : other;
}

function vwArtSigned(props, id, other) {
  return props[id] ? props[id].v | 0 : other;
}

VwArtWriter.prototype.fill = function (props) {
  if (!this.says(props, 0x1BF, 0x10, true)) return "<a:noFill/>";
  var kind = vwArtNum(props, 0x180, 0), self = this, front = vwArtNum(props, 0x181, 0xFFFFFF), back = vwArtNum(props, 0x183, 0xFFFFFF);
  var clear = vwArtNum(props, 0x182, 65536), clearBack = vwArtNum(props, 0x184, 65536);
  if (kind >= 4 && kind <= 8) {
    var focus = Math.max(-100, Math.min(100, vwArtSigned(props, 0x18C, 0))) / 100, turn = vwArtSigned(props, 0x18B, 0) / 65536;
    var stops = vwArtList(props[0x197]).map(function (r) { var c = r.u32(); return [self.colour(c, props, clear), r.u32() / 65536]; }).filter(function (s) { return s[0]; });
    if (stops.length < 2) stops = [[this.colour(front, props, clear), 0], [this.colour(back, props, clearBack), 1]];
    if (kind === 5 || kind === 6) {
      // From a place inside out to the edge
      var side = function (id) { return Math.round(vwArtSigned(props, id, 0) / 65536 * 1e5); };
      return vwArtStops(stops.map(function (s) { return [s[0], focus >= 0.5 ? s[1] : 1 - s[1]]; })) + '<a:path path="' + (kind === 6 ? "shape" : "rect") + '"><a:fillToRect l="' + side(0x18D) + '" t="' + side(0x18E) + '" r="' + (1e5 - side(0x18F)) + '" b="' + (1e5 - side(0x190)) + '"/></a:path></a:gradFill>';
    }
    // The first colour lies at the focus, which counts from the end the gradient runs to
    var at = Math.abs(focus), list = [];
    if (at < 0.01) stops.forEach(function (s) { list.push([s[0], 1 - s[1]]); });
    else if (at > 0.99) stops.forEach(function (s) { list.push([s[0], s[1]]); });
    else stops.forEach(function (s) { list.push([s[0], (1 - at) * (1 - s[1])], [s[0], 1 - at + at * s[1]]); });
    if (focus < 0) list.forEach(function (s) { s[1] = at < 0.99 && at > 0.01 ? s[1] < at ? at - s[1] : 1 - (s[1] - at) : 1 - s[1]; });
    var angle = ((90 - turn) % 360 + 360) % 360;
    return vwArtStops(list) + '<a:lin ang="' + Math.round(angle * 60000) + '" scaled="' + (kind === 7 ? 1 : 0) + '"/></a:gradFill>';
  }
  if (kind >= 1 && kind <= 3) {
    var rel = props[0x186] && this.host.blip(props[0x186].v);
    // A pattern is a picture of white for the first colour and black for the other
    if (kind === 1 && rel) {
      return '<a:blipFill><a:blip r:embed="' + rel + '"><a:duotone>' + this.colour(back, props, clearBack) + this.colour(front, props, clear) + '</a:duotone></a:blip><a:srcRect/><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>';
    }
    if (kind === 1) return '<a:pattFill prst="pct50"><a:fgClr>' + this.colour(front, props, clear) + "</a:fgClr><a:bgClr>" + this.colour(back, props, clearBack) + "</a:bgClr></a:pattFill>";
    if (rel) {
      return '<a:blipFill><a:blip r:embed="' + rel + '">' + (clear < 65536 ? '<a:alphaModFix amt="' + Math.round(clear / 65536 * 1e5) + '"/>' : "") + "</a:blip><a:srcRect/>" +
        (kind === 2 ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>' : "<a:stretch><a:fillRect/></a:stretch>") + "</a:blipFill>";
    }
  }
  var plain = this.colour(front, props, clear);
  return plain ? "<a:solidFill>" + plain + "</a:solidFill>" : "<a:noFill/>";
};

function vwArtStops(stops) {
  return '<a:gradFill rotWithShape="1"><a:gsLst>' + stops.slice().sort(function (x, y) { return x[1] - y[1]; }).map(function (s) {
    return '<a:gs pos="' + Math.round(Math.max(0, Math.min(1, s[1])) * 1e5) + '">' + s[0] + "</a:gs>";
  }).join("") + "</a:gsLst>";
}

var VW_ART_DASHES = { 1: "sysDash", 2: "sysDot", 3: "sysDashDot", 4: "sysDashDotDot", 5: "dot", 6: "dash", 7: "lgDash", 8: "dashDot", 9: "lgDashDot", 10: "lgDashDotDot" };
var VW_ART_ENDS = { 1: "triangle", 2: "stealth", 3: "diamond", 4: "oval", 5: "arrow" };
var VW_ART_SIZES = ["sm", "med", "lg"];

VwArtWriter.prototype.line = function (props, drawn) {
  if (!this.says(props, 0x1FF, 8, drawn)) return "<a:ln><a:noFill/></a:ln>";
  var self = this, kind = vwArtNum(props, 0x1CD, 0), dash = VW_ART_DASHES[vwArtNum(props, 0x1CE, 0)];
  function end(name, id, wide, long) {
    var how = VW_ART_ENDS[vwArtNum(props, id, 0)];
    return how ? "<a:" + name + ' type="' + how + '" w="' + VW_ART_SIZES[vwArtNum(props, wide, 1)] + '" len="' + VW_ART_SIZES[vwArtNum(props, long, 1)] + '"/>' : "";
  }
  return '<a:ln w="' + vwArtNum(props, 0x1CB, 9525) + '"' + (vwArtNum(props, 0x1D7, 2) === 0 ? ' cap="rnd"' : "") + (kind ? ' cmpd="' + ["sng", "dbl", "thickThin", "thinThick", "tri"][kind] + '"' : "") + "><a:solidFill>" +
    self.colour(vwArtNum(props, 0x1C0, 0), props, vwArtNum(props, 0x1C1, 65536)) + "</a:solidFill>" + (dash ? '<a:prstDash val="' + dash + '"/>' : "") +
    (vwArtNum(props, 0x1D6, 2) === 1 ? '<a:miter lim="800000"/>' : "<a:round/>") + end("headEnd", 0x1D0, 0x1D2, 0x1D3) + end("tailEnd", 0x1D1, 0x1D4, 0x1D5) + "</a:ln>";
};

VwArtWriter.prototype.shadow = function (props) {
  if (!this.says(props, 0x23F, 2, false)) return "";
  var x = vwArtSigned(props, 0x205, 25400), y = vwArtSigned(props, 0x206, 25400);
  return '<a:effectLst><a:outerShdw blurRad="' + vwArtNum(props, 0x21C, 0) + '" dist="' + Math.round(Math.sqrt(x * x + y * y)) + '" dir="' + Math.round(((Math.atan2(y, x) * 180 / Math.PI + 360) % 360) * 60000) + '" algn="tl" rotWithShape="0">' +
    this.colour(vwArtNum(props, 0x201, 0x808080), props, vwArtNum(props, 0x204, 65536)) + "</a:outerShdw></a:effectLst>";
};

/*
 * A preset shape's adjustments, which the two forms measure differently: here against a box of 21600
 * a side, whatever its shape, there mostly against the shorter side. [w] and [h] are the shape's.
 */
function vwArtAdjust(name, props, w, h) {
  var a = [], given = false, short = Math.max(1, Math.min(w, h)), acrossed = w / short, downed = h / short;
  for (var k = 0; k < 8; k++) {
    a.push(props[0x147 + k] ? props[0x147 + k].v | 0 : null);
    if (a[k] !== null) given = true;
  }
  if (!given) return "";
  function or(k, v) { return a[k] === null ? v : a[k]; }
  function part(v) { return v / 21600; }
  var out = null, m;
  if (/^(roundRect|flowChartAlternateProcess|plaque|octagon|plus|bracketPair|bracePair|cube|bevel|donut|noSmoking|triangle|verticalScroll|horizontalScroll|sun|moon)$/.test(name)) out = [part(a[0])];
  else if (name === "can") out = [part(a[0]) * downed];
  else if (/^(parallelogram|trapezoid|hexagon)$/.test(name)) out = [part(a[0]) * acrossed];
  else if (/^(homePlate|chevron)$/.test(name)) out = [(1 - part(a[0])) * acrossed];
  else if (name === "foldedCorner") out = [(1 - part(a[0])) * downed];
  else if (/^(rightArrow|notchedRightArrow|stripedRightArrow)$/.test(name)) out = [1 - 2 * part(or(1, 5400)), (1 - part(or(0, 16200))) * acrossed];
  else if (name === "leftArrow") out = [1 - 2 * part(or(1, 5400)), part(or(0, 5400)) * acrossed];
  else if (name === "upArrow") out = [1 - 2 * part(or(1, 5400)), part(or(0, 5400)) * downed];
  else if (name === "downArrow") out = [1 - 2 * part(or(1, 5400)), (1 - part(or(0, 16200))) * downed];
  else if (name === "leftRightArrow") out = [1 - 2 * part(or(1, 5400)), part(or(0, 4320)) * acrossed];
  else if (name === "upDownArrow") out = [1 - 2 * part(or(0, 5400)), part(or(1, 4320)) * downed];
  else if (/^star(4|8|16|24|32)$/.test(name)) out = [0.5 - part(a[0])];
  else if (name === "smileyFace") out = [part(a[0] - 16515)];
  else if (/^(left|right)Bracket$/.test(name)) out = [part(a[0]) * downed];
  else if (/^(left|right)Brace$/.test(name)) out = [part(or(0, 1800)) * downed, part(or(1, 10800))];
  else if (/^(wedge\w+Callout|cloudCallout)$/.test(name)) {
    out = [part(or(0, 1350)) - 0.5, part(or(1, 25920)) - 0.5];
    if (name === "wedgeRoundRectCallout") out.push(0.16667);
  } else if ((m = /allout([123])$/.exec(name))) {
    // From its far end back, and across before down
    out = [];
    for (k = +m[1] * 2; k >= 0; k -= 2) if (a[k] !== null || a[k + 1] !== null) out.push(part(or(k + 1, 0)), part(or(k, 0)));
  } else if (/^(wave|doubleWave)$/.test(name)) out = [part(or(0, 2809)), part(or(1, 10800)) - 0.5];
  else if (/^(bent|curved)Connector[345]$/.test(name)) out = a.filter(function (v) { return v !== null; }).map(part);
  else if (name === "arc" || name === "blockArc") {
    var turn = function (v) { return Math.round(((v / 65536) % 360 + 360) % 360 * 60000) / 1e5; };
    out = name === "arc" ? [turn(or(0, -5898240)), turn(or(1, 0))] : [turn(or(0, 11796480)), turn(180 * 65536 - or(0, 11796480)), 0.5 - part(or(1, 5400))];
  }
  return out ? out.map(function (v, i) { return '<a:gd name="adj' + (out.length > 1 || /Connector|moon/.test(name) && out.length > 1 ? i + 1 : "") + '" fmla="val ' + Math.round(v * 1e5) + '"/>'; }).join("") : "";
}

/* An arc, whose box here holds only the part it draws, about a middle given beside its two ends */
function vwArtArc(props) {
  var l = vwArtSigned(props, 0x140, 0), t = vwArtSigned(props, 0x141, 0), w = vwArtSigned(props, 0x142, 21600) - l, h = vwArtSigned(props, 0x143, 21600) - t;
  if (w <= 0 || h <= 0) return null;
  var from = vwArtSigned(props, 0x147, -5898240) / 65536, sweep = vwArtSigned(props, 0x148, 0) / 65536 - from, x = vwArtSigned(props, 0x149, 0) - l, y = vwArtSigned(props, 0x14A, 21600) - t;
  while (sweep <= 0) sweep += 360;
  function pt(tag, x, y) { return "<a:" + tag + '><a:pt x="' + Math.round(x) + '" y="' + Math.round(y) + '"/></a:' + tag + ">"; }
  var arc = pt("moveTo", x + 21600 * Math.cos(from * Math.PI / 180), y + 21600 * Math.sin(from * Math.PI / 180)) + '<a:arcTo wR="21600" hR="21600" stAng="' + Math.round((from + 360) % 360 * 60000) + '" swAng="' + Math.round(sweep * 60000) + '"/>', size = ' w="' + w + '" h="' + h + '"';
  return "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:pathLst><a:path" + size + ' stroke="0">' + arc + pt("lnTo", x, y) + "<a:close/></a:path><a:path" + size + ' fill="none">' + arc + "</a:path></a:pathLst></a:custGeom>";
}

/* A shape drawn by its own points: MS-ODRAW's pVertices and pSegmentInfo */
VwArtWriter.prototype.free = function (props, filled) {
  var points = vwArtList(props[0x145]), l = vwArtSigned(props, 0x140, 0), t = vwArtSigned(props, 0x141, 0), r = vwArtSigned(props, 0x142, 21600), b = vwArtSigned(props, 0x143, 21600);
  if (!points.length || r <= l || b <= t) return null;
  points = points.map(function (p) { return points.size === 8 ? [p.i32() - l, p.i32() - t] : [p.i16() - l, p.i16() - t]; });
  var steps = vwArtList(props[0x146]).map(function (s) { return s.u16(); }), at = 0, path = "", kind = vwArtNum(props, 0x144, 4), last = [0, 0], paths = [], stroke = true, shaded = true;
  function pt(p) { last = p; return '<a:pt x="' + Math.round(p[0]) + '" y="' + Math.round(p[1]) + '"/>'; }
  function next() { return points[at++] || last; }
  function to(name, n) {
    path += "<a:" + name + ">";
    while (n-- > 0) path += pt(next());
    path += "</a:" + name + ">";
  }
  function done() {
    if (path) paths.push('<a:path w="' + (r - l) + '" h="' + (b - t) + '"' + (filled && shaded ? "" : ' fill="none"') + (stroke ? "" : ' stroke="0"') + ">" + path + "</a:path>");
    path = "";
    stroke = shaded = true;
  }
  /* The curve of a quarter of an ellipse, setting off across or down */
  function quarter(across) {
    var from = last, end = next(), k = 0.5523, dx = end[0] - from[0], dy = end[1] - from[1];
    path += "<a:cubicBezTo>" + (across ? pt([from[0] + dx * k, from[1]]) + pt([end[0], end[1] - dy * k]) : pt([from[0], from[1] + dy * k]) + pt([end[0] - dx * k, end[1]])) + pt(end) + "</a:cubicBezTo>";
  }
  if (!steps.length) {
    to("moveTo", 1);
    while (at < points.length) to(kind === 2 || kind === 3 ? "cubicBezTo" : "lnTo", kind === 2 || kind === 3 ? 3 : 1);
    if (kind === 1 || kind === 3) path += "<a:close/>";
  }
  for (var k = 0; k < steps.length && k < 20000; k++) {
    var type = steps[k] >> 13, n = steps[k] & 0x1FFF;
    if (type === 0) while (n-- > 0 && at < points.length) to("lnTo", 1);
    else if (type === 1) while (n-- > 0 && at < points.length) to("cubicBezTo", 3);
    else if (type === 2) to("moveTo", 1);
    else if (type === 3) path += "<a:close/>";
    else if (type === 4) done();
    else if (type === 5) {
      var code = n >> 8, many = n & 0xFF, q;
      if (code === 7 || code === 8) for (q = 0; q < many; q++) quarter((code === 7) === !(q & 1));
      else if (code === 9) while (many > 1) { to("quadBezTo", 2); many -= 2; }
      else if (code === 10) shaded = false;
      else if (code === 11) stroke = false;
      else if (code >= 1 && code <= 6) {
        // Its box, and where it starts and stops, which an arc within it goes by
        while (many >= (code < 3 ? 3 : 4) && at < points.length) {
          var c0 = next(), c1 = next(), s = next(), e = code < 3 ? null : next();
          var cx = code < 3 ? c0[0] : (c0[0] + c1[0]) / 2, cy = code < 3 ? c0[1] : (c0[1] + c1[1]) / 2, rx = code < 3 ? c1[0] : Math.abs(c1[0] - c0[0]) / 2, ry = code < 3 ? c1[1] : Math.abs(c1[1] - c0[1]) / 2;
          var a0 = code < 3 ? (s[0] + l) / 65536 : Math.atan2((s[1] - cy) / (ry || 1), (s[0] - cx) / (rx || 1)) * 180 / Math.PI;
          var sweep = code < 3 ? (s[1] + t) / 65536 : Math.atan2((e[1] - cy) / (ry || 1), (e[0] - cx) / (rx || 1)) * 180 / Math.PI - a0;
          if (code === 5 || code === 6) while (sweep <= 0) sweep += 360;
          else if (code > 2) while (sweep >= 0) sweep -= 360;
          var from = [cx + rx * Math.cos(a0 * Math.PI / 180), cy + ry * Math.sin(a0 * Math.PI / 180)], stop = (a0 + sweep) * Math.PI / 180;
          path += "<a:" + (code === 2 || code === 4 || code === 6 || !path ? "moveTo" : "lnTo") + ">" + pt(from) + "</a:" + (code === 2 || code === 4 || code === 6 || !path ? "moveTo" : "lnTo") + ">";
          path = path.replace(/<a:lnTo>([^]*)<\/a:moveTo>$/, "<a:lnTo>$1</a:lnTo>");
          path += '<a:arcTo wR="' + Math.round(rx) + '" hR="' + Math.round(ry) + '" stAng="' + Math.round(a0 * 60000) + '" swAng="' + Math.round(sweep * 60000) + '"/>';
          last = [cx + rx * Math.cos(stop), cy + ry * Math.sin(stop)];
          many -= code < 3 ? 3 : 4;
        }
      } else at += many;
    }
  }
  done();
  return paths.length ? "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:pathLst>" + paths.join("") + "</a:pathLst></a:custGeom>" : null;
};

function vwArtFrame(box, turn, over, down, inside) {
  return "<a:xfrm" + (turn ? ' rot="' + Math.round(turn * 60000) + '"' : "") + (over ? ' flipH="1"' : "") + (down ? ' flipV="1"' : "") + '><a:off x="' + Math.round(box.x) + '" y="' + Math.round(box.y) +
    '"/><a:ext cx="' + Math.max(0, Math.round(box.w)) + '" cy="' + Math.max(0, Math.round(box.h)) + '"/>' +
    (inside ? '<a:chOff x="' + inside.x + '" y="' + inside.y + '"/><a:chExt cx="' + inside.w + '" cy="' + inside.h + '"/>' : "") + "</a:xfrm>";
}

/* A shape or a group, [box] being where it goes: its element, or "" for one that is not drawn */
VwArtWriter.prototype.shape = function (node, box) {
  var group = node.t === 0xF003, self = this, ns = this.host.ns, head = group ? node.kids && node.kids[0] : node, own = vwArtKid(head, 0xF00A);
  if (!own) return "";
  var flags = new VwBytes(own.d, 4).u32(), type = own.n, props = vwArtProps(head), id = ++this.count;
  if (flags & 8 || this.says(props, 0x3BF, 2, false)) return "";
  var turn = ((vwArtSigned(props, 4, 0) / 65536) % 360 + 360) % 360, over = !!(flags & 0x40), down = !!(flags & 0x80), side = turn % 180 >= 45 && turn % 180 < 135;
  // A mirrored one is turned before it is mirrored, which there comes first
  if (over !== down) turn = (360 - turn) % 360;
  // One on its side is placed by the box it fills once turned a quarter
  if (side) box = { x: box.x + (box.w - box.h) / 2, y: box.y + (box.h - box.w) / 2, w: box.h, h: box.w };
  var called = props[0x380] && props[0x380].d ? new VwBytes(props[0x380].d).chars(props[0x380].d.length >> 1, true).replace(/\0+$/, "") : "";
  var told = props[0x381] && props[0x381].d ? new VwBytes(props[0x381].d).chars(props[0x381].d.length >> 1, true).replace(/\0+$/, "") : "";
  var name = "<" + ns + ':cNvPr id="' + id + '" name="' + vwXmlEscape(called || "Shape " + id) + '"' + (told ? ' descr="' + vwXmlEscape(told) + '"' : "") + (this.host.click && this.host.click(head) ? ">" + this.host.click(head) + "</" + ns + ":cNvPr>" : "/>");
  if (group) {
    var space = vwArtKid(head, 0xF009), r = space ? new VwBytes(space.d) : null, inside = r ? { x: r.i32(), y: r.i32(), w: r.i32(), h: r.i32() } : null;
    if (!inside) return "";
    inside.w -= inside.x;
    inside.h -= inside.y;
    var held = node.kids.slice(1).map(function (kid) {
      if (kid.t !== 0xF003 && kid.t !== 0xF004) return "";
      var place = vwArtKid(kid.t === 0xF003 ? kid.kids[0] : kid, 0xF00F), p = place && new VwBytes(place.d), l = p && p.i32(), t = p && p.i32();
      return p ? self.shape(kid, { x: l, y: t, w: p.i32() - l, h: p.i32() - t }) : "";
    }).join("");
    return held ? "<" + ns + ":grpSp><" + ns + ":nvGrpSpPr>" + name + "<" + ns + ":cNvGrpSpPr/></" + ns + ":nvGrpSpPr><" + ns + ":grpSpPr>" + vwArtFrame(box, turn, over, down, inside) + "</" + ns + ":grpSpPr>" + held + "</" + ns + ":grpSp>" : "";
  }
  var special = this.host.special && this.host.special(node, props, box, name);
  if (special !== null && special !== undefined) return special;
  var frame = vwArtFrame(box, turn, over, down), modern = !this.host.plain && props[0x3A9] && props[0x3A9].d && (this.host.modern ? this.host.modern(props[0x3A9].d, frame, props, node) : this.modern(props[0x3A9].d, frame));
  if (modern) return modern;
  var picture = props[0x104] && this.host.blip(props[0x104].v), shape = VW_ART_SHAPES[type] || "", words = props[0xC0] && type >= 136 && type <= 175;
  var line = /^(line|(straight|bent|curved)Connector)/.test(shape), drawn = !picture;
  // Excel writes a shape these files have no number for as an arc, with its outline beside it
  var geometry = !shape || props[0x145] && (type === 0 || type === 100) ? this.free(props, true) : type === 19 ? vwArtArc(props) : null;
  if (!geometry) geometry = '<a:prstGeom prst="' + (words || !shape ? "rect" : shape) + '"><a:avLst>' + (words ? "" : vwArtAdjust(shape, props, box.w, box.h)) + "</a:avLst></a:prstGeom>";
  if (picture) {
    var cut = [["l", 0x102], ["t", 0x100], ["r", 0x103], ["b", 0x101]].map(function (c) { var v = vwArtSigned(props, c[1], 0); return v ? " " + c[0] + '="' + Math.round(v / 65536 * 1e5) + '"' : ""; }).join("");
    var light = vwArtSigned(props, 0x109, 0) / 32768, sharp = vwArtSigned(props, 0x108, 65536) / 65536, inner = "";
    if (light || sharp !== 1) inner += '<a:lum bright="' + Math.round(light * 1e5) + '" contrast="' + Math.round((sharp <= 1 ? sharp - 1 : 1 - 1 / sharp) * 1e5) + '"/>';
    if (this.says(props, 0x13F, 4, false)) inner += "<a:grayscl/>";
    if (this.says(props, 0x13F, 2, false)) inner += '<a:biLevel thresh="50000"/>';
    if (props[0x107]) inner += "<a:clrChange><a:clrFrom>" + this.colour(props[0x107].v, props) + '</a:clrFrom><a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>';
    if (this.host.inks) inner += this.host.inks(head);
    return "<" + ns + ":pic><" + ns + ":nvPicPr>" + name + "<" + ns + ":cNvPicPr/></" + ns + ":nvPicPr><" + ns + ':blipFill><a:blip r:embed="' + picture + '">' + inner + "</a:blip><a:srcRect" + cut +
      "/><a:stretch><a:fillRect/></a:stretch></" + ns + ":blipFill><" + ns + ":spPr>" + frame + geometry + (this.says(props, 0x1BF, 0x10, false) ? this.fill(props) : "") + this.line(props, false) + this.shadow(props) + "</" + ns + ":spPr></" + ns + ":pic>";
  }
  var text = words ? this.wordArt(props, shape) : this.host.text ? this.host.text(node, props, shape) : "";
  return "<" + ns + ":sp><" + ns + ":nvSpPr>" + name + "<" + ns + ":cNvSpPr/></" + ns + ":nvSpPr><" + ns + ":spPr>" + frame + geometry +
    (words ? "<a:noFill/><a:ln><a:noFill/></a:ln>" : (line ? "<a:noFill/>" : this.fill(props)) + this.line(props, drawn) + this.shadow(props)) + "</" + ns + ":spPr>" + (text || "") + "</" + ns + ":sp>";
};

/* Words that are the shape */
VwArtWriter.prototype.wordArt = function (props, shape) {
  function said(id) { return props[id] && props[id].d ? new VwBytes(props[id].d).chars(props[id].d.length >> 1, true).replace(/\0+$/, "") : ""; }
  var ns = this.host.ns, size = vwArtNum(props, 0xC3, 36 * 65536) / 65536, face = said(0xC5), algn = { 0: "just", 2: "l", 3: "r" }[vwArtNum(props, 0xC2, 1)] || "ctr";
  var run = '<a:rPr lang="en-US" sz="' + Math.round(size * 100) + '"' + (this.says(props, 0xFF, 0x20, false) ? ' b="1"' : "") + (this.says(props, 0xFF, 0x10, false) ? ' i="1"' : "") + ">" + this.line(props, true) + this.fill(props) + this.shadow(props) +
    (face ? '<a:latin typeface="' + vwXmlEscape(face) + '"/>' : "") + "</a:rPr>";
  return "<" + ns + ':txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" fromWordArt="1"><a:prstTxWarp prst="' + shape + '"><a:avLst/></a:prstTxWarp></a:bodyPr><a:lstStyle/>' + said(0xC0).split(/\r\n?|\n/).map(function (line) {
    return '<a:p><a:pPr algn="' + algn + '"/><a:r>' + run + "<a:t>" + vwXmlEscape(line) + "</a:t></a:r></a:p>";
  }).join("") + "</" + ns + ":txBody>";
};

/* The shape as Office 2007 and later keep it beside the old one, in a zip of its own, put in [frame] */
VwArtWriter.prototype.modern = function (bytes, frame) {
  try {
    var zip = XLSX.CFB.read(bytes, { type: "array" }), parts = {}, self = this;
    zip.FullPaths.forEach(function (path, i) { parts[path.replace(/^[^\/]*\//, "").toLowerCase()] = zip.FileIndex[i].content; });
    var xml = vwXmlText(parts["drs/shapexml.xml"]), m = new RegExp("<" + this.host.ns + ":(sp|pic|cxnSp)[\\s>][^]*</" + this.host.ns + ":\\1>").exec(xml);
    if (!m) return null;
    var rels = {};
    vwXmlAll(vwXmlText(parts["drs/_rels/shapexml.xml.rels"]), "Relationship").forEach(function (rel) {
      var path = vwPartPath("drs/shapexml.xml", vwXmlAttr(rel[0], "Target") || "").toLowerCase();
      if (parts[path]) rels[vwXmlAttr(rel[0], "Id")] = self.host.keep(path, parts[path]);
    });
    return m[0].replace(/<a:xfrm[^]*?<\/a:xfrm>/, frame.replace("<a:xfrm", '<a:xfrm xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'))
      .replace(/(\sr:(?:embed|link|id|pict)=")([^"]*)"/g, function (all, head, id) { return rels[id] ? head + rels[id] + '"' : head + '"'; });
  } catch (e) {
    return null;
  }
};
