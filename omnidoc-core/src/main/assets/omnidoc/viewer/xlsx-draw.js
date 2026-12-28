"use strict";

/*
 * What lies over a sheet's cells: its shapes, text boxes, pictures, charts and diagrams, drawn by
 * the code that draws a slide's (pptx-draw.js), since Excel writes them in the same language, and
 * its buttons and check boxes, which it keeps in an older one. xlsx.js loads this, and all it draws
 * with, for the first sheet to hold any, so that a workbook without them opens no later.
 */

/* Excel's own text in a shape whose file gives none a size or a colour */
var VW_SHEET_TEXT = '<a:lstStyle xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:lvl1pPr><a:defRPr sz="1100">' +
  '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></a:lstStyle>';

/*
 * The workbook as the slides' code reads a deck. [pack] is its zip, and [valuesOf] gives the cells
 * a chart's formula names, as { v, z }: a chart no Excel has saved holds only the formulas.
 */
function vwSheetDeck(pack, themePath, valuesOf) {
  var deck = new VwDeck(pack), read = deck.xml;
  deck.text = new DOMParser().parseFromString(VW_SHEET_TEXT, "application/xml").documentElement;
  deck.count = 0;
  deck.xml = function (path) {
    var got = read.call(deck, path);
    return /(^|\/)charts\/[^\/]*\.xml$/i.test(path || "") ? got.then(function (doc) {
      if (doc) vwFillChart(doc, valuesOf);
      return doc;
    }) : got;
  };
  deck.look = deck.xml(themePath).then(function (doc) {
    var theme = vwTheme(doc);
    theme.minor = theme.minor || "Calibri";
    theme.major = theme.major || theme.minor;
    theme.key = theme.from = themePath || "";
    return theme;
  });
  return deck;
}

/* Gives each series of a chart that has no saved values those of the cells it names */
function vwFillChart(doc, valuesOf) {
  ["numRef", "strRef", "multiLvlStrRef"].forEach(function (name) {
    [].slice.call(doc.getElementsByTagNameNS("*", name)).forEach(function (ref) {
      var f = vwAt(ref, "f"), space = ref.namespaceURI;
      if (!f || ref.getElementsByTagNameNS("*", "pt").length) return;
      var values = valuesOf(f.textContent) || [];
      if (!values.length) return;
      [].slice.call(ref.children).forEach(function (c) { if (/Cache$/.test(c.localName)) c.remove(); });
      var text = values.some(function (x) { return typeof x.v === "string"; });
      function add(to, tag, says) {
        var el = to.appendChild(doc.createElementNS(space, tag));
        if (says !== undefined) el.textContent = says;
        return el;
      }
      var cache = add(ref, text ? "strCache" : "numCache"), first = values.filter(function (x) { return x.v !== null; })[0];
      if (!text) add(cache, "formatCode", first && first.z || "General");
      add(cache, "ptCount").setAttribute("val", values.length);
      values.forEach(function (x, i) {
        if (x.v === null) return;
        var pt = add(cache, "pt");
        pt.setAttribute("idx", i);
        add(pt, "v", String(x.v));
      });
    });
  });
}

/* The shape an anchor holds, by the choice of drawings of it that this can draw */
function vwAnchored(anchor) {
  for (var el = anchor.firstElementChild; el; el = el.nextElementSibling) {
    var one = el.localName === "AlternateContent" ? (vwChoose(el) || el).firstElementChild : el;
    if (one && /^(sp|cxnSp|pic|grpSp|graphicFrame)$/.test(one.localName)) return one;
  }
  return null;
}

/*
 * Puts a shape in a box of [w] by [h] points: the cells say where it is, whatever it says itself.
 * Those of one on its side bound it as it looks, turned, and its own sides are the other way about.
 */
function vwSetFrame(el, w, h) {
  var doc = el.ownerDocument, holder = el, main = VW_DRAWING;
  if (el.localName === "graphicFrame") main = el.namespaceURI;
  else {
    var name = el.localName === "grpSp" ? "grpSpPr" : "spPr";
    holder = vwAt(el, name) || el.appendChild(doc.createElementNS(el.namespaceURI, name));
  }
  var xfrm = vwAt(holder, "xfrm") || holder.insertBefore(doc.createElementNS(main, "xfrm"), holder.firstChild);
  var turn = ((vwNum(xfrm, "rot", 0) / 60000 % 180) + 180) % 180, side = turn >= 45 && turn < 135;
  function set(name, values) {
    var at = vwAt(xfrm, name) || xfrm.insertBefore(doc.createElementNS(VW_DRAWING, name), name === "off" ? xfrm.firstChild : vwAt(xfrm, "off").nextSibling);
    for (var k in values) at.setAttribute(k, Math.round(values[k] * VW_EMU));
  }
  set("off", { x: side ? (w - h) / 2 : 0, y: side ? (h - w) / 2 : 0 });
  set("ext", { cx: side ? h : w, cy: side ? w : h });
}

/* Draws the [n]th thing of the drawing at [path] into [box], [w] by [h] points. Resolves once all of it is there */
function vwDrawAnchored(deck, path, n, box, w, h) {
  var waits = [];
  return Promise.all([deck.part(path, true), deck.look]).then(function (got) {
    var anchors = [].filter.call(got[0].xml.getElementsByTagNameNS("*", "*"), function (el) {
      return /^(twoCell|oneCell|absolute)Anchor$/.test(el.localName);
    });
    var one = anchors[n] && vwAnchored(anchors[n]);
    if (!one) throw new Error("nothing to draw");
    vwSetFrame(one, w, h);
    /* A picture keeps its colours at night, where all else is turned over with the sheet */
    box.classList.toggle("vw-art-picture", one.localName === "pic");
    vwDrawTree(one.parentNode, box, {
      deck: deck, part: got[0], theme: got[1], styles: null, number: 1, shown: "", waits: waits, zoom: 1, sheet: true,
      above: function () { return []; }
    }, VW_FLAT, null, false);
    vwSetTabs(box);
    return Promise.all(waits);
  }).then(function () { if (/Android/.test(navigator.userAgent)) vwFitWords(box); });
}

/* A picture of an object of another program's, as the sheet keeps one */
function vwDrawKept(deck, path, box) {
  return vwPicture(deck, path).then(function (url) {
    if (!url) throw new Error("no picture");
    var img = document.createElement("img");
    img.src = url;
    img.alt = "";
    img.style.cssText = "position:absolute;left:0;top:0;width:100%;height:100%";
    box.classList.add("vw-art-picture");
    box.appendChild(img);
  });
}
