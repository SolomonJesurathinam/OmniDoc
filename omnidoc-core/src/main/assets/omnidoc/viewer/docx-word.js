"use strict";

/*
 * A list's numbers, set where Word sets them once a document is drawn. What the engine reads of
 * Word's own settings is in docx-engine/src/word; it leaves each numbered paragraph's vwMark here.
 */

/*
 * The gap after a list's number, which reaches to the paragraph's indent or the next tab stop, as
 * a tab there would. docx-preview wrote a tab character, which a browser draws as one space. The
 * number is drawn by the stylesheet, so its width is read as where the text after it starts, with
 * every read made before any number is widened.
 */
function vwSetMarks(size, ratio) {
  var step = parseFloat(size) || 36;
  var marks = [].filter.call(document.querySelectorAll(".docx-wrapper p.vw-mark:not(.vw-marked)"), function (p) {
    return p.vwMark && !p.classList.contains("vw-cont");
  });
  marks.map(function (p) {
    var style = getComputedStyle(p), mark = p.vwMark, rtl = style.direction === "rtl";
    var indent = parseFloat(rtl ? style.marginRight : style.marginLeft) * ratio || 0;
    var hang = parseFloat(style.textIndent) * ratio || 0;
    var start = indent + hang, width = vwMarkWidth(p, style, rtl) * ratio - hang;
    if (!(width >= 0)) width = 0;
    var shift = mark.jc === "right" || mark.jc === "end" ? width : mark.jc === "center" ? width / 2 : 0;
    var at = start + width - shift, stop = null;
    if (mark.suff !== "tab") return { p: p, room: 0, shift: shift };
    var stops = (mark.tabs || []).filter(function (tab) { return !/^(clear|bar)$/.test(tab.style); })
      .map(function (tab) { return parseFloat(tab.position); });
    if (hang < 0) stops.push(indent);
    stops.forEach(function (pos) { if (pos > at + 0.05 && (stop === null || pos < stop)) stop = pos; });
    if (stop === null) stop = (Math.floor((at + 0.05) / step) + 1) * step;
    return { p: p, room: stop - start + shift, shift: shift };
  }).forEach(function (plan) {
    plan.p.classList.add("vw-marked");
    plan.p.style.setProperty("--vw-mark", plan.room.toFixed(2) + "pt");
    if (plan.shift) plan.p.style.setProperty("--vw-mark-out", (-plan.shift).toFixed(2) + "pt");
  });
}

/* From the paragraph's edge to its first text, in pixels, or NaN where its lines do not start there */
function vwMarkWidth(p, style, rtl) {
  if (!/^(start|justify|-webkit-auto)$/.test(style.textAlign) && !(!rtl && style.textAlign === "left") && !(rtl && style.textAlign === "right")) return NaN;
  var walker = vwOwnWalker(p, NodeFilter.SHOW_TEXT), node = walker.nextNode();
  while (node && !node.nodeValue) node = walker.nextNode();
  if (!node) return NaN;
  var range = vwSpareRange(8);
  range.setStart(node, 0);
  range.setEnd(node, 1);
  var text = range.getClientRects()[0], box = p.getBoundingClientRect();
  if (!text) return NaN;
  return rtl ? box.right - parseFloat(style.paddingRight) - parseFloat(style.borderRightWidth) - text.right :
    text.left - box.left - parseFloat(style.paddingLeft) - parseFloat(style.borderLeftWidth);
}
