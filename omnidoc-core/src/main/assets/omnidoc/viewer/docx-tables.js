"use strict";

/*
 * A table's lines, drawn in whole dots of the screen or the printer. How Word sets a table is
 * worked out by the engine (docx-engine/src/word/tables.ts), which lists the widths it used.
 */

/* The widths print was last given */
var vwThinPrint = "";

function vwFitLines(zoom) {
  var dots = (window.devicePixelRatio || 1) * (zoom || 1), root = document.getElementById("container"), print = "";
  function over(width, dots) {
    var px = width * 4 / 3, drawn = Math.max(1, Math.floor(px * dots + 0.001)) / dots;
    return (drawn - px).toFixed(4) + "px";
  }
  Object.keys(docx.word.vwThinLines).forEach(function (width) {
    var name = "--vw-thin-" + width.replace(".", "-"), here = over(width, dots);
    /* Written only when it changes: every element is styled afresh for it */
    if (root.style.getPropertyValue(name) !== here) root.style.setProperty(name, here);
    print += name + ": " + over(width, 1) + " !important; ";
  });
  /* Print rounds to whole pixels whatever the screen. With the screen's widths a page of table rows
     came out a little too tall, and took a second sheet. */
  if (print === vwThinPrint) return;
  vwThinPrint = print;
  var css = document.getElementById("vw-thin-print") || document.head.appendChild(document.createElement("style"));
  css.id = "vw-thin-print";
  css.textContent = "@media print { #container { " + print + "} }";
}
