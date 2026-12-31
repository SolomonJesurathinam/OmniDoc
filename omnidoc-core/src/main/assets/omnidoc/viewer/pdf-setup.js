"use strict";

/*
 * Before pdf.mjs, and a script of the older kind on purpose: a WebView too old for PDF.js cannot read a
 * line of a module that uses it, so what says so to the reader cannot be in there. PDF.js needs
 * structuredClone, which came with Chromium 98; for the smaller things that came later see pdf-old.mjs.
 */
var vwPdfBlocked = (function () {
  var is = /Chrom(?:e|ium)\/(\d+)/.exec(navigator.userAgent);
  if (!is || Number(is[1]) >= 98) return false;
  vwNeedsNewerWebView("PDFs", is[1], "98", false);
  // The module is asked for all the same, and why it cannot be read is nothing to the reader
  window.onerror = null;
  return true;
})();

/* Before the first page is laid out, or it would be white for a moment */
var vwNight = vwParams.get("night") === "1";
if (vwNight) document.documentElement.classList.add("vw-night");
