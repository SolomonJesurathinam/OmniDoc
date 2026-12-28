"use strict";

/*
 * The first pages of a long Word document, on screen while the rest of it is still being drawn.
 *
 * Its first few pages' worth of text is cut out of the file into a small document, which is drawn
 * the way any other is, and then put in a shadow root over the page, where nothing that looks for
 * the document's pages finds it. The whole document is drawn under it, out of sight, and as its
 * first pages come out the same the reader is not moved when it takes over. Whatever goes wrong
 * here is let go, and the document opens as it would without.
 */

/* A document with less than this much text and markup opens fast enough by itself */
var VW_PEEK_FROM = 1200000;
/* Where the cut is made: after so many letters, or so much markup */
var VW_PEEK_LETTERS = 9000, VW_PEEK_MARKUP = 500000;

var vwPeekHost = null;

/* Resolves once the first pages of [buf] are up, or at once where they are not to be */
function vwPeek(buf) {
  if (vwThumb) return Promise.resolve();
  // Only as pages one below the other, from the first one on
  if (!document.body.attachShadow || Number(vwParams.get("resume")) > 1 || !/^0000/.test(vwParams.get("view") || "0000")) return Promise.resolve();
  return vwPeekFile(buf).then(function (small) {
    if (!small) return;
    return vwDrawPages(small).then(function () {
      vwFinishPages();
      vwDrawLateMetafiles();
      vwShowPeek();
      vwTellApp("peek");
      // Two frames, for it to be seen before the page is busy again
      return new Promise(function (done) {
        requestAnimationFrame(function () { requestAnimationFrame(function () { setTimeout(done, 0); }); });
        setTimeout(done, 300);
      });
    });
  }).catch(function (e) { console.log("No first pages: " + (e && e.message || e)); }).then(function () {
    var container = document.getElementById("container");
    container.innerHTML = "";
    container.style.opacity = "0";
    // As if nothing had been drawn yet
    vwPages.settled = vwPages.distrust = false;
    vwPages.measure = vwPages.turnAt = vwPages.tabs = null;
    vwPages.rectScale = undefined;
    vwNightReady = false;
    vwNightSheets = null;
    document.documentElement.classList.remove("vw-night-ready");
    var rules = document.getElementById("vw-night-rules");
    if (rules) rules.remove();
  });
}

/* The start of [buf] alone, where no more is wanted than a picture of its first page */
function vwOnlyStart(buf) {
  if (!vwThumb) return Promise.resolve(buf);
  return vwPeekFile(buf).catch(function () { return null; }).then(function (small) { return small || buf; });
}

/* The start of a long document as a .docx of its own, or null for one that is not long */
function vwPeekFile(buf) {
  return JSZip.loadAsync(buf).then(function (zip) {
    var main = zip.file("word/document.xml");
    if (!main) return null;
    return main.async("string").then(function (xml) {
      var cut = xml.length < (vwThumb ? 60000 : VW_PEEK_FROM) ? null : vwPeekCut(xml);
      if (!cut) return null;
      var out = new JSZip(), used = {}, waits = [];
      cut.replace(/\br:(?:embed|id|link|pict)="([^"]+)"/g, function (all, id) { used[id] = 1; });
      return zip.file("word/_rels/document.xml.rels").async("string").then(function (rels) {
        var kept = {};
        rels.replace(/<Relationship\b[^>]*>/g, function (rel) {
          var id = /\bId="([^"]+)"/.exec(rel), to = /\bTarget="([^"]+)"/.exec(rel);
          if (id && to && used[id[1]]) kept[to[1].replace(/^\/?(word\/)?/, "word/")] = 1;
        });
        zip.forEach(function (name, entry) {
          if (entry.dir || name === "word/document.xml") return;
          // Pictures and the like only where these pages have them; its count of pages is the whole document's
          if (/^word\/(media|embeddings|charts|diagrams)\//.test(name) && !kept[name] && !/\/(charts|diagrams)\//.test(name)) return;
          if (/^docProps\//.test(name)) return;
          waits.push(entry.async("uint8array").then(function (bytes) { out.file(name, bytes); }));
        });
        out.file("word/document.xml", cut);
        return Promise.all(waits);
      }).then(function () { return out.generateAsync({ type: "arraybuffer", compression: "STORE" }); });
    });
  });
}

/* [xml] up to the end of a paragraph, a table or a table's row some pages in, closed as a document is */
function vwPeekCut(xml) {
  var body = /<w:body\b[^>]*>/.exec(xml);
  if (!body) return null;
  var from = body.index + body[0].length, tags = /<(\/?)([\w:.-]+)[^>]*?(\/?)>/g, open = [], letters = 0, m, last = from;
  tags.lastIndex = from;
  while ((m = tags.exec(xml))) {
    if (m[1]) {
      if (!open.length) return null; // The body's own end: nothing to cut
      if (open[open.length - 1] === "w:t") letters += m.index - last;
      open.pop();
      var enough = letters > (vwThumb ? 4000 : VW_PEEK_LETTERS) || m.index - from > VW_PEEK_MARKUP;
      if (enough && (!open.length || open.length === 1 && open[0] === "w:tbl" && m[2] === "w:tr")) break;
    } else if (!m[3]) {
      open.push(m[2]);
    }
    last = tags.lastIndex;
  }
  if (!m) return null;
  // The paper and margins these pages are on are named after them, by the end of their section
  var at = xml.indexOf("<w:sectPr", tags.lastIndex), end = at < 0 ? -1 : xml.indexOf("</w:sectPr>", at);
  return xml.slice(0, tags.lastIndex) + (open.length ? "</w:tbl>" : "") + (end < 0 ? "" : xml.slice(at, end + 11)) + "</w:body></w:document>";
}

/* Takes the pages just drawn out of the document's place and shows them over it */
function vwShowPeek() {
  var container = document.getElementById("container"), css = "";
  [].forEach.call(document.styleSheets, function (sheet) {
    if (container.contains(sheet.ownerNode)) return;
    [].forEach.call(sheet.cssRules, function (rule) { if (rule.type !== CSSRule.FONT_FACE_RULE) css += rule.cssText + "\n"; });
  });
  vwPeekHost = document.createElement("div");
  vwPeekHost.id = "vw-peek";
  var root = vwPeekHost.attachShadow({ mode: "open" }), style = document.createElement("style"), page = document.createElement("div"), inner = document.createElement("div");
  // What is said of the page as a whole is said here of the box standing for it
  style.textContent = css.replace(/\bhtml\./g, ".").replace(/:root\./g, ".");
  page.className = document.documentElement.className;
  inner.id = "container";
  while (container.firstChild) inner.appendChild(container.firstChild);
  page.appendChild(inner);
  root.appendChild(style);
  root.appendChild(page);
  var card = document.getElementById("vw-status");
  if (card) card.style.display = "none";
  document.body.appendChild(vwPeekHost);
}

/* The whole document is drawn: it takes the place of its first pages, where the reader now is */
function vwEndPeek() {
  if (!vwPeekHost) return;
  vwPeekHost.remove();
  vwPeekHost = null;
}
