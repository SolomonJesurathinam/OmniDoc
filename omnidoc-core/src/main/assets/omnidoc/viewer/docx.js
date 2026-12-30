/*
 * What this viewer does for the engine (docx-engine/src/viewer.ts): reads and draws Word's
 * drawings and equations, knows its fonts' lines, and cuts the document into pages.
 */
var VW_VIEWER = {
  chooseDrawing: vwNewerDrawing,
  readDrawing: vwReadDrawing,
  readShape: vwReadOldShape,
  readMath: vwMeetMath,
  lineFactor: vwLineFactor,
  prepare: function (renderer) {
    vwSplitAsWordDid(renderer);
    vwDrawDrawings(renderer);
    vwDrawEquations(renderer);
  }
};

/* Word bullet lists use Symbol/Wingdings private-use characters (U+F000 range)
   that Android has no glyphs for. Swap them for Unicode equivalents: by the font's own table in
   symbol-fonts.js where the text names one of these fonts, or else by the few Word uses most. */
function fixSymbolChars(root) {
  var map = {
    0xF0B7: "•", 0xF0A7: "▪", 0xF0A8: "◦", 0xF076: "❖",
    0xF0D8: "➢", 0xF0FC: "✓", 0xF0B0: "°", 0xF0D0: "➔"
  };
  var walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  var n;
  while ((n = walker.nextNode())) {
    if (/[\uF000-\uF0FF]/.test(n.nodeValue)) {
      var face = getComputedStyle(n.parentNode).fontFamily.split(",")[0].replace(/["']/g, "");
      var known = vwIsSymbolFont(face);
      n.nodeValue = n.nodeValue.replace(/[\uF000-\uF0FF]/g, function (c) {
        return known ? vwSymbolBullet(face, c) : map[c.charCodeAt(0)] || "•";
      });
    }
  }
}

/*
 * Scales the pages so the widest fills the screen, for the zoom in the stylesheet. The widest
 * rather than the first, so a document mixing portrait and landscape keeps every page whole and
 * in proportion: its portrait pages go from 80.2% of the screen to 76.1%, and its landscape page
 * from 103.7%, needing a sideways drag, to 98.5%. A document of one orientation goes from 83% to
 * 98%.
 *
 * The zoom is reset to 1 before measuring, because two roundings of a zoomed width would drift,
 * and because engines disagree on whether getBoundingClientRect includes zoom (WebView 152 does,
 * 103 does not) but agree at 1. Not re-run on rotation: with no viewport meta the layout width
 * is 980 CSS px either way.
 */
function fitPageWidth() {
  var wrap = document.querySelector(".docx-wrapper");
  var pages = wrap ? wrap.querySelectorAll("section.docx") : [];
  if (!pages.length) return;

  vwFitLines(1);
  if (wrap.style.getPropertyValue("--vw-page-zoom")) wrap.style.setProperty("--vw-page-zoom", "1");
  var pad = getComputedStyle(wrap);
  var room = wrap.clientWidth -
    parseFloat(pad.paddingLeft || 0) - parseFloat(pad.paddingRight || 0);

  var widest = 0, widestPage = null;
  for (var i = 0; i < pages.length; i++) {
    var width = pages[i].getBoundingClientRect().width;
    if (width > widest) { widest = width; widestPage = pages[i]; }
  }
  wrap.style.display = "";
  if (room > 0 && widest > 0) {
    wrap.style.setProperty("--vw-page-zoom", room / widest);
    vwFitLines(room / widest);
    /* 1 where a zoomed page's rect includes its zoom, 1 / zoom where it does not, so the
       page counter can read a rect either way. The widest page now fills the room. */
    vwPages.rectScale = widestPage.getBoundingClientRect().width / room;
  }
  return room / widest;
}

/* The pages as view.js sets them out, their sizes read before they were zoomed by [zoom] */
function vwStartView(sizes, zoom) {
  var sheets = vwSheets();
  [].forEach.call(sheets, function (sheet) { sheet.classList.add("vw-page"); });
  sheets[0].parentNode.classList.add("vw-pages");
  vwView.start({
    wrap: sheets[0].parentNode, items: sheets, zoom: zoom, rects: vwPages.rectScale, read: true,
    sizes: sizes.map(function (s) { return { w: s.w * zoom, h: s.h * zoom }; })
  });
}

/* A page this much taller than its paper still prints on one sheet, as lines set in the phone's fonts can run */
var VW_PRINT_OVER = 0.02;

/*
 * docx-preview sets a footer in the bottom margin with a negative margin below it, and print
 * keeps each sheet's whole margin free, so the footer printed on a sheet of its own. In print
 * the part of the margin it reaches into is the page's instead (docx.html), which leaves the
 * footer where it was. A page that runs a little past its paper gives up the part of the margin
 * it runs into as well, and prints on one sheet with its foot that much lower, where it took a
 * second sheet for a line or less. Read before fitPageWidth zooms the pages.
 */
function vwPrintFooters(sheets) {
  /* All read before any is written, or each page would be styled and laid out by itself */
  var plans = [];
  for (var i = 0; i < sheets.length; i++) {
    var footer = sheets[i].querySelector(":scope > footer");
    var into = footer ? Math.max(0, -parseFloat(getComputedStyle(footer).marginBottom) || 0) : 0;
    var style = getComputedStyle(sheets[i]);
    var paper = parseFloat(style.minHeight) || 0;
    var over = Math.max(0, sheets[i].getBoundingClientRect().height - paper);
    var pad = parseFloat(style.paddingBottom) || 0, box = sheets[i].getBoundingClientRect();
    /* The space below a page's last line may run into the margin too (vwFitsLine) */
    var ends = sheets[i].querySelectorAll(":scope > article:last-of-type > :last-child, :scope > article:last-of-type .vw-col > :last-child");
    for (var e = 0; e < ends.length; e++) into = Math.max(into, ends[e].getBoundingClientRect().bottom - (box.bottom - pad));
    /* A page too long for one sheet keeps its whole margin, which it repeats on every sheet. A
       rounding's worth over is not too long: a page reads a hair past paper that is not a whole
       number of pixels tall, as A4 is not, and a footer can fill the whole margin. */
    if (!(into + over > 0.02) || over > paper * VW_PRINT_OVER || into + over > pad + VW_SLACK) continue;
    plans.push({ sheet: sheets[i], pad: Math.max(0, pad - into - over), name: footer && into > 0 ? "vw-print-footer" : "vw-print-fit" });
  }
  plans.forEach(function (plan) {
    plan.sheet.style.setProperty("--vw-print-pad", plan.pad + "px");
    plan.sheet.classList.add(plan.name);
  });
}

/* What the app sends besides search: "g<n>" to go to a page, "e<n>" to go to an entry of the
   contents list, "i1" and "i0" for night mode */
window.vwPageCommand = function (msg) {
  var verb = msg.charAt(0);
  if (verb === "g") vwGoToPage(Math.floor(Number(msg.slice(1))));
  else if (verb === "e") vwGoToEntry(vwContentsEntry(vwContentsKept, msg));
  else if (verb === "i") vwSetNight(msg.charAt(1) === "1");
};

/* The page the document was left at, which the app hands back as resume=<n> (issue #92), as it
   does a PDF's. It forgets the first and the last, so neither comes back here. */
function vwResume() {
  var n = Math.floor(Number(vwParams.get("resume")));
  if (vwView.other()) vwView.go(n);
  else if (n >= 2 && n <= vwSheets().length) vwGoToPage(n);
}

function vwGoToEntry(entry) {
  if (!entry || !entry.place) return;
  // Among words alone a page says too little
  if (document.documentElement.classList.contains("vw-reading")) entry.el.scrollIntoView({ block: "start" });
  else if (vwView.other()) vwView.go(entry.place);
  else vwGoToPage(entry.place);
}

/* The document may be up before the port arrives, and would otherwise say nothing until scrolled */
window.vwPortReady = function () {
  vwPageSent = 0;
  vwReportPage();
  if (vwContentsSaid) vwFind.post(vwContentsSaid);
};

/*
 * The document's headings as its contents list, issue #79, the way Word's navigation pane makes
 * one: a paragraph with an outline level, set on the paragraph itself or by its style, Heading 1
 * to 9 and any style based on one. Each is marked data-vw-outline as it is drawn (vwMarkOutline)
 * and read here once the pages are final. Levels are counted from the highest one used, so a
 * document whose headings start at Heading 2 is not all set in by one. See vwContents in
 * app.js.
 */
var vwContentsSaid = "";
/* The entries sent, in their order, which an "e" command counts in */
var vwContentsKept = [];

function vwReadContents() {
  var sheets = vwSheets();
  var pageOf = new Map();
  for (var i = 0; i < sheets.length; i++) pageOf.set(sheets[i], i + 1);
  var found = [];
  var top = 9;
  var heads = document.querySelectorAll(".docx-wrapper > section.docx > article p[data-vw-outline]");
  for (var j = 0; j < heads.length && found.length < VW_CONTENTS_MOST; j++) {
    var p = heads[j];
    /* The rest of a heading a page cut in two is the same heading */
    if (p.classList.contains("vw-cont") || !p.textContent.trim()) continue;
    var level = Number(p.getAttribute("data-vw-outline"));
    found.push({ level: level, place: pageOf.get(p.closest("section.docx")) || 0, title: p.textContent, el: p });
    top = Math.min(top, level);
  }
  var sent = vwContents(found.map(function (e) {
    return { depth: e.level - top, place: e.place, title: e.title, el: e.el };
  }));
  vwContentsSaid = sent.message;
  vwContentsKept = sent.kept;
  if (vwContentsSaid) vwFind.post(vwContentsSaid);
}

var VW_DRAW = {
  inWrapper: true,
  breakPages: true,
  renderHeadersFooters: true,
  ignoreLastRenderedPageBreak: true,
  experimental: true,
  keepOrigin: true,
  viewer: VW_VIEWER
};

/*
 * renderAsync in its two halves, so docx-lines.js can read what docx-preview leaves out of the
 * styles from the XML it has just parsed (keepOrigin keeps it) instead of parsing it again, and
 * docx-pages.js can write in the page records it measured on the first drawing.
 */
function vwDrawWord(buf) {
  return vwWordObjectsAsPictures(buf)
    .then(function (word) { return docx.parseAsync(word, VW_DRAW); })
    .then(function (doc) {
      return vwMathMet ? vwLoadMath().then(function () { return doc; }) : doc;
    })
    .then(function (doc) {
      vwWordMetafiles(doc);
      vwMathSettings(doc);
      vwNumberNotes(doc);
      docx.word.vwReadTableStyles(doc);
      docx.word.vwStyleless(doc);
      vwDocTheme = vwTheme(doc.themePart && doc.themePart._xmlDocument);
      vwInkText();
      docx.word.vwContextualSpacing(doc);
      docx.word.vwOutlineLevels(doc);
      vwLearnFonts(doc);
      docx.word.vwStyleParagraphs(doc);
      vwNumberModel(doc);
      var used = (doc.fontTablePart && doc.fontTablePart.fonts || []).map(function (font) { return String(font.name || "").toLowerCase(); });
      return vwTwinsReady(used).then(function () { return docx.renderDocument(doc, VW_DRAW); });
    })
    .then(function (nodes) {
      var container = document.getElementById("container");
      container.innerHTML = "";
      nodes.forEach(function (node) { container.appendChild(node); });
      var wrap = container.querySelector(".docx-wrapper");
      if (wrap) {
        wrap.classList.toggle("vw-word-15", !docx.word.vwTableSet.hangs);
        /* One page below the other until fitPageWidth: as a flex container each page added lays out all of them */
        wrap.style.display = "block";
      }
      vwFitLines(1);
      vwPicturesInLine(container);
    });
}

/*
 * Windows metafiles, WMF and EMF, which no browser draws, are drawn as SVG by metafile.js
 * (#100). docx-preview fetches every picture through loadDocumentImage, a picture placed in
 * the text and one in a VML shape alike, so a metafile is drawn there before it reaches the
 * page, in the place the document gives it. One metafile.js cannot draw, as on a WebView
 * below Chromium 80, goes on as before, a picture the page cannot show.
 *
 * Drawing them is half the time a long document of diagrams takes to open, and none of it is
 * needed to lay the pages out, since the file says how large each is. So each is given an empty
 * picture, and drawn once the pages are up (vwDrawLateMetafiles), nearest the reader first.
 */
var VW_LATE = "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg'/%3E#vw-late-";
var vwLateMetafiles = [];
/* Those drawn, by their place in the file: the first pages of a long document are drawn twice */
var vwDrawnMetafiles = Object.create(null);

function vwWordMetafiles(doc) {
  if (typeof vwDrawMetafile !== "function" || typeof doc.loadDocumentImage !== "function") return;
  var load = doc.loadDocumentImage;
  vwLateMetafiles = [];
  /* [now], where the picture's own size is wanted, as for one a shape is tiled with */
  doc.loadDocumentImage = function (id, part, now) {
    var self = this, args = arguments;
    var path = null;
    try {
      path = this.getPathById(part || this.documentPart, id);
    } catch (e) {
      // A part with no relationships of its own: the picture is missing, as it is for load
    }
    if (!path || !/\.(wmf|emf)$/i.test(path)) return load.apply(this, args);
    function draw() {
      return self._package.load(path, "arraybuffer")
        .then(function (bytes) {
          if (!bytes || !vwIsMetafile(bytes)) throw new Error("not a metafile");
          return vwDrawMetafile(bytes);
        })
        .catch(function () { return load.apply(self, args); });
    }
    if (now) return draw();
    function once() { return vwDrawnMetafiles[path] || (vwDrawnMetafiles[path] = draw()); }
    var n = vwLateMetafiles.findIndex(function (one) { return one.path === path; });
    if (n < 0) n = vwLateMetafiles.push({ path: path, draw: once }) - 1;
    return Promise.resolve(VW_LATE + n);
  };
}

/* Puts the metafiles in their places, one at a time so that the page can be scrolled meanwhile */
function vwDrawLateMetafiles() {
  var waiting = new Map(), sheets = vwSheets(), pictures = vwLateMetafiles;
  [].forEach.call(sheets, function (sheet, page) {
    [].forEach.call(sheet.querySelectorAll("img, image"), function (el) {
      var name = el.tagName === "IMG" ? "src" : "href", url = el.getAttribute(name) || "";
      if (url.indexOf(VW_LATE) !== 0) return;
      var n = Number(url.slice(VW_LATE.length)), one = waiting.get(n);
      if (!one) waiting.set(n, one = { places: [], pages: [] });
      one.places.push([el, name]);
      one.pages.push(page);
    });
  });
  function next() {
    if (!waiting.size) return;
    var at = (vwView.page() || 1) - 1, pick = -1, least = Infinity;
    waiting.forEach(function (one, n) {
      one.pages.forEach(function (page) {
        var far = page < at ? (at - page) * 2 : page - at;
        if (far < least) { least = far; pick = n; }
      });
    });
    var places = waiting.get(pick).places;
    waiting.delete(pick);
    pictures[pick].draw().catch(function () { return ""; }).then(function (url) {
      places.forEach(function (place) {
        place[0].setAttribute(place[1], url || "");
        if (vwNightReady && place[1] === "src") vwNightPicture(place[0]);
      });
      setTimeout(next, 0);
    });
  }
  next();
}

/*
 * An object embedded in the text, such as a formula from Office's old equation editor, is a
 * w:object holding the VML shape that shows it, usually with a WMF for its picture (#100).
 * docx-preview reads a VML picture only inside a w:pict and leaves a w:object out, so such
 * formulas were not drawn at all. Each becomes a w:pict around the same shape before
 * docx-preview reads the file; the object itself, which no viewer can run, is let go. The
 * parts are read first, and a file with no w:object goes on as it came.
 */
var VW_WORD_TEXT_PARTS = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;

function vwWordObjectsAsPictures(buf) {
  return JSZip.loadAsync(buf).then(function (zip) {
    var parts = zip.file(VW_WORD_TEXT_PARTS);
    return Promise.all(parts.map(function (part) {
      return part.async("string").then(function (xml) { return { name: part.name, xml: xml }; });
    })).then(function (read) {
      var objects = read.filter(function (part) { return part.xml.indexOf("<w:object") >= 0; });
      if (!objects.length) return buf;
      objects.forEach(function (part) { zip.file(part.name, vwObjectsAsPictures(part.xml)); });
      // JSZip passes an entry on unread where it is asked for the method it already has, and
      // otherwise inflates it, every picture and embedded file in the document at once. The
      // parts changed here are stored: the zip is read once, and deflating them only costs time
      zip.forEach(function (name, entry) {
        var had = entry._data && entry._data.compression;
        if (had && had.magic === "\x08\x00") entry.options.compression = "DEFLATE";
      });
      return zip.generateAsync({ type: "arraybuffer", compression: "STORE" });
    });
  }).catch(function () { return buf; });
}

/* Read once from end to end, so that a file crafted to look like many objects costs no more */
function vwObjectsAsPictures(xml) {
  var kept = [], from = 0, at, end;
  var open = "<o:OLEObject", close = "</o:OLEObject>";
  while ((at = xml.indexOf(open, from)) >= 0) {
    end = xml.indexOf(">", at);
    if (end >= 0 && xml.charAt(end - 1) !== "/") {
      end = xml.indexOf(close, end);
      if (end >= 0) end += close.length - 1;
    }
    if (end < 0) break;
    kept.push(xml.slice(from, at));
    from = end + 1;
  }
  return (kept.join("") + xml.slice(from))
    .replace(/<w:object\b([^<>]*)>/g, function (tag, rest) { return /\/$/.test(rest) ? "<w:pict/>" : "<w:pict>"; })
    .replace(/<\/w:object>/g, "</w:pict>");
}

/*
 * docx-preview draws a VML picture in a div, which takes a line of its own, where Word sets one
 * that does not float in its line as a letter is, such as a formula in a sentence.
 */
function vwPicturesInLine(container) {
  [].forEach.call(container.querySelectorAll("svg image"), function (image) {
    var svg = image.ownerSVGElement;
    var box = svg.parentNode;
    if (box && box.tagName === "DIV" && box.parentNode.tagName === "SPAN" && svg.style.position !== "absolute") {
      box.style.display = "inline-block";
    }
  });
}

/*
 * A second drawing makes its pictures afresh, so the first one's are let go. The first drawing
 * leaves the page before the second is parsed, so that both are not held at once.
 */
function vwDrawWordAgain(buf) {
  var container = document.getElementById("container");
  var pictures = [].map.call(container.querySelectorAll('img[src^="blob:"]'),
    function (img) { return img.src; });
  container.innerHTML = "";
  return vwDrawWord(buf).then(function () {
    pictures.forEach(function (url) { URL.revokeObjectURL(url); });
  });
}

/* The reader of another format, in the files named, with what it needs */
function vwWordReader() {
  return vwLoadScripts(["office-file.js", "office-art.js", "word-parts.js"].concat([].slice.call(arguments)));
}

/*
 * Word can save a document as a single XML file, a pkg:package holding every part a .docx
 * zips together, XML parts as they are and binary ones in base64. Some systems hand these out
 * named .doc, and the app sends those here once their first bytes show what they are
 * (wordFileOpensAs). docx-preview reads only the zip, so the parts are zipped back up first.
 * Anything that is not such a package, a .docx included, goes on to docx-preview untouched.
 */
var VW_XML_PACKAGE = "http://schemas.microsoft.com/office/2006/xmlPackage";

/* Whether a file is an OpenDocument text: one whose zip does not say what it is goes by its name */
function vwOdfText(buf) {
  var head = String.fromCharCode.apply(null, new Uint8Array(buf, 0, Math.min(buf.byteLength, 2000)));
  if (head.slice(0, 2) !== "PK") return /<office:document[\s>]/.test(head);
  return head.slice(30, 38) === "mimetype" ? /^application\/vnd\.oasis\.opendocument\.text/.test(head.slice(38)) : vwExt === "odt";
}

function vwWordFromPackage(buf) {
  var head = new Uint8Array(buf, 0, Math.min(buf.byteLength, 80));
  if (vwExt === "txt") return vwWordReader("txt-read.js").then(function () { return vwTxtAsDocx(buf); });
  // A zip of OpenDocument says so in its first file, or in the way its flat kind begins
  if (vwOdfText(buf)) return vwWordReader("odf-parts.js", "odf-chart.js", "odt-read.js").then(function () { return vwOdtAsDocx(buf); });
  if (head[0] === 0x50 && head[1] === 0x4B) return Promise.resolve(buf);
  // Word 97-2003 and Rich Text, which prose.js sends here, become the parts of a .docx too
  if (head[0] === 0xD0 && head[1] === 0xCF) {
    return vwWordReader("office-crypt.js", "doc-read.js").then(function () {
      return vwUnlocked(new Uint8Array(buf), "This file has a password");
    }).then(function (bytes) {
      // A newer document had been put away whole under its password
      return bytes[0] === 0xD0 ? vwDocAsDocx(bytes) : bytes.slice().buffer;
    });
  }
  if (/^(\xEF\xBB\xBF)?\s*\{\\rtf/.test(String.fromCharCode.apply(null, head))) return vwWordReader("rtf-read.js").then(function () { return vwRtfAsDocx(buf); });
  var xml = new DOMParser().parseFromString(new TextDecoder().decode(buf), "application/xml");
  var root = xml.documentElement;
  if (!root || root.namespaceURI !== VW_XML_PACKAGE || root.localName !== "package") {
    return Promise.resolve(buf);
  }
  var zip = new JSZip();
  var serializer = new XMLSerializer();
  var types = "";
  var parts = root.getElementsByTagNameNS(VW_XML_PACKAGE, "part");
  for (var i = 0; i < parts.length; i++) {
    var part = parts[i];
    var name = String(part.getAttributeNS(VW_XML_PACKAGE, "name") || "").replace(/^\/+/, "");
    if (!name) continue;
    var xmlData = part.getElementsByTagNameNS(VW_XML_PACKAGE, "xmlData")[0];
    var binaryData = part.getElementsByTagNameNS(VW_XML_PACKAGE, "binaryData")[0];
    if (xmlData && xmlData.firstElementChild) {
      zip.file(name, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        serializer.serializeToString(xmlData.firstElementChild));
    } else if (binaryData) {
      zip.file(name, binaryData.textContent.replace(/\s+/g, ""), { base64: true });
    } else {
      continue;
    }
    types += '<Override PartName="/' + vwEscape(name) + '" ContentType="' +
      vwEscape(part.getAttributeNS(VW_XML_PACKAGE, "contentType") || "") + '"/>';
  }
  zip.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + types + "</Types>");
  return zip.generateAsync({ type: "arraybuffer" });
}

/* Draws the document in its pages, twice where the first drawing shows how */
function vwDrawPages(buf) {
  return vwDrawWord(buf)
    .then(function () {
      /* Out of sight until its pages are final, or a second drawing would move them on screen.
         Seen through and not hidden, which every element would be styled afresh for, twice. */
      document.getElementById("container").style.opacity = "0";
      return vwFindMissingPages();
    })
    .then(function (again) {
      if (!again) return;
      return vwDrawWordAgain(buf).then(function () {
        if (!vwPages.distrust) return;
        /* Drawn afresh as a file with no record, whose pages are cut from this drawing */
        document.getElementById("container").style.opacity = "0";
        return vwFindMissingPages();
      });
    })
    .then(function () {
      /* Tabs are lined up once the fonts are in, which docx-preview's own pass waited half a second for */
      document.body.getBoundingClientRect();
      return document.fonts.ready;
    });
}

/* All that is done to the pages once they are final. Returns their sizes and the zoom they are then given. */
function vwFinishPages() {
  vwPages.settled = true;
  var container = document.getElementById("container");
  vwNightSheets = container.querySelectorAll("style");
  container.style.opacity = "";
  vwDisarmLinks(container);
  fixSymbolChars(container);
  vwNumberPages(vwSheets());
  vwLineUpTabs();
  var more = vwCutEndnotes();
  more = vwFillColumns() || more;
  vwEndnoteLines();
  more = vwSplitNotes() || more;
  if (more) {
    /* The pages columns ran on to have numbers and tabs of their own, and the drawings have moved */
    vwNumberPages(vwSheets());
    vwLineUpTabs();
  }
  vwNotesEachPage(vwSheets());
  vwPageBorders(vwSheets());
  if (vwNightOn) vwPrepareNight();
  vwHideTails(vwSheets());
  var far = vwFarPages(vwSheets());
  vwPrintFooters(vwSheets());
  vwLeaveFar(far);
  /* Width first: it decides whether the document still overflows 980, which is the
     one thing that moves the height vwFitHeight is about to read. */
  var sizes = [].map.call(vwSheets(), function (sheet) {
    var box = sheet.getBoundingClientRect();
    return { w: box.width, h: box.height };
  });
  var zoom = fitPageWidth();
  vwKeepCuts();
  vwFitHeight();
  return { sizes: sizes, zoom: zoom };
}

/* Nothing is read below docx-preview's floor. The card is already up, and the library
   in the head may not even have parsed, which below Chromium 80 it cannot: issue #31,
   where this said "docx is not defined" instead. See vwWebViewTooOld in app.js. */
if (!vwWebViewTooOld("Word documents")) {
  /* Now, while there is nothing to style but the page itself */
  vwFitHeight();
  vwFetchDoc("buffer")
    .then(vwWordFromPackage)
    .then(vwOnlyStart)
    .then(function (buf) { return vwPeek(buf).then(function () { return vwDrawPages(buf); }); })
    .then(function () {
      var done = vwFinishPages();
      vwPrintSizes(vwSheets());
      vwEndPeek();
      vwStatusDone();
      vwFollowPages();
      if (done.zoom) vwStartView(done.sizes, done.zoom);
      vwResume();
      vwReadContents();
      vwDrawLateMetafiles();
    })
    .catch(function (e) {
      vwEndPeek();
      vwOpenFailed("This document could not be opened", String(e && e.message || e));
    });
}
