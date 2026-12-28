"use strict";

/*
 * Slides, for a .pptx and its kin: opens the deck, sets out a slide's room for each, and draws them
 * in order. The page is shown with the first, and the rest are drawn while it is read.
 */

/* Slides cost to draw as well as to read, so each counts for this much of a file's size (vwShowBusy) */
var VW_SLIDE_BYTES = 40 * 1024;

/* As long as slides may be drawn before the page is given a turn, in ms */
var VW_TURN_MS = 40;

/* Opens [bytes]: a VwDeck with its slides' parts in order as list, and their size in points as w and h */
function vwOpenDeck(bytes) {
  var head = new Uint8Array(bytes, 0, Math.min(8, bytes.byteLength)), deck, main;
  /* PowerPoint 97-2003, whose reader makes the parts of a .pptx of it. A newer file with a password is wrapped in the same kind */
  var old = head[0] === 0xD0 && head[1] === 0xCF, zip = old ? vwLoadScripts(["office-file.js", "office-art.js", "office-crypt.js", "ppt-read.js"]).then(function () {
    return vwUnlocked(new Uint8Array(bytes), "This file has a password");
  }).then(function (plain) { return plain[0] === 0xD0 ? vwPptAsPptx(plain) : JSZip.loadAsync(plain); }) : JSZip.loadAsync(bytes);
  return zip.then(function (zip) {
    deck = new VwDeck(zip);
    return deck.links("");
  }).then(function (top) {
    main = vwLinked({ rels: top }, "officeDocument") || "ppt/presentation.xml";
    return deck.part(main);
  }).then(function (pres) {
    if (!pres.xml) throw new Error("There is no presentation in this file.");
    var size = vwAt(pres.xml, "sldSz");
    deck.w = vwNum(size, "cx", 9144000) / VW_EMU;
    deck.h = vwNum(size, "cy", 6858000) / VW_EMU;
    deck.first = vwNum(pres.xml, "firstSlideNum", 1);
    deck.text = vwAt(pres.xml, "defaultTextStyle");
    deck.list = vwAll(vwAt(pres.xml, "sldIdLst"), "sldId").map(function (s) { return (pres.rels[vwRelId(s)] || {}).path; }).filter(Boolean);
    if (vwThumb) deck.list = deck.list.slice(0, 1);
    deck.count = deck.list.length;
    deck.list.forEach(function (path, i) { deck.slides[path] = i + 1; });
    return deck.xml(vwLinked(pres, "tableStyles"));
  }).then(function (styles) {
    vwAll(styles && styles.documentElement, "tblStyle").forEach(function (s) { deck.tables[s.getAttribute("styleId")] = s; });
    return deck;
  });
}

function vwShowDeck(deck) {
  var result = document.getElementById("result"), boxes = deck.list.map(function (path, i) {
    var box = vwPart("width:" + vwR(deck.w) + "pt;height:" + vwR(deck.h) + "pt", result);
    box.className = "slide vw-page";
    box.id = "vw-slide-" + (i + 1);
    return box;
  });
  /* Each slide prints on a sheet of its own size, which Android's print fits to the paper */
  vwPrintSizes(boxes);
  /* It is the slides that widen the page */
  vwFitHeight();
  result.classList.add("vw-pages");
  vwView.start({
    wrap: result, items: boxes, own: true,
    sizes: boxes.map(function () { return { w: deck.w * 4 / 3, h: deck.h * 4 / 3 }; })
  });
  window.vwPageCommand = function (msg) { vwSlideCommand(deck, msg); };
  var turn = Date.now();
  function next(i) {
    if (i === boxes.length) { vwTellSlides(boxes); return null; }
    return vwDrawSlide(deck, deck.list[i], i + 1, boxes[i]).catch(function (e) {
      console.warn("pptx: slide " + (i + 1), e);
      vwMarkMissing(boxes[i], "slide");
    }).then(function () {
      vwDisarmLinks(boxes[i]);
      /* Drawn, it is laid out again only as it comes near */
      boxes[i].classList.add("vw-far");
      vwView.drawn(i);
      if (!i) {
        vwStatusDone();
        // The slide it was left at, whose room is there though it may not be drawn yet
        vwView.go(Math.floor(Number(vwParams.get("resume"))) || 1);
      }
      if (Date.now() - turn < VW_TURN_MS) return next(i + 1);
      return new Promise(function (go) { setTimeout(go, 0); }).then(function () { turn = Date.now(); return next(i + 1); });
    });
  }
  return next(0);
}

/* The slides' titles as the contents list (see vwContents), and the colour each stands on for the app to show beside it */
function vwTellSlides(boxes) {
  var entries = boxes.map(function (box, i) { return { depth: 0, place: i + 1, title: box.vwTitle || "Slide " + (i + 1) }; });
  vwTellApp(vwContents(entries).message);
  vwTellApp("tints\n" + boxes.map(function (box) {
    var ground = box.querySelector(":scope > svg > rect"), fill = ground && getComputedStyle(ground).fill, run = /^url\("?#([^")]+)/.exec(fill || "");
    // One that runs from colour to colour goes by the first of them
    if (run) fill = (run = box.querySelector("[id='" + run[1] + "'] stop")) && getComputedStyle(run).stopColor;
    var m = /^rgb\((\d+), (\d+), (\d+)\)$/.exec(fill || "");
    return m ? "#" + ((1 << 24) + (m[1] << 16) + (m[2] << 8) + Number(m[3])).toString(16).slice(1) : "#ffffff";
  }).join("\n"));
}

/* "o<n>" for the speaker's notes of slide <n>, answered "notes <n>" and the words from the next line on, and "e<n>" to an entry of the contents */
function vwSlideCommand(deck, msg) {
  var n = Math.floor(Number(msg.slice(1)));
  if (msg.charAt(0) === "e") vwView.go(n + 1);
  if (msg.charAt(0) !== "o" || !(n >= 1 && n <= deck.count)) return;
  vwSlideNotes(deck, n).catch(function () { return ""; }).then(function (words) { vwTellApp("notes " + n + "\n" + words); });
}

function vwSlideNotes(deck, n) {
  if (deck.zip.notes) return Promise.resolve(deck.zip.notes(n));
  return deck.links(deck.list[n - 1]).then(function (rels) {
    return deck.xml(vwLinked({ rels: rels }, "notesSlide"));
  }).then(function (doc) {
    var body = doc && [].filter.call(doc.getElementsByTagNameNS("*", "sp"), function (sp) {
      var ph = vwAt(sp, "nvSpPr/nvPr/ph");
      return ph && ph.getAttribute("type") === "body";
    })[0];
    return vwWordsOf(vwAt(body, "txBody"));
  });
}

/* The words of a text body, a line to each paragraph */
function vwWordsOf(body) {
  return vwAll(body, "p").map(function (p) {
    return [].map.call(p.getElementsByTagNameNS("*", "*"), function (el) { return el.localName === "t" ? el.textContent : el.localName === "br" ? "\n" : ""; }).join("");
  }).join("\n").trim();
}

/* An engine too old for this page says so instead: see vwWebViewTooOld in app.js */
if (!vwWebViewTooOld("Presentations")) {
  vwFetchDoc("buffer").then(vwOpenDeck).then(function (deck) {
    if (!deck.count) throw new Error("There are no slides in this presentation.");
    return vwTwinsReady(Object.keys(VW_TWINS)).then(function () { return vwShowBusy(deck, deck.count * VW_SLIDE_BYTES); });
  }).then(vwShowDeck).then(function () {
    document.getElementById("result").setAttribute("data-vw-drawn", "");
    vwMarks.repaint();
  }).catch(function (e) {
    vwOpenFailed("This presentation could not be opened", String(e && e.message || e));
  });
}
