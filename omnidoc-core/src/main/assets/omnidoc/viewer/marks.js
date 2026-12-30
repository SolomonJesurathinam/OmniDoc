"use strict";

/*
 * What the app does with the words of a document beside searching them: the reader's highlights and
 * bookmarks, reading aloud, and a picture of a page. All of it goes by the text find.js reads, and
 * nothing is written into the document: a highlight is the browser's own, over the words, and
 * the app keeps where it is.
 *
 *   "a<json>"   the highlights to show, [{ id, part, at, len, text, color, note }]
 *   "h0", "h1"  asks for the words selected, answered "picked\n<json>", and for where the reader is, "here\n<json>"
 *   "j<id>"     to a highlight
 *   "r<n>"      asks for the nth piece to be read aloud, or "r@" for the one the reader is at,
 *               answered "say <n> <how many> <page>\n<words>"; "r=<n>" marks it as being read, "r!" none
 *   "y<n> <d>"  puts page n on screen for a picture, d down it, answered "frame <left> <top> <width> <height>",
 *               in ten thousandths of the screen's width; "y" puts all back
 */
var vwMarks = (function () {
  var COLORS = 4;

  /* A page, whatever drew it */
  var PAGES = ".docx-wrapper > section.docx, #result > .slide, #pages > .pg";

  var shown = [], units = null, held = null;

  function canPaint() { return window.CSS && CSS.highlights; }

  function sheets() { return document.querySelectorAll(PAGES); }

  /* The page, slide or sheet [node] is on, counted from one, with [part] its part of the document */
  function placeOf(node, part) {
    var where = window.vwFindParts && vwFindParts.where;
    if (where) return where(part).place;
    var el = node && (node.nodeType === 1 ? node : node.parentElement), page = el && el.closest(PAGES);
    return page ? [].indexOf.call(sheets(), page) + 1 : 1;
  }

  function tidy(s) { return s.replace(/\s+/g, " ").trim(); }

  function tell(what, data) { vwTellApp(what + "\n" + (data ? JSON.stringify(data) : "")); }

  /* ---- Highlights ---- */

  function picked() {
    var chosen = window.getSelection(), range = chosen && chosen.rangeCount ? chosen.getRangeAt(0) : null;
    var found = range && !range.collapsed && vwFind.placeOfRange(range);
    if (!found) return null;
    return { part: found.part, at: found.at, len: found.len, text: found.text.slice(0, 2000), place: placeOf(range.startContainer, found.part) };
  }

  /* Where a highlight now is: at the place it was put if its words are there, or at the nearest place they are */
  function find(mark) {
    var flat = vwFind.flat(mark.part);
    if (!flat) return null;
    var words = mark.text || "", at = mark.at;
    if (flat.text.substr(at, words.length) !== words) {
      var before = flat.text.lastIndexOf(words, at), after = flat.text.indexOf(words, at);
      if (before < 0 && after < 0) return null;
      at = before < 0 || after >= 0 && after - at < at - before ? after : before;
    }
    return vwFind.rangeAt(flat, at, at + mark.len);
  }

  function paint() {
    if (!canPaint()) return;
    var sets = [], noted = [];
    shown.forEach(function (mark) {
      mark.range = find(mark);
      if (!mark.range) return;
      (sets[mark.color % COLORS] = sets[mark.color % COLORS] || []).push(mark.range);
      if (mark.note) noted.push(mark.range);
    });
    for (var i = 0; i < COLORS; i++) set("vw-mark-" + i, sets[i]);
    set("vw-mark-note", noted);
  }

  function set(name, ranges) {
    if (!canPaint()) return;
    if (!ranges || !ranges.length) { CSS.highlights.delete(name); return; }
    var made = new Highlight();
    ranges.forEach(function (range) { made.add(range); });
    // Under what a search finds
    made.priority = name === "vw-read" ? 1 : -1;
    CSS.highlights.set(name, made);
  }

  /* The highlight at a place on screen, or null */
  function at(x, y) {
    if (!shown.length || !document.caretRangeFromPoint) return null;
    var caret = document.caretRangeFromPoint(x, y);
    if (!caret) return null;
    for (var i = shown.length - 1; i >= 0; i--) {
      var range = shown[i].range;
      try {
        if (range && range.isPointInRange(caret.startContainer, caret.startOffset)) return shown[i].id;
      } catch (e) { /* not in the document any more */ }
    }
    return null;
  }

  /* ---- Bookmarks ---- */

  /* Where the reader is, and the first words there to know it by */
  function here() {
    if (window.vwSheetHost) return vwSheetHost.here();
    var n = vwView.page() || 1, page = sheets()[n - 1], parts = window.vwFindParts;
    if (parts && parts.flat) return { place: n, text: tidy(parts.flat(n - 1).text.slice(0, 400)).slice(0, 120) };
    var body = page && (page.querySelector(":scope > article") || page), words = "";
    if (body) {
      var walker = document.createTreeWalker(body, NodeFilter.SHOW_TEXT, { acceptNode: function (t) { return t.parentElement.closest("style, script") ? 2 : 1; } }), node;
      while (words.length < 80 && (node = walker.nextNode())) words += node.nodeValue + " ";
    }
    return { place: n, text: (page && page.vwTitle || tidy(words)).slice(0, 120) };
  }

  /* ---- Reading aloud ---- */

  /* A piece no longer than this, for the phone's voice takes four thousand letters at most */
  var LONGEST = 1500;

  /* The document's sentences in their order: { text, page, runs }, runs the places each has in the flattened text */
  function pieces() {
    if (units) return units;
    var flat = vwFind.flat(0), text = flat.text, paras = [], at = 0, page = new Map(), i = 0;
    [].forEach.call(sheets(), function (s, k) { page.set(s, k + 1); });
    while (at < text.length) {
      var end = text.indexOf("\n", at);
      if (end < 0) end = text.length;
      if (/[^\s]/.test(text.slice(at, end))) {
        while (i + 1 < flat.starts.length && flat.starts[i + 1] <= at) i++;
        // The last text to start here, as an empty one starts where the next does
        var el = flat.nodes[i].parentElement, on = el.closest(PAGES);
        if (!el.closest("header, footer")) {
          var last = paras[paras.length - 1];
          // The rest of a paragraph a page cut in two goes with what came before it
          if (last && el.closest("p.vw-cont")) {
            last.runs.push([last.text.length, at]);
            last.text += text.slice(at, end);
          } else {
            paras.push({ text: text.slice(at, end), page: page.get(on) || 1, runs: [[0, at]], on: on, el: el });
          }
        }
      }
      at = end + 1;
    }
    paras = asSeen(paras);
    units = [];
    paras.forEach(function (para) {
      cut(para.text).forEach(function (some) { units.push({ text: some.text, page: para.page, runs: runsOf(para, some.from, some.to) }); });
    });
    return units;
  }

  /* [text] in sentences, each { from, to, text }, the last as it is said, without the sign a list's line starts with */
  function cut(text) {
    var cutter = window.Intl && Intl.Segmenter ? new Intl.Segmenter(undefined, { granularity: "sentence" }) : null, cuts = [], out = [], from = 0;
    if (cutter) for (var part of cutter.segment(text)) cuts.push(part.segment);
    else cuts = text.match(/[^.!?।。！？]+[.!?।。！？]*\s*/g) || [text];
    cuts.forEach(function (one) {
      for (var k = 0; k < one.length; k += LONGEST) {
        var some = one.slice(k, k + LONGEST);
        if (/[\p{L}\p{N}]/u.test(some)) out.push({ from: from + k, to: from + k + some.trimEnd().length, text: tidy(some).replace(/^[•▪◦·●○■□–—*➢✓❖➔-]+\s*/, "") });
      }
      from += one.length;
    });
    return out;
  }

  /*
   * A slide's boxes are in the file in the order they were made. They are read from the top down, and
   * those beside each other from the left, but for its number and boxes that are a letter in a drawing.
   */
  function asSeen(paras) {
    var out = [], box = null, boxes = [], slide = null;
    function done() {
      if (!boxes.length) return;
      var high = slide.getBoundingClientRect().height * 0.03, row = null;
      boxes.sort(function (a, b) { return a.top - b.top || a.left - b.left; });
      boxes.forEach(function (b) {
        if (row === null || b.top - row > high) row = b.top;
        b.row = row;
      });
      boxes.sort(function (a, b) { return a.row - b.row || a.left - b.left; });
      boxes.forEach(function (b) { out.push.apply(out, b.paras); });
      boxes = [];
    }
    paras.forEach(function (para) {
      if (!para.on || !para.on.classList.contains("slide")) { out.push(para); return; }
      if (para.on !== slide) { done(); slide = para.on; box = null; }
      if (/^\s*(\d{1,3}|.)\s*$/u.test(para.text)) return;
      var line = para.el.closest("div, td") || para.el, holder = line.closest("table") || line.parentElement;
      if (!box || box.of !== holder) {
        var at = line.getBoundingClientRect();
        box = { of: holder, top: at.top, left: at.left, paras: [] };
        boxes.push(box);
      }
      box.paras.push(para);
    });
    done();
    return out;
  }

  /* The places in the whole text that [from] to [to] of a paragraph has, more than one where pages cut it */
  function runsOf(para, from, to) {
    var out = [];
    para.runs.forEach(function (run, i) {
      var end = i + 1 < para.runs.length ? para.runs[i + 1][0] : para.text.length;
      var a = Math.max(from, run[0]), b = Math.min(to, end);
      if (a < b) out.push([run[1] + a - run[0], run[1] + b - run[0]]);
    });
    return out;
  }

  function rangesOf(unit) {
    var flat = vwFind.flat(0);
    return unit.runs.map(function (run) { return vwFind.rangeAt(flat, run[0], run[1]); }).filter(Boolean);
  }

  function onScreen(range) {
    var box = range.getBoundingClientRect(), vv = window.visualViewport;
    var top = vv ? vv.offsetTop : 0, high = vv ? vv.height : innerHeight;
    // Clear of the bars at the top, and of the reading bar at the foot
    return box.height > 0 && box.top >= top + vwTopPx && box.bottom <= top + high * 0.8 - vwFootPx;
  }

  function first() {
    var all = pieces(), n = vwView.page() || 1, i = 0;
    while (i < all.length && all[i].page < n) i++;
    // On the page the reader is in the middle of, from the first words they can see
    for (var k = i; k < all.length && all[k].page === n; k++) {
      var range = rangesOf(all[k])[0], box = range && range.getBoundingClientRect();
      if (box && box.height && box.top >= vwTopPx) return k;
    }
    return Math.min(i, Math.max(0, all.length - 1));
  }

  function say(which) {
    if (window.vwPdfHost) { vwPdfHost.say(which); return; }
    var all = pieces(), n = which === "@" ? first() : Math.floor(Number(which)), unit = all[n];
    vwTellApp("say " + (unit ? n : all.length) + " " + all.length + " " + (unit ? unit.page : 0) + "\n" + (unit ? unit.text : ""));
  }

  function reading(n) {
    if (window.vwPdfHost) { vwPdfHost.reading(n); return; }
    var unit = pieces()[n], ranges = unit ? rangesOf(unit) : [];
    set("vw-read", ranges);
    if (!ranges.length || onScreen(ranges[0])) return;
    vwFind.bringUp(ranges[0]);
  }

  /* ---- A picture of a page ---- */

  function frame(n, down) {
    // Of a PDF only the pages near the screen are drawn, and this may be another
    if (window.vwPdfHost && !down) vwPdfHost.ready(n).then(function () { framed(n, down); });
    else framed(n, down);
  }

  function framed(n, down) {
    var wrap = document.querySelector(".vw-pages"), vv = window.visualViewport, wide = vv ? vv.width : innerWidth;
    if (!held) held = { x: pageXOffset, y: pageYOffset, left: wrap ? wrap.scrollLeft : 0, top: wrap ? wrap.scrollTop : 0, page: vwView.page() };
    document.documentElement.classList.add("vw-still");
    var page = sheets()[n - 1];
    function box() {
      if (!page) return { left: 0, top: vwTopPx, width: innerWidth, height: innerHeight - vwTopPx - vwFootPx };
      var r = page.getBoundingClientRect(), by = vwView.other() ? 1 : window.vwPages && vwPages.rectScale || 1;
      return { left: r.left / by, top: r.top / by, width: r.width / by, height: r.height / by };
    }
    if (page) {
      if (vwView.other()) {
        if (!down) vwView.go(n);
        wrap.scrollTop += box().top + down / 1e4 * wide - (down ? 0 : vwTopPx);
      } else {
        scrollBy(0, box().top + down / 1e4 * wide);
      }
    }
    // It is drawn where it now is after the next frame
    requestAnimationFrame(function () {
      requestAnimationFrame(function () {
        var b = box(), vx = vv ? vv.offsetLeft : 0, vy = vv ? vv.offsetTop : 0;
        vwTellApp("frame " + [b.left - vx, b.top - vy, b.width, b.height].map(function (v) { return Math.round(v / wide * 1e4); }).join(" "));
      });
    });
  }

  function unframe() {
    if (window.vwPdfHost) vwPdfHost.framed();
    if (!held) return;
    var was = held, wrap = document.querySelector(".vw-pages");
    held = null;
    document.documentElement.classList.remove("vw-still");
    if (vwView.other()) { if (wrap) wrap.scrollTo(was.left, was.top); } else scrollTo(was.x, was.y);
  }

  /* ---- What the app says ---- */

  function command(msg) {
    var verb = msg.charAt(0), rest = msg.slice(1);
    if (verb === "a") {
      shown = JSON.parse(rest || "[]");
      paint();
    } else if (verb === "h") {
      if (rest === "1") tell("here", here());
      else tell("picked", picked());
    } else if (verb === "j") {
      shown.forEach(function (mark) {
        if (String(mark.id) !== rest) return;
        if (window.vwPdfHost) vwPdfHost.goTo(mark.part, mark.at, mark.at + mark.len);
        else if (mark.range) vwFind.bringUp(mark.range);
      });
    } else if (verb === "r") {
      if (rest === "!") { set("vw-read", null); units = null; if (window.vwPdfHost) vwPdfHost.quiet(); }
      else if (rest.charAt(0) === "=") reading(Number(rest.slice(1)));
      else say(rest);
    } else if (verb === "y") {
      var to = rest.split(" ");
      if (rest) frame(Number(to[0]) || 1, Number(to[1]) || 0); else unframe();
    } else {
      return false;
    }
    return true;
  }

  return { command: command, at: at, repaint: function () { units = null; if (shown.length) paint(); }, placeOf: placeOf,
    cut: cut, onScreen: onScreen, light: function (ranges) { set("vw-read", ranges); } };
})();
