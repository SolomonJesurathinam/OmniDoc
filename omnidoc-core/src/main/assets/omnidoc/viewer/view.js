"use strict";

/*
 * How a document's pages or slides are set out, for the Word and the slide page: one below the
 * other, side by side, one at a time, as a slide show, or a Word document's words set for the
 * phone's width. The app says which (view= on the URL and "v" over the channel), and is told what is
 * on screen: the page, the zoom, and how far through the document it is. The sheet page tells the
 * same from here, and sets out its own.
 *
 * One below the other is each page's own way and is left to it. In every other the pages are held in
 * a box as large as the room between the bars, which does the scrolling and stops at a page where
 * they come one at a time. A page is not laid out again for it: it is scaled as it stands, so no
 * line in it breaks anywhere else, and margins make up the room it then takes.
 */
var vwView = (function () {
  /* The room round a page, in the page's px */
  var EDGE = 8;

  /* The height of the small slides at the foot, and the size of the words in the reading view, in dp */
  var STRIP_DP = 84, READ_DP = 16;

  /* With more pages than this only those near the screen are laid out in the reading view */
  var LONG = 40;

  /* How long after a tap a second one still makes it a double tap, in ms */
  var DOUBLE_MS = 280;

  var root = document.documentElement;
  var on = wanted(vwParams.get("view")), strip = vwParams.get("strip") === "1";
  /* What the page gave start(), and for each page where it begins in the box and the room it takes */
  var set = null, starts = [], held = false, reading = false;
  var frame = 0, viewSaid = "", pageSaid = "", asked = null;
  /* The page last known, and the size of the box as last set out, by which a turn of the phone is told from a scroll */
  var current = 1, laidW = 0, laidH = 0;

  /* "<one at a time><sideways><whole page><reading><show> <text size>", each of the first five 1 or 0 */
  function wanted(text) {
    var m = /^([01])([01])([01])([01])([01]) (\d{2,3})$/.exec(text || "") || ["", "0", "0", "0", "0", "0", "100"];
    return { single: m[1] === "1", across: m[2] === "1", whole: m[3] === "1", read: m[4] === "1", show: m[5] === "1", size: Number(m[6]) };
  }

  /* This page's px to a dp of the phone's */
  function perDp() {
    var vv = window.visualViewport, across = vv ? vv.width * vv.scale : 0;
    return across > 0 && window.innerWidth > 0 ? window.innerWidth / across : 1;
  }

  /*
   * Takes on a document of pages: { wrap, items, sizes, zoom, own, read }. [wrap] holds the pages
   * [items], whose sizes on screen one below the other are [sizes], and [zoom] is the CSS zoom they
   * have there. [own] says that nothing else tells the app the page, and [read] that it can be read
   * as words alone. A PDF, whose pages are drawn as they come near and are not all known in size before
   * that, has more to say: laid(held) as it is set out anew, whole(part) for how much of the width shows a
   * whole page, shape(n) a promise where the size of page [n] is yet to be had, small(i, button, near) to
   * draw a small page or let go of it, zoom100() the zoom it has of its own, and link(event) what a tap
   * there follows, or null.
   */
  function start(given) {
    set = given;
    lay(1);
    if (window.visualViewport) {
      visualViewport.addEventListener("resize", soonRoam);
      visualViewport.addEventListener("scroll", soonRoam, { passive: true });
      ["touchstart", "touchend", "touchcancel"].forEach(function (name) {
        document.addEventListener(name, function (e) { fingers = e.touches.length; soonRoam(); }, { passive: true });
      });
    }
    if (window.ResizeObserver) new ResizeObserver(function () { if (held) lay(); }).observe(set.wrap);
    addEventListener("resize", function () { if (reading) lay(); });
  }

  /* Whether less than all of the width is on screen, how many fingers are on it, and the room roam() made: before the pages, by "l" and "t", and after them */
  var zoomed = false, fingers = 0, roaming = 0, none = { l: 0, t: 0, r: 0, b: 0 }, more = none;
  /* Across the way the pages go: the empty room on each side of a page and the page's own size, from place(); and what roam() put before each */
  var sides = [], shifts = [], relaid = false;

  /*
   * Zoomed in, the screen is a part of the box. The box scrolls and the zoom moves, but a finger moves only one
   * of the two at a time. So the box is given room round the pages, as much as brings each edge of them to that
   * part, and does all of the moving. What is on screen is left where it is. Across the way the pages go a page
   * has no more than that, or a slide, which is far lower than the screen, could be moved out of sight.
   */
  function roam() {
    var vv = window.visualViewport;
    if (!set || !vv || fingers) return;
    var on = vv.width < root.clientWidth - 1, wrap = set.wrap, was = more, now = none, last = set.items.length - 1;
    if (on && held) {
      var box = inside(), part = vv.width / root.clientWidth;
      now = {
        l: vv.offsetLeft - box.left, t: vv.offsetTop + vwTopPx * part - box.top,
        r: box.right - vv.offsetLeft - vv.width, b: box.bottom - vv.offsetTop - vv.height + vwFootPx * part
      };
      for (var k in now) now[k] = Math.max(0, Math.round(now[k]));
    }
    if (!relaid && on === zoomed && was.l === now.l && was.t === now.t && was.r === now.r && was.b === now.b) return;
    var sideways = across(), before = sideways ? "t" : "l", after = sideways ? "b" : "r", seen = now === none ? 0 : (sideways ? box.h : box.w) - now[before] - now[after];
    var put = now === none ? [] : sides.map(function (s) { return now[before] - s.gap + Math.max(Math.min(s.gap, EDGE), (seen - s.size) / 2); });
    var by = (put[current - 1] || 0) - (shifts[current - 1] || 0);
    var left = wrap.scrollLeft + (sideways ? now.l - was.l : by), top = wrap.scrollTop + (sideways ? by : now.t - was.t);
    zoomed = on;
    more = now;
    shifts = put;
    relaid = false;
    root.classList.toggle("vw-zoomed", on);
    // Across the way the pages go each has it, and along it the first and the last
    set.items.forEach(function (item, i) {
      ["l", "t", "r", "b"].forEach(function (k) {
        var along = k !== before && k !== after, room = along ? i === (k === "l" || k === "t" ? 0 : last) && now[k] : now !== none && put[i] - now[before] + now[k];
        if (room) item.style.setProperty("--vw-" + k, room / (set.zoom || 1) + "px"); else item.style.removeProperty("--vw-" + k);
      });
    });
    if (held) { wrap.scrollLeft = left; wrap.scrollTop = top; }
  }

  function soonRoam() {
    clearTimeout(roaming);
    if (!fingers) roaming = setTimeout(roam, 60);
  }

  /* The part of the box between the bars, where a page is put: { left, right, top, bottom, w, h } on the screen as it is laid out */
  function inside() {
    var box = set.wrap.getBoundingClientRect(), style = getComputedStyle(set.wrap);
    var top = box.top + parseFloat(style.paddingTop), bottom = box.bottom - parseFloat(style.paddingBottom);
    return { left: box.left, right: box.right, top: top, bottom: bottom, w: set.wrap.clientWidth, h: Math.round(bottom - top) };
  }

  function lay(at) {
    if (!set) return;
    var n = at || page(), single = on.single || on.show, was = held;
    var read = on.read && !!set.read && !on.show;
    held = !read && (single || on.across || strip && !!set.own);
    root.classList.toggle("vw-held", held);
    root.classList.toggle("vw-single", held && single);
    root.classList.toggle("vw-down", held && !on.across && !on.show);
    root.classList.toggle("vw-show", held && on.show);
    if (read || reading) readAs(read);
    if (set.laid) set.laid(held);
    if (held) place(single);
    else if (!read) fitDown();
    if (n > 1 || was !== held) go(n);
    soonRoam();
    showStrip();
    soon();
  }

  /* One below the other, each as wide as the screen or small enough to be seen whole */
  function fitDown() {
    var tall = 0, room = window.innerHeight - vwTopPx - vwFootPx - 2 * EDGE;
    if (on.whole) set.sizes.forEach(function (s) { tall = Math.max(tall, s.h); });
    var part = tall > room && room > 0 ? room / tall : 1;
    if (set.whole) set.whole(part); else set.wrap.style.setProperty("--vw-whole", part);
  }

  function place(single) {
    var box = inside(), W = box.w, H = box.h, across = on.across || on.show, whole = on.whole || on.show;
    if (!W || !H) return;
    laidW = W;
    laidH = H;
    var edge = on.show ? 0 : EDGE, main = across ? W : H, cross = across ? H : W, at = 0, all = Infinity;
    function fit(s) { return Math.min((W - 2 * edge) / s.w, whole ? (H - 2 * edge) / s.h : Infinity); }
    if (!single) set.sizes.forEach(function (s) { all = Math.min(all, fit(s)); });
    starts = [];
    sides = [];
    relaid = true;
    set.sizes.forEach(function (s, i) {
      var scale = single ? fit(s) : all, w = s.w * scale, h = s.h * scale;
      var long = (across ? w : h) + 2 * edge, room = single ? Math.max(main, long) : long, side = Math.max(cross, (across ? h : w) + 2 * edge);
      var style = set.items[i].style, zoom = set.zoom || 1;
      style.setProperty("--vw-scale", scale);
      style.setProperty("--vw-mx", ((across ? room : side) - s.w) / 2 / zoom + "px");
      style.setProperty("--vw-my", ((across ? side : room) - s.h) / 2 / zoom + "px");
      style.setProperty("--vw-snap", long > main + 1 ? "start" : "center");
      sides.push({ gap: (side - (across ? h : w)) / 2, size: across ? h : w });
      starts.push(at);
      at += room;
    });
    starts.push(at);
  }

  /* Some of [sizes] are not what they were taken for. The reader stays where they are. */
  function resized() {
    if (!set || !held || !starts.length) return;
    var way = across() ? "scrollLeft" : "scrollTop", n = current, off = run().from - starts[n - 1];
    place(on.single || on.show);
    set.wrap[way] = starts[n - 1] + off + front();
    if (asked) asked = { n: n, top: run().from };
    showStrip();
  }

  /* ---- Where the reader is ---- */

  function across() { return on.across || on.show; }

  /* The last page that starts at or above [at], by [top], which says where one starts */
  function lastBy(count, top, at) {
    var lo = 0, hi = count - 1, found = 0;
    while (lo <= hi) {
      var mid = (lo + hi) >> 1;
      if (top(mid) <= at) { found = mid; lo = mid + 1; } else hi = mid - 1;
    }
    return found;
  }

  /* What stands for page [i] in the reading view, where it has no box of its own */
  function mark(i) {
    var article = set.items[i].querySelector(":scope > article"), el = article && article.firstElementChild;
    while (el && !el.getClientRects().length) el = el.nextElementSibling || el.firstElementChild;
    return el || set.items[i];
  }

  function page() {
    return current = pageNow();
  }

  function pageNow() {
    if (!set || !set.items.length) return 1;
    var vv = window.visualViewport, box = held && starts.length ? inside() : null;
    if (box) {
      // The box has another size, and its pages still have the places of the one before
      if (box.w !== laidW || box.h !== laidH) return Math.min(current, set.items.length);
      var is = run();
      // Several small slides are on screen together, of which the one gone to is not always in the middle
      if (asked && Math.abs(asked.top - is.from) <= 1) return asked.n;
      if (!zoomed && is.from <= 1) return 1;
      if (!zoomed && is.from + is.room >= is.all - 1) return set.items.length;
      return lastBy(set.items.length, function (i) { return starts[i]; }, is.from + middle(is.room)) + 1;
    }
    var from = vv ? vv.pageTop : window.pageYOffset, tall = vv ? vv.height : window.innerHeight;
    if (asked && Math.abs(asked.top - from) <= 1) return asked.n;
    asked = null;
    if (from <= 1) return 1;
    if (from + tall >= document.documentElement.scrollHeight - 1) return set.items.length;
    return lastBy(set.items.length, function (i) {
      return (reading ? mark(i) : set.items[i]).getBoundingClientRect().top / (reading ? 1 : set.rects || 1) + window.pageYOffset;
    }, from + tall / 2) + 1;
  }

  /* How far into the box, which is [room] long, the middle of what is on screen is */
  function middle(room) {
    var vv = window.visualViewport, box = zoomed && inside();
    return !zoomed ? room / 2 : across() ? vv.offsetLeft + vv.width / 2 - box.left : vv.offsetTop + vv.height / 2 - box.top;
  }

  function go(n, smooth, shaped) {
    if (!set || !(n >= 1 && n <= set.items.length)) return;
    var shape = set.shape && !smooth && !shaped && set.shape(n);
    // Gone to at once, and again when its size is known, unless the reader has moved on
    if (shape) shape.then(function () { if (page() === n) go(n, false, true); });
    if (held) {
      var to = { behavior: smooth ? "smooth" : "auto", left: 0, top: 0 };
      to[across() ? "left" : "top"] = starts[n - 1] + front();
      set.wrap.scrollTo(to);
      var is = run();
      asked = { n: n, top: Math.min(starts[n - 1], Math.max(0, is.all - is.room + more.r * across() + more.b * !across())) };
      if (!smooth) current = n;
    } else {
      // The first page is at the very top, with the edge over it
      if (n === 1) window.scrollTo(window.pageXOffset, 0);
      else (reading ? mark(n - 1) : set.items[n - 1]).scrollIntoView({ block: "start" });
      asked = { n: n, top: window.visualViewport ? window.visualViewport.pageTop : window.pageYOffset };
    }
    soon();
  }

  /* Moves the box until [rect], a place on a page, is on the part of it that is on screen, which scrollIntoView() does not look at */
  function onto(rect) {
    if (!held || !zoomed) return;
    var vv = window.visualViewport, part = vv.width / root.clientWidth, side = vv.width / 12;
    var left = vv.offsetLeft + side, right = vv.offsetLeft + vv.width - side, top = vv.offsetTop + vwTopPx * part, foot = vv.offsetTop + vv.height - vwFootPx * part;
    // The beginning of what is too wide
    var x = rect.left < left || rect.width > right - left ? rect.left - left : Math.max(0, rect.right - right);
    var y = rect.top < top || rect.bottom > foot ? (rect.top + rect.bottom - top - foot) / 2 : 0;
    if (x || y) set.wrap.scrollBy(x, y);
  }

  /* The room before the first page */
  function front() { return across() ? more.l : more.t; }

  /* How far the document has been scrolled and how much of it is on screen: { from, room, all } */
  function run() {
    var vv = window.visualViewport, wrap = set && set.wrap, box = held && inside();
    if (held) return across() ? { from: wrap.scrollLeft - more.l, room: box.w, all: wrap.scrollWidth - more.l - more.r } : { from: wrap.scrollTop - more.t, room: box.h, all: wrap.scrollHeight - wrap.clientHeight + box.h - more.t - more.b };
    return { from: vv ? vv.pageTop : window.pageYOffset, room: vv ? vv.height : window.innerHeight, all: document.documentElement.scrollHeight };
  }

  /* Says the page, and "view <zoom, a hundred for the whole width> <how far down> <how much is on screen>", the last two in ten thousandths */
  function report() {
    frame = 0;
    if (!vwShown) return;
    var vv = window.visualViewport, at = run(), left = at.all - at.room;
    var zoom = window.vwSheetHost ? vwSheetHost.zoom() : vv && vv.width ? window.innerWidth / vv.width : 1;
    if (set && set.zoom100) zoom *= set.zoom100();
    var say = "view " + Math.round(zoom * 100) + " " + (left > 1 ? Math.round(Math.min(1, Math.max(0, at.from / left)) * 1e4) : 0) + " " + (at.all > 0 ? Math.round(Math.min(1, at.room / at.all) * 1e4) : 1e4);
    if (say !== viewSaid) vwTellApp(viewSaid = say);
    if (!set || !(set.own || held || reading)) { pageSaid = ""; return; }
    var n = page(), now = "page " + n + " " + set.items.length;
    if (now === pageSaid) return;
    vwTellApp(pageSaid = now);
    if (strip) markStrip(n);
  }

  function soon() {
    if (!frame) frame = requestAnimationFrame(report);
  }

  // A box's own scrolling does not come up to the window, but passes it on the way down
  addEventListener("scroll", soon, { passive: true, capture: true });
  addEventListener("resize", soon);
  if (window.visualViewport) {
    visualViewport.addEventListener("scroll", soon, { passive: true });
    visualViewport.addEventListener("resize", soon);
  }

  /* To [part], from nought to ten thousand, of the way through */
  function scrollTo(part) {
    var at = run(), to = Math.min(1, Math.max(0, part / 1e4)) * (at.all - at.room);
    if (held && (on.single || on.show)) { go(Math.round(part / 1e4 * (set.items.length - 1)) + 1); return; }
    if (held) set.wrap[across() ? "scrollLeft" : "scrollTop"] = to + front();
    else window.scrollTo(window.pageXOffset, to);
  }

  /* ---- Reading a Word document ---- */

  /* A length such as "120pt" in px, or nought for one that depends on something else */
  function px(length) {
    var m = /^([\d.]+)(px|pt|in|cm|mm)?$/.exec(length || "");
    return m ? m[1] * { px: 1, pt: 4 / 3, "in": 96, cm: 96 / 2.54, mm: 96 / 25.4 }[m[2] || "px"] : 0;
  }

  var readied = false, size = 14.67, drawings = [];

  /* Its words as large as is easy to read on the phone, one column of them, whatever the paper's width was */
  function readAs(yes) {
    reading = yes;
    root.classList.toggle("vw-reading", yes);
    if (!yes) return;
    if (!readied) {
      readied = true;
      if (set.items.length > LONG) root.classList.add("vw-long");
      var letters = {}, most = 0, looks = {}, paragraphs = set.wrap.querySelectorAll("section.docx > article p");
      [].forEach.call(paragraphs, function (p, i) {
        // Asked once for each look, since a long document has tens of thousands of paragraphs
        var look = p.className + "|" + p.style.textAlign;
        if (!(look in looks)) looks[look] = getComputedStyle(p).textAlign === "justify";
        if (looks[look]) p.classList.add("vw-ragged");
        if (i > 600) return;
        // The size most of the document is written in
        var font = parseFloat(getComputedStyle(p.querySelector("span") || p).fontSize), sum = letters[font] = (letters[font] || 0) + p.textContent.length;
        if (sum > most) { most = sum; size = font; }
      });
      [].forEach.call(set.wrap.querySelectorAll("section.docx > article .vw-draw"), function (el) {
        if (!el.parentNode.closest(".vw-draw")) drawings.push([el, px(el.style.width)]);
      });
      // Pictures in a box of their own, and drawings from before Word 2010
      [].forEach.call(set.wrap.querySelectorAll("section.docx > article :is(span > div, svg)"), function (el) {
        if (el.closest(".vw-draw") || el.parentNode.closest("svg, .vw-wide")) return;
        el.classList.add("vw-wide");
        drawings.push([el, px(el.style.width || el.getAttribute("width"))]);
      });
    }
    var zoom = READ_DP * perDp() / size * on.size / 100, room = (window.innerWidth / zoom - 2 * size) * 0.94;
    set.wrap.style.setProperty("--vw-read", zoom);
    drawings.forEach(function (one) { one[0].style.setProperty("--vw-shrink", one[1] > room ? room / one[1] : 1); });
  }

  /* ---- Small slides at the foot ---- */

  var bar = null, near = null;

  function showStrip() {
    var show = strip && held && !on.show && !!set.own, tall = show ? STRIP_DP * perDp() : 0;
    root.style.setProperty("--vw-strip", tall + "px");
    if (!show) { if (bar) bar.hidden = true; return; }
    if (!bar) makeStrip();
    bar.hidden = false;
    var pad = tall / 9, high = tall - 2 * pad;
    [].forEach.call(bar.children, function (button, i) {
      var s = set.sizes[i], scale = high / s.h;
      button.style.width = s.w * scale + "px";
      button.style.height = high + "px";
      button.style.setProperty("--vw-small", scale);
    });
    markStrip(page());
  }

  function makeStrip() {
    bar = document.createElement("div");
    bar.id = "vw-strip";
    document.body.appendChild(bar);
    near = new IntersectionObserver(function (seen) {
      seen.forEach(function (one) { if (set.small) set.small([].indexOf.call(bar.children, one.target), one.target, one.isIntersecting); else if (one.isIntersecting) fill(one.target); });
    }, { root: bar, rootMargin: "0px 100%" });
    [].forEach.call(set.items, function (item, i) {
      var button = document.createElement("button");
      button.type = "button";
      button.setAttribute("aria-label", String(i + 1));
      button.addEventListener("click", function () { go(i + 1); });
      bar.appendChild(button);
      near.observe(button);
    });
  }

  /* A copy of its slide in [button], once there is a slide to copy */
  function fill(button) {
    var item = set.items[[].indexOf.call(bar.children, button)];
    if (button.vwFull || !item || !item.classList.contains("vw-drawn")) return;
    button.vwFull = true;
    near.unobserve(button);
    var copy = item.cloneNode(true);
    copy.removeAttribute("id");
    copy.className = "slide vw-small";
    [].forEach.call(copy.querySelectorAll("a, button, video, audio"), function (el) {
      if (el.tagName === "A") el.removeAttribute("href"); else el.remove();
    });
    button.appendChild(copy);
  }

  function markStrip(n) {
    if (!bar || bar.hidden) return;
    [].forEach.call(bar.children, function (button, i) { button.classList.toggle("vw-on", i === n - 1); });
    var button = bar.children[n - 1];
    if (button) bar.scrollLeft = button.offsetLeft - (bar.clientWidth - button.offsetWidth) / 2;
  }

  /* Slide [i] has been drawn */
  function drawn(i) {
    set.items[i].classList.add("vw-drawn");
    if (!bar) return;
    // It is copied if its place is on screen, which is looked at again
    near.unobserve(bar.children[i]);
    near.observe(bar.children[i]);
  }

  /* ---- Taps ---- */

  /* A tap on nothing in particular is the app's, which may hide its bars or go to the next slide: "tap <how far across, in hundredths>" */
  var tapped = 0;
  document.addEventListener("click", function (e) {
    var hit = e.target.closest && e.target.closest("a[href], button, input, select, textarea, label, video, audio, [role=button], #vw-status, #vw-strip, #cellbar, #tabs");
    var chosen = window.getSelection && String(window.getSelection());
    if (tapped) { clearTimeout(tapped); tapped = 0; return; }
    if (hit || chosen || !vwShown) return;
    var vv = window.visualViewport, part = vv ? (e.clientX - vv.offsetLeft) / vv.width : e.clientX / window.innerWidth;
    var mark = window.vwMarks ? vwMarks.at(e.clientX, e.clientY) : null, follow = set && set.link ? set.link(e) : null;
    tapped = setTimeout(function () { tapped = 0; if (follow) follow(); else vwTellApp(mark !== null ? "mark " + mark : "tap " + Math.round(Math.min(1, Math.max(0, part)) * 100)); }, DOUBLE_MS);
  });

  /* ---- What the app says ---- */

  /*
   * "v" and a way to be set out, "k1" and "k0" for the small slides, "s<n>" to a place in ten
   * thousandths, "+" and "-" to the next page and the one before, "g<n>" to a page. Answers whether
   * it was one of those, and for this file.
   */
  function command(msg) {
    var verb = msg.charAt(0);
    // The page is asked for before the way it is known by has changed
    if (verb === "v") { var n = page(); on = wanted(msg.slice(1)); lay(n); }
    else if (verb === "k") { strip = msg.charAt(1) === "1"; lay(); }
    else if (verb === "s") scrollTo(Number(msg.slice(1)) || 0);
    else if (verb === "+" || verb === "-") go(page() + (verb === "+" ? 1 : -1), true);
    else if (verb === "g" && set && (set.own || held || reading)) go(Math.floor(Number(msg.slice(1))));
    else return false;
    return true;
  }

  return {
    start: start,
    command: command,
    drawn: drawn,
    go: go,
    page: page,
    soon: soon,
    resized: resized,
    onto: onto,
    perDp: perDp,
    /* Whether the pages are set out some way other than one below the other */
    other: function () { return held || reading; }
  };
})();
