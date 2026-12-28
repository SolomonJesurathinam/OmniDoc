"use strict";

/*
 * Text written in DrawingML, as SmartArt and PowerPoint hold it: a txBody of paragraphs, set into
 * the box it is given. Text in a Word text box is Word's own and is drawn by the .docx engine.
 */

/* A font by its name in the file, where +mn-lt and +mj-lt are the theme's own */
function vwTextFace(name, theme, otherwise) {
  if (!name) return otherwise;
  if (/^\+m[jn]-/.test(name)) return (name[2] === "j" ? theme.major : theme.minor) || otherwise;
  return name;
}

/* How many times its size a line of [face] is tall */
function vwTextLine(face) {
  var name = String(face).toLowerCase();
  return parseFloat(vwLineFactor(VW_SAME_FONTS[name] || face)) || 1.2;
}

/*
 * A font for CSS, and what to draw where it is not there: the one it is much the same as, and one
 * of its own kind, which the file gives in the upper half of [kind], its pitchFamily.
 */
function vwTextFamily(face, kind, other) {
  var same = VW_SAME_FONTS[face.toLowerCase()], mine = VW_WORD_FONTS[face.toLowerCase()], sort = parseInt(kind, 10) >> 4;
  var last = mine ? { sans: "sans-serif", serif: "serif", mono: "monospace" }[mine[1]] : sort === 1 ? "serif" : sort === 3 ? "monospace" : "sans-serif";
  return [face, same, other].filter(Boolean).map(function (f) { return "\"" + f.replace(/["\\]/g, "") + "\""; }).join(", ") + ", " + last;
}

/* What a number is written as in a numbered paragraph */
function vwAutoNumber(n, kind) {
  var text = String(n);
  if (/^alpha/.test(kind)) text = String.fromCharCode(97 + (n - 1) % 26).repeat(Math.ceil(n / 26));
  if (/^roman/.test(kind)) {
    text = "";
    [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]].forEach(function (r) {
      while (n >= r[0]) { text += r[1]; n -= r[0]; }
    });
  }
  if (/^circleNum/.test(kind)) return n < 21 ? String.fromCharCode(0x245f + n) : text;
  if (/Uc/.test(kind)) text = text.toUpperCase();
  return /ParenBoth$/.test(kind) ? "(" + text + ")" : /ParenR$/.test(kind) ? text + ")" : /Plain$/.test(kind) ? text : text + ".";
}

/*
 * Office sizes a diagram's words to its boxes in the document's own font, and a slide's where it is
 * asked to. A phone's stand-in for that font is a little wider here and there, and a word more on
 * the next line does not fit: such text is made as much smaller as it needs, down to four fifths.
 */
function vwFitWords(root) {
  [].forEach.call((root || document).querySelectorAll(".vw-fit"), function (holder) {
    holder.classList.remove("vw-fit");
    var room = holder.clientHeight * (root ? 1.03 : 1) + 1;
    for (var size = 0.97; size > 0.79 && holder.scrollHeight > room; size -= 0.03) holder.firstChild.style.zoom = size;
  });
}

/* Widens the tabs in [root], once it is on the page, to where the paragraph's stops are */
function vwSetTabs(root) {
  [].forEach.call(root.querySelectorAll(".vw-tab"), function (tab) {
    var para = tab.parentNode, stops = JSON.parse(para.getAttribute("data-vw-tabs")), PX = 0.75, more = 0, stop = null;
    var x = (tab.offsetLeft - para.offsetLeft) * PX;
    stops.at.forEach(function (s) { if (s[0] > x + 0.5 && (!stop || s[0] < stop[0])) stop = s; });
    /* Where a paragraph's later lines start is a stop for its first */
    if (stops.left > x + 0.5 && (!stop || stops.left < stop[0])) stop = [stops.left, "l"];
    if (!stop) stop = [(Math.floor((x + 0.5) / stops.each) + 1) * stops.each, "l"];
    if (stop[1] !== "l") {
      for (var next = tab.nextElementSibling; next && !next.classList.contains("vw-tab") && next.textContent !== "\n"; next = next.nextElementSibling) more += next.offsetWidth * PX;
      if (stop[1] === "ctr") more /= 2;
    }
    tab.style.width = vwR(Math.max(0, stop[0] - x - more)) + "pt";
  });
}

/* The shape letters are bent to, or null: one that is only a rectangle is drawn as other text is */
function vwTextWarp(set) {
  var warp = vwAt(set, "prstTxWarp"), kind = warp && warp.getAttribute("prst");
  return kind && kind !== "textNoShape" ? { el: warp, kind: kind } : null;
}

/*
 * The text of [body] in a box [w] by [h] points, or null where it has none. [style] is the shape's,
 * whose font and colour the text falls back on. how:
 *   theme
 *   line           how many times its size a line is tall whatever its font, as PowerPoint has it
 *   fit(set)       whether text too tall for its box is made smaller by vwFitWords; it is, unless said
 *   link(el)       where a hlinkClick leads, or null
 *   math(el, size) an equation, as an element
 *   picture(blip, image) loads a picture into an image, for a picture used as a bullet
 */
function vwDrawText(body, style, w, h, how) {
  var paras = vwAll(body, "p");
  if (!paras.some(function (p) { return p.getElementsByTagNameNS("*", "t").length; })) return null;
  var set = vwAt(body, "bodyPr"), list = vwAt(body, "lstStyle"), fit = vwAt(set, "normAutofit"), theme = how.theme;
  var scale = vwNum(fit, "fontScale", 1e5) / 1e5, less = vwNum(fit, "lnSpcReduction", 0) / 1e5;
  var ref = vwAt(style, "fontRef"), ink = (theme.map || VW_THEME_MAP).tx1, plain = {
    face: (ref && ref.getAttribute("idx") === "major" ? theme.major : theme.minor) || "Calibri",
    color: vwColor(ref, theme, null) || { rgb: vwHexRgb(theme.colors[ink] || theme.colors.dk1), alpha: 1 }
  };
  function tall(run) { return run.size * (how.line || vwTextLine(run.face)); }
  function inset(name, otherwise) { return vwNum(set, name, otherwise) / VW_EMU; }
  var l = inset("lIns", 91440), t = inset("tIns", 45720), r = inset("rIns", 91440), b = inset("bIns", 45720);
  function div(css, parent) {
    var el = document.createElement("div");
    el.style.cssText = css;
    if (parent) parent.appendChild(el);
    return el;
  }
  var anchor = (set && set.getAttribute("anchor")) || "t", vert = (set && set.getAttribute("vert")) || "horz";
  var unwrapped = set && set.getAttribute("wrap") === "none", columns = vwNum(set, "numCol", 1);
  /* A line that is over its room by less than can be seen is one PowerPoint keeps whole */
  var wide = vert === "horz" ? 0.04 : 0, high = 0.04 - wide;
  var holder = div("position:absolute;display:flex;flex-direction:column;left:" + vwR(l) + "pt;top:" + vwR(t) + "pt;width:" + vwR(Math.max(1, w - l - r) + wide) +
    "pt;height:" + vwR(Math.max(1, h - t - b) + high) + "pt;text-indent:0;text-align:left;letter-spacing:normal;line-height:0;font-size:0;white-space:pre-wrap;overflow-wrap:break-word;font-variant-ligatures:none");
  /* More text than fits runs over at both ends, or at the top where it stands on the foot */
  holder.style.justifyContent = anchor === "ctr" ? "center" : anchor === "b" ? "flex-end" : "flex-start";
  var middle = vwYes(set && set.getAttribute("anchorCtr"));
  if (vert === "horz" && (!how.fit || how.fit(set))) holder.className = "vw-fit";
  if (vert !== "horz") {
    holder.style.writingMode = /^(mongolianVert|wordArtVert)$/.test(vert) ? "vertical-lr" : "vertical-rl";
    /* Turned on their side, or stood one on another, or as each script has it */
    holder.style.textOrientation = /^wordArt/.test(vert) ? "upright" : /^vert/.test(vert) ? "sideways" : "mixed";
    if (vert === "vert270") holder.style.transform = "rotate(180deg)";
  }
  /* A turn of the text's own, about the middle of its box */
  var turn = vwNum(set, "rot", 0) / 60000;
  if (turn) holder.style.transform = "rotate(" + vwR(turn) + "deg)" + (holder.style.transform || "");
  var inner = div("flex:none;" + (unwrapped ? "white-space:pre;" : "max-width:100%;") + (columns > 1 ? "height:calc(100% + 2pt);column-fill:auto;column-count:" + columns + ";column-gap:" + vwR(vwNum(set, "spcCol", 0) / VW_EMU) + "pt;" : ""), holder);

  var counts = [], mirror = null, below = 0, ends = vwYes(set && set.getAttribute("spcFirstLastPara")), warp = vwTextWarp(set), art = [];
  paras.forEach(function (p, at) {
    var pPr = vwAt(p, "pPr"), level = vwNum(pPr, "lvl", 0), base = vwAt(list, "lvl" + (level + 1) + "pPr") || vwAt(list, "defPPr");
    var from = vwAt(base, "defRPr"), mine = vwAt(pPr, "defRPr");
    /* A setting of the paragraph's own, else its level's */
    function own(name) { return pPr && pPr.hasAttribute(name) ? pPr.getAttribute(name) : base && base.getAttribute(name); }
    function part(name) { return vwAt(pPr, name) || vwAt(base, name); }
    /* The same of settings that take the place of each other */
    function either(names) {
      function one(el) { return el && [].filter.call(el.children, function (c) { return names.test(c.localName); })[0]; }
      return one(pPr) || one(base) || null;
    }
    function look(rPr) {
      var all = [rPr, mine, from];
      function run(name) { for (var i = 0; i < 3; i++) if (all[i] && all[i].hasAttribute(name)) return all[i].getAttribute(name); return null; }
      function piece(name) { return vwAt(rPr, name) || vwAt(mine, name) || vwAt(from, name); }
      var latin = piece("latin"), fill = vwFillOf(rPr) || vwFillOf(mine) || vwFillOf(from), sym = piece("sym"), east = piece("ea");
      var name = latin && latin.getAttribute("typeface"), color = null, stops = null;
      if (fill && fill.localName === "gradFill") {
        stops = vwAll(vwAt(fill, "gsLst"), "gs").map(function (gs) { return { at: vwNum(gs, "pos", 0) / 1e5, color: vwColor(gs, theme, null) }; })
          .filter(function (s) { return s.color; }).sort(function (a, b) { return a.at - b.at; });
        if (stops.length) color = stops[0].color; else stops = null;
      } else if (fill && fill.localName === "pattFill") color = vwColor(vwAt(fill, "fgClr"), theme, null);
      else if (fill && fill.localName === "noFill") color = { rgb: [0, 0, 0], alpha: 0 };
      else color = vwColor(fill, theme, null);
      var ln = piece("ln"), edge = ln && vwFillOf(ln), edgeColor = edge && edge.localName !== "noFill" && (vwColor(edge, theme, null) || vwColor(vwAt(edge, "gsLst/gs"), theme, null));
      var link = vwAt(rPr, "hlinkClick"), href = link && (how.link ? how.link(link) : "#");
      return {
        size: (parseFloat(run("sz")) || 1800) / 100 * scale, bold: vwYes(run("b")), italic: vwYes(run("i")), under: run("u"), strike: run("strike"),
        cap: run("cap"), gap: (parseFloat(run("spc")) || 0) / 100, base: (parseFloat(run("baseline")) || 0) / 1e5, kern: parseFloat(run("kern")) / 100,
        /* A link may keep the colour its text has */
        link: href, plainLink: link && !!link.querySelector("*|hlinkClr[val=tx]"),
        face: vwTextFace(name, theme, plain.face), kind: latin && latin.getAttribute("pitchFamily"), sym: sym && sym.getAttribute("typeface"),
        east: east && !/^\+/.test(east.getAttribute("typeface") || "+") ? east.getAttribute("typeface") : null, color: color || plain.color,
        stops: stops, turn: vwNum(vwAt(fill, "lin"), "ang", 0) / 60000, edge: edgeColor || null, edgeWide: vwNum(ln, "w", 9525) / VW_EMU,
        effects: piece("effectLst"), mark: vwColor(piece("highlight"), theme, null)
      };
    }
    var runs = [];
    for (var c = p.firstElementChild; c; c = c.nextElementSibling) {
      if (c.localName === "br") runs.push({ text: "\n", look: look(vwAt(c, "rPr")) });
      else if (/^(r|fld)$/.test(c.localName) && vwAt(c, "t")) runs.push({ text: vwAt(c, "t").textContent, look: look(vwAt(c, "rPr")) });
      else if (c.localName === "m" && how.math) runs.push({ text: "", math: c.firstElementChild, look: look(c.querySelector("*|r > *|rPr[sz]")) });
    }
    var first = runs.length ? runs[0].look : look(vwAt(p, "endParaRPr")), most = first;
    runs.forEach(function (run) { if (run.look.size > most.size) most = run.look; });
    mirror = mirror || vwAt(first.effects, "reflection");
    if (warp) {
      var line2 = [];
      runs.forEach(function (run) {
        if (run.text === "\n") { if (line2.length) art.push(line2); line2 = []; return; }
        if (!run.text) return;
        var k = run.look;
        line2.align = { ctr: "center", r: "right" }[own("algn")] || "left";
        line2.push({ text: k.cap === "all" ? run.text.toUpperCase() : run.text, stops: k.stops && { stops: k.stops, turn: k.turn }, color: vwRgba(k.color), size: k.size, face: vwTextFamily(k.face, k.kind), bold: k.bold,
          italic: k.italic, gap: k.gap, stroke: k.edge && vwR(k.edgeWide) + "pt " + vwHex(k.edge) });
      });
      if (line2.length) art.push(line2);
    }
    /* Space given as a share is of the paragraph's line, in points as it says */
    function space(name, otherwise) {
      var el = part(name), pct = vwAt(el, "spcPct"), pts = vwAt(el, "spcPts");
      if (pts) return { pt: vwNum(pts, "val", 0) / 100 * scale };
      return { of: pct ? parseFloat(pct.getAttribute("val")) / (/%$/.test(pct.getAttribute("val")) ? 100 : 1e5) : otherwise };
    }
    var line = space("lnSpc", 1), before = space("spcBef", 0), after = space("spcAft", 0), full = tall(most);
    function lines(run) { return line.pt ? vwR(line.pt) + "pt" : vwR(tall(run) * Math.max(0.1, line.of - less)) + "pt"; }
    /* The space below one paragraph is added to the space above the next, where a browser takes the larger */
    var next = after.pt === undefined ? after.of * full : after.pt;
    /*
     * PowerPoint takes away from, or adds to, the top of a line, where a browser shares it between top and
     * foot. The first line has less added than the others.
     */
    var spread = how.line && line.pt === undefined ? Math.max(0.1, line.of - less) - 1 : 0;
    var left = (parseFloat(own("marL")) || 0) / VW_EMU, indent = (parseFloat(own("indent")) || 0) / VW_EMU, rtl = vwYes(own("rtl")), algn = own("algn") || "l";
    var el = div("margin-block:" + vwR(below - (at ? 0 : Math.max(0, spread) * most.size * 0.4) + (at || ends ? (before.pt === undefined ? before.of * full : before.pt) : 0)) + "pt " + vwR(ends && at === paras.length - 1 ? next : 0) + "pt;padding-inline-start:" + vwR(left) + "pt;text-indent:" + vwR(indent) + "pt;text-align:" +
      ({ ctr: "center", r: "right", just: "justify", justLow: "justify", dist: "justify", thaiDist: "justify" }[algn] || "left") + (algn === "dist" ? ";text-align-last:justify" : "") + (rtl ? ";direction:rtl" : ""), inner);
    below = next;
    if (spread) { el.style.position = "relative"; el.style.insetBlockStart = vwR(spread * full / 2) + "pt"; }
    if (vert !== "horz" && /^(l|r)$/.test(algn)) el.style.textAlign = algn === "r" ? "end" : "start";
    if (!at && !middle && unwrapped) inner.style.alignSelf = algn === "ctr" ? "center" : algn === "r" ? "flex-end" : "flex-start";

    function span(text, run) {
      var s = document.createElement(run.link ? "a" : "span"), st = s.style, lift = run.base, symbols = vwIsSymbolFont(run.sym || run.face);
      if (run.link && run.link !== "#") s.setAttribute("href", run.link);
      st.fontFamily = vwTextFamily(symbols && vwIsSymbolFont(run.face) ? plain.face : run.face, run.kind, run.east);
      st.fontSize = vwR(run.size * (lift ? 0.66 : 1)) + "pt";
      st.lineHeight = lines(run);
      st.fontWeight = run.bold ? "bold" : "normal";
      st.fontStyle = run.italic ? "italic" : "normal";
      if (!(run.kern <= run.size) || !run.kern) st.fontKerning = "none";
      st.color = run.link && !run.plainLink ? "#" + theme.colors[(theme.map || VW_THEME_MAP).hlink || "hlink"] : vwRgba(run.color);
      var under = (run.under && run.under !== "none") || run.link, through = run.strike && run.strike !== "noStrike";
      st.textDecoration = under || through ? (under ? "underline " : "") + (through ? "line-through" : "") + ({ dbl: " double", wavy: " wavy", dotted: " dotted", dash: " dashed" }[run.under] || (run.strike === "dblStrike" ? " double" : "")) : "none";
      if (run.cap === "all") st.textTransform = "uppercase"; else if (run.cap === "small") st.fontVariantCaps = "small-caps";
      if (run.gap) st.letterSpacing = vwR(run.gap) + "pt";
      if (lift) { st.verticalAlign = vwR(run.size * lift) + "pt"; st.lineHeight = "0"; }
      if (run.mark) st.backgroundColor = vwRgba(run.mark);
      if (run.edge) st.webkitTextStroke = vwR(run.edgeWide) + "pt " + vwRgba(run.edge);
      if (run.stops && !run.link) {
        st.background = "linear-gradient(" + vwR(run.turn + 90) + "deg, " + run.stops.map(function (g) { return vwRgba(g.color) + " " + vwR(g.at * 100) + "%"; }).join(", ") + ")";
        st.webkitBackgroundClip = "text";
        st.color = "transparent";
      }
      effects(st, run);
      s.textContent = symbols ? Array.from(text).map(function (ch) { return ch === " " ? ch : vwSymbolBullet(run.sym || run.face, ch); }).join("") : text;
      return s;
    }

    /* A shadow and a glow. One under letters that let light through would show in them, so theirs is a filter's */
    function effects(st, run) {
      var s = vwAt(run.effects, "outerShdw"), g = vwAt(run.effects, "glow"), out = [];
      var dark = s && vwColor(s, theme, null), light = g && vwColor(g, theme, null);
      if (dark && dark.alpha) {
        var a = vwNum(s, "dir", 0) / 60000 * Math.PI / 180, far = vwNum(s, "dist", 0) / VW_EMU;
        out.push(vwR(far * Math.cos(a)) + "pt " + vwR(far * Math.sin(a)) + "pt " + vwR(vwNum(s, "blurRad", 0) / VW_EMU / 2) + "pt " + vwRgba(dark));
      }
      if (light && light.alpha) out.push("0 0 " + vwR(vwNum(g, "rad", 0) / VW_EMU) + "pt " + vwRgba(light));
      if (!out.length) return;
      if (run.stops || run.color.alpha < 1) st.filter = out.map(function (o) { return "drop-shadow(" + o + ")"; }).join(" ");
      else st.textShadow = out.join(", ");
    }

    var bullet = either(/^bu(None|Char|AutoNum|Blip)$/), auto = bullet && bullet.localName === "buAutoNum";
    counts.length = level + 1;
    if (runs.length) {
      var way = auto ? bullet.getAttribute("type") + " " + bullet.getAttribute("startAt") : null, was = counts[level];
      counts[level] = auto ? { way: way, n: was && was.way === way ? was.n + 1 : vwNum(bullet, "startAt", 1) } : null;
    }
    if (bullet && bullet.localName !== "buNone" && runs.length) {
      var font = either(/^buFont(Tx)?$/), sized = either(/^buSz(Tx|Pct|Pts)$/), inked = either(/^buClr(Tx)?$/), named = font && font.getAttribute("typeface");
      var own2 = Object.assign({}, first, { under: null, strike: null, link: null, gap: 0, base: 0, cap: null, sym: null, mark: null });
      if (sized && sized.localName === "buSzPct") own2.size *= parseFloat(sized.getAttribute("val")) / (/%$/.test(sized.getAttribute("val")) ? 100 : 1e5) || 1;
      if (sized && sized.localName === "buSzPts") own2.size = vwNum(sized, "val", own2.size * 100) / 100;
      if (vwColor(inked, theme, null)) { own2.color = vwColor(inked, theme, null); own2.stops = null; }
      if (named) own2.face = vwTextFace(named, theme, own2.face);
      var mark;
      if (bullet.localName === "buBlip") {
        mark = document.createElement("span");
        mark.style.cssText = "line-height:0;font-size:" + vwR(own2.size) + "pt";
        var img = document.createElement("img");
        img.style.cssText = "height:0.75em;vertical-align:baseline";
        img.alt = "";
        mark.appendChild(img);
        if (how.picture && vwAt(bullet, "blip")) how.picture(vwAt(bullet, "blip"), img);
      } else {
        mark = span(auto ? vwAutoNumber(counts[level].n, bullet.getAttribute("type") || "") : bullet.getAttribute("char") || "", own2);
      }
      /* However large, it leaves its line as tall as the words make it */
      mark.style.lineHeight = "0";
      mark.style.display = "inline-block";
      mark.style.textIndent = "0";
      mark.style.textAlign = "start";
      if (indent < 0) mark.style.minInlineSize = vwR(-indent) + "pt";
      el.appendChild(mark);
    }
    runs.forEach(function (run) {
      if (run.math) { el.appendChild(how.math(run.math, run.look)); return; }
      run.text.split("\t").forEach(function (text, i) {
        if (i) {
          var tab = span("\t", run.look);
          tab.className = "vw-tab";
          tab.style.display = "inline-block";
          tab.style.textIndent = "0";
          tab.style.width = "36pt";
          el.appendChild(tab);
          if (!el.hasAttribute("data-vw-tabs")) el.setAttribute("data-vw-tabs", JSON.stringify({ left: left, each: Math.max(4, (parseFloat(own("defTabSz")) || 914400) / VW_EMU),
            at: vwAll(part("tabLst"), "tab").map(function (s) { return [vwNum(s, "pos", 0) / VW_EMU, s.getAttribute("algn") || "l"]; }) }));
        }
        if (text) el.appendChild(span(text, run.look));
      });
    });
    /* An empty paragraph is as tall as its text would be, and so is a line after a last break */
    if (!runs.length || runs[runs.length - 1].text === "\n") el.appendChild(span("\u200b", first));
  });
  if (warp && art.length && typeof vwWarpWords === "function") {
    var bent = document.createElement("div");
    bent.style.cssText = "position:absolute;left:0;top:0;width:" + vwR(w) + "pt;height:" + vwR(h) + "pt";
    if (vwWarpWords(art, bent, warp.kind, warp.el, null, { l: l, t: t, r: w - r, b: h - b })) return bent;
  }
  if (!unwrapped && !middle) inner.style.alignSelf = "stretch";
  if (middle) inner.style.alignSelf = "center";
  /* Letters mirrored below themselves */
  if (mirror) inner.style.webkitBoxReflect = vwMirror(mirror, -0.2 * parseFloat(inner.lastChild.lastChild.style.fontSize) || 0);
  return holder;
}

/* A reflection as CSS has it: [gap] points below, and fading out over as much of the height as it says */
function vwMirror(el, gap) {
  function share(name, otherwise) { return vwNum(el, name, otherwise) / 1e5; }
  return "below " + vwR(gap + vwNum(el, "dist", 0) / VW_EMU) + "pt linear-gradient(to top, rgba(0,0,0," + vwR(share("stA", 1e5)) + "), rgba(0,0,0," + vwR(share("endA", 0)) + ") " +
    vwR(share("endPos", 1e5) * 100) + "%, transparent " + vwR(share("endPos", 1e5) * 100) + "%)";
}
