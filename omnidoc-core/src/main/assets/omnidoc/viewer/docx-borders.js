"use strict";

/*
 * Borders docx-preview leaves out or sets otherwise than Word: the one round a page, and the box
 * round a paragraph, which Word draws outside the paragraph's indents and round a run of
 * paragraphs that share it.
 */

function vwPageBorders(sheets) {
  var last = null;
  [].forEach.call(sheets, function (sheet) {
    var article = sheet.querySelector(":scope > article"), props = article && article.vwProps;
    var first = props !== last, set = props && props.pageBorders;
    last = props;
    if (!set) return;
    var rules = set.vw || { from: "text", on: "allPages" };
    if ((rules.on === "firstPage" && !first) || (rules.on === "notFirstPage" && first)) return;
    vwPageBorder(sheet, props, set, rules);
  });
}

function vwPageBorder(sheet, props, set, rules) {
  var margins = props.pageMargins || {}, levels = 0, sides = {};
  function inked(name) {
    var part = sheet.querySelector(":scope > " + name);
    return part && (part.textContent.trim() || part.querySelector("img, svg, table"));
  }
  function edge(side) {
    var own = side === "top" ? "header" : side === "bottom" ? "footer" : null;
    return Math.abs(parseFloat(margins[own && inked(own) ? own : side])) || 0;
  }
  ["top", "right", "bottom", "left"].forEach(function (side) {
    var line = set[side], text = rules.from !== "page", start = text ? edge(side) : 0;
    if (!line || !line.type || /^(none|nil)$/.test(line.type)) { sides[side] = { at: [start], lines: [] }; return; }
    var lines = docx.word.vwBorderLines(line.type, parseFloat(line.size) || 0.5), gaps, total;
    if (side === "bottom" || side === "right") {
      gaps = lines.map(function (l) { return l[1]; });
      lines = lines.map(function (l, i) { return [l[0], i ? gaps[i - 1] : 0]; }).reverse();
    }
    total = lines.reduce(function (sum, l) { return sum + l[0] + l[1]; }, 0);
    var at = text ? Math.max(0, start - (parseFloat(line.offset) || 0) - total) : parseFloat(line.offset) || 0;
    sides[side] = {
      at: lines.map(function (l) { var here = at; at += l[0] + l[1]; return here; }),
      lines: lines.map(function (l) { return l[0]; }),
      css: docx.word.vwBorderDash(line.type) + " " + (/^[0-9a-f]{6}$/i.test(line.color || "") ? "#" + line.color : "black")
    };
    levels = Math.max(levels, lines.length);
  });
  /* A box for each line, from the outermost in */
  for (var k = 0; k < levels; k++) {
    var box = document.createElement("div"), css = "position:absolute;box-sizing:border-box;pointer-events:none;z-index:" + (rules.back ? -1 : 1);
    for (var side in sides) {
      var s = sides[side];
      css += ";" + side + ":" + (k < s.at.length ? s.at[k] : s.at[s.at.length - 1]) + "pt";
      if (k < s.lines.length) css += ";border-" + side + ":" + s.lines[k] + "pt " + s.css;
    }
    box.className = "vw-page-border";
    box.setAttribute("aria-hidden", "true");
    box.style.cssText = css;
    sheet.appendChild(box);
  }
}

/*
 * The space before a section's first paragraph and the space after the last one above it overlap, as
 * between any two paragraphs, though the two are apart here or on different pages.
 */
function vwSectionTops() {
  var articles = document.querySelectorAll(".docx-wrapper > section.docx > article"), plans = [];
  for (var i = 1; i < articles.length; i++) {
    var p = articles[i].firstElementChild, above = articles[i - 1].lastElementChild;
    if (articles[i].vwProps === articles[i - 1].vwProps || !p || !above || p.tagName !== "P" || above.tagName !== "P" || p.vwSectionTop) continue;
    p.vwSectionTop = true;
    var before = parseFloat(getComputedStyle(p).marginTop) || 0;
    if (!before) continue;
    /* No longer the last of its page for a moment, or it would say it has no space after */
    var end = above.parentNode.appendChild(document.createElement("i"));
    var after = parseFloat(getComputedStyle(above).marginBottom) || 0;
    end.remove();
    plans.push([p, Math.max(0, before - after)]);
  }
  plans.forEach(function (plan) { plan[0].style.marginTop = plan[1] + "px"; });
}

function vwParagraphBoxes() {
  if (!docx.word.vwBoxed) return;
  var plans = [];
  [].forEach.call(document.querySelectorAll(".docx-wrapper section.docx p:not(.vw-boxed)"), function (p) {
    var s = getComputedStyle(p), sides = ["Top", "Right", "Bottom", "Left"].map(function (side) {
      return s["border" + side + "Style"] === "none" ? "" : [s["border" + side + "Width"], s["border" + side + "Style"], s["border" + side + "Color"], s["padding" + side]].join(" ");
    });
    if (!sides.join("")) return;
    function n(v) { return parseFloat(v) || 0; }
    /* A line above or below starts where the paragraph's first line does, which can be left of the rest */
    var out = s.direction === "rtl" || p.vwMark ? 0 : Math.min(0, n(s.textIndent));
    plans.push({
      p: p, key: sides.concat(s.marginLeft, s.marginRight, s.textIndent).join("|"), out: out, pad: n(s.paddingLeft) - out,
      left: out + n(s.marginLeft) - n(s.paddingLeft) - n(s.borderLeftWidth), right: n(s.marginRight) - n(s.paddingRight) - n(s.borderRightWidth),
      top: n(s.marginTop), bottom: n(s.marginBottom)
    });
  });
  plans.forEach(function (plan, i) {
    var css = plan.p.style, next = plans[i + 1];
    plan.p.classList.add("vw-boxed");
    if (plan.out) {
      plan.p.vwOut = -plan.out;
      css.paddingLeft = plan.pad + "px";
    }
    /* Two that share their lines: the space between them is inside those, and no line is */
    if (next && next.key === plan.key && plan.p.nextElementSibling === next.p) {
      css.setProperty("border-bottom", "none", "important");
      css.setProperty("margin-bottom", "0", "important");
      css.paddingBottom = Math.max(plan.bottom, next.top) + "px";
      next.p.style.setProperty("border-top", "none", "important");
      next.p.style.setProperty("margin-top", "0", "important");
      next.p.style.paddingTop = "0";
    }
    css.marginLeft = plan.left + "px";
    css.marginRight = plan.right + "px";
  });
}

/*
 * A line with nothing but pictures in it is as tall as they are: Word leaves no room below for
 * letters that are not there. What a wider line spacing adds, a share of a line of text, goes below.
 */
function vwPictureLines() {
  /* A big first letter stands about four fifths down a line of a set height, where a browser sets it by its font */
  [].forEach.call(document.querySelectorAll(".docx-wrapper p.vw-drop"), function (p) {
    var high = parseFloat(p.style.height);
    if (!high || p.vwDropped || !p.lastElementChild) return;
    p.vwDropped = true;
    var mark = document.createElement("i");
    mark.style.cssText = "display:inline-block;width:0;height:0";
    p.lastElementChild.appendChild(mark);
    var at = (mark.getBoundingClientRect().bottom - p.getBoundingClientRect().top) * vwPointsPerPixel();
    mark.remove();
    p.style.top = (parseFloat(p.style.top) || 0) + 0.82 * high - at + "pt";
  });
  [].forEach.call(document.querySelectorAll(".docx-wrapper section.docx p .vw-draw:not(.vw-anchor), .docx-wrapper section.docx p img"), function (pic) {
    var p = pic.closest("p");
    if (!p || p.classList.contains("vw-pictured") || (pic.tagName === "IMG" && pic.closest(".vw-draw"))) return;
    var style = getComputedStyle(p), walker = vwOwnWalker(p, NodeFilter.SHOW_TEXT);
    for (var node = walker.nextNode(); node; node = walker.nextNode()) if (node.nodeValue) return;
    /* A line of a set height is as high as it says */
    if (style.getPropertyValue("--vw-lh").trim() && style.getPropertyValue("--vw-lh").trim() !== "initial") return;
    p.classList.add("vw-pictured");
  });
}
