"use strict";

/*
 * Newspaper columns as Word lays them out. A browser's own columns are all as wide as each other,
 * never go on to another page, and paint what floats in them in the wrong place. So a section set
 * in columns is given a box for each, the first takes all of its text, and what runs past its foot
 * is moved to the next and at last to a new page, by the same rules a page turns by
 * (docx-pages.js). Where the next section runs on below, the columns end level with each other.
 */

/* The columns of a section [room] points wide: the width of each and the gap after it */
function vwColumnSizes(props, room) {
  var set = props.columns, own = set.columns || [];
  function pt(v, otherwise) { v = parseFloat(v); return isFinite(v) ? v : otherwise; }
  if (!set.equalWidth && own.length > 1) {
    return own.map(function (c, i) { return { w: pt(c.width, room / own.length), gap: i < own.length - 1 ? pt(c.space, 0) : 0 }; });
  }
  var n = vwColumns(props), gap = pt(set.space, 36), out = [];
  for (var i = 0; i < n; i++) out.push({ w: Math.max(1, (room - gap * (n - 1)) / n), gap: i < n - 1 ? gap : 0 });
  return out;
}

/* Gives each section set in columns its boxes, with all it holds in the first */
function vwColumnFrames() {
  var articles = document.querySelectorAll(".docx-wrapper > section.docx > article");
  [].forEach.call(articles, function (article) {
    if (article.vwCols || vwColumns(article.vwProps) < 2) return;
    vwFrameColumns(article);
  });
}

function vwFrameColumns(article) {
  var props = article.vwProps, page = vwPaper(props), row = document.createElement("div");
  var kids = [].slice.call(article.childNodes), line = props.columns.separator;
  row.className = "vw-cols";
  article.style.columnCount = article.style.columnGap = article.style.columnRule = "";
  article.vwCols = vwColumnSizes(props, page.w - page.l - page.r).map(function (size, i, all) {
    var col = document.createElement("div"), before = i ? all[i - 1].gap : 0;
    col.className = "vw-col";
    col.style.width = size.w + "pt";
    /* The line between columns stands in the middle of the gap, on the column after it */
    if (line && i) {
      col.style.marginLeft = before / 2 - 0.5 + "pt";
      col.style.paddingLeft = before / 2 + "pt";
      col.style.borderLeft = "0.5pt solid transparent";
    } else {
      col.style.marginLeft = before + "pt";
    }
    row.appendChild(col);
    return col;
  });
  kids.forEach(function (kid) { article.vwCols[0].appendChild(kid); });
  article.appendChild(row);
}

/* Fills the columns of every page that has any, and makes the pages they run on to. Returns whether there were any. */
function vwFillColumns() {
  var any = false, wrap = document.querySelector(".docx-wrapper");
  if (!wrap) return false;
  [].slice.call(vwSheets()).forEach(function (sheet) {
    var articles = [].slice.call(sheet.querySelectorAll(":scope > article"));
    if (!articles.some(function (a) { return a.vwCols && !a.vwFilled; })) return;
    any = true;
    vwFlowSheet(sheet, articles);
  });
  if (any) [].forEach.call(document.querySelectorAll(".vw-cut"), function (p) { p.vwLines = vwLineBoxes(p).length; });
  return any;
}

/*
 * Letters are not quite in proportion once a page is zoomed to the screen, so the last line of a
 * paragraph cut at a column's foot, which is full, can come out a word too long. Its spaces give way.
 */
function vwKeepCuts() {
  var near = document.querySelectorAll(".docx-wrapper > section.docx:not(.vw-far) .vw-cut");
  [].forEach.call(near, vwKeepCut);
  var far = [].filter.call(document.querySelectorAll(".docx-wrapper > section.docx.vw-far"), function (sheet) { return sheet.querySelector(".vw-cut"); });
  if (!far.length) return;
  /* Pages not laid out yet, a little before they show */
  var watch = new IntersectionObserver(function (seen) {
    seen.forEach(function (one) {
      if (!one.isIntersecting) return;
      watch.unobserve(one.target);
      [].forEach.call(one.target.querySelectorAll(".vw-cut"), vwKeepCut);
    });
  }, { rootMargin: "100% 0px" });
  far.forEach(function (sheet) { watch.observe(sheet); });
}

function vwKeepCut(p) {
  p.style.wordSpacing = "";
  var style = getComputedStyle(p), own = (parseFloat(style.wordSpacing) || 0) / (parseFloat(style.fontSize) || 16);
  for (var i = 1; i < 6 && p.vwLines && vwLineBoxes(p).length > p.vwLines; i++) p.style.wordSpacing = own - 0.015 * i + "em";
}

/* The room a page has for its body, without the notes at its foot */
function vwSheetRoom(sheet) {
  var style = getComputedStyle(sheet);
  return (parseFloat(style.minHeight) || 0) - (parseFloat(style.paddingTop) || 0) - (parseFloat(style.paddingBottom) || 0) -
    vwOverMargin(sheet.querySelector(":scope > header")) - vwOverMargin(sheet.querySelector(":scope > footer"));
}

function vwFlowSheet(sheet, articles) {
  var pages = [sheet], room = vwSheetRoom(sheet), notes = sheet.querySelector(":scope > ol[data-vw-notes]"), kept = 0;
  var set = notes && vwColumnNotes(sheet, notes, articles), placed = 0, onPage = 0;
  if (!(room > 0)) return;
  if (notes && !set) {
    /* The notes go with their references once those are placed; till then each page keeps room for a few, or an even share of many */
    var all = articles.reduce(function (sum, a) { return sum + a.getBoundingClientRect().height / (a.vwCols ? a.vwCols.length : 1); }, 0);
    kept = vwOverMargin(notes);
    if (kept > room * 0.15) kept = Math.min(room / 2, Math.max(room * 0.15, kept / Math.max(1, Math.ceil(all / room))));
  }
  for (var a = 0; a < articles.length; a++) {
    for (var guard = 0; guard < 2000; guard++) {
      var article = articles[a], first = sheet.querySelector(":scope > article");
      var used = article.getBoundingClientRect().top - first.getBoundingClientRect().top, left = room - kept - used;
      var held = vwHoldBack(article, left);
      if (set) left = vwRoomAbove(article, left, set, placed, onPage);
      var rest = article.vwCols ? vwFillArticle(article, left, used > VW_SLACK, held.length ? null : articles[a + 1])
        : vwCutBox(article, left, used > VW_SLACK);
      if (held.length) rest = (rest || []).concat(held);
      article.vwFilled = true;
      if (set) {
        var here = article.querySelectorAll("[data-vw-note]").length;
        (rest || []).forEach(function (node) { if (node.querySelectorAll && article.contains(node)) here -= node.querySelectorAll("[data-vw-note]").length; });
        placed += here;
        onPage += here;
      }
      if (!rest) break;
      var index = [].indexOf.call(vwSheets(), sheet), next = vwPages.newSheet(sheet, article.vwProps, index + 1);
      var on = article.cloneNode(false);
      on.vwProps = article.vwProps;
      on.vwHeld = rest;
      if (article.vwCols) vwFrameColumns(on);
      var foot = next.querySelector(":scope > footer");
      next.insertBefore(on, foot);
      if (!article.textContent && !article.querySelector("img, svg, table, p") && article !== first) sheet.removeChild(article);
      articles[a] = on;
      for (var b = a + 1; b < articles.length; b++) next.insertBefore(articles[b], foot);
      sheet = next;
      onPage = 0;
      pages.push(sheet);
      room = vwSheetRoom(sheet);
      if (!(room > 0)) return;
    }
  }
  if (notes && pages.length > 1) vwMoveNotes(notes, pages);
  if (set) {
    pages.forEach(function (page) {
      var list = page.querySelector(":scope > ol[data-vw-notes]"), one = page.querySelector(":scope > article .vw-cols");
      if (!list || !one) return;
      list.style.columnCount = set.n;
      list.style.columnGap = set.gap + "pt";
    });
  }
}

/*
 * The notes of a page in columns are set in as many, which end level with each other: how many lines
 * each note takes at a column's width. Null where they are not to be paired with their references.
 */
function vwColumnNotes(sheet, notes, articles) {
  var cols = articles.filter(function (a) { return a.vwCols; })[0], items = notes.children;
  if (!cols || sheet.querySelectorAll(":scope > article [data-vw-note]").length !== items.length) return null;
  var sizes = vwColumnSizes(cols.vwProps, vwPaper(cols.vwProps).w - vwPaper(cols.vwProps).l - vwPaper(cols.vwProps).r);
  if (sizes.some(function (s) { return Math.abs(s.w - sizes[0].w) > 1; })) return null;
  notes.style.width = sizes[0].w + "pt";
  var line = vwNoteLine(items[0]), frame = items[0].getBoundingClientRect().top - notes.getBoundingClientRect().top;
  var heights = [].map.call(items, function (item) { return item.getBoundingClientRect().height; });
  notes.style.width = "";
  return line > 0 ? { n: sizes.length, gap: sizes[0].gap, line: line, frame: frame, heights: heights } : null;
}

/*
 * The room an article has above the notes its references bring to the page: as many notes as fit
 * with the lines that refer to them, and the text ends before the next one (article.vwStop).
 */
function vwRoomAbove(article, left, foot, placed, onPage) {
  var box = article.vwCols ? article.vwCols[0] : article, n = article.vwCols ? article.vwCols.length : 1;
  var top = box.getBoundingClientRect().top, refs = box.querySelectorAll("[data-vw-note]"), high;
  article.vwStop = null;
  article.vwNoted = onPage > 0;
  function room(to) {
    var rows = vwNoteRows(foot.heights.slice(placed - onPage, to).map(function (h) { return Math.round(h / foot.line); }), foot.n);
    return rows ? left - foot.frame - rows * foot.line : left;
  }
  high = room(placed);
  for (var r = 0; r < refs.length; r++) {
    var next = room(placed + r + 1);
    if (refs[r].getBoundingClientRect().bottom - top > next * n) { article.vwStop = refs[r]; break; }
    high = next;
    article.vwNoted = true;
  }
  return Math.max(high, left / 4);
}

/*
 * Lets no more into an article than a page of it could hold, and returns the blocks left out, for
 * the pages after. A page is laid out as often as it is cut, so with all that is left of a long
 * document on it, a hundred pages were laid out a hundred times over.
 */
function vwHoldBack(article, room) {
  var box = article.vwCols ? article.vwCols[0] : article, most = room * (article.vwCols ? article.vwCols.length : 1) * 1.1 + 200;
  var held = article.vwHeld;
  article.vwHeld = null;
  if (held) {
    /* How far apart they sit was read with the first page, so nothing is laid out for it here */
    for (var i = 0, from; i < held.length; i++) {
      var y = held[i].vwY;
      if (y !== undefined && from === undefined) from = y;
      if (y - from > most) break;
      box.appendChild(held[i]);
    }
    return held.slice(i);
  }
  /* The first page has it all, and all is read at once */
  var kids = box.children, start = box.getBoundingClientRect().top;
  if (kids.length < 60) return [];
  for (var k = 0; k < kids.length; k++) kids[k].vwY = kids[k].getBoundingClientRect().top - start;
  for (var lo = 0; lo < kids.length && kids[lo].vwY <= most;) lo++;
  if (lo >= kids.length) return [];
  held = vwFrom(kids[lo]);
  held.forEach(function (node) { node.remove(); });
  return held;
}

/* Each note to the page its reference is on */
function vwMoveNotes(notes, pages) {
  var items = [].slice.call(notes.children), n = 0;
  pages.forEach(function (page, i) {
    var refs = page.querySelectorAll(":scope > article [data-vw-note]").length, mine = items.slice(n, i === pages.length - 1 ? undefined : n + refs);
    n += refs;
    if (!i) return;
    if (!mine.length) return;
    var list = notes.cloneNode(false);
    mine.forEach(function (item) { list.appendChild(item); });
    page.insertBefore(list, page.querySelector(":scope > footer"));
  });
  if (!notes.children.length) notes.remove();
}

/*
 * Fills a section's columns to [room], and returns what is left over for another page, or null.
 * [mid]: something is above it on the page. [next] is the section below it.
 */
function vwFillArticle(article, room, mid, next) {
  var cols = article.vwCols, high = room, rest = null;
  if (next && !cols[0].querySelector("[data-vw-colbreak]")) high = vwLevel(article, room);
  for (var i = 0; i < cols.length; i++) {
    /* What levelling left over goes on the last column, as far as the page has room */
    var tall = i === cols.length - 1 ? room : high, stop = article.vwStop;
    if (stop && cols[i].contains(stop)) tall = Math.min(tall, vwAboveLine(stop) - cols[i].getBoundingClientRect().top);
    rest = vwCutBox(cols[i], tall, mid && !i, article.vwNoted);
    if (!rest) break;
    if (i < cols.length - 1) rest.forEach(function (node) { cols[i + 1].appendChild(node); });
  }
  cols.forEach(function (col, k) {
    if (k && col.style.borderLeftStyle && col.firstChild) col.style.borderLeftColor = "currentcolor";
  });
  return rest;
}

/* How many rows notes of so many [lines] take in [n] level columns, none leaving a line of it alone in one */
function vwNoteRows(lines, n) {
  var all = lines.reduce(function (a, b) { return a + b; }, 0);
  function fits(rows) {
    var column = 0, used = 0;
    for (var i = 0; i < lines.length; i++) {
      for (var left = lines[i]; left > 0;) {
        var some = Math.min(left, rows - used);
        if (some < left && left - some < 2) some = left - 2;
        if (some < left && some < 2) some = 0;
        left -= some;
        used += some;
        if (left && (++column >= n || (used = 0))) return false;
      }
    }
    return true;
  }
  var rows = Math.ceil(all / n);
  while (rows < all && !fits(rows)) rows++;
  return rows;
}

/* Where the line [ref] is on begins, as far as its paragraph's lines are read */
function vwAboveLine(ref) {
  var p = ref.closest("p"), at = ref.getBoundingClientRect(), lines = p && p.hasAttribute("data-vw-p") ? vwLineBoxes(p) : [];
  for (var i = 0; i < lines.length; i++) if (lines[i].bottom > (at.top + at.bottom) / 2) return lines[i].top;
  return at.top;
}

/* The least height at which columns hold all their text, or [room] where it takes more pages than this */
function vwLevel(article, room) {
  var cols = article.vwCols, sizes = cols.map(function (c) { return parseFloat(c.style.width); });
  var tall = cols[0].getBoundingClientRect().height, sum = sizes.reduce(function (a, b) { return a + b; }, 0);
  if (sizes.some(function (w) { return Math.abs(w - sizes[0]) > 1; })) return Math.min(room, tall * sizes[0] / sum * 1.04);
  function fits(high) {
    var top = cols[0].getBoundingClientRect().top;
    for (var i = 0; i < cols.length; i++) {
      var turn = vwFirstTurn(cols[0].children, { top: top, room: high, notes: null });
      if (!turn) return true;
      if (turn.y <= top + VW_SLACK) return false;
      top = turn.y;
    }
    return false;
  }
  if (!fits(room)) return room;
  var low = tall / cols.length * 0.7, high = room;
  for (var n = 0; n < 12 && high - low > 1; n++) {
    var mid = (low + high) / 2;
    if (fits(mid)) high = mid; else low = mid;
  }
  return high;
}

/* Where the first of [blocks] to run past the foot of [page] turns, or null where all fit */
function vwFirstTurn(blocks, page) {
  for (var b = 0; b < blocks.length; b++) {
    var box = blocks[b].getBoundingClientRect();
    if (box.bottom <= page.top || vwFitsLine(page, blocks[b], box.bottom)) continue;
    var turn = blocks[b].tagName === "TABLE" ? vwTableTurn(blocks, b, page, {})
      : blocks[b].hasAttribute("data-vw-p") ? vwParagraphTurn(blocks, b, page, {}) : null;
    if (turn && turn.y > page.top + VW_SLACK) return turn;
  }
  return null;
}

/*
 * Cuts what a box holds past [room] off it, or past a column break if that comes first, and
 * returns it, or null. Partway down a page, [mid], a box with no room for its first line gives all.
 */
function vwCutBox(box, room, mid, noted) {
  var blocks = box.children, page = { top: box.getBoundingClientRect().top, room: room, notes: null, noHang: noted };
  if (!blocks.length) return null;
  if (mid) {
    var lines = blocks[0].tagName === "P" ? vwLineBoxes(blocks[0]) : [], row = blocks[0].tagName === "TABLE" && vwRows(blocks[0])[0];
    var end = lines.length ? lines[0].bottom : (row || blocks[0]).getBoundingClientRect().bottom;
    if (!vwFitsLine(page, blocks[0], end)) return [].slice.call(box.childNodes);
  }
  var turn = vwFirstTurn(blocks, page), mark = box.querySelector("[data-vw-colbreak]");
  if (mark && (!turn || mark.getBoundingClientRect().top < turn.y - VW_SLACK)) {
    var holder = mark.closest("p"), inked = vwInkBefore(holder, mark);
    if (holder && holder.parentNode === box) {
      var part = vwSplitParagraph(holder, mark, inked);
      mark.remove();
      return vwFrom(part);
    }
  }
  if (!turn) return null;
  return vwFrom(vwCutAt(turn));
}

/* Cuts a paragraph or a table in two where a page or a column turns, and returns what goes on the next */
function vwCutAt(turn) {
  if (turn.piece) {
    var node = turn.piece.node, tail = turn.at.o > (node.vwO || 0) ? vwCutText(node, turn.at.o - (node.vwO || 0)) : node;
    return vwSplitParagraph(turn.p, tail, true, turn.justified);
  }
  if (turn.row) {
    var table = turn.row.closest("table"), more = table.cloneNode(false), body = turn.row.parentNode;
    var groups = table.querySelectorAll(":scope > colgroup");
    vwCutMerges(turn);
    for (var g = 0; g < groups.length; g++) more.appendChild(groups[g].cloneNode(true));
    var to = body === table ? more : more.appendChild(body.cloneNode(false));
    for (var h = 0; h < turn.heads; h++) to.appendChild(turn.rows[h].cloneNode(true));
    for (var r = turn.row; r;) { var after = r.nextElementSibling; to.appendChild(r); r = after; }
    table.after(more);
    return more;
  }
  if (turn.el.tagName === "P") turn.el.classList.add("vw-top");
  return turn.el;
}

/*
 * A cell merged down past the row a table is cut at ends there, and goes on, empty, in the rows
 * below. docx-preview keeps the cells it covers, out of sight, and the first of those takes over.
 */
function vwCutMerges(turn) {
  function columnOf(cell) {
    var at = 0;
    for (var c = cell.previousElementSibling; c; c = c.previousElementSibling) at += c.colSpan || 1;
    return at;
  }
  /* Rows cut off this table before are no longer in it, so what counts is its rows as they were */
  for (var r = turn.nth - 1, left = turn.row.cells.length; r >= 0 && left > 0; r--) {
    var cells = turn.rows[r].cells;
    for (var i = 0; i < cells.length; i++) {
      var over = r + cells[i].rowSpan - turn.nth;
      if (!(cells[i].rowSpan > 1 && over > 0)) continue;
      var column = columnOf(cells[i]);
      [].forEach.call(turn.row.cells, function (cell) {
        if (cell.style.display !== "none" || columnOf(cell) !== column) return;
        cell.style.display = "";
        cell.rowSpan = over;
      });
      cells[i].rowSpan -= over;
    }
    /* Once every cell of the row below is its own, no merge reaches it */
    if (![].some.call(turn.row.cells, function (cell) { return cell.style.display === "none"; })) break;
  }
}

/*
 * The pages of a file too long to draw twice, cut from its long sheets. Every sheet is read before
 * any is cut, so the document is laid out once, and each is cut from its foot up, so a page's
 * blocks move once and the places read above it still hold.
 */
function vwCutSheets(sheets, only) {
  var turns = [], plans = sheets.map(function (sheet, i) {
    var cuts = [], before = turns.length;
    if (!only || only(sheet)) vwSheetTurns(sheet, turns, i, cuts);
    cuts.forEach(function (turn) {
      if (turn.p) turn.justified = getComputedStyle(turn.p).textAlign === "justify";
    });
    return { sheet: sheet, cuts: cuts, before: before, props: vwPages.props[i], first: !i || vwPages.props[i] !== vwPages.props[i - 1] };
  });
  for (var i = plans.length - 1; i >= 0; i--) {
    var plan = plans[i], sheet = plan.sheet, pages = [sheet], notes = sheet.querySelector(":scope > ol[data-vw-notes]");
    for (var c = plan.cuts.length - 1; c >= 0; c--) {
      var turn = plan.cuts[c], start = vwCutAt(turn), article = start.parentNode;
      if (turn.p) turn.p.vwLines = turn.lines;
      var next = vwPages.newSheet(sheet, article.vwProps || plan.props, i + 1, i + plan.before + c + 1);
      var foot = next.querySelector(":scope > footer"), on = article.cloneNode(false), after = article.nextElementSibling;
      on.vwProps = article.vwProps;
      vwFrom(start).forEach(function (node) { on.appendChild(node); });
      next.insertBefore(on, foot);
      while (after && after.tagName === "ARTICLE") {
        var then = after.nextElementSibling;
        next.insertBefore(after, foot);
        after = then;
      }
      if (!article.firstChild) article.remove();
      pages.splice(1, 0, next);
    }
    if (notes && pages.length > 1) vwMoveNotes(notes, pages);
    if (plan.before % 2) vwPages.dressSheet(sheet, plan.props, i + plan.before, plan.first);
  }
}

/* An element and all that follow it in its box */
function vwFrom(el) {
  var out = [];
  for (; el; el = el.nextSibling) out.push(el);
  return out;
}

function vwInkBefore(p, mark) {
  var range = vwSpareRange(1);
  range.setStart(p, 0);
  range.setEndBefore(mark);
  return !!range.toString().trim();
}

/* Cuts a paragraph in two before [node], and returns the second half; [on]: it goes on from text in the first */
function vwSplitParagraph(p, node, on, justified) {
  var range = vwSpareRange(2), rest = p.cloneNode(false);
  range.setStartBefore(node);
  range.setEnd(p, p.childNodes.length);
  rest.appendChild(range.extractContents());
  rest.removeAttribute("id");
  if (on) {
    p.classList.add("vw-cut");
    rest.classList.remove("vw-cut");
    rest.classList.add("vw-cont");
    if (justified === undefined ? getComputedStyle(p).textAlign === "justify" : justified) p.style.textAlignLast = "justify";
  }
  p.after(rest);
  return rest;
}
