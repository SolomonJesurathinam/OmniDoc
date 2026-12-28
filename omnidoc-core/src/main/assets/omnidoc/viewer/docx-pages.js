"use strict";

/*
 * Word's own pages, issue #47, and measured ones, issue #55.
 *
 * docx-preview starts a page only at a page or section break, so a document written as one
 * flow of text came out as a single sheet. Word records where each page began when it last
 * laid the file out, as w:lastRenderedPageBreak, and where a file carries that record its
 * pages are split there and numbered here. WPS, LibreOffice and Google Docs write no such
 * record, so for their files the pages are cut from the drawing itself, wherever each page's
 * paper runs out (vwMeasurePages).
 */
var vwPages = {
  /* Whether this document's pages are Word's */
  split: false,
  /* Whether the document records no page at all, so its pages are measured */
  measure: null,
  /* Whether Word's record turned out to cover only some of the pages, and is left out; see vwPatchyRecord */
  distrust: false,
  /* Whether the drawing on screen is the last, which the page counter and night mode wait for:
     a second drawing replaces the first's pages and everything marked on them */
  settled: false,
  /* Word's own count of its pages when it last saved the file, from docProps/app.xml */
  wordPages: 0,
  /* The places a second drawing starts a page Word left no record of; see vwFindMissingPages */
  turnAt: null,
  /* The section properties each page was made with, in order */
  props: [],
  /* Fields being read, innermost last; see trackField */
  fields: [],
  nextField: 0,
  /* The document's styles, the class each is drawn with, and whether a header or footer is being
     drawn; see vwStyleClass */
  styles: null,
  classOf: null,
  margin: false,
  /* This drawing's tabs and its default tab stop, held for vwLineUpTabs */
  tabs: null,
  /* This drawing's footnotes, numbered as their references are drawn; see vwNoteBook */
  notes: vwNoteBook(),
  /* The room for the body on a page measured from a sheet; see vwSplitAsWordDid */
  pageRoom: null
};

/* The notes drawn so far: how many are numbered, each one's number by its id, and the ids
   already listed under a page */
function vwNoteBook() {
  return { count: 0, of: Object.create(null), listed: Object.create(null) };
}

function vwIsPageMark(node) {
  return node.type === "break" && node.break === "lastRenderedPageBreak";
}

function vwHasPageMark(node) {
  var kids = node.children || [];
  for (var i = 0; i < kids.length; i++) {
    if (vwIsPageMark(kids[i]) || vwHasPageMark(kids[i])) return true;
  }
  return false;
}

/* Takes Word's record out of the document, where it is not to be gone by */
function vwDropPageMarks(node) {
  if (!node.children) return;
  if (node.children.some(vwIsPageMark)) node.children = node.children.filter(function (c) { return !vwIsPageMark(c); });
  node.children.forEach(vwDropPageMarks);
}

/* Whether anything would show: a paragraph that only holds a bookmark or a break is empty. */
var VW_BLANK = { "break": 1, bookmarkStart: 1, bookmarkEnd: 1 };
var VW_HOLDERS = { run: 1, hyperlink: 1, smartTag: 1, inserted: 1, paragraph: 1 };

function vwHasInk(node) {
  var kids = node.children || [];
  for (var i = 0; i < kids.length; i++) {
    var c = kids[i];
    if (VW_BLANK[c.type]) continue;
    if (VW_HOLDERS[c.type] ? vwHasInk(c) : true) return true;
  }
  return false;
}

function vwColumns(props) {
  var set = props && props.columns;
  if (!set) return 1;
  return (!set.equalWidth && set.columns && set.columns.length > 1 ? set.columns.length : set.numberOfColumns) || 1;
}

/*
 * Word records where each column began as well as each page, and the two look the same. So a
 * section set in columns loses every record, [all], and a section running on from one loses
 * the record at its top, which marks where those columns ended.
 */
function vwColumnMarksOut(elements, all) {
  var inked = false;
  function out(node) {
    if (!node.children) return node;
    var kept = [], changed = false;
    node.children.forEach(function (c) {
      if (vwIsPageMark(c) && (all || !inked)) { changed = true; return; }
      if (!c.children && !VW_BLANK[c.type]) inked = true;
      var d = out(c);
      if (d !== c) changed = true;
      kept.push(d);
    });
    return changed ? Object.assign({}, node, { children: kept }) : node;
  }
  return elements.map(out);
}

/*
 * A section with no header or footer of a kind of its own shows the one before it, as Word
 * does. docx-preview drew none there, which on a document of several sections left the page
 * numbers off every page after the first section.
 */
function vwInheritRefs(prev, props, key) {
  var own = props[key] || [];
  var inherited = (prev && prev[key] || []).filter(function (ref) {
    return !own.some(function (mine) { return mine.type === ref.type; });
  });
  if (inherited.length) props[key] = own.concat(inherited);
}

/*
 * Installed from the h hook in docx.js, before the first page is made. Replaces how
 * docx-preview groups the body into pages, with Word's records where the file has them.
 */
function vwSplitAsWordDid(renderer) {
  var createPageElement = renderer.createPageElement;
  var renderHeaderFooter = renderer.renderHeaderFooter;
  var renderRun = renderer.renderRun;
  var renderParagraph = renderer.renderParagraph;
  var renderTableRow = renderer.renderTableRow;
  var renderText = renderer.renderText;

  renderer.splitBySection = function (elements, bodyProps) {
    /* A second drawing counts its pages, fields and footnotes afresh */
    vwPages.props = [];
    vwPages.fields = [];
    vwPages.notes = vwNoteBook();
    vwPages.styles = this.document.stylesPart && this.document.stylesPart.styles;
    vwPages.classOf = function (id) { return renderer.processStyleName(id); };
    var app = this.document.extendedPropsPart;
    vwPages.wordPages = (app && app.props && app.props.pages) || 0;
    if (vwPages.distrust) elements.forEach(vwDropPageMarks);
    vwPages.split = elements.some(vwHasPageMark);
    if (vwPages.measure === null) vwPages.measure = !vwPages.split;
    return splitPieces(this, elements, bodyProps);
  };

  renderer.groupByPageBreaks = function (pieces) {
    var pages = [], page = [];
    pieces.forEach(function (piece) {
      page.push(piece);
      if (piece.pageBreak) { pages.push(page); page = []; }
    });
    if (page.length) pages.push(page);
    return pages;
  };

  /*
   * Another page after the sheet [after], the [index]th of the document, with its header and
   * footer and no body yet. [shown] is its place once all are made, where that is another: odd
   * and even pages can have their own.
   */
  vwPages.newSheet = function (after, props, index, shown) {
    vwPages.props.splice(index, 0, props);
    if (shown !== undefined) index = shown;
    renderer.currentTabs = [];
    var page = createPageElement.call(renderer, renderer.className, props, vwPages.sheetStyle);
    after.after(page);
    renderer.renderHeaderFooter(props.headerRefs, props, index, false, page);
    renderer.renderHeaderFooter(props.footerRefs, props, index, false, page);
    var held = vwPages.tabs || (vwPages.tabs = { tabs: [], size: renderer.defaultTabSize });
    held.tabs = held.tabs.concat(renderer.currentTabs);
    return page;
  };

  /* Draws a page's header and footer again, for its place [index] in the document */
  vwPages.dressSheet = function (sheet, props, index, first) {
    var settings = renderer.document.settingsPart && renderer.document.settingsPart.settings;
    if (!settings || !settings.evenAndOddHeaders) return;
    [].forEach.call(sheet.querySelectorAll(":scope > header, :scope > footer"), function (el) { el.remove(); });
    renderer.currentTabs = [];
    renderer.renderHeaderFooter(props.headerRefs, props, index, first, sheet);
    var header = sheet.querySelector(":scope > header");
    if (header) sheet.insertBefore(header, sheet.firstChild);
    renderer.renderHeaderFooter(props.footerRefs, props, index, first, sheet);
    var held = vwPages.tabs || (vwPages.tabs = { tabs: [], size: renderer.defaultTabSize });
    held.tabs = held.tabs.concat(renderer.currentTabs);
  };

  /* A column break has nothing to show, but vwCutBox looks for where it is */
  var renderBreak = renderer.renderBreak;
  renderer.renderBreak = function (node) {
    if (node.break !== "column") return renderBreak.call(this, node);
    var mark = document.createElement("span");
    mark.setAttribute("data-vw-colbreak", "");
    return mark;
  };

  renderer.createPageElement = function (className, props, docStyle) {
    vwPages.sheetStyle = docStyle;
    vwPages.props.push(props);
    return createPageElement.call(this, className, props, docStyle);
  };

  /* A header or footer is read on its own, so a field left open in one cannot reach another */
  renderer.renderHeaderFooter = function () {
    var outer = vwPages.fields;
    vwPages.fields = [];
    vwPages.margin = true;
    try {
      return renderHeaderFooter.apply(this, arguments);
    } finally {
      vwPages.margin = false;
      vwPages.fields = outer;
    }
  };

  renderer.renderRun = function (run) {
    var bare = run.fieldRun && trackField(run);
    /* A page number no value was saved for, as writers other than Word leave it, still has its place */
    var span = renderRun.call(this, bare ? Object.assign({}, run, { fieldRun: false, children: [{ type: "text", text: "0" }] }) : run);
    if (span && bare) span.setAttribute("data-vw-field", bare.id + " " + bare.kind + " " + bare.format);
    if (bare) return span;
    var field = vwPages.fields[vwPages.fields.length - 1];
    if (span && field && field.showing && field.kind) {
      span.setAttribute("data-vw-field", field.id + " " + field.kind + " " + field.format);
      field.shown = true;
    }
    return span;
  };

  /*
   * The places splitPieces numbered, marked for vwFindMissingPages to measure. Every paragraph,
   * row and piece of text is also named by its place in the document (vwNumberModel), for
   * vwSheetTurns to say where a page turns and vwCutBox where a column does.
   */
  renderer.renderParagraph = function (para) {
    var el = vwMarkPlace(renderParagraph.call(this, para), para);
    if (el && para.vwP !== undefined) {
      el.setAttribute("data-vw-p", para.vwP);
      var keep = vwKeeps(this, para);
      if (keep) el.setAttribute("data-vw-keep", keep);
    }
    return el;
  };
  renderer.renderTableRow = function (row) {
    var el = vwMarkPlace(renderTableRow.call(this, row), row);
    if (el && row.vwR !== undefined) {
      el.setAttribute("data-vw-r", row.vwR);
      if (vwIsHeaderRow(row)) el.setAttribute("data-vw-head", "");
    }
    return el;
  };
  renderer.renderText = function (text) {
    var node = renderText.call(this, text);
    if (node && text.vwT !== undefined) node.vwT = text.vwT;
    return node;
  };

  /*
   * docx-preview lines up tabs half a second after it draws, on a timer. Here its tabs are held
   * for vwLineUpTabs to line up once the drawing is on the page and its fonts are in, so a page
   * is measured with its tabs as they are drawn, and before fitPageWidth zooms the pages: tabs
   * are placed by getBoundingClientRect, which takes the zoom in from about Chromium 128.
   */
  renderer.refreshTabStops = function () {
    if (this.options.experimental) vwPages.tabs = { tabs: this.currentTabs, size: this.defaultTabSize };
  };

  /*
   * docx-preview numbers a footnote by its place in its own page's list, so a document cut
   * into pages started again at 1 on each. Word numbers them through the document, and so does
   * this. A reference drawn again, as in a table's header row repeated on each page, keeps its
   * note's number, and the note is listed once, under the first page that cites it. References
   * are also marked, for vwNotesOn to find the notes each page measured from a sheet holds.
   */
  var renderFootnoteReference = renderer.renderFootnoteReference;
  renderer.renderFootnoteReference = function (ref) {
    var sup = renderFootnoteReference.call(this, ref), notes = vwPages.notes;
    var n = ref.id != null && notes.of[ref.id];
    if (!n) {
      n = ++notes.count;
      if (ref.id != null) notes.of[ref.id] = n;
    }
    if (!sup || !sup.setAttribute) return sup;
    /* Raised only where its run or the run's style raises it, as the engine draws it */
    var mark = document.createElement("span");
    mark.textContent = ref.vwNo !== undefined ? ref.vwNo : String(n);
    mark.setAttribute("data-vw-note", ref.vwEach ? ref.vwEach.join(" ") : "");
    return mark;
  };
  var renderNotes = renderer.renderNotes;
  renderer.renderNotes = function (ids, map) {
    if (map !== this.footnoteMap) return renderNotes.apply(this, arguments);
    var notes = vwPages.notes;
    var fresh = ids.filter(function (id) {
      if (id == null) return true;
      if (notes.listed[id]) return false;
      notes.listed[id] = true;
      return true;
    });
    var list = renderNotes.call(this, fresh, map);
    if (list && list.setAttribute) {
      /* docx-preview lists the notes it has, in the order cited */
      var shown = fresh.filter(function (id) { return map[id]; });
      for (var i = 0; i < list.children.length && i < shown.length; i++) {
        if (notes.of[shown[i]]) list.children[i].value = notes.of[shown[i]];
      }
      list.setAttribute("data-vw-notes", "");
    }
    return list;
  };

  /* Each part of a page keeps its section's properties, for vwSheetTurns to read the margins of a page that starts in it */
  var createSectionContent = renderer.createSectionContent;
  renderer.createSectionContent = function (props) {
    var article = createSectionContent.call(this, props);
    if (article) article.vwProps = props;
    return article;
  };

  /*
   * The room for the body on the page at [index] made with [props], for a page vwSheetTurns
   * cuts from a sheet: its own margins, which a section running on from the sheet's first can
   * change, and its header and footer, which can be an even page's or not the first page's.
   * The page is drawn once, out of sight, and let go.
   */
  vwPages.pageRoom = function (props, index) {
    var cache = props.vwRoom || (props.vwRoom = {}), key = index % 2;
    if (cache[key] !== undefined) return cache[key];
    var wrap = document.querySelector(".docx-wrapper");
    if (!wrap) return 0;
    var page = createPageElement.call(renderer, renderer.className, props, {});
    page.style.position = "absolute";
    page.style.visibility = "hidden";
    wrap.appendChild(page);
    try {
      renderer.renderHeaderFooter(props.headerRefs, props, index, false, page);
      renderer.renderHeaderFooter(props.footerRefs, props, index, false, page);
      var style = getComputedStyle(page);
      cache[key] = (parseFloat(style.minHeight) || 0) - (parseFloat(style.paddingTop) || 0) -
        (parseFloat(style.paddingBottom) || 0) - vwOverMargin(page.querySelector(":scope > header")) -
        vwOverMargin(page.querySelector(":scope > footer"));
    } finally {
      wrap.removeChild(page);
    }
    return cache[key];
  };
}

/*
 * Lines up the tabs of the drawing on the page, which docx-preview left for later. Its own pass
 * reads where a tab sits and then moves it, tab by tab, so the page was laid out again for each
 * tab: with the CPU slowed four times, 3,600 tabs on one long sheet took 3.6 s and 9,000 took
 * 25 s. This is the same pass (vwTabPlan) with the reads for one tab of every paragraph made
 * before any of them moves, so the page is laid out once for each tab a paragraph holds. A tab
 * is placed from its own paragraph's left edge and moves only the text after it in that
 * paragraph, so the tabs of one paragraph move another's only beside a float: a line beside an
 * anchored picture, a drop cap or a floating table starts after it, and a paragraph that grows
 * or shrinks as its tabs are set can move the paragraphs below it from beside the float to
 * below it, or back. So where the page holds a float, each tab is read with where the floats
 * beside its paragraph sit (vwTabKey), the page is read once more after the rounds, and a
 * paragraph with a tab that no longer has the same floats beside it is put back as drawn and
 * lined up on its own, a tab at a time, as upstream's pass reads it. A document without floats
 * is lined up in the rounds alone. A table laid out to its content moves its cells' edges as
 * their tabs are set too, in either order, and is left to the rounds.
 */
function vwLineUpTabs() {
  var held = vwPages.tabs;
  vwPages.tabs = null;
  /* Kept for the pages endnotes run on to, see vwCutEndnotes */
  if (held) vwPages.lined = held;
  vwSectionTops();
  vwParagraphBoxes();
  vwPictureLines();
  vwColumnFrames();
  /* Drawings first: the lines beside them, and so their tabs, depend on where they sit */
  vwSettleDrawings(vwPointsPerPixel());
  if (!held) return;
  var ratio = vwPointsPerPixel();
  /* A list's number first: the tabs after it start from where it ends */
  vwSetMarks(held.size, ratio);
  try {
    var paras = [], of = new Map();
    held.tabs.forEach(function (tab) {
      /* docx-preview's pass threw on a tab outside any paragraph; a drawing already gone has nothing to line up */
      var p = tab.span.isConnected && tab.span.closest("p");
      if (!p) return;
      var group = of.get(p);
      if (!group) {
        group = { p: p, tabs: [] };
        of.set(p, group);
        paras.push(group);
      }
      group.tabs.push(tab);
    });
    vwTabsPastIndent(paras, ratio);
    var pass = { size: held.size, ratio: ratio, floats: vwFloats() };
    vwLineUpInRounds(paras, pass);
    for (var n = 0; pass.floats.length && n < VW_TAB_PASSES; n++) {
      var moved = vwTabsMoved(paras, pass);
      if (!moved.length) break;
      moved.forEach(function (group) {
        group.tabs.forEach(vwUnsetTab);
        vwLineUpInRounds([group], pass);
      });
    }
  } catch (e) {
    /* The tabs not yet lined up stay as drawn, as when docx-preview's own pass threw */
  }
}

/* How often the page is read again after the rounds: a paragraph lined up again can move the
   paragraphs below it past a float's edge in turn, so a pass can leave the next one more to do */
var VW_TAB_PASSES = 4;

/*
 * A contents line keeps its words off the page numbers with an indent on the right, and its numbers
 * are at a stop past that. Word lets the line that has the tab run on to the stop. Such a paragraph
 * has its indent only beside the lines above that one.
 */
function vwTabsPastIndent(paras, ratio) {
  var wide = paras.map(function (group) {
    if (group.p.vwPast) return null;
    var stops = group.tabs[group.tabs.length - 1].stops || [], style = getComputedStyle(group.p), room = parseFloat(style.marginRight);
    if (!(room > 0.5) || style.direction === "rtl" || /^(right|center)$/.test(style.textAlign)) return null;
    var to = Math.max.apply(null, stops.map(function (s) { return /^(right|end)$/.test(s.style) ? parseFloat(s.position) : 0; }));
    var past = to / ratio - group.p.getBoundingClientRect().width - parseFloat(style.marginLeft);
    return past > 0.5 && past <= room + 1 ? { p: group.p, past: Math.min(past, room), room: room } : null;
  }).filter(Boolean);
  wide.forEach(function (w) {
    w.p.vwPast = true;
    w.p.style.marginRight = vwPt((w.room - w.past) * ratio);
  });
  var tall = wide.map(function (w) {
    var line = parseFloat(getComputedStyle(w.p).lineHeight) || parseFloat(getComputedStyle(w.p).fontSize) * 1.2;
    return Math.round(w.p.getBoundingClientRect().height / line - 1) * line;
  });
  wide.forEach(function (w, i) {
    if (tall[i] < 1) return;
    var hold = document.createElement("span");
    hold.style.cssText = "float:right;width:" + vwPt(w.past * ratio) + ";height:" + vwPt((tall[i] - 2) * ratio);
    w.p.insertBefore(hold, w.p.firstChild);
  });
}

/* The rounds: the tab at [k] of every paragraph in [paras] read, then every one of them set */
function vwLineUpInRounds(paras, pass) {
  for (var k = 0; paras.length; k++) {
    var floats = pass.floats.length ? vwFloatBoxes(pass.floats) : null;
    var plans = paras.map(function (group) {
      var tab = group.tabs[k], para = group.p.getBoundingClientRect();
      if (floats) tab.vwKey = vwTabKey(group.p, para, floats, null);
      if (!tab.vwDrawn) tab.vwDrawn = { text: tab.span.textContent, style: tab.span.getAttribute("style") };
      return vwTabPlan(tab, group.p, pass.size, pass.ratio, para);
    });
    plans.forEach(function (plan, i) { if (plan) vwSetTab(paras[i].tabs[k].span, plan); });
    paras = paras.filter(function (group) { return group.tabs.length > k + 1; });
  }
}

/* The paragraphs with a tab that no longer has beside it the floats it was read beside */
function vwTabsMoved(paras, pass) {
  var floats = vwFloatBoxes(pass.floats);
  return paras.filter(function (group) {
    var para = group.p.getBoundingClientRect();
    return group.tabs.some(function (tab) {
      return tab.vwKey && !vwSameKey(tab.vwKey.edges, vwTabKey(group.p, para, floats, tab.vwKey.height).edges);
    });
  });
}

/* A tab as docx-preview drew it, for a paragraph to be lined up again from the start */
function vwUnsetTab(tab) {
  if (!tab.vwDrawn) return;
  tab.span.textContent = tab.vwDrawn.text;
  if (tab.vwDrawn.style === null) tab.span.removeAttribute("style");
  else tab.span.setAttribute("style", tab.vwDrawn.style);
}

/*
 * Where each float beside paragraph [p], whose box is [para], sits against it. A float is
 * beside it where its margin box reaches into the paragraph's, read [height] tall or as it is,
 * so that the paragraph's own growth as its tabs are set pulls no float below it in. A float
 * drawn after the paragraph sits below its lines, and one anchored inside it or one that holds
 * it moves with it, so none of them counts.
 */
function vwTabKey(p, para, floats, height) {
  var edges = [];
  var bottom = para.top + (height === null ? para.height : height);
  floats.forEach(function (f) {
    // The overlap test goes first: it rules out nearly every float, and the tree walks cost seconds on long files
    if (f.bottom <= para.top || f.top >= bottom) return;
    if (f.el.contains(p) || (p.compareDocumentPosition(f.el) & Node.DOCUMENT_POSITION_FOLLOWING)) return;
    edges.push(f.left - para.left, f.right - para.left, f.top - para.top, f.bottom - para.top);
  });
  return { edges: edges, height: para.height };
}

function vwSameKey(a, b) {
  if (a.length !== b.length) return false;
  for (var i = 0; i < a.length; i++) {
    if (Math.abs(a[i] - b[i]) > VW_SLACK) return false;
  }
  return true;
}

/* What docx-preview floats, which it does by inline style: anchored drawings, drop caps and floating tables, with the margins a line keeps clear of too */
function vwFloats() {
  var floats = [], styled = document.querySelectorAll('.docx-wrapper [style*="float"]');
  for (var i = 0; i < styled.length; i++) {
    var style = getComputedStyle(styled[i]);
    if (style.cssFloat === "none") continue;
    floats.push({ el: styled[i], margins: [style.marginTop, style.marginRight, style.marginBottom, style.marginLeft].map(function (m) {
      return parseFloat(m) || 0;
    }) });
  }
  return floats;
}

function vwFloatBoxes(floats) {
  return floats.map(function (f) {
    var box = f.el.getBoundingClientRect(), m = f.margins;
    return { el: f.el, top: box.top - m[0], right: box.right + m[1], bottom: box.bottom + m[2], left: box.left - m[3] };
  });
}

/* Points to a pixel, as docx-preview reads it: 100pt over the whole pixels a div that wide takes */
var vwPointsKept = 0;
function vwPointsPerPixel() {
  if (vwPointsKept) return vwPointsKept;
  var probe = document.createElement("div");
  probe.style.width = "3000pt";
  document.body.appendChild(probe);
  var ratio = 3000 / probe.offsetWidth;
  document.body.removeChild(probe);
  return (vwPointsKept = ratio);
}

var VW_TAB_LEFT = { pos: 0, leader: "none", style: "left" };

/*
 * docx-preview's updateTabStop up to where it writes: the stop a tab reaches and the width that
 * takes it there, with the paragraph's own stops, then default stops to its width, at most 50.
 * Null for a tab past the last stop, which stays as drawn. Reads only, and takes the paragraph's
 * box as [para]. It differs from upstream's for a right or centred tab with nothing drawn after
 * it; in measuring from the page's margin where the paragraph is indented; in counting a hanging
 * indent as a stop; and in setting the default stops at multiples of their size, all as Word
 * does. [spacing] is how wide the tab ends up.
 */
function vwTabPlan(tab, p, size, ratio, para) {
  var span = tab.span, box = span.getBoundingClientRect();
  var rtl = getComputedStyle(p).direction === "rtl", margin = parseFloat(rtl ? getComputedStyle(p).marginRight : getComputedStyle(p).marginLeft);
  /* How far into the line a box starts, from the side the paragraph runs from */
  function lead(r) { return rtl ? para.right + margin - r.right : r.left - (para.left - margin); }
  var stops = tab.stops && tab.stops.length > 0 ? tab.stops.map(function (s) {
    return { pos: parseFloat(s.position), leader: s.leader, style: s.style };
  }).sort(function (a, b) { return a.pos - b.pos; }) : [VW_TAB_LEFT];
  var width = (para.width + margin) * ratio, step = parseFloat(size), indent = (margin + (p.vwOut || 0)) * ratio;
  if (parseFloat(getComputedStyle(p).textIndent) < 0 && !stops.some(function (s) { return Math.abs(s.pos - indent) < 0.5; })) {
    stops.push({ pos: indent, leader: "none", style: "left" });
    stops.sort(function (a, b) { return a.pos - b.pos; });
  }
  for (var pos = (Math.floor((stops[stops.length - 1].pos + 0.05) / step) + 1) * step; pos < width && stops.length < 50; pos += step) {
    stops.push({ pos: pos, leader: "none", style: "left" });
  }
  var at = lead(box) * ratio, stop = null;
  for (var i = 0; i < stops.length && !stop; i++) {
    if (stops[i].style !== "clear" && stops[i].pos > at + 0.05) stop = stops[i];
  }
  if (!stop) return null;
  if (!/^(right|end|center|decimal)$/.test(stop.style)) return { stop: stop, spacing: stop.pos - at };
  /* The text from the tab to the next one, or to the paragraph's end, ends at the stop or centres on it */
  var tabs = [].slice.call(p.querySelectorAll("." + span.className)), next = tabs[tabs.indexOf(span) + 1];
  var range = vwSpareRange(5);
  range.setStart(span, 1);
  if (next) range.setEndBefore(next); else range.setEndAfter(p);
  if (stop.style === "decimal") vwEndAtPoint(range, span, next, p);
  var text = range.getBoundingClientRect(), share = stop.style === "center" ? 0.5 : 1;
  /* With nothing drawn after it, as when it ends its paragraph, the tab sets empty text at its
     own end, and never pulls its line back where that end is past the stop. Upstream read the
     empty range as a box at the page's left edge, so a contents line whose dotted tab ends it
     had the dots drawn past its line, on a line of their own. */
  if (!text.width) {
    return { stop: stop, spacing: Math.max(0, stop.pos - lead(box) * ratio) };
  }
  var to = stop.pos - (lead(text) + share * text.width) * ratio;
  /* A hair short, so that rounding cannot push text that ends at the edge on to a new line */
  return { stop: stop, spacing: Math.max(0, to + box.width * ratio - 0.5) };
}

/* A number at a decimal stop ends its whole part there, so [range] stops short of its point */
function vwEndAtPoint(range, span, next, p) {
  var walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), node;
  walker.currentNode = span.lastChild || span;
  while ((node = walker.nextNode())) {
    if (next && (next.compareDocumentPosition(node) & (Node.DOCUMENT_POSITION_FOLLOWING | Node.DOCUMENT_POSITION_CONTAINED_BY))) return;
    var point = node.nodeValue.search(/[.,](?=\d*\D*$)/);
    if (point >= 0) { range.setEnd(node, point); return; }
  }
}

/* The rest of updateTabStop: the tab widened to its stop, with the stop's leader drawn under it */
function vwSetTab(span, plan) {
  span.innerHTML = "&nbsp;";
  span.style.textDecoration = "inherit";
  /* The space it is drawn as is about a quarter of its size wide already */
  span.style.wordSpacing = "calc(" + plan.spacing.toFixed(2) + "pt - 0.25em)";
  switch (plan.stop.leader) {
    case "dot":
    case "middleDot":
      span.style.textDecoration = "underline";
      span.style.textDecorationStyle = "dotted";
      break;
    case "hyphen":
    case "heavy":
    case "underscore":
      span.style.textDecoration = "underline";
  }
}

/* Word's keep with next ("n") and keep lines together ("l"), set on the paragraph or its styles */
function vwKeeps(renderer, para) {
  var next = para.keepNext, lines = para.keepLines;
  var style = renderer.findStyle(para.styleName);
  for (var depth = 0; style && depth < 20; depth++) {
    var props = style.paragraphProps || {};
    if (next === undefined) next = props.keepNext;
    if (lines === undefined) lines = props.keepLines;
    style = style.basedOn ? renderer.findStyle(style.basedOn) : null;
  }
  return (next ? "n" : "") + (lines ? "l" : "");
}

function vwMarkPlace(el, node) {
  var spot = node.vwPlace;
  if (el && spot && spot.canTurn) el.setAttribute("data-vw-place", spot.n + " " + spot.stretch);
  return el;
}

/* A paragraph with no run: Word records where a page began in its first run, so here it cannot */
function vwRunless(node) {
  return !(node.children || []).some(function (c) {
    return c.type === "run" || !vwRunless(c);
  });
}

/* docx-preview reads Word's <w:tblHeader/>, which carries no value, as null, and a row
   without one has no isHeader */
function vwIsHeaderRow(row) {
  return "isHeader" in row && row.isHeader !== false;
}

function vwRowStartsRunless(row) {
  var cell = (row.children || [])[0];
  var first = cell && (cell.children || [])[0];
  return !!first && first.type === "paragraph" && vwRunless(first);
}

/*
 * A field is a code between its begin and separate marks, then the value it showed between
 * separate and end. docx-preview drops the code and draws that saved value, so the runs
 * showing a page number are marked here for vwNumberPages to write the right one into.
 */
var VW_FIELD = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b(.*)$/i;
/* Word also works out afresh for each page a header's STYLEREF, the text there in a style, as a chapter's name is */
var VW_STYLE_FIELD = /^\s*STYLEREF\s+(?:"([^"]+)"|([^\s\\"]+))(.*)$/i;
var VW_FIELD_FORMATS = {
  roman: "lowerRoman", ROMAN: "upperRoman", Roman: "upperRoman",
  alphabetic: "lowerLetter", ALPHABETIC: "upperLetter", Alphabetic: "upperLetter",
  arabic: "decimal", Arabic: "decimal", ARABIC: "decimal", ArabicDash: "numberInDash"
};

/* Returns a page number field that ends in this run with nothing drawn for it */
function trackField(run) {
  var fields = vwPages.fields, bare = null;
  (run.children || []).forEach(function (part) {
    var top = fields[fields.length - 1];
    if (part.type === "instruction") {
      if (top && !top.showing) top.code += part.text || "";
    } else if (part.type === "complexField") {
      if (part.charType === "begin") {
        fields.push({ id: ++vwPages.nextField, code: "", showing: false });
      } else if (part.charType === "separate" && top) {
        top.showing = true;
        vwReadField(top);
      } else if (part.charType === "end") {
        fields.pop();
        if (top && !top.showing) vwReadField(top);
        if (top && top.kind && !top.shown) bare = top;
      }
    }
  });
  return bare;
}

/* The class what is in the style [name] is drawn with, or null. A number alone is a heading's level. */
function vwStyleClass(name) {
  name = name.trim().toLowerCase();
  if (/^[1-9]$/.test(name)) name = "heading " + name;
  var hit = (vwPages.styles || []).filter(function (style) { return style.id && String(style.name || "").toLowerCase().split(",").indexOf(name) >= 0; })[0];
  return hit ? vwPages.classOf(hit.id) : null;
}

/*
 * What a STYLEREF shows on page [p]: the first text in its style there, or the last where the field
 * says so, else the nearest on the pages above, else on those below. Null where there is none.
 */
function vwStyleText(sheets, p, ask, found) {
  var last = ask.indexOf("last:") === 0, name = ask.slice(ask.indexOf(":") + 1);
  function on(n) {
    var key = name + " " + n;
    if (found[key]) return found[key];
    return (found[key] = [].map.call(sheets[n].querySelectorAll(":scope > article ." + CSS.escape(name)), function (el) {
      var copy = el.cloneNode(true);
      [].forEach.call(copy.querySelectorAll("del, [data-vw-note], .vw-draw"), function (gone) { gone.remove(); });
      return copy.textContent.replace(/\s+/g, " ").trim();
    }).filter(Boolean));
  }
  var here = on(p);
  if (here.length) return here[last ? here.length - 1 : 0];
  for (var up = p - 1; up >= 0; up--) if (on(up).length) return on(up)[on(up).length - 1];
  for (var down = p + 1; down < sheets.length; down++) if (on(down).length) return on(down)[0];
  return null;
}

function vwReadField(field) {
  var said = VW_FIELD.exec(field.code);
  if (!said) {
    var ref = vwPages.margin && VW_STYLE_FIELD.exec(field.code);
    if (!ref || /\\[nprtw]/i.test(ref[3])) return;
    var style = vwStyleClass(ref[1] || ref[2]);
    if (!style) return;
    field.kind = "STYLEREF";
    field.format = (/\\l/i.test(ref[3]) ? "last:" : "first:") + style;
    return;
  }
  var as = /\\\*\s*(\w+)/.exec(said[2]);
  field.kind = said[1].toUpperCase();
  field.format = (as && VW_FIELD_FORMATS[as[1]]) || "-";
}

/*
 * The body as pages. A section break starts one unless the next section runs on, a page
 * break always does, and Word's record does once the page has something on it, so a record
 * that repeats a break already made adds no empty page.
 */
function splitPieces(renderer, elements, bodyProps) {
  var sections = [], held = [];
  elements.forEach(function (el) {
    held.push(el);
    if (el.type === "paragraph" && el.sectionProps) {
      sections.push({ props: el.sectionProps, elements: held });
      held = [];
    }
  });
  sections.push({ props: bodyProps, elements: held });

  var pieces = [], piece = null, inked = false;
  /* Places numbered, stretches between ink, and places with no ink after them yet */
  var places = 0, stretch = 0, open = [];
  function start(props) {
    piece = { sectProps: props, elements: [], pageBreak: false };
    pieces.push(piece);
  }
  /*
   * Numbers a place a page can begin without Word's record, the same on every drawing, and
   * says whether this drawing turns there. A turn makes a page only with ink above and below
   * it on the page, and places with no ink between them share a stretch, one turn to each.
   */
  function place(node, canTurn) {
    /* An object, so the copy of the paragraph that is drawn sees a verdict reached later */
    var spot = node.vwPlace = { n: places++, stretch: stretch, canTurn: canTurn };
    if (canTurn) open.push(spot);
    return !!(vwPages.turnAt && vwPages.turnAt[spot.n]);
  }
  function inkSeen() {
    stretch++;
    open = [];
  }
  function pageEnds() {
    open.forEach(function (spot) { spot.canTurn = false; });
    open = [];
  }
  function turn(hard) {
    if (!inked && !hard) return;
    pageEnds();
    piece.pageBreak = true;
    piece.hard = hard;
    start(piece.sectProps);
    inked = false;
  }
  /* A table's ink is seen row by row as it is read, since its rows are added in slices */
  function add(el) {
    piece.elements.push(el);
    if (el.type === "paragraph" || el.type === "table" ? vwHasInk(el) : !VW_BLANK[el.type]) {
      inked = true;
      if (el.type !== "table") inkSeen();
    }
  }
  function rows(table, list) { return Object.assign({}, table, { children: list }); }

  sections.forEach(function (s, si) {
    var prev = si > 0 ? sections[si - 1].props : null;
    var runsOn = false;
    if (prev) {
      vwInheritRefs(prev, s.props, "headerRefs");
      vwInheritRefs(prev, s.props, "footerRefs");
      runsOn = (s.props.type === "continuous" || s.props.type === "nextColumn") &&
        !renderer.isPageBreakSection(prev, s.props);
      if (!runsOn) {
        pageEnds();
        piece.pageBreak = true;
        inked = false;
      }
    }
    start(s.props);

    var columned = vwColumns(s.props) > 1;
    var after = sections[si + 1], ending = s.elements[s.elements.length - 1];
    /* An empty paragraph that only ends a section takes no room in Word where the next runs on below it */
    if (after && s.elements.length > 1 && (after.props.type === "continuous" || after.props.type === "nextColumn") &&
        !renderer.isPageBreakSection(s.props, after.props) && ending.type === "paragraph" && !vwHasInk(ending) && !vwHasBreak(ending)) {
      s.elements = s.elements.slice(0, -1).concat(Object.assign({}, ending, { className: [ending.className, "vw-sect-end"].filter(Boolean).join(" ") }));
    }
    /* Where there is one column, a break to the next is a break to the next page */
    function isBreak(node) {
      return vwIsBreak(node) || (!columned && node.type === "break" && node.break === "column");
    }
    var elements = columned || (runsOn && vwColumns(prev) > 1)
      ? vwColumnMarksOut(s.elements, columned) : s.elements;
    /* Columns fill side by side, so how far down a page a place sits says nothing in them */
    var placing = !columned;

    elements.forEach(function (el, nth) {
      if (el.type === "table") {
        var all = el.children || [], heads = [], from = 0;
        while (heads.length < all.length && vwIsHeaderRow(all[heads.length])) heads.push(all[heads.length]);
        for (var r = 0; r < all.length; r++) {
          /* Whether rows of the body, or what came before the table, are above this row */
          var above = r > Math.max(from, heads.length) || (!from && inked);
          var turns = placing && !vwIsHeaderRow(all[r]) && vwRowStartsRunless(all[r]) &&
            place(all[r], above);
          if (r === from && (turns || vwHasPageMark(all[r]))) {
            turn();
          } else if (turns || vwHasPageMark(all[r])) {
            add(rows(el, (from >= heads.length && from ? heads : []).concat(all.slice(from, r))));
            turn();
            from = r;
          }
          if (vwHasInk(all[r])) inkSeen();
        }
        add(from ? rows(el, (from >= heads.length ? heads : []).concat(all.slice(from))) : el);
        return;
      }
      if (el.type !== "paragraph") { add(el); return; }
      /* A section that ends on an empty line right after a page break ends on the page above, and leaves none blank */
      if (el.sectionProps && after && !piece.elements.length && pieces.length > 1 && pieces[pieces.length - 2].hard && !vwHasInk(el) && !vwHasBreak(el) &&
          renderer.isPageBreakSection(s.props, after.props)) return;
      if (placing && vwRunless(el) && place(el, inked)) turn();

      var style = renderer.findStyle(el.styleName);
      if (el.pageBreakBefore || (style && style.paragraphProps && style.paragraphProps.pageBreakBefore)) {
        turn();
      }

      var part = Object.assign({}, el, { children: [] }), broken = false;
      var runs = [];
      (el.children || []).forEach(function (run) {
        /* Text put in while changes were tracked holds its runs one level down */
        if (run.type === "inserted" && (run.children || []).some(function (r) { return r.children && r.children.some(isBreak); })) {
          runs.push.apply(runs, run.children.map(function (r) { return Object.assign({}, run, { children: [r], vwOne: r.children && r.children.some(isBreak) }); }).map(function (one) {
            return one.vwOne ? one.children[0] : one;
          }));
        } else runs.push(run);
      });
      runs.forEach(function (run) {
        var rest = run;
        var at = run.type === "run" && run.children ? run.children.findIndex(isBreak) : -1;
        while (at >= 0) {
          if (at > 0) part.children.push(Object.assign({}, rest, { children: rest.children.slice(0, at) }));
          var hard = rest.children[at].break !== "lastRenderedPageBreak";
          var before = vwHasInk(part);
          if (before || hard) {
            if (!hard) part.className = [part.className, "vw-goes-on"].filter(Boolean).join(" ");
            /* With nothing on this page but the break, its lines are on the next */
            else if (!before) part.className = [part.className, "vw-bare"].filter(Boolean).join(" ");
            add(part);
            turn(hard);
            broken = hard;
            part = Object.assign({}, el, { children: [], vwRest: hard });
            /* The rest of a paragraph a page cut in two: no second list number, no indent */
            if (before) part.className = [el.className, "vw-cont"].filter(Boolean).join(" ");
          } else {
            turn();
          }
          rest = Object.assign({}, rest, { children: rest.children.slice(at + 1) });
          at = rest.children.findIndex(isBreak);
        }
        if (rest === run || rest.children.length) part.children.push(rest);
      });
      /* A paragraph that ends with a page break ends on that page, and leaves no blank line on the next */
      if (broken && nth < elements.length - 1 && !el.sectionProps && !vwHasInk(part) &&
          part.children.every(function (c) { return !(c.children && c.children.length); })) return;
      add(part);
    });
  });

  pageEnds();

  /* Word gives the first paragraph of a page no space before it, unless its section starts there (vwSectionTops) */
  pieces.forEach(function (p, i) {
    var top = p.elements[0];
    if (!i || !top || top.type !== "paragraph" || p.sectProps !== pieces[i - 1].sectProps || !pieces[i - 1].pageBreak) return;
    /* A Word before 2013 left it to what follows a break the writer made in the paragraph itself */
    if (top.vwRest && docx.word.vwTableSet.hangs) return;
    p.elements[0] = Object.assign({}, top, { className: [top.className, "vw-top"].filter(Boolean).join(" ") });
  });

  /* An empty page left by a break at a section's end gives its break to the page before */
  var kept = [];
  pieces.forEach(function (p) {
    if (p.elements.length || !kept.length) kept.push(p);
    else if (p.pageBreak) kept[kept.length - 1].pageBreak = true;
  });
  return kept;
}

/* Whether a paragraph holds a break of any kind but Word's own records */
function vwHasBreak(node) {
  return (node.children || []).some(function (c) { return (c.type === "break" && !vwIsPageMark(c)) || vwHasBreak(c); });
}

function vwIsBreak(node) {
  return node.type === "break" && (node.break === "page" || node.break === "lastRenderedPageBreak");
}

/*
 * Word records no page that begins on a paragraph without a run, such as a blank line or an
 * empty first cell, so its own count of pages says how many went unrecorded. Resolves true
 * once vwPages.turnAt has places for them, for the document to be drawn again.
 */
function vwFindMissingPages() {
  if (vwPages.measure) return vwMeasurePages();
  var sheets = vwSheets(), missing = vwPages.wordPages - sheets.length;
  var columned = vwPages.props.some(function (props) { return vwColumns(props) > 1; }) ||
    [].some.call(document.querySelectorAll(".docx-wrapper > section.docx > article"), function (a) { return vwColumns(a.vwProps) > 1; });
  if (!vwPages.split) return Promise.resolve(false);
  /* A layout first, so a font the document embeds is loading by the time fonts.ready is read */
  document.body.getBoundingClientRect();
  return document.fonts.ready.then(function () {
    if (!(missing > 0)) return vwPatchyRecord([].map.call(sheets, vwMeasureSheet));
    var held = vwPages.tabs;
    vwLineUpTabs();
    vwTabsAgain(held);
    /* The pages columns run on to are not missing */
    if (columned && vwFillColumns()) {
      sheets = vwSheets();
      missing = vwPages.wordPages - sheets.length;
      if (!(missing > 0)) return false;
    }
    var plan = [].map.call(sheets, vwMeasureSheet);
    vwPages.turnAt = vwPlaceTurns(plan, missing);
    return vwPatchyRecord(plan) || !!vwPages.turnAt;
  });
}

/*
 * Word saves its record as far as it had laid the file out, so one saved in a hurry has the first
 * few pages, a count that stops there too, and all the rest of the document on one sheet. A sheet
 * over twice its paper says so, and the pages are then measured as in a file with no record.
 */
function vwPatchyRecord(plan) {
  if (!plan.some(function (s) { return s.room > 0 && s.height > 2 * (s.turns.length + 1) * s.room; })) return false;
  vwPages.distrust = vwPages.measure = true;
  vwPages.turnAt = null;
  return true;
}

/*
 * The tabs of headers and footers, to be lined up once more where this drawing stays: a tab to
 * the right margin depends on how long the page number after it is, which is not yet known.
 */
function vwTabsAgain(held) {
  var again = held ? held.tabs.filter(function (tab) { return tab.span.closest("header, footer"); }) : [];
  again.forEach(vwUnsetTab);
  if (again.length) vwPages.tabs = { tabs: again, size: held.size };
}

/* Over its paper by more than 2%: lines as Word sets them (docx-lines.js) run that close to Word's */
var VW_OVERFLOW = 1.02;

/*
 * Each missing page goes to the sheet that runs furthest over its paper, while one does and
 * has a place to turn for it.
 */
function vwPlaceTurns(plan, missing) {
  var given = 0, turnAt = null;
  while (given < missing) {
    var best = null, most = VW_OVERFLOW;
    plan.forEach(function (s) {
      var over = s.height / ((s.turns.length + 1) * s.room);
      if (s.room > 0 && !s.full && over > most) { best = s; most = over; }
    });
    if (!best) break;
    var turns = vwTurnsOn(best, best.turns.length + 2);
    if (turns) {
      best.turns = turns;
      given++;
    } else {
      best.full = true;
    }
  }
  plan.forEach(function (s) {
    s.turns.forEach(function (spot) { (turnAt = turnAt || {})[spot.n] = true; });
  });
  return turnAt;
}

/*
 * Where a sheet turns to make [pages] pages: at the place nearest each even share of it, one
 * to a stretch. Word turns at a blank line or a row only once the page above is full, so a
 * turn leaving less than half a page above it is not one Word made, and null says so.
 */
function vwTurnsOn(sheet, pages) {
  var turns = [], next = 0, above = 0;
  for (var j = 1; j < pages; j++) {
    var want = j * sheet.height / pages, pick = null, stretch = 0;
    for (var r = next; r < sheet.places.length; r++) {
      for (var q = 0; q < sheet.places[r].length; q++) {
        var spot = sheet.places[r][q];
        if (spot.at - above < sheet.room / 2) continue;
        if (!pick || Math.abs(spot.at - want) < Math.abs(pick.at - want)) {
          pick = spot;
          stretch = r;
        }
      }
    }
    if (!pick) return null;
    turns.push(pick);
    above = pick.at;
    next = stretch + 1;
  }
  return turns;
}

/*
 * How far down a sheet its body runs, the room its paper has for one, and the places a page
 * could begin on it, a list to each stretch, read before fitPageWidth zooms the sheets.
 */
function vwMeasureSheet(sheet) {
  var style = getComputedStyle(sheet);
  var padTop = parseFloat(style.paddingTop) || 0;
  var room = (parseFloat(style.minHeight) || 0) - padTop - (parseFloat(style.paddingBottom) || 0);
  var top = sheet.getBoundingClientRect().top + padTop, bottom = top;
  /* To the last ink, since Word lets a page's last space after fall below its margin */
  var blocks = sheet.querySelectorAll(":scope > article > *");
  for (var a = 0; a < blocks.length; a++) {
    bottom = Math.max(bottom, blocks[a].getBoundingClientRect().bottom);
  }
  var places = [], last = null;
  var marked = sheet.querySelectorAll(":scope > article [data-vw-place]");
  for (var m = 0; m < marked.length; m++) {
    var said = marked[m].getAttribute("data-vw-place").split(" ");
    var spot = { n: Number(said[0]), at: marked[m].getBoundingClientRect().top - top };
    if (said[1] === last) places[places.length - 1].push(spot);
    else places.push([spot]);
    last = said[1];
  }
  /* A page with columns on it is laid out already (vwFillColumns) */
  return { room: sheet.querySelector(":scope > article > .vw-cols") ? 0 : room, height: bottom - top, places: places, turns: [], full: false };
}

/*
 * Measured pages, issue #55: a file that records no page at all, as WPS, LibreOffice and
 * Google Docs write them, turns a page wherever its paper runs out on the first drawing.
 *
 * Names every paragraph, table row and piece of text in the body by its place, by which the page
 * turns are found once it is drawn.
 */
function vwNumberModel(doc) {
  var body = doc.documentPart && doc.documentPart.body, paras = 0, rows = 0;
  /* [para] is the paragraph the text is in, with the count of its texts */
  function walk(node, para) {
    (node.children || []).forEach(function (c) {
      if (c.type === "paragraph") {
        c.vwP = paras++;
        walk(c, { p: c.vwP, texts: 0 });
        return;
      }
      if (c.type === "row") c.vwR = rows++;
      if (c.type === "text" && para) c.vwT = para.p + "." + para.texts++;
      walk(c, c.type === "table" ? null : para);
    });
  }
  if (body) walk(body, null);
}

/*
 * Cuts the document into pages from its one drawing, a long sheet to each section. Drawing it again
 * with the measured turns written in gave the same pages for as much time again. Resolves false:
 * nothing is left to draw.
 */
function vwMeasurePages() {
  /* Text goes into its columns before anything is laid out, or all of it would be laid out twice */
  vwSectionTops();
  vwColumnFrames();
  /* A layout first, so a font the document embeds is loading by the time fonts.ready is read */
  document.body.getBoundingClientRect();
  return document.fonts.ready.then(function () {
    var held = vwPages.tabs;
    vwLineUpTabs();
    vwTabsAgain(held);
    vwCutSheets([].slice.call(vwSheets()));
    return false;
  });
}

/* From this many pages on, those after the first few are left till they are near the screen */
var VW_FAR_FROM = 8, VW_FAR_FIRST = 3;

/*
 * The pages a long document need not style and lay out again for the page's zoom, half its time to
 * open on an older WebView: the browser does it as each comes near (vw-far in docx.html). It counts
 * such a page's list numbers apart from the others', so each part of a page starts from the numbers
 * reached before it, worked out here. A page past its paper stays as it is, since nothing else says
 * how tall it is, and one with drawings, which night mode reads the places of.
 */
function vwFarPages(sheets) {
  var out = { sheets: [], counts: [] }, wrap = document.querySelector(".docx-wrapper");
  if (sheets.length < VW_FAR_FROM || !window.IntersectionObserver || !(window.CSS && CSS.supports("content-visibility", "auto"))) return out;
  if (wrap.querySelector(':scope > section > header [class*="docx-num-"], :scope > section > footer [class*="docx-num-"], ol [class*="docx-num-"]')) return out;
  var counts = {}, rules = {};
  function pairs(value, each) {
    if (!value || value === "none") return;
    var parts = value.split(/\s+/);
    for (var i = 0; i + 1 < parts.length; i += 2) each(parts[i], Number(parts[i + 1]) || 0);
  }
  pairs(getComputedStyle(wrap).counterReset, function (name, n) { counts[name] = n; });
  var names = Object.keys(counts);
  [].forEach.call(sheets, function (sheet, i) {
    [].forEach.call(sheet.querySelectorAll(":scope > article"), function (article) {
      if (names.length) out.counts.push([article, names.map(function (name) { return name + " " + counts[name]; }).join(" ")]);
      [].forEach.call(article.querySelectorAll('p[class*="docx-num-"]'), function (p) {
        var rule = rules[p.className] || (rules[p.className] = { set: getComputedStyle(p).counterSet, add: getComputedStyle(p, "::before").counterIncrement });
        pairs(rule.set, function (name, n) { counts[name] = n; });
        pairs(rule.add, function (name, n) { counts[name] = (counts[name] || 0) + n; });
      });
    });
    if (i < VW_FAR_FIRST || sheet.querySelector(".vw-draw")) return;
    if (sheet.getBoundingClientRect().height <= (parseFloat(getComputedStyle(sheet).minHeight) || 0) + VW_SLACK) out.sheets.push(sheet);
  });
  return out;
}

function vwLeaveFar(far) {
  if (!far.sheets.length) return;
  far.counts.forEach(function (one) { one[0].style.counterReset = one[1]; });
  far.sheets.forEach(function (sheet) { sheet.classList.add("vw-far"); });
}

/* A rounding's worth: a line that reaches past its paper by less still fits */
var VW_SLACK = 0.5;

/* How much of the body's room a header or footer takes: none while it fits in its margin */
function vwOverMargin(el) {
  if (!el) return 0;
  var style = getComputedStyle(el);
  return Math.max(0, el.getBoundingClientRect().height +
    (parseFloat(style.marginTop) || 0) + (parseFloat(style.marginBottom) || 0));
}

/* Where a block starts, its space before included, which comes with it to a new page */
function vwBlockTop(el) {
  return el.getBoundingClientRect().top - (parseFloat(getComputedStyle(el).marginTop) || 0);
}

/*
 * The turns one sheet needs: down its blocks, a page turns at the first that runs past the
 * paper, before it or, for a paragraph, at a line of it and, for a table, at a row. The sheet
 * is the [index]th of the first drawing, and [turns] holds those of the sheets before it. [cuts],
 * where given, is told all of each turn, for vwCutSheets. Read before fitPageWidth zooms the sheets.
 */
function vwSheetTurns(sheet, turns, index, cuts) {
  var articles = sheet.querySelectorAll(":scope > article");
  if (!articles.length) return;
  for (var a = 0; a < articles.length; a++) {
    /* A page with columns on it is laid out by vwFlowSheet instead */
    if (vwColumns(articles[a].vwProps) > 1) return;
  }
  var style = getComputedStyle(sheet);
  /* The sheet's own margins, header and footer are its first page's; a later page's come from vwPages.pageRoom */
  var room = (parseFloat(style.minHeight) || 0) - (parseFloat(style.paddingTop) || 0) -
    (parseFloat(style.paddingBottom) || 0) - vwOverMargin(sheet.querySelector(":scope > header")) -
    vwOverMargin(sheet.querySelector(":scope > footer"));
  if (!(room > 0)) return;
  var notes = vwNotesOn(sheet);

  var blocks = vwBlocks(sheet);
  /* Blank lines that end the sheet start no page: the break or the end after them does (vwHideTails) */
  var last = vwInked(blocks);

  var page = { top: articles[0].getBoundingClientRect().top, room: room, notes: notes, carry: 0 };
  for (var b = 0; b < last; b++) {
    var memo = {};
    for (var guard = 0; guard < 1000; guard++) {
      if (vwFitsLine(page, blocks[b], blocks[b].getBoundingClientRect().bottom, vwSpaceAfter(blocks[b], page))) break;
      var turn = blocks[b].tagName === "TABLE" ? vwTableTurn(blocks, b, page, memo)
        : blocks[b].hasAttribute("data-vw-p") ? vwParagraphTurn(blocks, b, page, memo) : null;
      /* A turn that would not move the page on, as for a blank line taller than the paper */
      if (!turn || turn.y <= page.top + VW_SLACK) break;
      turns.push(turn.at);
      if (cuts) cuts.push(turn);
      var props = blocks[b].parentNode.vwProps || vwPages.props[index];
      if (props && vwPages.pageRoom) room = vwPages.pageRoom(props, index + turns.length);
      if (!(room > 0)) return;
      page = { top: turn.y, room: room, notes: notes, carry: vwNotesLeft(page, turn.y, room) };
    }
  }
  /*
   * Blank lines that end the sheet, and a break on a line of its own, need room for their line. Where
   * the page above is full, Word gives them the next one, and turns again after a break, so a page is
   * left blank. Not for less than two points, which one font drawn for another comes to.
   */
  if (!last || !vwPages.measure) return;
  var spare = 2 / vwPointsPerPixel();
  for (var e = last; e < blocks.length; e++) {
    var line = parseFloat(getComputedStyle(blocks[e]).minHeight) || 0;
    if (!blocks[e].hasAttribute("data-vw-p") || vwFits(page, blocks[e].getBoundingClientRect().top + line - spare)) continue;
    var blank = { at: { p: Number(blocks[e].getAttribute("data-vw-p")) }, y: blocks[e].getBoundingClientRect().top, el: blocks[e] };
    if (blank.y <= page.top + VW_SLACK) return;
    turns.push(blank.at);
    if (cuts) cuts.push(blank);
    return;
  }
}

/* Whether a page that ends at [bottom] fits its paper, with the footnotes of what is on it */
function vwFits(page, bottom, after, top) {
  var notes = vwNotesHeight(page.notes, page.top, bottom, page.carry);
  if (bottom - page.top + notes + (notes && after || 0) <= page.room + VW_SLACK) return true;
  /* A line from [top] that refers to a long note needs room for the first lines of it only: the rest goes on, on the next page */
  if (top === undefined || !page.notes) return false;
  for (var i = page.notes.at.length - 1; i >= 0 && page.notes.at[i] >= bottom;) i--;
  if (i < 0 || page.notes.at[i] < top - VW_SLACK) return false;
  var lines = 2 * page.notes.line[i], spare = page.notes.height[i] >= 2 * lines - VW_SLACK ? page.notes.height[i] - lines : 0;
  return bottom - page.top + notes - spare <= page.room + VW_SLACK;
}

/*
 * Whether a line of [el] that ends at [bottom] is the last a page has room for: what a wider line
 * spacing adds below it may run off the page, though not into its footnotes.
 */
function vwFitsLine(page, el, bottom, after, top) {
  if (vwFits(page, bottom, after, top)) return true;
  if (page.noHang || el.tagName !== "P" || vwNotesHeight(page.notes, page.top, bottom, page.carry)) return false;
  if (el.vwHang === undefined) {
    var style = getComputedStyle(el), times = parseFloat(style.getPropertyValue("--vw-m")) || 1;
    el.vwHang = times > 1 && style.getPropertyValue("--vw-m-room").trim() !== "0" ? parseFloat(style.lineHeight) * (1 - 1 / times) || 0 : 0;
  }
  return el.vwHang > 0 && vwFits(page, bottom - el.vwHang, after, top);
}

/* How much of the notes of the page that ends at [bottom] is left for the next, which has [room] */
function vwNotesLeft(page, bottom, room) {
  var notes = page.notes, line = notes && notes.line[0], all = vwNotesHeight(notes, page.top, bottom, page.carry);
  if (!all || !(line > 0)) return 0;
  function lines(high) { return Math.max(0, Math.floor((high + VW_SLACK) / line) * line); }
  if (bottom - page.top + all <= page.room + VW_SLACK) return 0;
  var left = all - notes.frame - lines(page.room - (bottom - page.top) - notes.frame);
  /* More than a page of it takes pages of its own (vwSplitNotes) */
  while (left + notes.frame + VW_LEAST_BODY > room && lines(room - notes.frame) > 0) left -= lines(room - notes.frame);
  return Math.max(0, left);
}

/* The least of a page, in pixels, that notes gone on from the last leave for its text */
var VW_LEAST_BODY = 24;

/* The space after a paragraph, which Word lets fall off the foot of a page, but not into the footnotes there */
function vwSpaceAfter(el, page) {
  return page.notes && el.tagName === "P" ? parseFloat(getComputedStyle(el).marginBottom) || 0 : 0;
}

/*
 * The footnotes of a sheet, which docx-preview lists below its body: where each one's reference
 * sits and the height the note takes in the list, and what the list adds around its notes. A
 * page cut from the sheet holds the notes of its own references (vwNotesHeight). Null for a
 * sheet without any, or whose references and notes do not pair up.
 */
function vwNotesOn(sheet) {
  var list = sheet.querySelector(":scope > ol[data-vw-notes]");
  var refs = sheet.querySelectorAll(":scope > article [data-vw-note]");
  if (!list || !refs.length || list.children.length !== refs.length) return null;
  var items = list.children, box = list.getBoundingClientRect(), style = getComputedStyle(list);
  var tops = [].map.call(items, function (li) { return li.getBoundingClientRect().top; });
  var end = box.bottom - (parseFloat(style.paddingBottom) || 0) - (parseFloat(style.borderBottomWidth) || 0);
  var at = [], height = [], line = [];
  for (var i = 0; i < items.length; i++) {
    at.push(refs[i].getBoundingClientRect().top);
    height.push((i + 1 < items.length ? tops[i + 1] : end) - tops[i]);
    line.push(vwNoteLine(items[i]));
  }
  var whole = box.height + (parseFloat(style.marginTop) || 0) + (parseFloat(style.marginBottom) || 0);
  return { at: at, height: height, line: line, frame: whole - (end - tops[0]) };
}

/* How tall a line of a note is */
function vwNoteLine(item) {
  var p = item.querySelector("p");
  return p && parseFloat(getComputedStyle(p).lineHeight) || 0;
}

/* The height of the list of the footnotes whose references sit between [top] and [bottom] */
function vwNotesHeight(notes, top, bottom, carry) {
  if (!notes) return 0;
  var sum = carry || 0, any = sum > 0;
  for (var i = 0; i < notes.at.length; i++) {
    if (notes.at[i] >= top - VW_SLACK && notes.at[i] < bottom) {
      sum += notes.height[i];
      any = true;
    }
  }
  return any ? sum + notes.frame : 0;
}

/* The blocks of a page's body, from the top, across the parts its sections make of it */
function vwBlocks(sheet) {
  var articles = sheet.querySelectorAll(":scope > article"), blocks = [];
  for (var a = 0; a < articles.length; a++) {
    (articles[a].vwCols || [articles[a]]).forEach(function (box) { blocks.push.apply(blocks, box.children); });
  }
  return blocks;
}

/* How many of a page's [blocks] come before the blank paragraphs that end it */
function vwInked(blocks) {
  var last = blocks.length;
  while (last > 0 && vwBlank(blocks[last - 1])) last--;
  return last;
}

/* What an empty paragraph can hold and still draw nothing: empty runs, links, bookmarks and breaks */
var VW_EMPTY = { SPAN: 1, A: 1, BR: 1, WBR: 1 };

/*
 * A paragraph with nothing drawn on it, which a page can lose at its foot. It holds no text at
 * all, since spaces or a tab can carry an underline or a leader, as a line to sign on does,
 * and nothing besides empty runs. It has no list number, border or ground.
 */
function vwBlank(el) {
  if (el.tagName !== "P" || el.textContent) return false;
  var inside = el.getElementsByTagName("*");
  for (var i = 0; i < inside.length; i++) {
    if (!VW_EMPTY[inside[i].tagName]) return false;
  }
  /* A list's number is drawn before the paragraph, or as its marker where the level has no text */
  var number = getComputedStyle(el, "::before").content;
  if (number && number !== "none" && number !== "normal" && number !== '""') return false;
  var style = getComputedStyle(el);
  if (style.display === "list-item" && (style.listStyleType !== "none" || style.listStyleImage !== "none")) return false;
  return !(parseFloat(style.borderTopWidth) || parseFloat(style.borderBottomWidth) ||
    parseFloat(style.borderLeftWidth) || parseFloat(style.borderRightWidth)) &&
    /^(transparent|rgba\(0, 0, 0, 0\))$/.test(style.backgroundColor);
}

/*
 * Blank lines at the foot of a page that runs past its paper take no room there, and the
 * block above them no space after, as a page's last block has none (docx.html). A page
 * measured without them (see vwSheetTurns) would otherwise run past its paper, and a blank
 * line ending a full page before a page break became a page of its own. A page that fits
 * keeps them, where they show nothing anyway. Every page is read before any is changed, so
 * the pages are laid out once.
 */
function vwHideTails(sheets) {
  var ends = [];
  for (var i = 0; i < sheets.length; i++) {
    var blocks = vwBlocks(sheets[i]), last = vwInked(blocks);
    if (last === blocks.length) continue;
    var style = getComputedStyle(sheets[i]);
    if (sheets[i].getBoundingClientRect().height > (parseFloat(style.minHeight) || 0) + VW_SLACK) {
      ends.push({ blocks: blocks, last: last });
    }
  }
  ends.forEach(function (end) {
    for (var b = end.last; b < end.blocks.length; b++) end.blocks[b].classList.add("vw-tail");
    if (end.last > 0) end.blocks[end.last - 1].classList.add("vw-page-end");
  });
}

/*
 * A turn before block [b], or before the paragraphs kept with it, as Word keeps a heading on
 * the page its text starts. Word gives up on keeping once that would leave the page empty.
 */
function vwTurnBefore(blocks, b, page) {
  var from = b;
  while (from > 0) {
    var prev = blocks[from - 1];
    if ((prev.getAttribute("data-vw-keep") || "").indexOf("n") < 0) break;
    if (vwBlockTop(prev) <= page.top + VW_SLACK) { from = b; break; }
    from--;
  }
  var el = blocks[from];
  if (vwBlockTop(el) <= page.top + VW_SLACK) return null;
  var row = el.tagName === "TABLE" ? vwRows(el)[0] : null;
  if (el.hasAttribute("data-vw-p")) return { at: { p: Number(el.getAttribute("data-vw-p")) }, y: el.getBoundingClientRect().top, el: el };
  if (row && row.hasAttribute("data-vw-r")) return { at: { r: Number(row.getAttribute("data-vw-r")) }, y: vwBlockTop(el), el: el };
  return null;
}

function vwRows(table) {
  return table.querySelectorAll(":scope > tr, :scope > tbody > tr, :scope > thead > tr");
}

/*
 * A table turns before its first row that runs past the paper, and its header rows are drawn
 * again above that row on the new page. If not even its first row of the body fits, the
 * whole table goes, rather than leave its header rows alone at the foot of the page. A row
 * taller than the paper keeps a page to itself, and the table turns again after it. [memo]
 * keeps what was read of the table for its next turn, so a long one is read once.
 */
function vwTableTurn(blocks, b, page, memo) {
  if (!memo.rows) {
    var rows = vwRows(blocks[b]), heads = 0, headHeight = 0;
    while (heads < rows.length && rows[heads].hasAttribute("data-vw-head")) {
      headHeight += rows[heads].getBoundingClientRect().height;
      heads++;
    }
    memo.rows = rows;
    memo.boxes = [].map.call(rows, function (row) { return row.getBoundingClientRect(); });
    memo.heads = heads;
    memo.lift = heads ? headHeight : 0;
    memo.from = 0;
  }
  for (var r = memo.from; r < memo.rows.length; r++) {
    var box = memo.boxes[r];
    if (box.top < page.top - VW_SLACK || vwFits(page, box.bottom)) continue;
    var at = r;
    if (r <= memo.heads) {
      if (vwBlockTop(blocks[b]) > page.top + VW_SLACK) return vwTurnBefore(blocks, b, page);
      at = memo.heads + 1;
    } else if (box.top - memo.lift <= page.top + VW_SLACK) {
      /* Already at the head of the page and still too tall: the next row starts the next one */
      at = r + 1;
    }
    /* Header rows that fill a page by themselves would be drawn again on every page with one
       row under them, so the table goes on as one page */
    if (memo.lift >= page.room) return null;
    if (at >= memo.rows.length || !memo.rows[at].hasAttribute("data-vw-r")) return null;
    memo.from = at;
    return { at: { r: Number(memo.rows[at].getAttribute("data-vw-r")) }, y: memo.boxes[at].top - memo.lift, row: memo.rows[at], rows: memo.rows, heads: memo.heads, nth: at };
  }
  return null;
}

/*
 * A paragraph turns at the first of its lines that runs past the paper, keeping two lines at
 * the foot of the page and two at the head of the next, as Word's widow and orphan control
 * does, or before it when fewer would stay or it is to be kept together. [memo] keeps its
 * lines for its next turn, so a long paragraph is read once, not once a page.
 */
function vwParagraphTurn(blocks, b, page, memo) {
  var el = blocks[b], lines = memo.lines || (memo.lines = vwLineBoxes(el));
  /* A blank line has nothing on it to measure, so it goes to the next page whole */
  if (!lines.length) return vwBlockTop(el) <= page.top + VW_SLACK ? null : vwTurnBefore(blocks, b, page);
  var first = memo.first || 0;
  while (first < lines.length && lines[first].top < page.top - VW_SLACK) first++;
  memo.first = first;
  var cut = first;
  var after = vwSpaceAfter(el, page);
  while (cut < lines.length && vwFitsLine(page, el, lines[cut].bottom, cut === lines.length - 1 ? after : 0, lines[cut].top)) cut++;
  if (cut >= lines.length) return null;
  var atTop = (first ? lines[first].top : vwBlockTop(el)) <= page.top + VW_SLACK;
  if ((el.getAttribute("data-vw-keep") || "").indexOf("l") >= 0) {
    cut = first;
  } else {
    if (lines.length - cut === 1 && cut - first >= 2) cut--;
    if (cut - first < 2) cut = first;
  }
  if (cut === first) {
    if (!first && !atTop) return vwTurnBefore(blocks, b, page);
    /* Already at the head of the page, so as many lines as fit stay, at least one */
    cut = first + 1;
    while (cut < lines.length && vwFitsLine(page, el, lines[cut].bottom)) cut++;
  }
  for (var k = cut; k < lines.length; k++) {
    if (!lines[k].texts.length) continue;
    var piece = lines[k].texts[0];
    return { at: { t: piece.node.vwT, o: vwLineStart(piece) + (piece.node.vwO || 0) }, y: lines[k].top, piece: piece, p: el, lines: k - first };
  }
  return null;
}

/*
 * The range of each place that uses one, kept and used again. The browser corrects every range ever
 * made for each text cut in two, so thousands of them made a long file's pages slow to cut.
 */
var vwRanges = {};
function vwSpareRange(n) {
  return vwRanges[n] || (vwRanges[n] = document.createRange());
}

/*
 * A paragraph's lines in reading order, each with the pieces of named text drawn on it, and
 * where each line's part of the paragraph starts and ends. A piece starts a new line once it
 * sits more than half its height below the line's ink, which holds where tight spacing makes
 * neighbouring lines' text overlap.
 *
 * Text is drawn half its line's spacing inside the line, so a line reaches halfway to the
 * next, and the first and last to the paragraph's edges. Measured by its text alone, a
 * double-spaced page took one line more than its paper held.
 */
function vwLineBoxes(p) {
  var lines = [], line = null, range = vwSpareRange(6);
  function add(r, piece) {
    if (!(r.height > 0)) return;
    if (!line || r.top >= line.inkTop + Math.min(line.inkBottom - line.inkTop, r.height) / 2) {
      line = { inkTop: r.top, inkBottom: r.bottom, texts: [] };
      lines.push(line);
    } else {
      line.inkTop = Math.min(line.inkTop, r.top);
      line.inkBottom = Math.max(line.inkBottom, r.bottom);
    }
    if (piece) line.texts.push(piece);
  }
  var walker = vwOwnWalker(p, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, function (el) {
    /* A drawing in the line is as tall as its box, whatever is in it; one set apart is on no line */
    if (!el.classList.contains("vw-anchor")) add(el.getBoundingClientRect(), null);
  });
  for (var node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.nodeType === 3) {
      if (!node.nodeValue) continue;
      range.selectNodeContents(node);
      var rects = range.getClientRects();
      for (var i = 0; i < rects.length; i++) {
        add(rects[i], node.vwT !== undefined ? { node: node, rect: rects[i] } : null);
      }
    } else if (/^(img|svg|canvas|br)$/i.test(node.tagName)) {
      add(node.getBoundingClientRect(), null);
    }
  }
  if (lines.length) {
    /* The rest of a paragraph a page cut in two keeps its padding and border, but no space before */
    var box = p.getBoundingClientRect(), style = getComputedStyle(p);
    var above = (parseFloat(style.paddingTop) || 0) + (parseFloat(style.borderTopWidth) || 0);
    var below = (parseFloat(style.paddingBottom) || 0) + (parseFloat(style.borderBottomWidth) || 0);
    for (var k = 0; k < lines.length; k++) {
      lines[k].top = k ? (lines[k - 1].inkBottom + lines[k].inkTop) / 2 - above : box.top;
      lines[k].bottom = k + 1 < lines.length ? (lines[k].inkBottom + lines[k + 1].inkTop) / 2 + below : box.bottom;
    }
  }
  return lines;
}

/* Where in its text a piece of a line begins: the first character drawn below the middle of the line before */
function vwLineStart(piece) {
  var node = piece.node, text = node.nodeValue, range = vwSpareRange(7);
  var mid = piece.rect.top + piece.rect.height / 2;
  function onOrAfter(o) {
    for (var k = o; k < text.length; k++) {
      range.setStart(node, k);
      range.setEnd(node, k + 1);
      var r = range.getBoundingClientRect();
      if (r.height > 0) return r.bottom > mid;
    }
    return true;
  }
  var lo = 0, hi = text.length;
  while (lo < hi) {
    var m = (lo + hi) >> 1;
    if (onOrAfter(m)) hi = m; else lo = m + 1;
  }
  /* Never between the halves of a character outside the BMP */
  var code = text.charCodeAt(lo);
  return code >= 0xDC00 && code <= 0xDFFF && lo > 0 ? lo - 1 : lo;
}

/*
 * Writes each page's number into the fields marked while it was drawn, counting as Word
 * does: on from the page before, unless a section restarts it, in the section's format
 * unless the field asks for its own.
 */
function vwNumberPages(sheets) {
  if (!(vwPages.split || vwPages.measure) || sheets.length !== vwPages.props.length) return;
  var numbers = [], sectionOf = [], sectionPages = [], found = {};
  for (var i = 0; i < sheets.length; i++) {
    var props = vwPages.props[i];
    var first = i === 0 || props !== vwPages.props[i - 1];
    var start = props.pageNumber && props.pageNumber.start;
    numbers.push(first && isFinite(start) && start !== null ? start : (i ? numbers[i - 1] + 1 : 1));
    if (first) sectionPages.push(0);
    sectionOf.push(sectionPages.length - 1);
    sectionPages[sectionPages.length - 1]++;
  }

  for (var p = 0; p < sheets.length; p++) {
    var own = vwPages.props[p].pageNumber;
    var seen = {};
    var marked = sheets[p].querySelectorAll("[data-vw-field]");
    for (var m = 0; m < marked.length; m++) {
      var said = marked[m].getAttribute("data-vw-field").split(" ");
      var text = "";
      if (said[1] === "STYLEREF") {
        text = vwStyleText(sheets, p, said[2], found);
        if (text === null) continue;
        writeText(marked[m], seen[said[0]] ? "" : text);
        seen[said[0]] = true;
        continue;
      }
      if (!seen[said[0]]) {
        seen[said[0]] = true;
        var value = said[1] === "PAGE" ? numbers[p]
          : said[1] === "NUMPAGES" ? sheets.length : sectionPages[sectionOf[p]];
        var format = said[2] !== "-" ? said[2] : said[1] === "PAGE" && own ? own.format : "";
        text = vwFormatPageNumber(value, format);
      }
      writeText(marked[m], text);
    }
  }
}

/* The first text in [el] says [text] and the rest says nothing, so the run keeps its look */
function writeText(el, text) {
  var walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  var node, done = false;
  while ((node = walker.nextNode())) {
    node.nodeValue = done ? "" : text;
    done = true;
  }
}

function vwFormatPageNumber(n, format) {
  switch (format) {
    case "lowerRoman": return roman(n).toLowerCase();
    case "upperRoman": return roman(n);
    case "lowerLetter": return letters(n).toLowerCase();
    case "upperLetter": return letters(n);
    case "numberInDash": return "- " + n + " -";
    default: return String(n);
  }
}

function roman(n) {
  if (n < 1 || n > 3999) return String(n);
  var out = "", marks = [[1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"],
    [90, "XC"], [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]];
  marks.forEach(function (m) {
    while (n >= m[0]) { out += m[1]; n -= m[0]; }
  });
  return out;
}

/* A to Z, then AA to ZZ, as Word counts in letters, but never more than 20, since a damaged
   file can start a section at a number whose letters would not fit in memory */
function letters(n) {
  if (n < 1) return String(n);
  var c = String.fromCharCode(65 + (n - 1) % 26);
  return new Array(Math.min(Math.floor((n - 1) / 26) + 1, 20) + 1).join(c);
}

/*
 * The page under the middle of the screen, told to the app for its page counter and Go to
 * page, as pdf.html does. A zoomed page's rect leaves the zoom out below about Chromium
 * 128 (see fitPageWidth in docx.js), so rects are read through vwPages.rectScale.
 */
var vwPageSent = 0;
var vwPageAskedFor = null;
var vwPageFrame = 0;

function vwSheets() {
  return document.querySelectorAll(".docx-wrapper > section.docx");
}

function vwSheetTop(sheet) {
  return sheet.getBoundingClientRect().top / (vwPages.rectScale || 1);
}

function vwPageOnScreen(sheets, vv) {
  if (vv.pageTop <= 1) return 1;
  if (vv.pageTop + vv.height >= document.documentElement.scrollHeight - 1) return sheets.length;
  var middle = vv.pageTop + vv.height / 2;
  var lo = 0, hi = sheets.length - 1, at = 0;
  while (lo <= hi) {
    var mid = (lo + hi) >> 1;
    if (vwSheetTop(sheets[mid]) + window.scrollY <= middle) { at = mid; lo = mid + 1; } else { hi = mid - 1; }
  }
  return at + 1;
}

function vwReportPage() {
  var sheets = vwSheets();
  var vv = window.visualViewport;
  if (!vwPages.settled || vwView.other() || !sheets.length || !vv || !vv.height) return;
  /* A page Go to page put on screen is named until the reader moves */
  if (vwPageAskedFor && Math.abs(vv.pageTop - vwPageAskedFor.top) > 1) vwPageAskedFor = null;
  var n = vwPageAskedFor ? vwPageAskedFor.n : vwPageOnScreen(sheets, vv);
  if (n !== vwPageSent && vwFind.post("page " + n + " " + sheets.length)) vwPageSent = n;
}

function vwSchedulePageReport() {
  if (vwPageFrame) return;
  vwPageFrame = requestAnimationFrame(function () { vwPageFrame = 0; vwReportPage(); });
}

/* At the top of the screen, or in the middle for a page too short for the middle to fall on */
function vwGoToPage(n) {
  var sheets = vwSheets();
  if (!(n >= 1 && n <= sheets.length)) return;
  var sheet = sheets[n - 1];
  var vv = window.visualViewport;
  var tall = sheet.getBoundingClientRect().height / (vwPages.rectScale || 1);
  sheet.scrollIntoView({ block: vv && tall <= vv.height / 2 ? "center" : "start" });
  vwPageAskedFor = vv ? { n: n, top: vv.pageTop } : null;
  vwReportPage();
}

function vwFollowPages() {
  window.addEventListener("scroll", vwSchedulePageReport, { passive: true });
  window.visualViewport.addEventListener("scroll", vwSchedulePageReport, { passive: true });
  window.visualViewport.addEventListener("resize", vwSchedulePageReport, { passive: true });
  vwReportPage();
}
