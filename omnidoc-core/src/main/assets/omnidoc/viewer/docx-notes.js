"use strict";

/*
 * Footnotes and endnotes as Word sets them. docx-preview lists both as a numbered list under the
 * page, without the notes' own number, the line above them, or the number style the file asks for,
 * and puts every endnote below the last page. Here each note is numbered before anything is drawn,
 * and endnotes join the text they follow, so they are cut into pages with it.
 */

function vwNoteText(n, format) {
  if (format === "chicago") {
    var mark = ["*", "\u2020", "\u2021", "\u00a7"][(n - 1) % 4];
    return new Array(Math.min(20, Math.floor((n - 1) / 4) + 1) + 1).join(mark);
  }
  return format === "none" ? "" : vwFormatPageNumber(n, format);
}

/* Every node below [node] that is one of [types], in order */
function vwNodesOf(node, types, out) {
  (node.children || []).forEach(function (c) {
    if (types.indexOf(c.type) >= 0) out.push(c);
    else vwNodesOf(c, types, out);
  });
  return out;
}

function vwNumberNotes(doc) {
  var body = doc.documentPart && doc.documentPart.body;
  if (!body || !body.children) return;
  var settings = doc.settingsPart && doc.settingsPart._xmlDocument;
  var all = docx.word.vwNoteRules(settings && settings.documentElement);
  var kinds = {
    footnoteReference: { name: "footnotePr", part: doc.footnotesPart, format: "decimal" },
    endnoteReference: { name: "endnotePr", part: doc.endnotesPart, format: "lowerRoman" }
  };
  for (var k in kinds) {
    var kind = kinds[k], notes = kind.part && kind.part.notes || [];
    kind.byId = {};
    kind.used = {};
    kind.count = null;
    kind.rule = [];
    notes.forEach(function (note) {
      if (note.noteType === "separator") kind.rule = note.children || [];
      else if (note.id != null && !note.noteType) kind.byId[note.id] = note;
    });
  }
  /* The sections, each up to the paragraph that ends it */
  var sections = [], from = 0;
  body.children.forEach(function (node, i) {
    if (node.type === "paragraph" && node.sectionProps) { sections.push({ from: from, to: i + 1, props: node.sectionProps }); from = i + 1; }
  });
  sections.push({ from: from, to: body.children.length, props: body.props });

  var atEnd = all.endnotePr.pos !== "sectEnd", waiting = [], out = [];
  sections.forEach(function (section, s) {
    var nodes = body.children.slice(section.from, section.to), said = section.props && section.props.vwNotes || {};
    var here = {};
    for (var k in kinds) {
      var kind = kinds[k], own = Object.assign({}, all[kind.name], said[kind.name]);
      here[k] = own;
      if (kind.count === null || own.numRestart === "eachSect") kind.count = (Number(own.numStart) || 1) - 1;
    }
    vwNodesOf({ children: nodes }, Object.keys(kinds), []).forEach(function (ref) {
      var kind = kinds[ref.type], own = here[ref.type], note = kind.byId[ref.id];
      if (ref.vwCustom) ref.vwNo = "";
      else {
        ref.vwNo = vwNoteText(++kind.count, own.numFmt || kind.format);
        if (ref.type === "footnoteReference" && own.numRestart === "eachPage") ref.vwEach = [own.numFmt || kind.format, Number(own.numStart) || 1];
      }
      if (!note || kind.used[ref.id]) return;
      kind.used[ref.id] = true;
      vwNodesOf(note, ["vwNoteMark"], []).forEach(function (mark) { mark.vwNo = ref.vwNo; });
      if (ref.type === "endnoteReference") waiting.push(note);
    });
    if (waiting.length && (!atEnd || s === sections.length - 1)) {
      var added = kinds.endnoteReference.rule.slice();
      waiting.forEach(function (note) {
        (note.children || []).forEach(function (p) { if (p.type === "paragraph") docx.word.vwAddClass(p, "vw-endnote"); });
        added.push.apply(added, note.children || []);
      });
      waiting = [];
      /* The paragraph that ends the section ends it below its notes */
      var last = nodes[nodes.length - 1], end = added[added.length - 1];
      if (last && last.sectionProps && end && end.type === "paragraph") {
        end.sectionProps = last.sectionProps;
        last.sectionProps = null;
      }
      nodes = nodes.concat(added);
    }
    out.push.apply(out, nodes);
  });
  body.children = out;
}

/*
 * Word's record of where its pages start says nothing of the endnotes, so where they run past the
 * foot of a page split by that record the rest goes on to a page of its own. Returns whether any did.
 */
function vwCutEndnotes() {
  var sheets = [].slice.call(vwSheets()), held = vwPages.lined;
  function over(sheet) {
    return !!sheet.querySelector(":scope > article > p .vw-note-rule") &&
      sheet.getBoundingClientRect().height > (parseFloat(getComputedStyle(sheet).minHeight) || Infinity) + VW_SLACK;
  }
  if (vwPages.props.length !== sheets.length || !sheets.some(over)) return false;
  vwTabsAgain(held);
  vwCutSheets(sheets, over);
  return true;
}

/* The line above the endnotes in the text, as its paragraph */
function vwEndnoteRule() {
  var rule = document.querySelector(".docx-wrapper > section.docx > article p:not(.vw-rule-on) .vw-note-rule");
  return rule && rule.closest("p");
}

/*
 * Where endnotes go on to another page, Word draws a line above them again, as wide as the page's
 * text. It leaves the line out when it reckons how much the page holds, so a full page runs that
 * much into its bottom margin.
 */
function vwEndnoteLines() {
  var rule = vwEndnoteRule(), before = null;
  if (!rule) return;
  [].forEach.call(vwSheets(), function (sheet) {
    var first = sheet.querySelector(":scope > article > p:first-child"), held = before;
    before = sheet;
    if (!held || !first || !first.classList.contains("vw-endnote") || first.previousElementSibling) return;
    var line = rule.cloneNode(true);
    line.removeAttribute("id");
    line.removeAttribute("data-vw-p");
    line.classList.add("vw-rule-on");
    first.before(line);
    var wide = sheet.getBoundingClientRect().width / sheet.offsetWidth || 1;
    line.parentNode.style.marginBottom = -line.getBoundingClientRect().height / wide + "px";
  });
}

/*
 * A footnote with no room left on its page goes on at the foot of the next, before that page's own,
 * and one longer than a page takes pages to itself. Returns whether it made any.
 */
function vwSplitNotes() {
  var sheets = [].slice.call(vwSheets()), on = null, added = false, over = vwPages.measure ? VW_SLACK : 48;
  /* The space after a page's last paragraph stays above its notes (vwSpaceAfter) */
  if (vwPages.measure) sheets.forEach(function (sheet) { sheet.classList.toggle("vw-noted", !!sheet.querySelector(":scope > ol[data-vw-notes]")); });
  if (!document.querySelector(".docx-wrapper > section.docx > ol[data-vw-notes]") || vwPages.props.length !== sheets.length) return false;
  /* Read before any is changed, so the pages are laid out once; only a page after one that was cut is read again */
  var full = sheets.map(function (sheet) {
    return !!sheet.querySelector(":scope > ol[data-vw-notes]") && sheet.getBoundingClientRect().height > (parseFloat(getComputedStyle(sheet).minHeight) || Infinity) + over;
  });
  for (var i = 0; i < sheets.length || on; i++) {
    if (on && (!sheets[i] || !vwTakesNotes(sheets[i], on))) {
      var above = sheets[i - 1], article = above.querySelector(":scope > article:last-of-type"), blank = article.cloneNode(false);
      var page = vwPages.newSheet(above, article.vwProps || vwPages.props[i - 1], i);
      blank.vwProps = article.vwProps;
      page.insertBefore(blank, page.querySelector(":scope > footer"));
      vwPutNotes(page, on);
      sheets.splice(i, 0, page);
      full.splice(i, 0, true);
      added = true;
    }
    on = on || full[i] ? vwCutNotes(sheets[i], over) : null;
  }
  return added;
}

function vwPutNotes(sheet, items) {
  var list = sheet.querySelector(":scope > ol[data-vw-notes]");
  if (!list) {
    list = document.createElement("ol");
    list.setAttribute("data-vw-notes", "");
    sheet.insertBefore(list, sheet.querySelector(":scope > footer"));
  }
  if (vwPages.measure) sheet.classList.add("vw-noted");
  items.slice().reverse().forEach(function (item) { list.insertBefore(item, list.firstChild); });
  return list;
}

/* Puts what is left of the notes on a page, unless it would leave no room there for text */
function vwTakesNotes(sheet, items) {
  var list = vwPutNotes(sheet, items), end = items[items.length - 1];
  if (end.getBoundingClientRect().bottom - list.getBoundingClientRect().top + VW_LEAST_BODY <= vwSheetRoom(sheet)) return true;
  items.forEach(function (item) { item.remove(); });
  if (!list.children.length) list.remove();
  return false;
}

/* Cuts what a page has no room for off the end of its notes, and returns it, or null */
function vwCutNotes(sheet, slack) {
  var list = sheet.querySelector(":scope > ol[data-vw-notes]"), blocks = vwBlocks(sheet), last = vwInked(blocks);
  if (!list || list.style.columnCount) return null;
  var over = sheet.getBoundingClientRect().height - (parseFloat(getComputedStyle(sheet).minHeight) || Infinity);
  /* Blank lines that end the text take no room on a full page (vwHideTails) */
  if (last && last < blocks.length) over -= blocks[blocks.length - 1].getBoundingClientRect().bottom - blocks[last - 1].getBoundingClientRect().bottom;
  if (!(over > slack)) return null;
  var limit = list.getBoundingClientRect().bottom - over + VW_SLACK, items = [].slice.call(list.children);
  for (var i = 0; i < items.length; i++) {
    if (items[i].getBoundingClientRect().bottom <= limit) continue;
    var kids = items[i].children, k = 0;
    while (k < kids.length - 1 && kids[k].getBoundingClientRect().bottom <= limit) k++;
    var rest = kids[k] ? vwCutNote(kids[k], limit) : null;
    if (!rest && !k) {
      /* Nothing of it fits: it goes whole, unless the page is all it could have */
      if (!i && !last) return null;
      items.slice(i).forEach(function (item) { item.classList.add("vw-note-on"); item.remove(); });
      if (!list.children.length) list.remove();
      return items.slice(i);
    }
    var on = items[i].cloneNode(false);
    vwFrom(rest || kids[k]).forEach(function (node) { on.appendChild(node); });
    var out = [on].concat(items.slice(i + 1));
    out.forEach(function (item) { item.classList.add("vw-note-on"); item.remove(); });
    return out;
  }
  return null;
}

/* Cuts a paragraph of a note at the last line above [limit], two lines at least on either side, and returns the rest */
function vwCutNote(p, limit) {
  if (p.tagName !== "P") return null;
  var line = parseFloat(getComputedStyle(p).lineHeight), box = p.getBoundingClientRect();
  if (!(line > 0)) return null;
  var all = Math.round(box.height / line), keep = Math.min(Math.floor((limit - box.top) / line), all - 2);
  if (keep < 2) return null;
  var from = box.top + (keep + 0.5) * line, walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), range = vwSpareRange(4);
  function below(node, o) {
    range.setStart(node, o);
    range.setEnd(node, o + 1);
    var r = range.getBoundingClientRect();
    return r.height > 0 && r.bottom > from;
  }
  for (var node = walker.nextNode(); node; node = walker.nextNode()) {
    var lo = 0, hi = node.nodeValue.length - 1;
    if (hi < 0 || !below(node, hi)) continue;
    while (lo < hi) { var mid = (lo + hi) >> 1; if (below(node, mid)) hi = mid; else lo = mid + 1; }
    return vwSplitParagraph(p, lo ? vwCutText(node, lo) : node, true);
  }
  return null;
}

/* Footnotes that start again on each page can only be counted once the pages are known */
function vwNotesEachPage(sheets) {
  [].forEach.call(sheets, function (sheet) {
    var refs = sheet.querySelectorAll(":scope > article [data-vw-note]"), items = sheet.querySelectorAll(":scope > ol[data-vw-notes] > li:not(.vw-note-on)"), n = 0;
    [].forEach.call(refs, function (ref, i) {
      var each = ref.getAttribute("data-vw-note").split(" ");
      if (each.length < 2) return;
      var text = vwNoteText(Number(each[1]) + n++, each[0]), mark = items[i] && items[i].querySelector("[data-vw-note-mark]");
      ref.textContent = text;
      if (mark) mark.textContent = text;
    });
  });
}
