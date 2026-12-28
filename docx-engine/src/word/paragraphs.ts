/*
 * What of a paragraph and a run docx-preview passes over: contextual spacing, frames and big first
 * letters, the look of a list's number, tabs written as characters, form boxes and note marks.
 */
import { VW_MARK_LOOK, vwCloseStyles } from "./styles";
import { vwAddClass, vwIsOn, vwKids, vwVal } from "./xml";

/* Whether a paragraph or a style asks for a box, so that no other document has its paragraphs looked through */
export let vwBoxed = false;

export function vwSeeBox(el: any) {
  if (vwKids(el, "pBdr").some(function (set) { return set.firstElementChild; })) vwBoxed = true;
}

/* A paragraph taken out while changes were tracked, its words and its end both, leaves no blank line where it was */
export function vwDropDeleted(body: any) {
  for (var p = body.firstElementChild, next; p; p = next) {
    next = p.nextElementSibling;
    if (p.localName !== "p" || !next || next.localName !== "p") continue;
    var props = vwKids(p, "pPr")[0], mark = props && vwKids(props, "rPr")[0];
    if (!mark || !vwKids(mark, "del").length || vwKids(props, "sectPr").length) continue;
    var left = [].some.call(p.children, function (c) {
      return !/^(pPr|del|moveFrom|bookmarkStart|bookmarkEnd|proofErr|commentRangeStart|commentRangeEnd|permStart|permEnd)$/.test(c.localName) &&
        !(c.localName === "r" && [].every.call(c.children, function (k) { return /^(rPr|fldChar|instrText|lastRenderedPageBreak)$/.test(k.localName); }));
    });
    /* A field that begins or ends in it goes on in the next */
    if (left) continue;
    if (!p.getElementsByTagName("w:fldChar").length) body.removeChild(p);
  }
}

/* [css] is the look of the paragraph's mark */
export function vwReadParagraph(el: any, para: any, css: any) {
  var set = vwKids(el, "contextualSpacing")[0], frame = vwKids(el, "framePr")[0];
  /* A list's number is drawn as the paragraph's mark is, not as its first words */
  if (css) VW_MARK_LOOK.forEach(function (k) { if (css[k] !== undefined) (para.vwMarkCss = para.vwMarkCss || {})[k] = css[k]; });
  if (set) {
    vwAddClass(para, vwIsOn(set) ? "vw-close" : "vw-apart");
    if (vwIsOn(set)) vwCloseStyles[para.styleName || ""] = true;
  }
  /* As Word's own page numbers are framed: over the text and at the middle or a side of it */
  if (frame && !vwVal(frame, "dropCap") && !vwVal(frame, "w") && /^(center|right|left|inside|outside)$/.test(vwVal(frame, "xAlign") || "")) {
    vwAddClass(para, "vw-frame");
    para.cssStyle["text-align"] = { inside: "left", outside: "right" }[vwVal(frame, "xAlign")] || vwVal(frame, "xAlign");
  }
  /* A big first letter: as many lines tall as its line says, and lowered in that without making it taller */
  if (frame && vwVal(frame, "dropCap") === "drop") {
    var mark = vwKids(el, "rPr")[0], down = mark && vwKids(mark, "position")[0], line = vwKids(el, "spacing")[0];
    vwAddClass(para, "vw-drop");
    if (line && vwVal(line, "lineRule") === "exact") para.cssStyle.height = vwVal(line, "line") / 20 + "pt";
    para.cssStyle.position = "relative";
    para.cssStyle.top = (down ? -vwVal(down) / 2 : 0) + "pt";
  }
}

export function vwReadRun(el: any, run: any) {
  var refs = 0;
  /* A note's own number, the line above the notes, and a mark the writer typed instead of a number */
  for (var c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (c.localName === "footnoteRef" || c.localName === "endnoteRef") run.children.push({ type: "vwNoteMark", vwNo: "" });
    else if (c.localName === "separator" || c.localName === "continuationSeparator") run.children.push({ type: "vwNoteRule" });
    else if (c.localName === "footnoteReference" || c.localName === "endnoteReference") {
      var ref = run.children.filter(function (n) { return n.type === c.localName; })[refs++], custom = c.getAttribute("w:customMarkFollows");
      if (ref && custom && !/^(0|false|off)$/.test(custom)) ref.vwCustom = true;
    }
  }
  var box = vwKids(el, "vwCheck")[0];
  if (box) run.children.push({ type: "vwCheck", on: box.getAttribute("on"), size: box.getAttribute("size") });
  /* A tab can be written as a character of the text, which Word draws as it does w:tab */
  if (run.children.some(function (c) { return c.type === "text" && c.text.indexOf("\t") >= 0; })) {
    var out = [];
    run.children.forEach(function (c) {
      if (c.type !== "text") { out.push(c); return; }
      c.text.split("\t").forEach(function (text, i) {
        if (i) out.push({ type: "tab" });
        if (text) out.push({ type: "text", text: text });
      });
    });
    run.children = out;
  }
}
