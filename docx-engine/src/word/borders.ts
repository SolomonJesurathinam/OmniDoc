/*
 * What a section says of its borders and notes, and how Word draws the kinds of line.
 */
import { vwKids, vwVal } from "./xml";

/* What docx-preview passes over in a section: where its border is measured from, and on which pages it goes */
export function vwSectionRules(sectPr: any, props: any) {
  var margins = props && props.pageMargins;
  if (margins) {
    /* Word's own distance for a header or footer the file gives none */
    margins.header = margins.header || "36pt";
    margins.footer = margins.footer || "36pt";
  }
  if (sectPr && props) props.vwNotes = vwNoteRules(sectPr);
  var set = sectPr && vwKids(sectPr, "pgBorders")[0];
  if (!set || !props || !props.pageBorders) return;
  props.pageBorders.vw = { from: vwVal(set, "offsetFrom") || "text", on: vwVal(set, "display") || "allPages", back: vwVal(set, "zOrder") === "back" };
}

/* What a section or the settings say of notes, under footnotePr and endnotePr */
export function vwNoteRules(el: any) {
  var out = {};
  ["footnotePr", "endnotePr"].forEach(function (name) {
    var set = el && vwKids(el, name)[0], rules = {};
    if (set) ["numFmt", "numStart", "numRestart", "pos"].forEach(function (k) {
      var one = vwKids(set, k)[0];
      if (one) rules[k] = vwVal(one);
    });
    out[name] = rules;
  });
  return out;
}

/*
 * The lines of a border from its top or left: [how thick, the gap after it]..., in points. Word
 * draws a thin line beside a thick one three quarters of a point wide.
 */
export function vwBorderLines(type: any, size: any) {
  var thin = 0.75, gap = /Large/.test(type) ? Math.max(1.5, size) : /Medium/.test(type) ? size / 2 : thin;
  if (/Medium/.test(type)) thin = Math.max(thin, size / 2);
  if (/^(double|doubleWave)$/.test(type)) return [[size, size], [size, 0]];
  if (type === "triple") return [[size, size], [size, size], [size, 0]];
  if (/^thinThickThin/.test(type)) return [[thin, gap], [size, gap], [thin, 0]];
  if (/^thinThick/.test(type)) return [[thin, gap], [size, 0]];
  if (/^thickThin/.test(type)) return [[size, gap], [thin, 0]];
  return [[size, 0]];
}

export function vwBorderDash(type: any) {
  if (/^(dashed|dashSmallGap|dotDash|dashDotStroked)$/.test(type)) return "dashed";
  return /^(dotted|dotDotDash)$/.test(type) ? "dotted" : "solid";
}
