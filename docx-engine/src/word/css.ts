/*
 * Style values as Word means them: its line spacing is a multiple of the font's own line.
 */

/* A font not listed gets about the middle of Word's common ones; docx.html falls back to the same */
const VW_LINE = 1.2;

/* The line of a font, by its family, where the viewer has no table of them */
function VW_ONE_LINE(family: string) { return String(VW_LINE); }

/*
 * A copy of docx-preview's style values with its line spacing moved into the properties the rule
 * in docx.html draws each line from: --vw-m for "auto", --vw-lh for "exact" and "atLeast", and
 * --vw-f, the line of the font in use. "atLeast" came out as the size plus the minimum.
 */
export function vwWordValues(values: any, lineOf = VW_ONE_LINE) {
  var out = {}, k, at;
  for (k in values) out[k] = values[k];
  var lh = out["line-height"];
  if (lh !== undefined) {
    delete out["line-height"];
    /* A line of a set height makes no room for its list number */
    out["--vw-m-room"] = /pt$/.test(lh) ? "0" : "1";
    if ((at = /^calc\(100% \+ (.+)\)$/.exec(lh))) {
      out["--vw-lh"] = "max(" + at[1] + ", calc(var(--vw-f, " + VW_LINE + ") * 1em))";
    } else if (/^\d*\.?\d+$/.test(lh)) {
      out["--vw-m"] = lh;
      out["--vw-lh"] = "initial";
    } else {
      out["--vw-lh"] = lh;
      if (out["min-height"] === lh) delete out["min-height"];
    }
  }
  if (out["text-align"] !== undefined) out["--vw-squeeze"] = out["text-align"] === "justify" ? "1" : "0";
  /* The line of the font for words that run from the right goes with that font (parseFont) */
  if (out["--vw-cs"] !== undefined) out["--vw-csf"] = lineOf(out["--vw-cs"]);
  var other = /^var\(--vw-cs, (.*)\)$/.exec(out["font-family"] || "");
  if (other) out["--vw-f"] = "var(--vw-csf, " + (other[1] === "inherit" ? "inherit" : lineOf(other[1])) + ")";
  else if (out["font-family"] !== undefined) out["--vw-f"] = lineOf(out["font-family"]);
  for (k in values) {
    var theme = /^--docx-(\w+)-font$/.exec(k);
    if (theme) out["--vw-f-" + theme[1].toLowerCase()] = lineOf(values[k]);
  }
  return out;
}

/* The paragraphs a rule for runs is about: their blank lines and struts take its font, as a mark does */
export function vwMarkSelector(selector: any) {
  var marks = [];
  String(selector).split(",").forEach(function (one) {
    var m = /^(.*\S)\s+span$/.exec(one.trim());
    if (m) marks.push(/(^|\s)p(\.[\w-]+)*$/.test(m[1]) ? m[1] : m[1] + " p");
  });
  return marks.join(", ");
}

/* A paragraph's or run's own formatting, as the h hook builds it; returns the custom properties
   to set once the element exists, since docx-preview assigns its style object property by property */
export function vwWordElement(spec: any, lineOf = VW_ONE_LINE) {
  if (!spec || (spec.tagName !== "p" && spec.tagName !== "span") || !spec.style || typeof spec.style !== "object") {
    return null;
  }
  var v = vwWordValues(spec.style, lineOf), custom = null;
  for (var k in v) {
    if (k.lastIndexOf("--", 0) === 0) {
      (custom = custom || {})[k] = v[k];
      delete v[k];
    }
  }
  spec.style = v;
  return custom;
}

/*
 * A browser starts each line with an empty box in the paragraph's own font, which docx-preview
 * leaves at the page's default, so a line of 11pt text stood 12pt tall. Word has no such box, so
 * the paragraph takes its first run's font, or for a blank line the size Word gave its mark.
 */
export function vwStrutAsText(el: any, para: any) {
  var spans = el.getElementsByTagName("span");
  for (var i = 0; i < spans.length; i++) {
    var run = spans[i];
    if (!run.textContent || run.getElementsByTagName("span").length || run.closest(".vw-draw")) continue;
    for (var at = run; at && at !== el; at = at.parentNode) {
      if (!at.style) continue;
      if (at.style.fontFamily && !el.style.fontFamily) el.style.fontFamily = at.style.fontFamily;
      if (at.style.fontSize && !el.style.fontSize) el.style.fontSize = at.style.fontSize;
      var f = at.style.getPropertyValue("--vw-f");
      if (f && !el.style.getPropertyValue("--vw-f")) el.style.setProperty("--vw-f", f);
    }
    return;
  }
  if (para.runProps && para.runProps.fontSize) el.style.fontSize = para.runProps.fontSize;
}

function vwCan(selector) { return !!window.CSS && CSS.supports("selector(" + selector + ")"); }

/* A rule's selector, kept to the text it is about in Word */
export function vwRuleSelector(selector: any) {
  selector = String(selector);
  if (vwCan("a:not(:where(b c))")) {
    /* A paragraph style's look stops at a text box in it, whose text has styles of its own */
    var m = /^p\.([^\s,.:>]+) span$/.exec(selector);
    /* A character style's rule is made stronger than its paragraph's and its table's, which it goes over in Word */
    var own = /^span(\.[^\s,.:>]+)$/.exec(selector);
    if (own) selector += own[1] + own[1];
    if (m) selector += ":not(:where(p." + m[1] + " .vw-words span)), :where(.vw-words) " + selector;
  }
  /* A table style's rules reach its own table's cells, and not those of a table inside one of them */
  if (vwCan("a:where(b > c)")) {
    var inside = { td: "", p: " > p", span: " > p *" };
    var t = /^(table\.[^\s,.:>]+)(?:\.[^\s,>]+)?(?:\s[^,]*)?\s(td|p|span)(\.[\w-]+)?$/.exec(selector);
    if (t) selector += ":where(" + t[1] + " > tr > td" + inside[t[2]] + ")";
  }
  return selector;
}
