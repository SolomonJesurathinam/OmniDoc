/*
 * The run settings docx-preview has no case for: spacing, raised text, outlines, shadows, two kinds of line at once.
 */
import { vwIsOn, vwVal } from "./xml";

/* The run settings docx-preview has no case for, as CSS. In points: Word gives spacing in
   twentieths and a position in halves */
export function vwTextEffects(el: any, values: any) {
  var lines = [], style = "", said = false;
  for (var c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (/^text(Fill|Outline)$/.test(c.localName)) vwInks.push({ values: values, el: vwKeepPlain(c) });
    if (c.localName === "ligatures") values["font-variant-ligatures"] = (vwVal(c) || "none") === "none" ? "none" : "normal";
    if (c.namespaceURI !== el.namespaceURI) continue;
    var on = vwIsOn(c), n = parseFloat(vwVal(c));
    switch (c.localName) {
      case "u":
        /* As docx-preview read it, or read again where a strike setting after it wrote over it */
        said = true;
        if (on) {
          lines.push("underline");
          var kind = vwVal(c) || "";
          style = /^double$/.test(kind) ? "double" : /^wav/.test(kind) ? "wavy" :
            /^dotted/.test(kind) ? "dotted" : /^(dash|dotD)/.test(kind) ? "dashed" : "";
        }
        break;
      case "strike":
        said = true;
        if (on) lines.push("line-through");
        break;
      case "dstrike":
        said = true;
        if (on) { lines.push("line-through"); style = "double"; }
        break;
      case "kern":
        values["font-kerning"] = n > 0 ? "normal" : "none";
        break;
      case "spacing":
        if (isFinite(n)) values["letter-spacing"] = n / 20 + "pt";
        break;
      case "position":
        delete values.verticalAlign;
        if (isFinite(n)) values["vertical-align"] = n / 2 + "pt";
        break;
      case "w":
        /* Wider or narrower letters, which a browser cannot set in running text: the room they
           take is kept, so lines still break where Word's do */
        if (isFinite(n) && n !== 100) values["--vw-stretch"] = (n / 100 - 1) * 0.5 + "em";
        break;
      case "outline":
        if (on) {
          values["-webkit-text-stroke"] = "0.9px currentcolor";
          values["-webkit-text-fill-color"] = "transparent";
        }
        break;
      case "shadow":
        if (on) values["text-shadow"] = "0.06em 0.06em 0.05em rgba(128,128,128,0.8)";
        break;
      case "emboss":
      case "imprint":
        if (on) {
          /* In its own colour over a shadow, as Word prints it */
          values["text-shadow"] = (c.localName === "emboss" ? "0.07em 0.07em" : "-0.05em -0.05em") +
            " 0 rgba(128,128,128,0.75)";
        }
    }
  }
  if (values["--vw-stretch"]) {
    values["letter-spacing"] = "calc(" + (values["letter-spacing"] || "0pt") + " + " + values["--vw-stretch"] + ")";
    delete values["--vw-stretch"];
  }
  if (said) {
    lines = lines.filter(function (line, i) { return lines.indexOf(line) === i; });
    values["text-decoration"] = lines.length ? lines.join(" ") + (style ? " " + style : "") : "none";
  }
}

/* Letters filled or outlined as shapes are: each run's settings with what the file says of them,
   kept until the theme's colours are known */
export let vwInks = [];

/* The fills and outlines met since they were last asked for */
export function vwTakeInks() {
  var met = vwInks;
  vwInks = [];
  return met;
}

/* The same for Word's own elements, whose settings carry a prefix DrawingML's do not */
export function vwKeepPlain(el: any) {
  var doc = document.implementation.createDocument(null, null, null);
  return (function copy(from) {
    var to = doc.createElement(from.localName);
    for (var i = 0; i < from.attributes.length; i++) {
      if (from.attributes[i].prefix !== "xmlns" && from.attributes[i].name !== "xmlns") to.setAttribute(from.attributes[i].localName, from.attributes[i].value);
    }
    for (var c = from.firstElementChild; c; c = c.nextElementSibling) to.appendChild(copy(c));
    return to;
  })(el);
}
