"use strict";

/*
 * Word's equations, drawn by KaTeX. docx-preview turns them into MathML, which needs a font made
 * for mathematics to stretch its brackets and roots, and Android has none; KaTeX brings its own.
 * Each equation is written out as TeX here, and one KaTeX refuses is drawn as docx-preview would.
 */

/* Whether the file has any equation, so a file without one does not load KaTeX */
var vwMathMet = false;
var vwMathReady = null;
/* The document's own rules for equations, from its settings: where they stand and where limits go */
var vwMathRules = { jc: "centerGroup", int: "subSup", nary: "undOvr" };

function vwLoadMath() {
  if (vwMathReady) return vwMathReady;
  vwMathReady = new Promise(function (resolve, reject) {
    var left = 2, css = document.createElement("link"), js = document.createElement("script");
    css.rel = "stylesheet";
    css.href = "lib/katex/katex.min.css";
    js.src = "lib/katex/katex.min.js";
    css.onload = js.onload = function () { if (--left === 0) resolve(css.sheet); };
    css.onerror = js.onerror = reject;
    document.head.appendChild(css);
    document.head.appendChild(js);
  }).then(function (sheet) {
    /* The formulas are made of elements of their own name, see vwMathHtml, so the rules that name a span are said again for them */
    for (var i = sheet.cssRules.length - 1; i >= 0; i--) {
      var rule = sheet.cssRules[i];
      if (/>\s*span/.test(rule.selectorText || "")) {
        sheet.insertRule(rule.cssText.replace(/>\s*span/g, ">vw-m"), i + 1);
      }
    }
    /* Pages are measured with the fonts in */
    return Promise.all(["KaTeX_Main", "italic 16px KaTeX_Math", "KaTeX_AMS", "KaTeX_Size1", "KaTeX_Size2", "KaTeX_Size3", "KaTeX_Size4"].map(function (f) {
      return document.fonts.load(/ /.test(f) ? f : "16px " + f);
    }));
  }).catch(function (e) { console.warn("docx-math: KaTeX not loaded", e); });
  return vwMathReady;
}

function vwMathSettings(doc) {
  var root = doc.settingsPart && doc.settingsPart._xmlDocument, set = root && root.documentElement && vwKids(root.documentElement, "mathPr")[0];
  function read(name, or) { var el = set && vwKids(set, name)[0]; return el && vwMathVal(el) || or; }
  vwMathRules = { jc: read("defJc", "centerGroup"), int: read("intLim", "subSup"), nary: read("naryLim", "undOvr") };
}

function vwMathVal(el) {
  for (var i = 0; el && i < el.attributes.length; i++) if (el.attributes[i].localName === "val") return el.attributes[i].value;
  return null;
}

function vwMathOn(el) { return !!el && !/^(0|false|off)$/.test(vwMathVal(el) || "1"); }

/* The setting [name] of an equation's part, from its own properties */
function vwMathProp(el, name) {
  var props = vwKids(el, el.localName + "Pr")[0];
  return props ? vwKids(props, name)[0] || null : null;
}

/* The setting's value; [or] where it is left out */
function vwMathSet(el, name, or) {
  var set = vwMathProp(el, name);
  if (!set) return or;
  var v = vwMathVal(set);
  return v === null ? or : v;
}

var VW_TEX_CHAR = {
  "\\": "\\backslash ", "{": "\\{", "}": "\\}", "$": "\\$", "%": "\\%", "_": "\\_", "~": "\\sim ", "^": "\\hat{}",
  "'": "{'}", "\"": "\\text{\"}", " ": "\\ ", "\u00a0": "\\ ", "\u2009": "\\,", "\u2005": "\\:", "\u2004": "\\;", "\u2003": "\\quad ",
  "\u200a": "\\,", "\u2002": "\\enspace ", "\u205f": "\\:", "\u200b": "", "\u2061": "", "\u2062": "", "\u2063": "", "\u2064": "",
  "\u2219": "\\cdot ", "\u22c5": "\\cdot ", "\u2212": "-", "\u2032": "{'}", "\u2033": "{''}", "\u2016": "\\Vert ", "\u2026": "\\ldots ", "\u22ef": "\\cdots ",
  "\u210f": "\\hbar ", "\u2260": "\\neq "
};

var VW_TEX_FACE = { "double-struck": "\\mathbb", script: "\\mathscr", fraktur: "\\mathfrak", "sans-serif": "\\mathsf", monospace: "\\mathtt" };

/* A run's text: letters take the run's face, signs keep the spaces their kind has around them */
function vwMathRun(el) {
  var props = vwKids(el, "rPr"), own = null, word = null, out = "";
  props.forEach(function (p) { if (/math/i.test(p.namespaceURI)) own = p; else word = p; });
  var text = "";
  for (var c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (c.localName === "t") text += c.textContent;
    else if (c.localName === "br") text += "\n";
    else if (c.localName === "tab") text += "\u2003";
    else if (c.localName === "sym") text += vwMathSymbol(c);
  }
  var nor = own && vwMathOn(vwKids(own, "nor")[0]);
  var sty = own && vwMathVal(vwKids(own, "sty")[0]), scr = own && vwMathVal(vwKids(own, "scr")[0]);
  if (nor) {
    var bold = word && vwMathOn(vwKids(word, "b")[0]), slant = word && vwMathOn(vwKids(word, "i")[0]);
    out = text.replace(/\n/g, " ").replace(/[\\{}$%_#&~^]/g, function (ch) {
      return ch === "\\" ? "\\textbackslash " : ch === "~" ? "\\textasciitilde " : ch === "^" ? "\\textasciicircum " : "\\" + ch;
    });
    out = (bold ? "\\textbf{" : slant ? "\\textit{" : "\\text{") + out + "}";
  } else {
    var face = VW_TEX_FACE[scr] || { p: "\\mathrm", b: "\\mathbf", bi: "\\boldsymbol" }[sty];
    (text.match(/[A-Za-z\u0391-\u03a9]+|[0-9]+(?:[.,][0-9]+)*|[\ud800-\udbff][\udc00-\udfff]|[^]/g) || []).forEach(function (bit) {
      if (bit === "&") { out += "\u0002"; return; }
      if (bit === "#") { out += "\u0001"; return; }
      if (bit === "\n") { out += "\u0003"; return; }
      /* Word slants capital Greek letters, as it does all letters */
      var letters = /^[A-Za-z0-9\u0391-\u03a9\u03b1-\u03c9]/.test(bit);
      var tex = VW_TEX_CHAR[bit] !== undefined ? VW_TEX_CHAR[bit] : bit;
      if (letters && face) tex = face + "{" + bit + "}";
      else if (/^[\u0391-\u03a9]/.test(bit)) tex = "\\mathit{" + bit + "}";
      out += tex;
    });
  }
  var colour = word && vwKids(word, "color")[0], hex = colour && vwMathVal(colour);
  return hex && /^[0-9a-f]{6}$/i.test(hex) && out && !/[\u0001-\u0003]/.test(out) ? "\\textcolor{#" + hex + "}{" + out + "}" : out;
}

function vwMathSymbol(el) {
  var code = 0;
  for (var i = 0; i < el.attributes.length; i++) if (el.attributes[i].localName === "char") code = parseInt(el.attributes[i].value, 16);
  return code && (code < 0xf000 || code > 0xf0ff) ? String.fromCharCode(code) : "";
}

var VW_TEX_NARY = {
  "\u2211": "\\sum", "\u220f": "\\prod", "\u2210": "\\coprod", "\u222b": "\\int", "\u222c": "\\iint", "\u222d": "\\iiint",
  "\u222e": "\\oint", "\u222f": "\\oiint", "\u2230": "\\oiiint", "\u22c3": "\\bigcup", "\u22c2": "\\bigcap", "\u22c1": "\\bigvee",
  "\u22c0": "\\bigwedge", "\u2a01": "\\bigoplus", "\u2a02": "\\bigotimes", "\u2a00": "\\bigodot", "\u2a04": "\\biguplus", "\u2a06": "\\bigsqcup"
};

var VW_TEX_FENCE = {
  "(": "(", ")": ")", "[": "[", "]": "]", "{": "\\{", "}": "\\}", "|": "|", "/": "/", "\\": "\\backslash",
  "\u2016": "\\Vert", "\u2225": "\\Vert", "\u2223": "|", "\u27e8": "\\langle", "\u27e9": "\\rangle", "\u2329": "\\langle", "\u232a": "\\rangle", "<": "\\langle", ">": "\\rangle",
  "\u2308": "\\lceil", "\u2309": "\\rceil", "\u230a": "\\lfloor", "\u230b": "\\rfloor", "\u2191": "\\uparrow", "\u2193": "\\downarrow", "\u2195": "\\updownarrow"
};

/* [narrow, wide]: the mark over one letter, and over more */
var VW_TEX_ACCENT = {
  "\u0300": ["\\grave"], "\u0301": ["\\acute"], "\u0302": ["\\hat", "\\widehat"], "\u0303": ["\\tilde", "\\widetilde"], "\u0304": ["\\bar", "\\overline"],
  "\u0305": ["\\bar", "\\overline"], "\u0306": ["\\breve"], "\u0307": ["\\dot"], "\u0308": ["\\ddot"], "\u030a": ["\\mathring"], "\u030c": ["\\check", "\\widecheck"],
  "\u20db": ["\\dddot"], "\u20dc": ["\\ddddot"], "\u20d7": ["\\vec", "\\overrightarrow"], "\u20d6": ["\\overleftarrow"], "\u20e1": ["\\overleftrightarrow"],
  "\u20d1": ["\\overrightharpoon"], "\u20d0": ["\\overleftharpoon"], "^": ["\\hat", "\\widehat"], "~": ["\\tilde", "\\widetilde"], "\u00af": ["\\bar", "\\overline"]
};

var VW_TEX_GROUP = {
  "\u23df": "\\underbrace", "\u23de": "\\overbrace", "\u23dd": "\\undergroup", "\u23dc": "\\overgroup", "\u2192": "\\xrightarrow", "\u2190": "\\xleftarrow",
  "\u2194": "\\xleftrightarrow", "\u21d2": "\\xRightarrow", "\u21d0": "\\xLeftarrow", "\u21d4": "\\xLeftrightarrow"
};

function vwTexFence(ch) { return ch === "" ? "." : VW_TEX_FENCE[ch] || "."; }

/* The parts of [el] one after the other */
function vwMathAll(el) {
  var out = "";
  for (var c = el && el.firstElementChild; c; c = c.nextElementSibling) out += vwMathTex(c);
  return out;
}

/* The part of [el] called [name], held together */
function vwMathPart(el, name) { return "{" + vwMathAll(vwKids(el, name)[0]) + "}"; }

function vwMathTex(el) {
  var e, chr, out, lim;
  switch (el.localName) {
    case "r": return vwMathRun(el);
    case "f":
      var a = vwMathPart(el, "num"), b = vwMathPart(el, "den");
      switch (vwMathSet(el, "type", "bar")) {
        case "lin": return "{" + a + "/" + b + "}";
        case "skw": return "{{}^{" + a + "}\\!/_{\\!" + b + "}}";
        case "noBar": return "\\genfrac{}{}{0pt}{}" + a + b;
        default: return "\\frac" + a + b;
      }
    case "rad":
      var deg = vwKids(el, "deg")[0];
      return "\\sqrt" + (deg && deg.firstElementChild && !vwMathOn(vwMathProp(el, "degHide")) ? "[" + vwMathPart(el, "deg") + "]" : "") + vwMathPart(el, "e");
    case "sSup": return vwMathPart(el, "e") + "^" + vwMathPart(el, "sup");
    case "sSub": return vwMathPart(el, "e") + "_" + vwMathPart(el, "sub");
    case "sSubSup": return vwMathPart(el, "e") + "_" + vwMathPart(el, "sub") + "^" + vwMathPart(el, "sup");
    case "sPre": return "{{}_" + vwMathPart(el, "sub") + "^" + vwMathPart(el, "sup") + vwMathPart(el, "e") + "}";
    case "nary":
      chr = vwMathSet(el, "chr", vwMathProp(el, "chr") ? "" : "\u222b");
      var whole = /[\u222b-\u2233]/.test(chr);
      lim = vwMathSet(el, "limLoc", whole ? vwMathRules.int : vwMathRules.nary);
      out = chr ? (VW_TEX_NARY[chr] || "\\mathop{" + (VW_TEX_CHAR[chr] || chr) + "}") + (lim === "undOvr" ? "\\limits" : "\\nolimits") : "{}";
      if (!vwMathOn(vwMathProp(el, "subHide"))) out += "_" + vwMathPart(el, "sub");
      if (!vwMathOn(vwMathProp(el, "supHide"))) out += "^" + vwMathPart(el, "sup");
      return out + vwMathPart(el, "e");
    case "d":
      var parts = vwKids(el, "e").map(vwMathAll), sep = vwMathSet(el, "sepChr", vwMathProp(el, "sepChr") ? "" : "|");
      var open = vwMathSet(el, "begChr", vwMathProp(el, "begChr") ? "" : "("), close = vwMathSet(el, "endChr", vwMathProp(el, "endChr") ? "" : ")");
      sep = sep === "|" || VW_TEX_FENCE[sep] ? "\\middle" + VW_TEX_FENCE[sep] + " " : VW_TEX_CHAR[sep] || sep;
      /* Held together, or KaTeX parts a function's name from its brackets */
      return "{\\left" + vwTexFence(open) + " " + parts.join(sep) + "\\right" + vwTexFence(close) + "}";
    case "m": return vwMathMatrix(el);
    case "eqArr": return vwMathRows(el);
    case "func":
      var name = vwKids(el, "fName")[0], only = name && name.children.length === 1 ? name.firstElementChild : null;
      /* A limit under the name goes under the whole of it */
      if (only && /^lim(Low|Upp)$/.test(only.localName)) return vwMathTex(only) + vwMathPart(el, "e");
      return "\\mathop" + vwMathPart(el, "fName") + "\\nolimits " + vwMathPart(el, "e");
    case "limLow": return "\\mathop" + vwMathPart(el, "e") + "\\limits_" + vwMathPart(el, "lim");
    case "limUpp": return "\\mathop" + vwMathPart(el, "e") + "\\limits^" + vwMathPart(el, "lim");
    case "acc":
      chr = VW_TEX_ACCENT[vwMathSet(el, "chr", "\u0302")] || ["\\hat"];
      e = vwKids(el, "e")[0];
      return (e && e.textContent.trim().length > 1 && chr[1] || chr[0]) + vwMathPart(el, "e");
    case "bar": return (vwMathSet(el, "pos", "bot") === "top" ? "\\overline" : "\\underline") + vwMathPart(el, "e");
    case "groupChr":
      chr = vwMathSet(el, "chr", "\u23df");
      var top = vwMathSet(el, "pos", "bot") === "top";
      out = VW_TEX_GROUP[chr];
      if (!out) return (top ? "\\overset{" : "\\underset{") + (VW_TEX_CHAR[chr] || chr) + "}" + vwMathPart(el, "e");
      return /^\\x/.test(out) && top ? out + "[" + vwMathPart(el, "e") + "]{}" : out + vwMathPart(el, "e");
    case "borderBox": return "\\boxed" + vwMathPart(el, "e");
    case "phant":
      return vwMathProp(el, "show") && !vwMathOn(vwMathProp(el, "show")) ? "\\phantom" + vwMathPart(el, "e") : vwMathPart(el, "e");
    case "box": return vwMathPart(el, "e");
    /* What wraps other parts without being one: a change someone made, a tag, a content control */
    case "ins": case "moveTo": case "smartTag": case "sdt": case "sdtContent": case "hyperlink": case "oMath": case "customXml":
    case "e": case "num": case "den": case "sub": case "sup": case "deg": case "lim": case "fName":
      return vwMathAll(el);
    default: return "";
  }
}

function vwMathMatrix(el) {
  var cols = [];
  vwKids(vwKids(el, "mPr")[0] || el, "mcs").forEach(function (set) {
    vwKids(set, "mc").forEach(function (mc) {
      var pr = vwKids(mc, "mcPr")[0], n = pr && Number(vwMathVal(vwKids(pr, "count")[0])) || 1, jc = pr && vwMathVal(vwKids(pr, "mcJc")[0]) || "center";
      for (; n > 0 && cols.length < 64; n--) cols.push(jc.charAt(0));
    });
  });
  var rows = vwKids(el, "mr").map(function (row) { return vwKids(row, "e").map(vwMathAll).join("&"); }).join("\\\\");
  if (!cols.length || cols.every(function (c) { return c === "c"; })) return "\\begin{matrix}" + rows + "\\end{matrix}";
  return "\\!\\begin{array}{" + cols.join("") + "}" + rows + "\\end{array}\\!";
}

/* Equations one under the other, lined up where the document says; rows that say nowhere are centred */
function vwMathRows(el) {
  var rows = vwKids(el, "e").map(vwMathAll);
  /* An equation and its number: "E = mc²#(1)" */
  if (rows.length === 1 && rows[0].indexOf("\u0001") >= 0) return rows[0];
  var lined = rows.some(function (r) { return r.indexOf("\u0002") >= 0; });
  rows = rows.map(function (r) { return r.replace(/\u0002/g, "&").replace(/\u0001/g, "\\#"); });
  return lined ? "\\begin{aligned}" + rows.join("\\\\") + "\\end{aligned}" : "\\begin{gathered}" + rows.join("\\\\") + "\\end{gathered}";
}

/* An equation read from the file: its lines, each with its number if it has one, and the size it is written in */
function vwReadMath(el) {
  var para = el.localName === "oMathPara", lines = [];
  (para ? vwKids(el, "oMath") : [el]).forEach(function (one) {
    vwMathAll(one).split("\u0003").forEach(function (tex) {
      var at = tex.indexOf("\u0001"), tag = at >= 0 ? tex.slice(at + 1) : "";
      if (at >= 0) tex = tex.slice(0, at);
      lines.push({ tex: tex.replace(/\u0002/g, ""), tag: tag.replace(/[\u0001\u0002]/g, "") });
    });
  });
  var sz = el.getElementsByTagNameNS("*", "sz")[0], jc = para && vwMathVal(vwKids(vwKids(el, "oMathParaPr")[0] || el, "jc")[0]);
  var size = sz && sz.parentNode.localName === "rPr" ? Number(vwMathVal(sz)) / 2 : 0;
  return { para: para, jc: jc || "", lines: lines.filter(function (l) { return l.tex || l.tag; }), size: size > 0 && size < 400 ? size : 0 };
}

/*
 * KaTeX's drawing, made of vw-m elements in place of its spans: a paragraph's style sets the size
 * and font of every span in it, which would undo the sizes KaTeX gives its own.
 */
function vwMathHtml(tex, display) {
  return katex.renderToString((display ? "\\displaystyle " : "") + tex, {
    output: "html", throwOnError: true, strict: "ignore", maxSize: 20, maxExpand: 1000
  }).replace(/<(\/?)span\b/g, "<$1vw-m");
}

function vwDrawMath(math) {
  var el = document.createElement("vw-eq");
  if (math.size) el.style.fontSize = math.size + "pt";
  if (math.para) {
    var jc = math.jc || vwMathRules.jc;
    el.className = "vw-eq-own";
    el.style.textAlign = jc === "left" || jc === "right" ? jc : "center";
  }
  math.lines.forEach(function (line) {
    var row = document.createElement("vw-m");
    row.className = line.tag ? "vw-eq-line vw-eq-numbered" : "vw-eq-line";
    row.innerHTML = vwMathHtml(line.tex, math.para);
    if (line.tag) {
      var tag = document.createElement("vw-m");
      tag.className = "vw-eq-tag";
      tag.innerHTML = vwMathHtml(line.tag, false);
      row.appendChild(tag);
    }
    el.appendChild(row);
  });
  return el;
}

/* The children of [el] called [name] in its own language: a run's look in Word's or a slide's own has the same name */
function vwKids(el, name) {
  return vwAll(el, name).filter(function (c) { return c.namespaceURI === el.namespaceURI; });
}

/* Called by the engine with each equation it reads */
function vwMeetMath(el) {
  var math = vwReadMath(el);
  vwMathMet = true;
  return math;
}

/* An equation is drawn by KaTeX where the page has it, else in the engine's own MathML */
function vwDrawEquations(renderer) {
  var renderElement = renderer.renderElement;
  renderer.renderElement = function (node) {
    if (node.vwMath && typeof katex !== "undefined") {
      try {
        return node.vwMath.lines.length ? vwDrawMath(node.vwMath) : null;
      } catch (e) {
        console.warn("docx-math: equation drawn without KaTeX", e);
      }
    }
    return renderElement.apply(this, arguments);
  };
}
