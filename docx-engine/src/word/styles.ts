/*
 * Styles as Word reads them: its defaults, what a style takes from the one it is based on, spacing between paragraphs of one style, bold that switches back, and a table style's parts.
 */
import { VW_W, vwIsOn, vwKids, vwVal } from "./xml";

/*
 * What Word goes by where a file's styles do not state the defaults, written in for docx-preview to
 * read: Calibri 11, and 8 points after a paragraph with its lines 1.08 apart. A file that states
 * some of the text's defaults has Times New Roman 10 for the rest.
 */
export function vwStateDefaults(styles: any) {
  var ns = styles.namespaceURI, doc = styles.ownerDocument;
  function add(parent, name, values?) {
    var el = parent.insertBefore(doc.createElementNS(ns, "w:" + name), null);
    for (var k in values) el.setAttributeNS(ns, "w:" + k, values[k]);
    return el;
  }
  function font(name) { return { ascii: name, hAnsi: name, cs: name }; }
  var all = vwKids(styles, "docDefaults")[0];
  if (!all) all = styles.insertBefore(doc.createElementNS(ns, "w:docDefaults"), styles.firstChild);
  var text = vwKids(all, "rPrDefault")[0], given = !!text;
  if (!text) text = add(all, "rPrDefault");
  var run = vwKids(text, "rPr")[0] || add(text, "rPr"), fonts = vwKids(run, "rFonts")[0];
  if (!fonts || !(vwVal(fonts, "ascii") || vwVal(fonts, "asciiTheme"))) {
    if (fonts) fonts.remove();
    add(run, "rFonts", font(given ? "Times New Roman" : "Calibri"));
  }
  if (!vwKids(run, "sz")[0]) add(run, "sz", { val: given ? 20 : 22 });
  if (!vwKids(all, "pPrDefault")[0]) add(add(add(all, "pPrDefault"), "pPr"), "spacing", { after: 160, line: 259, lineRule: "auto" });
}

/* A file with no styles at all goes by the same defaults */
export function vwStyleless(doc: any) {
  if (doc.stylesPart || !doc._parser) return;
  var xml = new DOMParser().parseFromString('<w:styles xmlns:w="' + VW_W + '"/>', "application/xml");
  doc.stylesPart = { styles: doc._parser.parseStylesFile(xml.documentElement) };
}

/*
 * A paragraph style that is based on none has nothing of the default one, which is drawn on every
 * paragraph: what that says and the style does not is put back to what the document starts from.
 */
export function vwRootStyles(styles: any[]) {
  var plain = styles.filter(function (s) { return s.isDefault && s.target === "p"; })[0], start = styles.filter(function (s) { return !s.id && !s.target; })[0];
  if (!plain) return;
  styles.forEach(function (style) {
    if (style.target !== "p" || style === plain || style.basedOn || !style.id) return;
    plain.styles.forEach(function (from) {
      var own = style.styles.filter(function (s) { return s.target === from.target; })[0], first = start && start.styles.filter(function (s) { return s.target === from.target; })[0];
      if (!own) style.styles.push(own = { target: from.target, values: {} });
      Object.keys(from.values).forEach(function (k) {
        if (own.values[k] !== undefined || k.charAt(0) === "$" || from.values[k] === undefined) return;
        own.values[k] = first && first.values[k] !== undefined ? first.values[k] : /^(margin|padding|text-indent)/.test(k) ? "0" : k === "line-height" ? "normal" : "inherit";
      });
    });
  });
}

/* The character styles that raise or lower their text, which docx-preview reads only on a run itself */
export let vwRaises = {};

export function vwReadRaises(styles: any) {
  var based = {}, own = {};
  vwRaises = {};
  vwKids(styles, "style").forEach(function (style) {
    var id = style.getAttribute("w:styleId"), props = vwKids(style, "rPr")[0], set = props && vwKids(props, "vertAlign")[0], base = vwKids(style, "basedOn")[0];
    if (style.getAttribute("w:type") !== "character") return;
    if (set) own[id] = { superscript: "sup", subscript: "sub" }[vwVal(set)] || "";
    if (base) based[id] = vwVal(base);
  });
  for (var id in Object.assign({}, based, own)) {
    for (var at = id, n = 0; at && n < 20 && own[at] === undefined; n++) at = based[at];
    if (at && own[at]) vwRaises[id] = own[at];
  }
}

export function vwStyleRaises(name: any) { return name && vwRaises[name] || null; }

/* What of a paragraph mark's look its list number takes, held in --vw-m-... for the rule in docx.html */
export let VW_MARK_LOOK = ["font-size", "color", "font-weight", "font-style"];

/*
 * A line spacing that gives no rule is a multiple of the line, which docx-preview takes for a
 * height, and it rounds the multiple. The gap between a border and the text it passes over.
 */
export function vwParagraphGaps(el: any, values: any) {
  var spacing = vwKids(el, "spacing")[0], line = spacing && parseFloat(vwVal(spacing, "line")), rule = spacing && vwVal(spacing, "lineRule");
  if (line > 0 && (!rule || rule === "auto")) {
    if (values["min-height"] === values["line-height"]) delete values["min-height"];
    values["line-height"] = String(Math.round(line / 240 * 1e4) / 1e4);
  }
  var set = vwKids(el, "pBdr")[0];
  for (var side = set && set.firstElementChild; side; side = side.nextElementSibling) {
    var name = { start: "left", end: "right" }[side.localName] || side.localName;
    if (!/^(top|right|bottom|left)$/.test(name)) continue;
    values["padding-" + name] = /^(none|nil)$/.test(vwVal(side) || "none") ? "0pt" : (parseFloat(vwVal(side, "space")) || 0) + "pt";
  }
}

/*
 * Each paragraph style's own tab stops and list, kept on it before drawing. Drawing merges a
 * style's settings with its base's and the base's win, as vwOutlineLevels says.
 */
export function vwStyleParagraphs(doc: any) {
  var styles = doc.stylesPart && doc.stylesPart.styles;
  if (!styles) return;
  var byId = {}, levels = (doc.numberingPart && doc.numberingPart.domNumberings) || [];
  styles.forEach(function (style) { if (style.id) byId[style.id] = style; });
  styles.forEach(function (style) {
    var chain = [];
    for (var s = style; s && chain.length < 20; s = byId[s.basedOn]) chain.push(s);
    style.vwTabs = chain.reduceRight(function (tabs, s) {
      return vwMergeTabs(tabs, s.paragraphProps && s.paragraphProps.tabs);
    }, null);
    var list = null;
    chain.forEach(function (s) {
      var own = s.paragraphProps && s.paragraphProps.numbering;
      if (!own) return;
      list = list || {};
      if (list.id == null) list.id = own.id;
      if (list.level == null) list.level = own.level;
    });
    if (list && list.id != null) {
      levels.forEach(function (level) {
        if (level.pStyleName === style.id && String(level.id) === String(list.id)) list.level = level.level;
      });
      style.vwNumbering = { id: list.id, level: list.level || 0 };
    }
  });
}

/* A paragraph's stops add to its style's, and one marked clear takes the style's at its place away */
export function vwMergeTabs(base: any, own: any) {
  if (!own || !own.length) return base;
  if (!base || !base.length) return own;
  var at = {};
  own.forEach(function (tab) { at[parseFloat(tab.position)] = true; });
  return base.filter(function (tab) { return !at[parseFloat(tab.position)]; }).concat(own);
}

/*
 * Which row and column of its style each row and cell of a table is, worked out as Word does from
 * the table's own look. docx-preview had it only from the w:cnfStyle tags Word leaves behind,
 * which other writers do not, and so drew their tables without heading or bands.
 */
export function vwTableParts(table: any, renderer: any) {
  if (!table.styleName) return;
  var look = " " + (table.className || "") + " ";
  function has(name) { return look.indexOf(" " + name + " ") >= 0; }
  var bands = { row: table.rowBandSize, col: table.colBandSize };
  for (var s = renderer.findStyle(table.styleName), n = 0; s && n < 20; s = renderer.findStyle(s.basedOn), n++) {
    if (s.vwBands) {
      bands.row = bands.row || s.vwBands.row;
      bands.col = bands.col || s.vwBands.col;
    }
  }
  var rows = (table.children || []).filter(function (row) { return row.type === "row"; });
  var columns = (table.columns || []).length;
  function band(i, size) { return Math.floor(i / (size || 1)) % 2 ? "even" : "odd"; }
  rows.forEach(function (row, r) {
    var first = has("first-row") && r === 0;
    var last = !first && has("last-row") && r === rows.length - 1;
    row.className = first ? "first-row" : last ? "last-row" :
      has("no-hband") ? "" : band(r - (has("first-row") ? 1 : 0), bands.row) + "-row";
    var col = row.gridBefore || 0;
    (row.children || []).forEach(function (cell) {
      var span = cell.span || 1;
      cell.className = has("first-col") && col === 0 ? "first-col" :
        has("last-col") && col + span >= columns ? "last-col" :
        has("no-vband") ? "" : band(col - (has("first-col") ? 1 : 0), bands.col) + "-col";
      col += span;
    });
  });
}

/*
 * A table style's parts in the order Word lays them, each over the one before: bands of columns,
 * bands of rows, the first and last columns, the first and last rows. Files list them in another
 * order, and with a column's rule weaker than a row's.
 */
export let VW_TABLE_PARTS = ["td.odd-col", "td.even-col", "tr.odd-row", "tr.even-row",
  "td.last-col", "td.first-col", "tr.last-row", "tr.first-row"];

export function vwTableStyleOrder(style: any) {
  function rank(rule) {
    var target = String(rule.target).replace(/^tr td\./, "td.");
    for (var i = 0; i < VW_TABLE_PARTS.length; i++) {
      if (target.indexOf(VW_TABLE_PARTS[i]) === 0) return i;
    }
    return -1;
  }
  style.styles = style.styles.map(function (rule, i) { return { rule: rule, rank: rank(rule), i: i }; })
    .sort(function (a, b) { return a.rank - b.rank || a.i - b.i; })
    .map(function (one) {
      var rule = one.rule;
      if (/^td\./.test(rule.target)) rule.target = "tr " + rule.target;
      else if (/^tr\.(odd|even)-row$/.test(rule.target)) rule.target += " td";
      else if (/^tr\.(odd|even)-row (p|span)$/.test(rule.target)) rule.target = rule.target.replace(" ", " td ");
      return rule;
    });
}

export function vwCssString(text: any) {
  return '"' + text.replace(/["\\\n\r\f]/g, function (c) { return "\\" + c.charCodeAt(0).toString(16) + " "; }) + '"';
}

/* The styles of the paragraphs that ask for contextual spacing themselves, for vwContextualSpacing */
export let vwCloseStyles = {};

/*
 * Word sets no space between paragraphs of a style that asks for none (w:contextualSpacing, as
 * List Paragraph does), and docx-preview reads no such setting, so it is read here, from the
 * styles' XML that vwDrawWord has docx-preview keep. Then every part's XML is let go before the
 * document is drawn, so a long one is not held twice.
 */
export function vwContextualSpacing(doc: any) {
  var styles = doc.stylesPart && doc.stylesPart._xmlDocument;
  var css = (styles ? vwContextualCss(styles) : "") + vwCloseCss();
  (doc.parts || []).forEach(function (part) { part._xmlDocument = null; });
  /* A second drawing of the same file needs the same rules, which are already in */
  if (!css || document.getElementById("vw-contextual")) return;
  var style = document.createElement("style");
  style.id = "vw-contextual";
  style.textContent = css;
  document.head.appendChild(style);
}

export function vwStyleClass(id: any) {
  /* docx-preview's class for the style, as its processStyleName makes it */
  return "p." + CSS.escape("docx_" + id.replace(/[ .]+/g, "-").replace(/[&]+/g, "and").toLowerCase());
}

/* For the paragraphs that ask for it themselves, whatever their style says */
export function vwCloseCss() {
  return Object.keys(vwCloseStyles).map(function (id) {
    var p = id ? vwStyleClass(id) : 'p:not([class*="docx_"])';
    return ".docx-wrapper " + p + " + " + p + ".vw-close { margin-top: 0 !important; }\n" +
      ".docx-wrapper " + p + ".vw-close:has(+ " + p + ") { margin-bottom: 0 !important; }\n";
  }).join("");
}

export function vwContextualCss(doc: any) {
  /* Most files set it nowhere, and walking each of a long template's styles costs the phone milliseconds */
  if (!doc.getElementsByTagNameNS(VW_W, "contextualSpacing").length) return "";
  var own = {}, basedOn = {}, done = {}, css = "";
  [].forEach.call(doc.getElementsByTagNameNS(VW_W, "style"), function (style) {
    if (style.getAttributeNS(VW_W, "type") !== "paragraph") return;
    var id = style.getAttributeNS(VW_W, "styleId");
    var base = style.getElementsByTagNameNS(VW_W, "basedOn")[0];
    if (base) basedOn[id] = base.getAttributeNS(VW_W, "val");
    var set = style.getElementsByTagNameNS(VW_W, "contextualSpacing")[0];
    if (set) own[id] = !/^(0|false|off)$/.test(set.getAttributeNS(VW_W, "val"));
  });
  function on(id, depth) {
    if (id in own) return own[id];
    return depth < 20 && id in basedOn ? on(basedOn[id], depth + 1) : false;
  }
  Object.keys(basedOn).concat(Object.keys(own)).forEach(function (id) {
    if (done[id] || !on(id, 0)) return;
    done[id] = true;
    var p = vwStyleClass(id);
    css += ".docx-wrapper " + p + " + " + p + ":not(.vw-apart) { margin-top: 0 !important; }\n" +
      ".docx-wrapper " + p + ":not(.vw-apart):has(+ " + p + ") { margin-bottom: 0 !important; }\n";
  });
  return css;
}

/*
 * Each paragraph style's outline level, kept on it as vwOutline, read before drawing. A style
 * takes the level of the one it is based on unless it sets its own, 9 for body text included.
 * Drawing merges each style's settings with its base's, but the base's level wins there, which
 * would make a style that sets body text over Heading 2 a heading, so the chain is walked here
 * while each style still holds only its own.
 */
export function vwOutlineLevels(doc: any) {
  var styles = doc.stylesPart && doc.stylesPart.styles;
  if (!styles) return;
  var byId = {};
  styles.forEach(function (style) { if (style.id) byId[style.id] = style; });
  styles.forEach(function (style) {
    var level = null;
    for (var s = style, n = 0; s && level == null && n < 20; s = byId[s.basedOn], n++) {
      level = s.paragraphProps ? s.paragraphProps.outlineLevel : null;
    }
    style.vwOutline = typeof level === "number" ? level : -1;
  });
}

/*
 * Bold and italic are switches in Word: a character style that turns one on turns it off in a
 * paragraph whose own style has it on already, as "Strong" does in a bold heading.
 */
export function vwSwitchBack(styles: any) {
  var css = "";
  function having(target, name, value) {
    return styles.filter(function (style) {
      return style.cssName && style.target === target && style.styles.some(function (rule) {
        return rule.target === "span" && rule.values[name] === value;
      });
    }).map(function (style) { return style.cssName; });
  }
  [["font-weight", "bold"], ["font-style", "italic"]].forEach(function (one) {
    var paras = having("p", one[0], one[1]), chars = having("span", one[0], one[1]);
    if (!paras.length || !chars.length) return;
    css += ":is(" + paras.map(function (p) { return "p." + CSS.escape(p); }).join(", ") + ") :is(" + chars.map(function (c) {
      c = "." + CSS.escape(c);
      return "span" + c + c + c;
    }).join(", ") + ") { " + one[0] + ": normal; }\n";
  });
  return css;
}

/* A paragraph cut in two at a page's end is a copy, whose words have to know it for theirs: a tab asks its paragraph for its stops */
function vwOwnRuns(node: any) {
  (node.children || []).forEach(function (c) {
    if (c.parent === node) return;
    c.parent = node;
    if (c.type !== "paragraph" && c.type !== "table") vwOwnRuns(c);
  });
}

/*
 * A paragraph's stops and list with its style's, before it is drawn, which hands its tabs their
 * stops: docx-preview adds the style's after.
 */
export function vwStyleParagraph(para: any, style: any) {
  vwOwnRuns(para);
  if (para.vwStyled) return;
  para.vwStyled = true;
  if (!style) return;
  para.tabs = vwMergeTabs(style.vwTabs, para.tabs) || undefined;
  if (!para.numbering && style.vwNumbering) para.numbering = style.vwNumbering;
}

/* What vwSetMarks needs to place a list's number, kept on its paragraph's element. [level] is the list's. */
export function vwKeepMark(el: any, para: any, level: any) {
  if (!level || !level.levelText || level.bullet) return;
  var own = level.rStyle && level.rStyle["font-size"];
  if (own) (para.vwMarkCss = para.vwMarkCss || {})["font-size"] = own;
  for (var k in para.vwMarkCss) el.style.setProperty("--vw-m-" + k, para.vwMarkCss[k]);
  el.classList.add("vw-mark");
  el.vwMark = { jc: level.vwJc, suff: level.suff, tabs: para.tabs };
}

/*
 * Marks each paragraph drawn with an outline level of 0 to 8 as data-vw-outline: its own level, a
 * paragraph's setting outranking its style's as in Word, else its style's (vwOutlineLevels). Some
 * writers set the level on each heading paragraph and on no style at all.
 */
export function vwMarkOutline(el: any, para: any, style: any) {
  var level = typeof para.outlineLevel === "number" ? para.outlineLevel : style ? style.vwOutline : -1;
  if (level >= 0 && level <= 8) el.setAttribute("data-vw-outline", level);
}
