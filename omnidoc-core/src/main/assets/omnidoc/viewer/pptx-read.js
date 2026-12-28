"use strict";

/*
 * Reading a .pptx: its parts out of the zip, which part leads to which, and what a slide takes from
 * the layout and the master it stands on. Nothing here draws; pptx-draw.js does.
 */
var VW_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
var VW_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main";

/* The part an element names, by r:id or another such attribute */
function vwRelId(el, name) {
  name = name || "id";
  return el && (el.getAttributeNS(VW_REL, name) || el.getAttribute("r:" + name));
}

/* A deck: [zip], and the parts more than one slide uses, which are read once */
function VwDeck(zip) {
  this.zip = zip;
  this.kept = {};
  this.pictures = {};
  this.themes = {};
  this.tables = {};
  /* The number of each slide by its part, for links from one to another */
  this.slides = {};
  this.names = null;
}

/* A file in the zip; some programs write its name in letters of another size than they call it by */
VwDeck.prototype.file = function (path) {
  var hit = this.zip.file(path), names = this.names;
  if (hit) return hit;
  if (!names) {
    names = this.names = {};
    this.zip.forEach(function (name, file) { names[name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase()] = file; });
  }
  return names[path.toLowerCase()] || null;
};

VwDeck.prototype.xml = function (path) {
  var file = path && this.file(path);
  if (!file) return Promise.resolve(null);
  return file.async("string").then(function (text) {
    var doc = new DOMParser().parseFromString(text.replace(/^\uFEFF/, ""), "application/xml");
    return doc.getElementsByTagName("parsererror").length ? null : doc;
  });
};

/* What a part leads to: by its id, { path, type, out }, out being an address outside the file */
VwDeck.prototype.links = function (path) {
  return this.xml(path.replace(/([^\/]*)$/, "_rels/$1.rels")).then(function (doc) {
    var out = {};
    vwAll(doc && doc.documentElement, "Relationship").forEach(function (r) {
      var target = r.getAttribute("Target") || "", outside = r.getAttribute("TargetMode") === "External", at = path.split("/").slice(0, -1);
      if (!outside) {
        if (target.charAt(0) === "/") at = [];
        target.split("/").forEach(function (p) { if (p === "..") at.pop(); else if (p && p !== ".") at.push(p); });
        target = at.join("/");
      }
      out[r.getAttribute("Id")] = { path: target, type: (r.getAttribute("Type") || "").replace(/.*\//, ""), out: outside };
    });
    return out;
  });
};

/* A part with what it leads to: { path, xml, rels }. One many slides share is [kept] */
VwDeck.prototype.part = function (path, kept) {
  if (kept && this.kept[path]) return this.kept[path];
  var got = Promise.all([this.xml(path), path ? this.links(path) : {}]).then(function (g) {
    return { path: path, xml: g[0] && g[0].documentElement, rels: g[1] };
  });
  if (kept) this.kept[path] = got;
  return got;
};

function vwLinked(part, type) {
  for (var id in part.rels) if (part.rels[id].type === type) return part.rels[id].path;
  return null;
}

/* A master's theme, or a slide's own over it, with where the theme's pictures are */
VwDeck.prototype.theme = function (part, base) {
  var deck = this, path = vwLinked(part, base ? "themeOverride" : "theme"), key = path + "|" + (base ? base.key : "");
  if (!path && base) return Promise.resolve(base);
  if (this.themes[key]) return this.themes[key];
  return this.themes[key] = this.part(path, true).then(function (got) {
    var theme;
    if (!base) {
      theme = vwTheme(got.xml && got.xml.ownerDocument);
    } else {
      /* An override has the same lists as a theme, without the element around them, and only those it changes */
      var doc = document.implementation.createDocument(VW_DRAWING, "a:theme", null), all = doc.documentElement.appendChild(doc.createElementNS(VW_DRAWING, "a:themeElements"));
      [].forEach.call(got.xml ? got.xml.children : [], function (c) { all.appendChild(doc.importNode(c, true)); });
      var over = vwTheme(doc);
      theme = Object.assign({}, base, vwAt(all, "clrScheme") ? { colors: over.colors } : {}, vwAt(all, "fontScheme") ? { major: over.major, minor: over.minor } : {},
        vwAt(all, "fmtScheme") ? { fills: over.fills, lines: over.lines, effects: over.effects, backs: over.backs } : {});
    }
    theme.key = key;
    theme.from = path;
    return theme;
  });
};

/* Which of the theme's colours a drawing's names for them stand for */
function vwColorMap(el) {
  var map = Object.assign({}, VW_THEME_MAP);
  [].forEach.call(el ? el.attributes : [], function (a) { if (!/^xmlns/.test(a.name)) map[a.name] = a.value; });
  return map;
}

/* ---- What a slide takes from its layout and master ---- */

/* The mark that a shape fills one of the places a layout has, or null */
function vwPlaceOf(sp) {
  return vwAt(sp, "nvSpPr/nvPr/ph") || vwAt(sp, "nvPicPr/nvPr/ph") || vwAt(sp, "nvGraphicFramePr/nvPr/ph") || null;
}

function vwPlaceKind(ph) {
  var type = ph.getAttribute("type") || "body";
  return type === "ctrTitle" ? "title" : /^(subTitle|obj|body|tbl|chart|dgm|media|clipArt|pic|half)$/.test(type) ? "body" : type;
}

/* The place in [tree] that [ph] fills: by its number in a layout, else by its kind */
function vwFindPlace(tree, ph, numbered) {
  if (!ph || !tree) return null;
  var all = [].filter.call(tree.children, function (s) { return /^(sp|pic|graphicFrame)$/.test(s.localName) && vwPlaceOf(s); });
  var idx = ph.getAttribute("idx"), type = ph.getAttribute("type") || "body";
  function first(is) { return all.filter(function (s) { return is(vwPlaceOf(s)); })[0]; }
  return (numbered && idx && first(function (p) { return p.getAttribute("idx") === idx; })) ||
    first(function (p) { return (p.getAttribute("type") || "body") === type; }) ||
    (numbered && idx ? null : first(function (p) { return vwPlaceKind(p) === vwPlaceKind(ph); })) || null;
}

/* Settings that take the place of each other in a paragraph's look */
var VW_TAKE_PLACES = [/^bu(None|Char|AutoNum|Blip)$/, /^buClr(Tx)?$/, /^buSz(Tx|Pct|Pts)$/, /^buFont(Tx)?$/, VW_FILLS, /^effect(Lst|Dag)$/];

/* Lays the settings of [from] over those of [to] */
function vwOverlay(to, from) {
  if (!from) return;
  [].forEach.call(from.attributes, function (a) { to.setAttribute(a.name, a.value); });
  [].forEach.call(from.children, function (c) {
    var same = vwAt(to, c.localName);
    if (same && (c.localName === "defRPr" || /pPr$/i.test(c.localName))) { vwOverlay(same, c); return; }
    VW_TAKE_PLACES.concat(new RegExp("^" + c.localName + "$")).forEach(function (names) {
      if (names.test(c.localName)) [].slice.call(to.children).forEach(function (old) { if (names.test(old.localName)) old.remove(); });
    });
    to.appendChild(to.ownerDocument.importNode(c, true));
  });
}

/* The looks of text by level, each of [lists] over the one before it, as one list */
function vwLevels(doc, lists) {
  var out = doc.createElementNS(VW_DRAWING, "a:lstStyle");
  lists.forEach(function (list) {
    if (!list) return;
    for (var i = 1; i < 10; i++) {
      var name = "lvl" + i + "pPr", level = vwAt(out, name) || out.appendChild(doc.createElementNS(VW_DRAWING, "a:" + name));
      vwOverlay(level, vwAt(list, "defPPr"));
      vwOverlay(level, vwAt(list, name));
    }
  });
  return out;
}

/* Which part a picture was named in, kept on it when it is copied into a shape of another part */
var VW_FROM = "vw-from";

/* A shape's look over that of the places it fills, given nearest first as { el, part } */
function vwShapeProps(props, places) {
  var out = props ? props.cloneNode(true) : null;
  places.forEach(function (place) {
    var old = vwAt(place.el, "spPr");
    if (!old) return;
    function take(el) {
      if (!el) return;
      var copy = out.ownerDocument.importNode(el, true), blips = copy.getElementsByTagNameNS("*", "blip");
      [].forEach.call(blips, function (b) { if (!b.hasAttribute(VW_FROM)) b.setAttribute(VW_FROM, place.part.path); });
      out.appendChild(copy);
    }
    if (!out) out = old.cloneNode(false);
    if (!vwFillOf(out)) take(vwFillOf(old));
    ["xfrm", "ln", "effectLst"].forEach(function (name) { if (!vwAt(out, name)) take(vwAt(old, name)); });
    if (!vwAt(out, "prstGeom") && !vwAt(out, "custGeom")) take(vwAt(old, "prstGeom") || vwAt(old, "custGeom"));
  });
  return out;
}

/* A shape's style, or that of the nearest of the places it fills to have one */
function vwShapeStyle(el, places) {
  return [el].concat(places.map(function (p) { return p.el; })).map(function (s) { return vwAt(s, "style"); }).filter(Boolean)[0] || null;
}

/*
 * A shape's text with all it takes from elsewhere written into it: how its box is set, from the
 * places it fills, and how each level looks, from the deck, the master, and those places.
 */
function vwShapeText(el, ctx, places) {
  var body = vwAt(el, "txBody"), out = body.cloneNode(true), doc = out.ownerDocument, ph = vwPlaceOf(el);
  var set = vwAt(out, "bodyPr") || out.insertBefore(doc.createElementNS(VW_DRAWING, "a:bodyPr"), out.firstChild);
  var olds = places.map(function (p) { return vwAt(p.el, "txBody"); }).filter(Boolean);
  olds.forEach(function (old) {
    var s = vwAt(old, "bodyPr");
    if (!s) return;
    [].forEach.call(s.attributes, function (a) { if (!set.hasAttribute(a.name)) set.setAttribute(a.name, a.value); });
    if (!vwAt(set, "normAutofit") && !vwAt(set, "noAutofit") && !vwAt(set, "spAutoFit")) {
      ["normAutofit", "noAutofit", "spAutoFit"].forEach(function (name) { if (vwAt(s, name)) set.appendChild(doc.importNode(vwAt(s, name), true)); });
    }
    if (!vwAt(set, "prstTxWarp") && vwAt(s, "prstTxWarp")) set.appendChild(doc.importNode(vwAt(s, "prstTxWarp"), true));
  });
  var kind = ph && vwPlaceKind(ph), own = vwAt(body, "lstStyle");
  var lists = [ctx.deck.text, ph && vwAt(ctx.styles, kind === "title" ? "titleStyle" : kind === "body" ? "bodyStyle" : "otherStyle")];
  olds.slice().reverse().forEach(function (old) { lists.push(vwAt(old, "lstStyle")); });
  var levels = vwLevels(doc, lists.concat(own));
  /* The style of a shape, or of the place it fills, colours its text over the deck's plain colour for it */
  if (vwColor(vwAt(vwShapeStyle(el, places), "fontRef"), ctx.theme, null)) {
    for (var i = 1; i < 10; i++) {
      var fill = vwFillOf(vwAt(levels, "lvl" + i + "pPr/defRPr"));
      if (fill && !lists.slice(2).concat(own).some(function (list) { return vwFillOf(vwAt(list, "lvl" + i + "pPr/defRPr")); })) fill.remove();
    }
  }
  vwSetLevels(out, levels);
  return out;
}

function vwSetLevels(body, levels) {
  var old = vwAt(body, "lstStyle");
  if (old) old.parentNode.replaceChild(levels, old); else body.insertBefore(levels, vwAt(body, "bodyPr").nextSibling);
}
