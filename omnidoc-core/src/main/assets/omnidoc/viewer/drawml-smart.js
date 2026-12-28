"use strict";

/*
 * SmartArt. Office saves beside a diagram's data the shapes it last drew it with, already placed,
 * and those are drawn as they are. A file made by another program can lack them; its diagram is
 * then laid out here by the kind it is of: a tree, a ring, a row of steps, a pyramid or a list.
 */

/* The shapes of a saved drawing [w] by [h] points, onto [box] */
function vwDrawSmart(xml, box, how) {
  function each(tree) {
    for (var el = tree && tree.firstElementChild; el; el = el.nextElementSibling) {
      if (el.localName === "sp") shape(el);
      else if (el.localName === "grpSp") each(el);
    }
  }
  function place(x, turn) {
    var off = vwAt(x, "off"), ext = vwAt(x, "ext"), w = vwNum(ext, "cx", 0) / VW_EMU, h = vwNum(ext, "cy", 0) / VW_EMU;
    var el = document.createElement("div");
    el.style.cssText = "position:absolute;left:" + vwR(vwNum(off, "x", 0) / VW_EMU) + "pt;top:" + vwR(vwNum(off, "y", 0) / VW_EMU) + "pt;width:" + vwR(w) + "pt;height:" + vwR(h) + "pt" +
      (turn % 360 ? ";transform:rotate(" + vwR(turn % 360) + "deg)" : "");
    box.appendChild(el);
    return { el: el, w: w, h: h };
  }
  function shape(el) {
    var props = vwAt(el, "spPr"), x = vwAt(props, "xfrm"), style = vwAt(el, "style"), body = vwAt(el, "txBody");
    if (!x) return;
    var turn = vwNum(x, "rot", 0) / 60000, at = place(x, turn), svg = vwDrawShape(props, style, at.w, at.h, how).svg;
    var across = vwYes(x.getAttribute("flipH")), over = vwYes(x.getAttribute("flipV"));
    if (across || over) svg.style.transform = "scale(" + (across ? -1 : 1) + "," + (over ? -1 : 1) + ")";
    at.el.appendChild(svg);
    /* The words have a box of their own, turned on from the shape's turn */
    var own = vwAt(el, "txXfrm") || x, to = body && { w: vwNum(vwAt(own, "ext"), "cx", 0) / VW_EMU, h: vwNum(vwAt(own, "ext"), "cy", 0) / VW_EMU };
    var words = body && vwDrawText(body, style, to.w, to.h, how);
    if (words) place(own, turn + (own === x ? 0 : vwNum(own, "rot", 0) / 60000)).el.appendChild(words);
  }
  each(vwAt(xml.documentElement, "spTree"));
}

/* ---- Diagrams saved without their shapes ---- */

/* The points of a diagram as a tree: { text, asst, kids } */
function vwSmartTree(data) {
  var points = {}, top = null, links = vwAll(vwAt(data, "cxnLst"), "cxn").filter(function (c) { return !c.getAttribute("type") || c.getAttribute("type") === "parOf"; });
  vwAll(vwAt(data, "ptLst"), "pt").forEach(function (pt) {
    var type = pt.getAttribute("type") || "node";
    if (!/^(doc|node|asst)$/.test(type)) return;
    var text = vwAll(vwAt(pt, "t"), "p").map(function (p) {
      return [].map.call(p.getElementsByTagNameNS("*", "t"), function (t) { return t.textContent; }).join("");
    }).join("\n").trim();
    var node = points[pt.getAttribute("modelId")] = { text: text, asst: type === "asst", kids: [] };
    if (type === "doc") top = node;
  });
  links.sort(function (a, b) { return vwNum(a, "srcOrd", 0) - vwNum(b, "srcOrd", 0); }).forEach(function (c) {
    var from = points[c.getAttribute("srcId")], to = points[c.getAttribute("destId")];
    if (from && to && to !== top && !to.placed) { to.placed = true; from.kids.push(to); }
  });
  return top;
}

/* The kind of picture a diagram makes, by its layout */
function vwSmartKind(data, layout) {
  var doc = vwAll(vwAt(data, "ptLst"), "pt").filter(function (p) { return p.getAttribute("type") === "doc"; })[0], set = vwAt(doc, "prSet");
  var id = ((set && set.getAttribute("loTypeId")) || (layout && layout.getAttribute("uniqueId")) || "").replace(/^.*\/layout\//, "");
  var cat = vwAt(layout, "catLst/cat"), kind = (set && set.getAttribute("loCatId")) || (cat && cat.getAttribute("type")) || "";
  if (/^(orgChart|hierarchy[1256]|pictureOrg|NameandTitle|HalfCircleOrg|HorizontalOrg|HorizontalMulti|CirclePictureH)/i.test(id)) return "tree";
  if (/^pyramid[13]/.test(id)) return id === "pyramid3" ? "funnel" : "pyramid";
  if (/^(venn1|rings)/.test(id)) return "venn";
  if (/^(cycle|radial|gear|HexagonRadial|RadialCluster)/.test(id)) return "ring";
  if (/^(chevron1|hChevron3)/.test(id)) return "chevrons";
  if (/^(process2|vProcess|process4)/.test(id)) return "down";
  if (/^(vList|list1|LinedList|chevron2|Vertical)/.test(id)) return "stack";
  if (/^(process|hProcess|.*Process$)/.test(id)) return "steps";
  return { hierarchy: "tree", process: "steps", cycle: "ring", pyramid: "pyramid" }[kind] || "list";
}

function vwSmartEscape(text) {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/* A drawing of [data] such as Office would have saved, [w] by [h] points, or null where it has no words */
function vwLaySmart(data, layout, w, h, theme) {
  var top = vwSmartTree(data), kind = top && vwSmartKind(data, layout), out = [], blocks = [];
  var nodes = top ? top.kids.slice() : [], face = theme.minor || "Calibri", pen = document.createElement("canvas").getContext("2d");
  if (!nodes.length) return null;
  pen.font = "100px \"" + face + "\", sans-serif";
  function emu(n) { return Math.round(n * VW_EMU); }
  function xfrm(name, x, y, w, h, turn) {
    return "<" + name + (turn ? " rot=\"" + Math.round(turn * 60000) + "\"" : "") + "><a:off x=\"" + emu(x) + "\" y=\"" + emu(y) + "\"/><a:ext cx=\"" + emu(w) + "\" cy=\"" + emu(h) + "\"/></" + name + ">";
  }
  function color(name, tint, alpha) { return "<a:solidFill><a:schemeClr val=\"" + name + "\">" + (tint ? "<a:tint val=\"" + tint + "\"/>" : "") + (alpha ? "<a:alpha val=\"" + alpha + "\"/>" : "") + "</a:schemeClr></a:solidFill>"; }
  /* prst, with its adjustments; words: { list: [{ text, level }], color, algn, box } */
  function shape(prst, x, y, w, h, fill, line, words, more) {
    more = more || {};
    /* A line turned about its start, not its middle */
    if (more.about) { x += w / 2 * (Math.cos(more.turn * Math.PI / 180) - 1); y += w / 2 * Math.sin(more.turn * Math.PI / 180); }
    if (words) blocks.push(words);
    out.push(function () {
      var body = "";
      if (words) {
        body = "<d:txBody><a:bodyPr lIns=\"" + emu(words.pad) + "\" rIns=\"" + emu(words.pad) + "\" tIns=\"" + emu(words.pad) + "\" bIns=\"" + emu(words.pad) + "\" anchor=\"" + (words.anchor || "ctr") + "\"/>" + words.list.map(function (p) {
          return "<a:p><a:pPr algn=\"" + (p.level ? "l" : words.algn || "ctr") + "\"" + (p.level ? " marL=\"" + emu(words.size * 0.7 * p.level) + "\" indent=\"-" + emu(words.size * 0.7) + "\"" : "") +
            "><a:lnSpc><a:spcPct val=\"90000\"/></a:lnSpc><a:spcAft><a:spcPct val=\"15000\"/></a:spcAft>" + (p.level ? "<a:buChar char=\"&#8226;\"/>" : "") + "</a:pPr>" + p.text.split("\n").map(function (t) {
            return "<a:r><a:rPr sz=\"" + Math.round(words.size * 100) + "\">" + color(words.color) + "</a:rPr><a:t>" + vwSmartEscape(t) + "</a:t></a:r>";
          }).join("<a:br/>") + "</a:p>";
        }).join("") + "</d:txBody>" + (words.box ? xfrm("d:txXfrm", words.box[0], words.box[1], words.box[2], words.box[3], -(more.turn || 0)) : "");
      }
      return "<d:sp><d:spPr>" + xfrm("a:xfrm", x, y, w, h, more.turn).replace(/^<a:xfrm/, "<a:xfrm" + (more.flip ? " flipV=\"1\"" : "")) + "<a:prstGeom prst=\"" + prst + "\"><a:avLst>" +
        (more.adj === undefined ? "" : "<a:gd name=\"adj\" fmla=\"val " + Math.round(more.adj) + "\"/>") + "</a:avLst></a:prstGeom>" + (fill || "<a:noFill/>") +
        "<a:ln w=\"12700\">" + (line || "<a:noFill/>") + "</a:ln></d:spPr>" + body + "</d:sp>";
    });
  }
  var main = color("accent1"), pale = color("accent1", 40000), white = color("lt1");
  /* The words of a node and all under it, each level further in */
  function points(node, level) {
    return [{ text: node.text, level: level }].concat(node.kids.reduce(function (all, kid) { return all.concat(points(kid, level + 1)); }, []));
  }
  function wordsIn(list, w, h, more) {
    var pad = Math.min(5, w * 0.05, h * 0.1);
    return Object.assign({ list: list.filter(function (p) { return p.text; }), color: "lt1", w: w - 2 * pad, h: h - 2 * pad, pad: pad }, more);
  }
  /* A node as a block, its points below it in a paler one where it has any and there is room */
  function block(node, x, y, w, h, prst) {
    var under = node.kids.reduce(function (all, kid) { return all.concat(points(kid, 1)); }, []);
    if (!under.length) { shape(prst || "rect", x, y, w, h, main, white, wordsIn([{ text: node.text, level: 0 }], w, h)); return; }
    var head = Math.min(h * 0.4, h / (1 + under.length) * 1.4);
    shape("rect", x, y, w, head, main, main, wordsIn([{ text: node.text, level: 0 }], w, head));
    shape("rect", x, y + head, w, h - head, pale, pale, wordsIn(under, w, h - head, { color: "dk1", anchor: "t", algn: "l" }));
  }
  var n = nodes.length, i;

  if (kind === "tree") {
    var deep = 0, wide = 0;
    (function walk(list, level) {
      deep = Math.max(deep, level);
      list.forEach(function (node) {
        node.level = level;
        if (node.kids.length) { walk(node.kids, level + 1); node.at = (node.kids[0].at + node.kids[node.kids.length - 1].at) / 2; } else node.at = wide++;
      });
    })(nodes, 0);
    var cell = w / wide, row = h / (deep + 1 + deep * 0.45), bw = Math.min(cell * 0.88, row * 2.2), bh = Math.min(row, Math.max(bw * 0.6, 24)), step = Math.min(row * 1.45, bh * 1.6);
    var high = (h - bh - step * deep) / 2;
    (function lines(list) {
      list.forEach(function (node) {
        var x = (node.at + 0.5) * cell, y = high + node.level * step + bh, mid = y + (step - bh) / 2;
        if (node.kids.length) {
          var a = (node.kids[0].at + 0.5) * cell, b = (node.kids[node.kids.length - 1].at + 0.5) * cell;
          shape("line", x, y, 0, mid - y, null, main);
          if (b > a) shape("line", a, mid, b - a, 0, null, main);
          node.kids.forEach(function (kid) { shape("line", (kid.at + 0.5) * cell, mid, 0, (step - bh) / 2, null, main); });
        }
        lines(node.kids);
      });
    })(nodes);
    (function boxes(list) {
      list.forEach(function (node) {
        shape("rect", (node.at + 0.5) * cell - bw / 2, high + node.level * step, bw, bh, main, white, wordsIn([{ text: node.text, level: 0 }], bw, bh));
        boxes(node.kids);
      });
    })(nodes);
  } else if (kind === "ring" && n === 1 && nodes[0].kids.length > 1) {
    /* One node with others under it stands in the middle of them */
    var round = nodes[0].kids, all = round.length, most = Math.min(w, h), reach = most * 0.36, disc = Math.min(most * 0.28, 2 * reach * Math.sin(Math.PI / all) * 0.9);
    round.forEach(function (kid, k) { var a = 2 * Math.PI * k / all - Math.PI / 2; shape("line", w / 2, h / 2, reach, 0, null, main, null, { turn: a * 180 / Math.PI, about: true }); });
    [nodes[0]].concat(round).forEach(function (node, k) {
      var a = 2 * Math.PI * (k - 1) / all - Math.PI / 2, x = w / 2 + (k ? reach * Math.cos(a) : 0), y = h / 2 + (k ? reach * Math.sin(a) : 0);
      shape("ellipse", x - disc / 2, y - disc / 2, disc, disc, main, white, wordsIn(k ? points(node, 0) : [{ text: node.text, level: 0 }], disc * 0.8, disc * 0.8, { box: [x - disc * 0.4, y - disc * 0.4, disc * 0.8, disc * 0.8] }));
    });
  } else if (kind === "venn" && n > 1 && n < 8) {
    var small = Math.min(w, h), ringed = small * (n === 2 ? 0.16 : 0.22), circle = small - 2 * ringed;
    for (i = 0; i < n; i++) {
      var way = 2 * Math.PI * i / n - (n === 2 ? 0 : Math.PI / 2), mx = w / 2 + ringed * Math.cos(way), my = h / 2 + ringed * Math.sin(way), out2 = circle * 0.16, ww = circle * 0.5;
      shape("ellipse", mx - circle / 2, my - circle / 2, circle, circle, color("accent1", 0, 45000), white, wordsIn(points(nodes[i], 0), ww, ww * 0.7, { color: "dk1",
        box: [mx + out2 * Math.cos(way) - ww / 2, my + out2 * Math.sin(way) - ww * 0.35, ww, ww * 0.7] }));
    }
  } else if (kind === "ring" && n > 1) {
    var big = Math.min(w, h), r = Math.min(big * 0.36, big / 2 / (1 + Math.sin(Math.PI / n) * 0.72)), size = Math.min(big - 2 * r, 2 * r * Math.sin(Math.PI / n) * 0.72);
    for (i = 0; i < n; i++) {
      var turn = 2 * Math.PI * i / n - Math.PI / 2, half = turn + Math.PI / n, gap = 2 * r * Math.sin(Math.PI / n) - size;
      shape("ellipse", w / 2 + r * Math.cos(turn) - size / 2, h / 2 + r * Math.sin(turn) - size / 2, size, size, main, white, wordsIn(points(nodes[i], 0), size * 0.75, size * 0.75, {
        box: [w / 2 + r * Math.cos(turn) - size * 0.375, h / 2 + r * Math.sin(turn) - size * 0.375, size * 0.75, size * 0.75] }));
      var far = r * Math.cos(Math.PI / n), aw = Math.max(4, gap * 0.6), ah = size * 0.33;
      if (n > 2) shape("rightArrow", w / 2 + far * Math.cos(half) - aw / 2, h / 2 + far * Math.sin(half) - ah / 2, aw, ah, pale, null, null, { turn: ((half * 180 / Math.PI + 90) % 360 + 360) % 360 });
    }
  } else if (kind === "pyramid" || kind === "funnel") {
    var layer = h / n, slope = w / 2 / h;
    for (i = 0; i < n; i++) {
      var from = kind === "pyramid" ? i : n - 1 - i, long = 2 * slope * layer * (from + 1), room = Math.max(long * 0.75, Math.min(w, layer * 2.4));
      shape(from ? "trapezoid" : "triangle", (w - long) / 2, i * layer, long, layer, pale, white, wordsIn(points(nodes[i], 0), room, layer, { color: "dk1", box: [(w - room) / 2, i * layer, room, layer] }),
        { adj: from ? slope * layer / Math.min(long, layer) * 1e5 : 50000, flip: kind === "funnel" });
    }
  } else if (kind === "chevrons") {
    var each = w / (n * 0.9 + 0.1), deepest = Math.min(h, each * 0.4);
    for (i = 0; i < n; i++) shape("chevron", i * each * 0.9, (h - deepest) / 2, each, deepest, main, white, wordsIn(points(nodes[i], 0), each - deepest, deepest, { box: [i * each * 0.9 + deepest / 2, (h - deepest) / 2, each - deepest, deepest] }), { adj: 50000 });
  } else if (kind === "stack" || kind === "down") {
    var part = h / (n + (n - 1) * (kind === "down" ? 0.5 : 0.12)), skip = part * (kind === "down" ? 0.5 : 0.12), full = kind === "down" ? Math.min(w, part * 5) : w;
    for (i = 0; i < n; i++) {
      var y = i * (part + skip), under = nodes[i].kids.length;
      if (under && kind === "stack") block(nodes[i], 0, y, w, part);
      else shape("roundRect", (w - full) / 2, y, full, part, main, white, wordsIn(points(nodes[i], 0), full, part, kind === "stack" ? { algn: "l" } : {}));
      if (kind === "down" && i < n - 1) shape("downArrow", w / 2 - skip * 0.5, y + part + skip * 0.1, skip, skip * 0.8, pale, null, null);
    }
  } else {
    /* Steps in one row while they fit, else as a list: as many across as keeps the blocks near 5 by 3 */
    var arrows = kind === "steps", over = arrows && n < 7 ? n : 1, best = 0, g = arrows ? 0.4 : 0.1;
    if (over === 1) for (i = 1; i <= n; i++) {
      var rows = Math.ceil(n / i), side = Math.min(w / (i + (i - 1) * g), h / (rows + (rows - 1) * g) / 0.6);
      if (side > best + 0.01) { best = side; over = i; }
    }
    var down = Math.ceil(n / over), width = w / (over + (over - 1) * g), kids = nodes.some(function (node) { return node.kids.length; });
    var height = Math.min(h / (down + (down - 1) * g), kids ? h : width * 0.6);
    if (down > 1) width = Math.min(width, height / 0.6);
    var topY = (h - height * (down + (down - 1) * g)) / 2;
    for (i = 0; i < n; i++) {
      var line = Math.floor(i / over), inLine = Math.min(over, n - line * over), startX = (w - width * (inLine + (inLine - 1) * g)) / 2;
      var bx = startX + (i % over) * width * (1 + g), by = topY + line * height * (1 + g);
      block(nodes[i], bx, by, width, height, arrows ? "roundRect" : "rect");
      if (arrows && i % over < inLine - 1) shape("rightArrow", bx + width * 1.1, by + height / 2 - width * 0.12, width * 0.2, width * 0.24, pale, null, null);
    }
  }

  /* One size for the blocks of a colour: the largest all their words fit at, broken only between words */
  function tall(words, size) {
    var lines = 0, wide = 0;
    words.list.forEach(function (p) {
      p.text.split("\n").forEach(function (text) {
        var room = words.w - p.level * size * 0.7, x = 0, space = pen.measureText(" ").width * size / 100;
        lines++;
        text.split(/\s+/).forEach(function (word) {
          var len = pen.measureText(word).width * size / 100;
          wide = Math.max(wide, len / room);
          if (x && x + space + len > room) { lines++; x = len; } else x += (x ? space : 0) + len;
        });
      });
    });
    return wide > 0.98 && size > 6 ? Infinity : (lines * 0.9 + (words.list.length - 1) * 0.15) * size * vwTextLine(face);
  }
  ["lt1", "dk1"].forEach(function (shade) {
    var same = blocks.filter(function (b) { return b.color === shade; }), size = 40;
    while (size > 3 && same.some(function (b) { return tall(b, size) > b.h; })) size -= size > 12 ? 1 : 0.5;
    same.forEach(function (b) { b.size = size; });
  });
  return new DOMParser().parseFromString("<d:drawing xmlns:d=\"http://schemas.microsoft.com/office/drawing/2008/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><d:spTree>" +
    out.map(function (make) { return make(); }).join("") + "</d:spTree></d:drawing>", "application/xml");
}
