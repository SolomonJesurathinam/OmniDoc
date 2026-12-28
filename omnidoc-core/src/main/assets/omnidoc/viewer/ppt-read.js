"use strict";

/*
 * PowerPoint 97-2003 (.ppt, .pps, .pot), read into the parts of a .pptx for pptx-draw.js to draw.
 *
 * Such a file is a compound file (docCompound in office-file.js) whose "PowerPoint Document" stream is
 * a tree of records ([MS-PPT] 2.3). It is a log of saves, so where an object is now is looked up in the
 * persist directories, newest first. Its drawings are in office-art.js' form. What PowerPoint 2007 or
 * later saved also holds, beside the old form, the newer one of what the old cannot say: its themes,
 * and shapes, tables and diagrams, each in a zip of its own. Those are drawn from that.
 */

var VW_PPT_EMU = 1587.5;    // in a master unit, 576 to the inch
var VW_PPT_LINKS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
var VW_PPT_SPACES = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

/* ---- Records ---- */

/* The records in [d], each { t: its type, n: its instance, d: its bytes, at: where it is in [d] } */
function vwPptRecords(d) {
  var out = [], at = 0;
  while (at + 8 <= d.length) {
    var one = vwPptRecord(d, at);
    out.push(one);
    at += 8 + one.size;
  }
  return out;
}

function vwPptRecord(d, at) {
  if (!(at >= 0) || at + 8 > d.length) return null;
  var size = docU32(d, at + 4);
  return { t: docU16(d, at + 2), n: docU16(d, at) >> 4, size: size, at: at, d: d.subarray(at + 8, Math.min(d.length, at + 8 + size)) };
}

function vwPptKids(one) {
  return one ? one.kids || (one.kids = vwPptRecords(one.d)) : [];
}

function vwPptKid(one, type, n) {
  return vwPptKids(one).filter(function (k) { return k.t === type && (n === undefined || k.n === n); })[0] || null;
}

function vwPptWords(d) {
  return new VwBytes(d).chars(d.length >> 1, true).replace(/\0[^]*$/, "");
}

/* What a program newer than PowerPoint 97 adds to [one], under its [name], as "___PPT9" */
function vwPptAdded(one, name) {
  var tags = vwPptKid(one, 0x1388), out = [];
  vwPptKids(tags).forEach(function (tag) {
    var called = tag.t === 0x138A && vwPptKid(tag, 0x0FBA), data = called && vwPptWords(called.d) === name && vwPptKid(tag, 0x138B);
    if (data) out = out.concat(vwPptRecords(data.d));
  });
  return out;
}

/* ---- How text looks ---- */

/* Settings of a paragraph, those of its fields that are there ([MS-PPT] 2.9.20) */
function vwPptParagraph(r) {
  var mask = r.u32(), out = {};
  if (mask & 0xF) { out.bullet = r.u16(); out.says = mask & 0xF; }
  if (mask & 0x80) out.sign = r.u16();
  if (mask & 0x10) out.signFont = r.u16();
  if (mask & 0x40) out.signSize = r.i16();
  if (mask & 0x20) out.signInk = r.u32();
  if (mask & 0x800) out.algn = r.u16();
  if (mask & 0x1000) out.line = r.i16();
  if (mask & 0x2000) out.before = r.i16();
  if (mask & 0x4000) out.after = r.i16();
  if (mask & 0x100) out.left = r.i16();
  if (mask & 0x400) out.first = r.i16();
  if (mask & 0x8000) out.tab = r.u16();
  if (mask & 0x100000) out.tabs = vwPptTabs(r);
  if (mask & 0x10000) r.u16();
  if (mask & 0xE0000) r.u16();
  if (mask & 0x200000) out.rtl = r.u16();
  return out;
}

function vwPptTabs(r) {
  var out = [];
  for (var n = r.u16(); n > 0 && r.left() >= 4; n--) out.push([r.i16(), r.u16()]);
  return out;
}

/* Settings of characters (2.9.13). [group] counts the runs that newer programs say more of */
function vwPptLetters(r) {
  var mask = r.u32(), out = {};
  if (mask & 0xFFFF) { out.style = r.u16(); out.told = mask & 0x3FF; if (mask & 0x3C00) out.group = out.style >> 10 & 15; }
  if (mask & 0x10000) out.font = r.u16();
  if (mask & 0x200000) out.east = r.u16();
  if (mask & 0x400000) out.ansi = r.u16();
  if (mask & 0x800000) out.symbol = r.u16();
  if (mask & 0x20000) out.size = r.u16();
  if (mask & 0x40000) out.ink = r.u32();
  if (mask & 0x80000) out.raise = r.i16();
  return out;
}

/* What PowerPoint 2000 adds to a paragraph: a picture for its bullet, or numbers. [whole] has the language of its words after that */
function vwPptMore(r, whole) {
  var mask = r.u32(), out = {}, more;
  if (mask & 0x800000) out.picture = r.u16();
  if (mask & 0x2000000) out.counted = r.u16();
  if (mask & 0x1000000) { out.scheme = r.u16(); out.start = r.u16(); }
  more = r.u32();
  if (more & 0x100000) r.u32();
  if (whole) {
    more = r.u32();
    if (more & 1) r.u16();
    if (more & 2) r.u16();
    if (more & 4) r.u16();
    if (more & 0x40) r.u16();
    if (more & 0x20) r.u32();
    if (more & 0x200) for (var n = r.u32(); n > 0 && r.left() > 0; n--) r.u32();
  }
  return out;
}

/* [more] over [had], as a new one. Yes and no answers come several in one */
function vwPptOver(had, more) {
  var out = Object.assign({}, had, more || {});
  if (had && more) {
    if (more.says !== undefined && had.bullet !== undefined) { out.bullet = had.bullet & ~more.says | more.bullet & more.says; out.says = had.says | more.says; }
    if (more.told !== undefined && had.style !== undefined) { out.style = had.style & ~more.told | more.style & more.told; out.told = had.told | more.told; }
  }
  return out;
}

/* How the levels of each kind of text look, over [base], by the kind: a list of { p, c } */
function vwPptStyles(holder, base) {
  var out = base ? base.slice() : [], own = {};
  vwPptKids(holder).forEach(function (one) {
    if (one.t !== 0x0FA3) return;
    var r = new VwBytes(one.d), list = [];
    for (var n = r.u16(), k = 0; k < n && k < 9 && r.left() >= 8; k++) {
      var level = one.n >= 5 ? r.u16() : k;
      list[level] = { p: vwPptParagraph(r), c: vwPptLetters(r) };
    }
    own[one.n] = list;
  });
  vwPptAdded(holder, "___PPT9").forEach(function (one) {
    if (one.t !== 0x0FAD || !own[one.n]) return;
    var r = new VwBytes(one.d);
    for (var n = r.u16(), k = 0; k < n && k < 9 && r.left() >= 8; k++) {
      var level = one.n >= 5 ? r.u16() : k, had = own[one.n][level];
      if (had) Object.assign(had.p, vwPptMore(r, false)); else vwPptMore(r, false);
    }
  });
  for (var kind = 0; kind < 9; kind++) {
    var given = own[kind], from = { 5: 1, 6: 0, 7: 1, 8: 1 }[kind], under = from === undefined ? out[kind] : out[from], last = null;
    if (!given && from === undefined) continue;
    out[kind] = [0, 1, 2, 3, 4, 5, 6, 7, 8].map(function (k) {
      var had = from !== undefined && under ? under[k] : last || under && under[k] || { p: {}, c: {} }, mine = given && given[k];
      // Each level goes on from the one before it
      return last = mine ? { p: vwPptOver(had.p, mine.p), c: vwPptOver(had.c, mine.c) } : had;
    });
  }
  return out;
}

/* ---- Texts ---- */

/* The atoms that say what a "*" in a text stands for */
var VW_PPT_FIELDS = { 0x0FD8: "number", 0x0FF7: "date", 0x0FF8: "saved", 0x1015: "date", 0x0FF9: "header", 0x0FFA: "footer" };

/* The texts among [records], each { kind, words, style, ruler, levels, fields, links } */
function vwPptTexts(records) {
  var out = [], cur = null, link = null;
  records.forEach(function (one) {
    var d = one.d;
    if (one.t === 0x0F9F) out.push(cur = { kind: docU32(d, 0), words: "", fields: {}, links: [] });
    if (!cur) return;
    if (one.t === 0x0FA0) cur.words = new VwBytes(d).chars(d.length >> 1, true);
    else if (one.t === 0x0FA8) cur.words = new VwBytes(d).chars(d.length, false);
    else if (one.t === 0x0FA1) cur.style = d;
    else if (one.t === 0x0FA2) cur.levels = d;
    else if (one.t === 0x0FA6) cur.ruler = d;
    else if (VW_PPT_FIELDS[one.t]) cur.fields[docU32(d, 0)] = { is: VW_PPT_FIELDS[one.t], how: one.t === 0x0FF7 ? d[4] : 0 };
    else if (one.t === 0x0FF2) link = one;
    else if (one.t === 0x0FDF && link) { cur.links.push({ from: docU32(d, 0), to: docU32(d, 4), link: link }); link = null; }
  });
  return out;
}

/* The runs of [text]'s own settings: paragraphs' as { to, level, p }, letters' as { to, c } */
function vwPptRuns(text) {
  var many = text.words.length + 1, out = { paragraphs: [], letters: [] }, at, n, r;
  if (text.style) {
    r = new VwBytes(text.style);
    for (at = 0; at < many && r.left() >= 10;) { at += n = r.u32(); out.paragraphs.push({ to: at, level: Math.min(8, r.u16()), p: vwPptParagraph(r) }); if (!n) break; }
    for (at = 0; at < many && r.left() >= 8;) { at += n = r.u32(); out.letters.push({ to: at, c: vwPptLetters(r) }); if (!n) break; }
  } else if (text.levels) {
    r = new VwBytes(text.levels);
    for (at = 0; at < many && r.left() >= 6;) { at += n = r.u32(); out.paragraphs.push({ to: at, level: Math.min(8, r.u16()), p: {} }); if (!n) break; }
  }
  return out;
}

/* A shape's own tabs and indents, by level: { all, each } */
function vwPptRuler(d) {
  var out = { all: {}, each: [] };
  if (!d || d.length < 4) return out;
  var r = new VwBytes(d), mask = r.u32();
  if (mask & 2) r.u16();
  if (mask & 1) out.all.tab = r.u16();
  if (mask & 4) out.all.tabs = vwPptTabs(r);
  for (var k = 0; k < 5; k++) {
    var one = out.each[k] = {};
    if (mask & 8 << k) one.left = r.i16();
    if (mask & 0x100 << k) one.first = r.i16();
  }
  return out;
}

var VW_PPT_COUNTS = ("alphaLcPeriod|alphaUcPeriod|arabicParenR|arabicPeriod|romanLcParenBoth|romanLcParenR|romanLcPeriod|romanUcPeriod|alphaLcParenBoth|alphaLcParenR|" +
  "alphaUcParenBoth|alphaUcParenR|arabicParenBoth|arabicPlain|romanUcParenBoth|romanUcParenR|ea1ChsPlain|ea1ChsPeriod|circleNumDbPlain|circleNumWdWhitePlain|" +
  "circleNumWdBlackPlain|ea1ChtPlain|ea1ChtPeriod|arabic1Minus|arabic2Minus|hebrew2Minus|ea1JpnKorPlain|ea1JpnKorPeriod|arabicDbPlain|arabicDbPeriod|" +
  "thaiAlphaPeriod|thaiAlphaParenR|thaiAlphaParenBoth|thaiNumPeriod|thaiNumParenR|thaiNumParenBoth|hindiAlphaPeriod|hindiNumPeriod|ea1JpnChsDbPeriod|" +
  "hindiNumParenR|hindiAlpha1Period").split("|");

/* ---- The file ---- */

function VwPpt(bytes) {
  var what = "PowerPoint presentation", file = this.file = docCompound(bytes, what);
  // One saved for PowerPoint 95 as well has its newer form in a storage of its own
  var dual = this.dual = file.has("PP97_DUALSTORAGE/PowerPoint Document") ? "PP97_DUALSTORAGE/" : "";
  var doc = this.doc = file.stream(dual + "PowerPoint Document"), user = file.stream(dual + "Current User");
  if (!doc) {
    if (file.has("PP40") || file.has("Header")) docFail("This is a PowerPoint 95 presentation or older, which this viewer cannot read.");
    docFail("This is not a PowerPoint presentation.");
  }
  this.places = {};
  this.follow(user && user.length >= 20 ? docU32(user, 16) : -1);
  var top = this.top = this.persisted(this.docRef, 0x03E8) || vwPptRecords(doc).filter(function (one) { return one.t === 0x03E8; }).pop();
  if (!top) docFail("This PowerPoint presentation is damaged.");

  var group = vwPptKid(top, 0x040B), self = this;
  this.group = group ? vwArtRead(group.d)[0] : null;
  this.fonts = [];
  var env = vwPptKid(top, 0x03F2);
  vwPptKids(vwPptKid(env, 0x07D5)).forEach(function (one) { if (one.t === 0x0FB7) self.fonts[one.n] = { name: vwPptWords(one.d.subarray(0, 64)), set: one.d[64] }; });
  this.styles = vwPptStyles(env, null);
  // Pictures that stand for bullets
  this.signs = [];
  var lists = vwPptKid(top, 0x07D0);
  vwPptAdded(lists, "___PPT9").forEach(function (one) {
    if (one.t === 0x07F8) vwPptRecords(one.d).forEach(function (sign) { if (sign.t === 0x07F9) self.signs[sign.n] = vwArtRead(sign.d.subarray(2))[0]; });
  });
  this.links = {};
  vwPptKids(vwPptKid(top, 0x0409)).forEach(function (one) {
    var id = one.t === 0x0FD7 && vwPptKid(one, 0x0FD3);
    if (id) self.links[docU32(id.d, 0)] = { to: vwPptSaid(one, 1), at: vwPptSaid(one, 3) };
  });
  this.feet = vwPptFeet(vwPptKid(top, 0x0FD9, 3));

  // What there is in order, with the words its places are filled with
  this.slides = this.listed(0, 0x03EE);
  this.masters = this.listed(1, 0);
  if (!this.slides.length) this.slides = vwPptRecords(doc).filter(function (one) { return one.t === 0x03EE; }).map(function (one, i) { return { record: one, id: 256 + i, texts: [] }; });
}

function vwPptSaid(one, n) {
  var said = vwPptKid(one, 0x0FBA, n);
  return said ? vwPptWords(said.d) : "";
}

/* Reads where each object is now, from the save at [at] back to the first */
VwPpt.prototype.follow = function (at) {
  var doc = this.doc, seen = {}, edit = vwPptRecord(doc, at);
  if (!edit || edit.t !== 0x0FF5) edit = vwPptRecords(doc).filter(function (one) { return one.t === 0x0FF5; }).pop();
  while (edit && edit.t === 0x0FF5 && edit.d.length >= 20 && !seen[edit.at]) {
    seen[edit.at] = true;
    if (!this.docRef) this.docRef = docU32(edit.d, 16);
    var list = vwPptRecord(doc, docU32(edit.d, 12));
    if (list && list.t === 0x1772) {
      var r = new VwBytes(list.d);
      while (r.left() >= 4) {
        var head = r.u32(), id = head % 0x100000;
        for (var n = head >>> 20; n > 0 && r.left() >= 4; n--, id++) { var place = r.u32(); if (!(id in this.places)) this.places[id] = place; }
      }
    }
    var before = docU32(edit.d, 8);
    edit = before ? vwPptRecord(doc, before) : null;
  }
};

VwPpt.prototype.persisted = function (id, type) {
  var one = id in this.places ? vwPptRecord(this.doc, this.places[id]) : null;
  return one && (!type || one.t === type) ? one : null;
};

VwPpt.prototype.listed = function (n, type) {
  var self = this, out = [], cur = null, run = [];
  function end() { if (cur) cur.texts = vwPptTexts(run); run = []; }
  vwPptKids(vwPptKid(this.top, 0x0FF0, n)).forEach(function (one) {
    if (one.t !== 0x03F3) { run.push(one); return; }
    end();
    cur = { record: self.persisted(docU32(one.d, 0), type), id: docU32(one.d, 12), texts: [] };
    out.push(cur);
  });
  end();
  return out;
};

/* The speaker's notes by their slide's id */
VwPpt.prototype.notes = function () {
  if (this.said) return this.said;
  var said = this.said = {};
  this.listed(2, 0x03F0).forEach(function (one) {
    var about = one.record && vwPptKid(one.record, 0x03F1), words = [];
    if (!about) return;
    (function walk(record) {
      if (record.t === 0xF00D) vwPptTexts(vwPptRecords(record.d)).forEach(function (text) { if (text.kind === 2) words.push(text.words); });
      else if (record === one.record || record.t === 0x040C || record.t >= 0xF002 && record.t <= 0xF004) vwPptKids(record).forEach(walk);
    })(one.record);
    said[docU32(about.d, 0)] = words.join("\n").replace(/[\r\v]/g, "\n").trim();
  });
  return said;
};

/* What a slide says at its foot: which of them it shows, and the words */
function vwPptFeet(one) {
  var how = vwPptKid(one, 0x0FDA);
  if (!how) return null;
  var flags = docU16(how.d, 2);
  return { how: docU16(how.d, 0), date: !!(flags & 1), today: !!(flags & 2), number: !!(flags & 8), footer: !!(flags & 0x20), saved: vwPptSaid(one, 0), header: vwPptSaid(one, 1), says: vwPptSaid(one, 2) };
}

/* Today as PowerPoint writes it for people in the States, in the [how]th of its ways */
function vwPptToday(how) {
  var now = new Date(), two = function (n) { return (n < 10 ? "0" : "") + n; };
  function say(o) { return now.toLocaleDateString("en-US", o); }
  var month = say({ month: "long" }), short = say({ month: "short" }), day = now.getDate(), year = now.getFullYear(), plain = now.getMonth() + 1 + "/" + day + "/" + year;
  var hour = now.getHours(), clock = (hour % 12 || 12) + ":" + two(now.getMinutes()), half = hour < 12 ? " AM" : " PM", seconds = ":" + two(now.getSeconds());
  return [plain, say({ weekday: "long" }) + ", " + month + " " + two(day) + ", " + year, day + " " + month + " " + year, month + " " + two(day) + ", " + year, day + "-" + short + "-" + two(year % 100), month + " " + two(year % 100),
    short + "-" + two(year % 100), plain + " " + clock + half, plain + " " + clock + seconds + half, two(hour) + ":" + two(now.getMinutes()), two(hour) + ":" + two(now.getMinutes()) + seconds, clock + half, clock + seconds + half][how] || plain;
}

/* ---- The parts ---- */

/*
 * The deck in [buffer] as what pptx.js opens: a stand-in for the zip of a .pptx, whose files are made
 * as they are asked for, so that the first slide need not wait for the last.
 */
function vwPptAsPptx(buffer) {
  var ppt = new VwPpt(new Uint8Array(buffer)), files = {}, made = {}, parts = new VwPptParts(ppt, files);
  parts.write();
  return {
    /* What the speaker of slide [n] is to say */
    notes: function (n) { return ppt.notes()[ppt.slides[n - 1].id] || ""; },
    file: function (path) {
      if (!(path in files)) return null;
      return {
        async: function (kind) {
          if (!made[path]) made[path] = Promise.resolve(typeof files[path] === "function" ? files[path]() : files[path]);
          return made[path].then(function (got) {
            if (got && got.async) return got.async(kind);
            if (kind === "string") return typeof got === "string" ? got : new TextDecoder().decode(got);
            var bytes = typeof got === "string" ? new TextEncoder().encode(got) : got;
            return kind === "blob" ? new Blob([bytes]) : bytes;
          });
        }
      };
    },
    forEach: function (each) { Object.keys(files).forEach(function (path) { each(path, this.file(path)); }, this); }
  };
}

function VwPptParts(ppt, files) {
  this.ppt = ppt;
  this.files = files;
  this.pictures = null;
}

VwPptParts.prototype.write = function () {
  var self = this, ppt = this.ppt, files = this.files, about = vwPptKid(ppt.top, 0x03E9), size = about ? [docI32(about.d, 0), docI32(about.d, 4)] : [5760, 4320];
  var rels = this.rels(), list = ppt.slides.map(function (slide, i) {
    slide.path = "ppt/slides/slide" + (i + 1) + ".xml";
    return '<p:sldId id="' + (256 + i) + '" r:id="' + rels.add("slide", slide.path) + '"/>';
  }).join("");
  ppt.masters.forEach(function (master, i) { if (master.record) self.master(master, i + 1); });
  ppt.slides.forEach(function (slide) { if (slide.record) self.sheet(slide, slide.path, "sld"); });
  // Tables' looks, which only newer programs know of
  var looks = vwPptKid(ppt.top, 0x0428);
  if (looks) files["ppt/tableStyles.xml"] = function () { return vwPptOpen(looks.d).then(function (zip) { var one = zip && zip.file(/tableStyles\.xml$/i)[0]; return one || "<none/>"; }); };
  if (looks) rels.add("tableStyles", "ppt/tableStyles.xml");
  files["ppt/presentation.xml"] = "<p:presentation " + VW_PPT_SPACES + (about ? ' firstSlideNum="' + docU16(about.d, 32) + '"' : "") + "><p:sldIdLst>" + list + '</p:sldIdLst><p:sldSz cx="' + Math.round(size[0] * VW_PPT_EMU) + '" cy="' + Math.round(size[1] * VW_PPT_EMU) + '"/></p:presentation>';
  files["ppt/_rels/presentation.xml.rels"] = rels.xml();
  files["_rels/.rels"] = vwPptRels('<Relationship Id="rId1" Type="' + VW_PPT_LINKS + 'officeDocument" Target="ppt/presentation.xml"/>');
};

function vwPptRels(list) {
  return '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + list + "</Relationships>";
}

/* What a part leads to, as it comes to it */
VwPptParts.prototype.rels = function () {
  var known = {}, list = [];
  return {
    add: function (type, target, outside) {
      var key = type + " " + target;
      if (!known[key]) {
        known[key] = "rId" + (list.length + 1);
        list.push('<Relationship Id="' + known[key] + '" Type="' + (/^http/.test(type) ? type : VW_PPT_LINKS + type) + '" Target="' + (outside ? "" : "/") + vwXmlEscape(target) + '"' + (outside ? ' TargetMode="External"' : "") + "/>");
      }
      return known[key];
    },
    xml: function () { return vwPptRels(list.join("")); }
  };
};

/* The zip in [d], or null: what is in one that cannot be read is drawn from the old form beside it */
function vwPptOpen(d) {
  return JSZip.loadAsync(d).catch(function () { return null; });
}

/* The eight colours a slide or master has */
function vwPptScheme(record) {
  var one = vwPptKid(record, 0x07F0, 1);
  if (!one || one.d.length < 32) return null;
  return [0, 1, 2, 3, 4, 5, 6, 7].map(function (k) { return vwPptHex(docU32(one.d, k * 4)); });
}

function vwPptHex(v) {
  return ((1 << 24) + ((v & 255) << 16) + (v & 0xFF00) + (v >>> 16 & 255)).toString(16).slice(1).toUpperCase();
}

/* What a sheet stands on, and what it says of that: { on, objects, colours, back } */
function vwPptAbout(sheet) {
  var one = vwPptKid(sheet.record, 0x03EF), flags = one && one.d.length >= 22 ? docU16(one.d, 20) : 7;
  return { on: one && one.d.length >= 16 ? docU32(one.d, 12) : 0, objects: !!(flags & 1), colours: !!(flags & 2), back: !!(flags & 4) };
}

/* A master, whose layout has nothing of its own. One for title slides stands on another master, which its layout leads to */
VwPptParts.prototype.master = function (master, n) {
  var self = this, files = this.files, about = master.about = vwPptAbout(master), title = master.record.t === 0x03EE, under = title && this.on(about.on);
  master.layout = "ppt/slideLayouts/slideLayout" + n + ".xml";
  master.path = title && under ? null : "ppt/slideMasters/slideMaster" + n + ".xml";
  master.scheme = vwPptScheme(master.record);
  if (under && under !== master) {
    master.under = under;
    if (about.colours || !master.scheme) master.scheme = under.scheme || master.scheme;
    self.sheet(master, master.layout, "sldLayout");
    return;
  }
  master.path = master.path || "ppt/slideMasters/slideMaster" + n + ".xml";
  master.styles = vwPptStyles(master.record, this.ppt.styles);
  this.sheet(master, master.path, "sldMaster");
  files[master.layout] = "<p:sldLayout " + VW_PPT_SPACES + "><p:cSld><p:spTree/></p:cSld></p:sldLayout>";
  files[master.layout.replace(/([^\/]*)$/, "_rels/$1.rels")] = vwPptRels('<Relationship Id="rId1" Type="' + VW_PPT_LINKS + 'slideMaster" Target="/' + master.path + '"/>');
};

VwPptParts.prototype.on = function (id) {
  return this.ppt.masters.filter(function (m) { return m.id === id && m.record; })[0] || null;
};

/* The master whose styles of text a sheet has */
function vwPptRoot(sheet) {
  for (var one = sheet, k = 0; one && k < 4; k++, one = one.under) if (one.styles) return one;
  return null;
}

/* A theme for a master from before there were themes, by its eight colours */
function vwPptTheme(scheme) {
  function ink(name, k) { return "<a:" + name + '><a:srgbClr val="' + scheme[k] + '"/></a:' + name + ">"; }
  return "<a:theme " + VW_PPT_SPACES + '><a:themeElements><a:clrScheme name="">' + ink("dk1", 1) + ink("lt1", 0) + ink("dk2", 3) + ink("lt2", 2) + ink("accent1", 4) + ink("accent2", 5) + ink("accent3", 0) + ink("accent4", 1) + ink("accent5", 4) + ink("accent6", 5) + ink("hlink", 6) + ink("folHlink", 7) +
    '</a:clrScheme><a:fontScheme name=""><a:majorFont><a:latin typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>';
}

/* Puts the theme in the zip [d] where [rels] can lead to it, by the name of its [type] */
VwPptParts.prototype.theme = function (d, rels, type) {
  var files = this.files, folder = "ppt/theme/at" + d.byteOffset + "/";
  return vwPptOpen(d).then(function (zip) {
    var main = zip && (zip.file(/theme\/theme\d*\.xml$/i)[0] || zip.file(/themeOverride\d*\.xml$/i)[0]);
    if (!main) return false;
    zip.forEach(function (name, one) { if (!one.dir) files[folder + name] = one; });
    rels.add(type, folder + main.name);
    return true;
  });
};

/* ---- A slide or a master ---- */

/* Makes the part of [sheet] at [path], of the kind [tag], when it or its links are first asked for */
VwPptParts.prototype.sheet = function (sheet, path, tag) {
  var self = this, done = null;
  function part() { return done || (done = self.draw(sheet, tag)); }
  this.files[path] = function () { return part().then(function (p) { return p.xml; }); };
  this.files[path.replace(/([^\/]*)$/, "_rels/$1.rels")] = function () { return part().then(function (p) { return p.rels; }); };
};

VwPptParts.prototype.draw = function (sheet, tag) {
  var self = this, ppt = this.ppt, record = sheet.record, about = sheet.about || (sheet.about = vwPptAbout(sheet)), rels = this.rels(), slide = tag === "sld";
  if (slide) {
    sheet.under = this.on(about.on) || ppt.masters.filter(function (m) { return m.record && m.styles; })[0] || null;
    sheet.scheme = !about.colours && vwPptScheme(record) || sheet.under && sheet.under.scheme || vwPptScheme(record);
  }
  if (!sheet.scheme) sheet.scheme = ["FFFFFF", "000000", "808080", "000000", "BBE0E3", "333399", "009999", "99CC00"];
  if (slide && sheet.under) rels.add("slideLayout", sheet.under.layout);
  else if (sheet.under) rels.add("slideMaster", vwPptRoot(sheet).path);

  var dg = vwPptArt(sheet), map = vwPptKid(record, 0x040F), theme = vwPptKid(record, 0x040E), blobs = [];
  (function look(nodes) {
    (nodes || []).forEach(function (node) {
      if (node.t !== 0xF004) { look(node.kids); return; }
      var more = vwArtProps(node)[0x3A9];
      if (more && more.d) blobs.push(more.d);
    });
  })(dg ? dg.kids : []);
  return Promise.all([
    this.open(blobs).then(function (got) { return self.spaced(vwPptRoot(sheet)).then(function () { return got; }); }),
    theme ? this.theme(theme.d, rels, tag === "sldMaster" ? "theme" : "themeOverride") : false
  ]).then(function (got) {
    if (tag === "sldMaster" && !got[1]) {
      var plain = sheet.path.replace("slideMasters/slideMaster", "theme/plain");
      self.files[plain] = vwPptTheme(sheet.scheme);
      rels.add("theme", plain);
    }
    var pen = self.pen(sheet, rels, got[0]), back = "", tree = "", all = dg && vwArtKid(dg, 0xF003), under = dg && vwArtKid(dg, 0xF004);
    if (under && !(sheet.under && about.back)) back = pen.back(under);
    if (all) tree = all.kids.slice(1).map(function (node) { return pen.top(node, tag !== "sld"); }).join("");
    if (slide) tree += pen.feet(all ? all.kids : []);
    var names = map ? (/<(?:\w+:)?(?:clrMap|overrideClrMapping)(\s[^>]*)\/?>/.exec(new TextDecoder().decode(map.d)) || [])[1] : "", colours = "";
    names = (names || "").replace(/\sxmlns(:\w+)?="[^"]*"/g, "").replace(/\/$/, "");
    if (tag === "sldMaster") colours = "<p:clrMap" + (names || ' bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"') + "/>";
    else if (/bg1=/.test(names)) colours = "<p:clrMapOvr><a:overrideClrMapping" + names + "/></p:clrMapOvr>";
    return {
      xml: "<p:" + tag + " " + VW_PPT_SPACES + (sheet.under && !about.objects ? ' showMasterSp="0"' : "") + "><p:cSld>" + back + "<p:spTree>" + tree + "</p:spTree></p:cSld>" + colours + "</p:" + tag + ">",
      rels: rels.xml()
    };
  });
};

/* Reads what only the newer form of [master]'s styles says: the room between letters, how pairs of them close up, and capitals */
VwPptParts.prototype.spaced = function (master) {
  var one = master && vwPptKid(master.record, 0x0423);
  if (!one || window.vwArtPlain) return Promise.resolve();
  return master.reading || (master.reading = vwPptOpen(one.d).then(function (zip) {
    var main = zip && zip.file(/slideMaster\d*\.xml$/i)[0];
    return main && main.async("string");
  }).then(function (xml) {
    var all = xml && new DOMParser().parseFromString(xml, "application/xml").documentElement, out = {};
    if (all && all.localName !== "txStyles") all = vwAt(all, "txStyles");
    if (!all) return;
    ["title", "body", "other"].forEach(function (kind) {
      out[kind] = [1, 2, 3, 4, 5, 6, 7, 8, 9].map(function (n) {
        var look = vwAt(all, kind + "Style/lvl" + n + "pPr/defRPr"), caps = look && look.getAttribute("cap");
        return look && { space: vwNum(look, "spc", 0), kern: vwNum(look, "kern", 0), caps: caps === "none" ? null : caps };
      });
    });
    master.spaced = out;
  }).catch(function () {}));
};

/* A sheet's drawing, with its places by their kind and its shapes by their number, which others take from */
function vwPptArt(sheet) {
  if (sheet.art !== undefined) return sheet.art;
  var one = vwPptKid(sheet.record, 0x040C), dg = sheet.art = one ? vwArtRead(one.d)[0] || null : null;
  sheet.shapes = {};
  (function look(nodes) {
    (nodes || []).forEach(function (node) {
      if (node.t !== 0xF004) { look(node.kids); return; }
      var own = vwArtKid(node, 0xF00A);
      if (own && own.d.length >= 4) sheet.shapes[docU32(own.d, 0)] = node;
    });
  })(dg ? dg.kids : []);
  return dg;
}

/* Opens the newer form of shapes, by where each is in the file: { zip, xml, rels, folder }, their files being put where the deck finds them */
VwPptParts.prototype.open = function (blobs) {
  var out = {}, files = this.files;
  if (window.vwArtPlain) return Promise.resolve(out);
  return Promise.all(blobs.map(function (d) {
    return vwPptOpen(d).then(function (zip) {
      var main = zip && (zip.file(/^drs\/shapexml\.xml$/i)[0] || zip.file(/^drs\/e2odoc\.xml$/i)[0]);
      if (!main) return null;
      var folder = "ppt/own/at" + d.byteOffset + "/", links = zip.file(main.name.replace(/([^\/]*)$/, "_rels/$1.rels"));
      zip.forEach(function (name, one) { if (!one.dir) files[folder + name] = one; });
      return Promise.all([main.async("string"), links ? links.async("string") : ""]).then(function (got) { out[d.byteOffset] = { xml: got[0], rels: got[1], folder: folder }; });
    });
  }).map(function (p) { return p.catch(function () {}); })).then(function () { return out; });
};

/* The [n]th picture of the file, from one */
VwPptParts.prototype.picture = function (n, rels) {
  var ppt = this.ppt;
  if (!this.pictures) this.pictures = ppt.group ? vwArtPictures(ppt.group, ppt.file.stream(ppt.dual + "Pictures")) : [];
  return this.keep("image" + n, this.pictures[n - 1], rels);
};

VwPptParts.prototype.keep = function (name, picture, rels) {
  if (!picture) return null;
  var path = "ppt/media/" + name + "." + picture.name;
  this.files[path] = picture.content;
  return rels.add("image", path);
};

/* ---- Shapes ---- */

/* What draws the shapes of [sheet], whose links are [rels]. [modern] has the newer form of those that hold one */
VwPptParts.prototype.pen = function (sheet, rels, modern) {
  var self = this, ppt = this.ppt, root = vwPptRoot(sheet), styles = root ? root.styles : ppt.styles, feet = vwPptFeet(vwPptKid(sheet.record, 0x0FD9)) || ppt.feet || {};
  function hex(v) { return v >>> 24 & 0x08 ? sheet.scheme[v & 255] || null : vwPptHex(v); }
  function ink(v) { var k = v >>> 24; return k < 8 ? sheet.scheme[k] : k === 0xFE ? vwPptHex(v) : null; }
  function face(n) { return ppt.fonts[n] && ppt.fonts[n].name ? ppt.fonts[n] : null; }

  var writer = new VwArtWriter({
    ns: "p", plain: !!window.vwArtPlain,
    colour: function (v) { var c = hex(v); return c ? '<a:srgbClr val="' + c + '"/>' : null; },
    blip: function (n) { return self.picture(n, rels); },
    inks: function (node) {
      // An equation, say, drawn in black for a slide that writes in another colour
      var how = vwPptRecords((vwArtKid(node, 0xF011) || { d: new Uint8Array(0) }).d).filter(function (one) { return one.t === 0x0FE7; })[0], d = how && how.d, black = null, white = "FFFFFF";
      if (!d || d.length < 56 || !(d[0] & 1)) return "";
      for (var n = docU16(d, 2) + docU16(d, 4), k = 0, at = 12; k < n && at + 44 <= d.length; k++, at += 44) {
        var to = d[at + 8] < 8 ? sheet.scheme[d[at + 8]] : null, from = [1, 3, 5].map(function (p) { return d[at + 26 + p]; });
        if (docU16(d, at) !== 1 || !to) continue;
        if (from[0] + from[1] + from[2] === 0) black = to; else if (Math.min(from[0], from[1], from[2]) === 255) white = to; else return "";
      }
      return black && black !== "000000" ? '<a:duotone><a:srgbClr val="' + black + '"/><a:srgbClr val="' + white + '"/></a:duotone>' : "";
    },
    text: function (node, props) { var text = textOf(node); return text ? "<p:txBody>" + room(props) + "<a:lstStyle/>" + write(text) + "</p:txBody>" : ""; },
    click: function (node) { return click(vwPptRecords((vwArtKid(node, 0xF011) || { d: new Uint8Array(0) }).d).filter(function (one) { return one.t === 0x0FF2; })[0]); },
    modern: function (bytes, frame, props, node) { return newer(modern[bytes.byteOffset], frame, props, node); }
  });

  /* What a shape is, with what it takes from the one on the master it stands for, and from the file's plain shape */
  function prepare(node) {
    if (node.t === 0xF003) { (node.kids || []).forEach(prepare); return; }
    if (node.props || node.t !== 0xF004) return;
    var own = vwArtProps(node), from = own[0x301] && own[0x301].v, chain = [own];
    for (var on = sheet.under || (sheet.feetOf || null), k = 0; from && on && k < 4; on = on.under) {
      vwPptArt(on);
      var above = on.shapes[from];
      if (!above || above === node) continue;
      var got = above.taken || (above.taken = vwArtProps(above));
      chain.push(got);
      from = got[0x301] && got[0x301].v;
      k++;
    }
    node.props = chain.reduceRight(vwPptMerge, {});
  }

  /* The place a shape fills, by the number of its kind, and the words of what it holds */
  function place(node) {
    var held = vwArtKid(node, 0xF011), out = 0;
    vwPptRecords(held ? held.d : new Uint8Array(0)).forEach(function (one) {
      if (one.t === 0x0BC3 && one.d.length > 4) out = one.d[4];
      else if (one.t === 0x0420 && one.d.length) out = one.d[0];
    });
    return out;
  }
  function textOf(node) {
    if (node.text !== undefined) return node.text;
    var held = vwArtKid(node, 0xF00D), records = held ? vwPptRecords(held.d) : [], ref = records.filter(function (one) { return one.t === 0x0F9E; })[0];
    var text = ref ? sheet.texts[docU32(ref.d, 0)] : vwPptTexts(records)[0], data = vwArtKid(node, 0xF011);
    if (!text || !text.words && !text.style) return node.text = null;
    if (!text.runs) {
      text.runs = vwPptRuns(text);
      // The ruler and what newer programs add stand beside the shape
      records.forEach(function (one) { if (one.t === 0x0FA6) text.ruler = one.d; });
      var more = data && vwPptAdded({ d: data.d }, "___PPT9").filter(function (one) { return one.t === 0x0FAC; })[0] || ref && added(docU32(ref.d, 0));
      text.more = [];
      if (more) for (var r = new VwBytes(more.d); r.left() >= 12;) text.more.push(vwPptMore(r, true));
    }
    return node.text = text;
  }
  /* What newer programs say of the [n]th text of this slide's outline */
  function added(n) {
    if (!ppt.outline) {
      ppt.outline = {};
      vwPptAdded(vwPptKid(ppt.top, 0x07D0), "___PPT9").forEach(function (one) {
        var head = one.t === 0x0FAE && vwPptKid(one, 0x0FAF), what = head && vwPptKid(one, 0x0FAC);
        if (what) (ppt.outline[docU32(head.d, 0)] = ppt.outline[docU32(head.d, 0)] || {})[docU32(head.d, 4)] = what;
      });
    }
    return ppt.outline[sheet.id] && ppt.outline[sheet.id][sheet.texts[n].kind];
  }

  /* The room a shape leaves for its words */
  function room(props) {
    var anchor = vwArtNum(props, 0x87, 0), turn = vwArtNum(props, 0x88, 0);
    // What rounding a place to whole units can take from a line it gives back
    return '<a:bodyPr lIns="' + (vwArtNum(props, 0x81, 91440) - 800) + '" tIns="' + vwArtNum(props, 0x82, 45720) + '" rIns="' + (vwArtNum(props, 0x83, 91440) - 800) + '" bIns="' + vwArtNum(props, 0x84, 45720) +
      '" vert="' + ({ 1: "eaVert", 2: "vert270", 3: "vert", 5: "vert" }[turn] || "horz") + '" wrap="' + (vwArtNum(props, 0x85, 0) === 2 ? "none" : "square") + '" anchor="' + (["t", "ctr", "b", "t", "ctr", "b"][anchor] || "t") + '" anchorCtr="' + (anchor > 2 && anchor < 6 ? 1 : 0) + '">' +
      (writer.says(props, 0xBF, 2, false) ? "<a:spAutoFit/>" : "<a:noAutofit/>") + "</a:bodyPr>";
  }

  /* ---- Words ---- */

  function level(text, k) {
    var kind = styles[text.kind] || styles[4] || styles[1] || [], had = kind[k] || kind[0] || { p: {}, c: {} }, ruler = text.rules || (text.rules = vwPptRuler(text.ruler));
    var newer = root && root.spaced && root.spaced[{ 0: "title", 6: "title", 1: "body", 5: "body", 7: "body", 8: "body" }[text.kind] || "other"];
    return { p: Object.assign({}, had.p, ruler.all, ruler.each[k] || {}), c: newer && newer[k] ? Object.assign({}, had.c, newer[k]) : had.c };
  }
  function space(tag, v) {
    return v === undefined ? "" : "<a:" + tag + ">" + (v < 0 ? '<a:spcPts val="' + Math.round(-v / 8 * 100) + '"/>' : '<a:spcPct val="' + v * 1000 + '"/>') + "</a:" + tag + ">";
  }
  function paragraph(tag, k, p, more, inner) {
    var left = p.left || 0, first = p.first === undefined ? left : p.first, sign = "<a:buNone/>", flags = p.bullet || 0;
    if (more && more.picture !== undefined && more.picture !== 0xFFFF && ppt.signs[more.picture]) {
      var drawn = self.keep("sign" + more.picture, vwArtBlip(ppt.signs[more.picture]), rels);
      if (drawn && flags & 1) sign = '<a:buBlip><a:blip r:embed="' + drawn + '"/></a:buBlip>';
    }
    if (flags & 1 && sign === "<a:buNone/>") {
      sign = more && more.counted ? '<a:buAutoNum type="' + (VW_PPT_COUNTS[more.scheme === undefined ? 3 : more.scheme] || "arabicPeriod") + '"' + (more.start > 1 ? ' startAt="' + more.start + '"' : "") + "/>" :
        '<a:buChar char="' + vwXmlEscape(String.fromCharCode(p.sign || 0x2022)) + '"/>';
    }
    if (flags & 1) {
      var tone = flags & 4 && p.signInk !== undefined ? ink(p.signInk) : null, font = flags & 2 && p.signFont !== undefined ? face(p.signFont) : null, big = flags & 8 ? p.signSize : undefined;
      sign = (tone ? '<a:buClr><a:srgbClr val="' + tone + '"/></a:buClr>' : "<a:buClrTx/>") + (big === undefined || !big ? "<a:buSzTx/>" : big > 0 ? '<a:buSzPct val="' + big * 1000 + '"/>' : '<a:buSzPts val="' + -big * 100 + '"/>') +
        (font ? '<a:buFont typeface="' + vwXmlEscape(font.name) + '" charset="' + font.set + '"/>' : "<a:buFontTx/>") + sign;
    }
    return "<a:" + tag + (k ? ' lvl="' + k + '"' : "") + ' marL="' + Math.round(left * VW_PPT_EMU) + '" indent="' + Math.round((first - left) * VW_PPT_EMU) + '" algn="' + (["l", "ctr", "r", "just", "dist", "thaiDist", "justLow"][p.algn || 0] || "l") +
      '" defTabSz="' + Math.round((p.tab || 576) * VW_PPT_EMU) + '" rtl="' + (p.rtl ? 1 : 0) + '">' + space("lnSpc", p.line) + space("spcBef", p.before) + space("spcAft", p.after) + sign +
      (p.tabs && p.tabs.length ? "<a:tabLst>" + p.tabs.map(function (t) { return '<a:tab pos="' + Math.round(t[0] * VW_PPT_EMU) + '" algn="' + (["l", "ctr", "r", "dec"][t[1]] || "l") + '"/>'; }).join("") + "</a:tabLst>" : "") + (inner || "") + "</a:" + tag + ">";
  }
  function letters(tag, c, link, signs) {
    var style = c.style || 0, tone = c.ink === undefined ? null : ink(c.ink), latin = face(c.font), east = face(c.east), symbol = face(c.symbol);
    function typeface(tag, f) { return f ? "<a:" + tag + ' typeface="' + vwXmlEscape(f.name) + '" charset="' + f.set + '"/>' : ""; }
    return "<a:" + tag + ' lang="en-US" sz="' + (c.size || 18) * 100 + '" b="' + (style & 1) + '" i="' + (style >> 1 & 1) + '" u="' + (style & 4 ? "sng" : "none") + '"' + (c.raise ? ' baseline="' + c.raise * 1000 + '"' : "") + (c.space ? ' spc="' + c.space + '"' : "") + (c.kern ? ' kern="' + c.kern + '"' : "") + (c.caps && tag === "defRPr" ? ' cap="' + c.caps + '"' : c.small ? ' cap="small"' : "") + ">" +
      (tone ? '<a:solidFill><a:srgbClr val="' + tone + '"/></a:solidFill>' : "") +
      (style & 0x10 ? '<a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="' + (dark(tone) ? "C0C0C0" : "000000") + '"/></a:outerShdw></a:effectLst>' : "") +
      typeface("latin", signs && symbol || latin) + typeface("ea", east) + (link || "") + "</a:" + tag + ">";
  }
  function dark(tone) {
    var v = parseInt(tone || "000000", 16);
    return (v >> 16) * 0.3 + (v >> 8 & 255) * 0.59 + (v & 255) * 0.11 < 128;
  }

  function alike(a, b) { return !a && !b || !!a && !!b && a.space === b.space && a.caps === b.caps; }

  /* The paragraphs of a text, each and all their runs with the whole of their look */
  function write(text) {
    var words = text.words, out = "", start = 0, runs = text.runs, at = 0, run = 0, group = 0, seen = -1, last;
    // Each count of newer settings goes round after fifteen
    function enter() {
      var g = runs.letters[run] && runs.letters[run].c.group || 0;
      if (run !== seen) { while (group % 16 !== g) group++; seen = run; }
    }
    function own(i) {
      while (run < runs.letters.length - 1 && i >= runs.letters[run].to) { run++; enter(); }
      return runs.letters[run] && i < runs.letters[run].to ? runs.letters[run].c : null;
    }
    enter();
    for (var end = 0, nth = 0; end <= words.length; end++) {
      if (end < words.length && words.charAt(end) !== "\r") continue;
      while (at < runs.paragraphs.length - 1 && start >= runs.paragraphs[at].to) at++;
      own(start);
      var mine = runs.paragraphs[at] && start < runs.paragraphs[at].to ? runs.paragraphs[at] : null, k = mine ? mine.level : 0, base = level(text, k), p = vwPptOver(base.p, mine && mine.p), more = Object.assign({}, base.p, text.more[group] || {});
      if (text.edges && text.edges[nth]) Object.assign(p, text.edges[nth]);
      nth++;
      var body = "";
      for (var i = start; i < end; i = last) {
        var c = vwPptOver(base.c, own(i)), stop = runs.letters[run] && i < runs.letters[run].to ? Math.min(end, runs.letters[run].to) : end, link = "", field = text.fields[i], ch = words.charAt(i);
        text.links.forEach(function (l) {
          if (i >= l.from && i < l.to) { link = l.made === undefined ? l.made = click(l.link) : l.made; stop = Math.min(stop, l.to); }
          else if (l.from > i) stop = Math.min(stop, l.from);
        });
        if (ch === "\u000B") { body += "<a:br>" + letters("rPr", c) + "</a:br>"; last = i + 1; continue; }
        if (field && ch === "*") {
          var says = { number: "", date: vwPptToday(field.how), saved: feet.today ? vwPptToday(feet.how) : feet.saved || "", header: feet.header || "", footer: feet.says || "" }[field.is];
          if (field.is === "number") body += '<a:fld id="" type="slidenum">' + letters("rPr", c, link) + "<a:t>1</a:t></a:fld>";
          else if (says) body += "<a:r>" + letters("rPr", c, link) + "<a:t>" + vwXmlEscape(says) + "</a:t></a:r>";
          last = i + 1;
          continue;
        }
        var look = text.looks && text.looks[i];
        if (look) c = Object.assign({}, c, { space: look.space || c.space, small: look.caps });
        // The signs of a symbol font are in a face of their own
        var signs = /[\uF000-\uF0FF]/.test(ch);
        for (last = i + 1; last < stop && words.charAt(last) !== "\u000B" && !text.fields[last] && /[\uF000-\uF0FF]/.test(words.charAt(last)) === signs && alike(look, text.looks && text.looks[last]); last++);
        var part = words.slice(i, last).replace(/[^]/g, function (mark, n) { return look && text.looks[i + n].small ? mark.toLowerCase() : mark; });
        body += "<a:r>" + letters("rPr", c, link, signs) + "<a:t>" + vwXmlEscape(part.replace(/[\0-\x08\x0E-\x1F\uFFFE\uFFFF]/g, "")) + "</a:t></a:r>";
      }
      out += "<a:p>" + paragraph("pPr", k, p, more) + body + letters("endParaRPr", vwPptOver(base.c, own(Math.max(start, end)))) + "</a:p>";
      start = end + 1;
    }
    return out;
  }

  /* Where tapping something leads, as a hlinkClick */
  function click(link) {
    var how = vwPptKid(link, 0x0FF3);
    if (!how || how.d.length < 13) return "";
    var jump = { 1: "nextslide", 2: "previousslide", 3: "firstslide", 4: "lastslide" }[how.d[10]], known = ppt.links[docU32(how.d, 4)];
    if (how.d[8] === 3) return jump ? '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=' + jump + '"/>' : "";
    if (!known || how.d[8] !== 4) return "";
    var slide = /^(\d+),\d+,/.exec(known.at), to = slide && !known.to && ppt.slides.filter(function (s) { return String(s.id) === slide[1]; })[0];
    if (to) return '<a:hlinkClick r:id="' + rels.add("slide", to.path) + '" action="ppaction://hlinksldjump"/>';
    return known.to ? '<a:hlinkClick r:id="' + rels.add("hyperlink", known.to + (known.at && !slide ? "#" + known.at : ""), true) + '"/>' : "";
  }

  /* ---- The newer form ---- */

  function parse(xml) { return new DOMParser().parseFromString("<p:x " + VW_PPT_SPACES + ">" + xml + "</p:x>", "application/xml").documentElement.firstElementChild; }

  /*
   * A shape, table or diagram from its newer form, [got], put in [frame], which is where the old form
   * has it. It leaves unsaid what it takes from its slide's layout, which the old form says.
   */
  function newer(got, frame, props, node) {
    if (!got) return null;
    var doc = new DOMParser().parseFromString(got.xml.replace(/(<\/?\w+:)E2oFrame\b/g, "$1graphicFrame"), "application/xml"), el = doc.documentElement;
    if (!/^(sp|pic|cxnSp|graphicFrame)$/.test(el.localName) || el.getElementsByTagName("parsererror").length) return null;
    var framed = el.localName === "graphicFrame", spPr = vwAt(el, "spPr"), holder = framed ? el : spPr;
    if (!holder) return null;
    function put(into, xml, before) { return into.insertBefore(doc.importNode(typeof xml === "string" ? parse(xml) : xml, true), before || null); }
    // Its links, by the names this slide has for them, before anything of the old form is put in
    var links = {}, re = /<Relationship\s[^>]*>/g, one;
    while ((one = re.exec(got.rels))) {
      var id = /\sId="([^"]*)"/.exec(one[0]), target = /\sTarget="([^"]*)"/.exec(one[0]), type = /\sType="([^"]*)"/.exec(one[0]), out = /TargetMode="External"/.test(one[0]);
      if (!id || !target || !type) continue;
      var path = got.folder + ("drs/" + target[1]).replace(/^drs\/\//, "").replace(/[^\/]+\/\.\.\//g, "");
      if (out || path in self.files) links[id[1]] = { id: rels.add(type[1], out ? new DOMParser().parseFromString("<x>" + target[1] + "</x>", "application/xml").documentElement.textContent : path, out), path: path, data: /diagramData$/.test(type[1]) };
    }
    [].forEach.call(el.getElementsByTagName("*"), function (e) {
      [].forEach.call(e.attributes, function (a) { if (a.namespaceURI === VW_REL && a.value) a.value = links[a.value] ? links[a.value].id : ""; });
    });
    var had = vwAt(holder, "xfrm");
    // The old form's place is in whole units, and a picture's has room for the shape's shadow as well
    if (had && !vwArtKid(node, 0xF00F) && (props[0x104] || near(had, frame))) frame = "";
    if (had && frame) had.remove();
    if (frame) put(holder, framed ? frame.replace(/(<\/?)a:xfrm/g, "$1p:xfrm") : frame, framed ? vwAt(el, "graphic") : holder.firstChild);
    var ph = vwPlaceOf(el), body = vwAt(el, "txBody"), text = framed ? null : textOf(node), pictured = !framed && props[0x104];
    // One the old form can only have a picture of says all of itself here
    if (body && !text && pictured) text = { kind: ph ? { title: 0, ctrTitle: 6, subTitle: 5, body: 1, obj: 1 }[ph.getAttribute("type") || "obj"] : 4, words: said(body), fields: {} };
    if (ph) ph.remove();
    if (spPr) {
      if (!vwAt(spPr, "prstGeom") && !vwAt(spPr, "custGeom")) put(spPr, '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>');
      var fill = vwFillOf(spPr);
      if (el.localName === "sp" && (fill ? fill.localName === "grpFill" : ph)) { if (fill) fill.remove(); put(spPr, writer.fill(props)); }
      if (ph && !vwAt(spPr, "ln") && el.localName === "sp") put(spPr, writer.line(props, false));
    }
    if (text) {
      var mine = parse("<p:txBody>" + room(props) + "<a:lstStyle>" + [0, 1, 2, 3, 4].map(function (k) {
        var l = level(text, k);
        return paragraph("lvl" + (k + 1) + "pPr", 0, l.p, l.p, letters("defRPr", l.c));
      }).join("") + "</a:lstStyle></p:txBody>");
      if (body && said(body).toLowerCase() === text.words.replace(/[\s\0]+/g, "").toLowerCase() && !Object.keys(text.fields).length) {
        var set = vwAt(body, "bodyPr") || put(body, "<a:bodyPr/>", body.firstChild), known = vwAt(mine, "bodyPr");
        [].forEach.call(known.attributes, function (a) { if (!set.hasAttribute(a.name)) set.setAttribute(a.name, a.value); });
        vwSetLevels(body, doc.importNode(vwLevels(doc, [vwAt(mine, "lstStyle"), vwAt(body, "lstStyle")]), true));
      } else {
        if (body) { finer(body, text); body.remove(); }
        put(el, "<p:txBody>" + room(props) + "<a:lstStyle/>" + write(text) + "</p:txBody>");
      }
    } else if (body) body.remove();
    // A diagram's words name the drawing of it by the shape's own name for that
    Object.keys(links).forEach(function (id) {
      var file = links[id].data && self.files[links[id].path];
      if (file && file.async) self.files[links[id].path] = function () { return file.async("string").then(function (xml) { return xml.replace(/\brelId="([^"]*)"/g, function (all, id) { return links[id] ? 'relId="' + links[id].id + '"' : all; }); }); };
    });
    return new XMLSerializer().serializeToString(el);
  }
  function near(had, frame) {
    var nums = /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(frame), off = vwAt(had, "off"), ext = vwAt(had, "ext");
    return !!nums && !!off && !!ext && [off.getAttribute("x"), off.getAttribute("y"), ext.getAttribute("cx"), ext.getAttribute("cy")].every(function (v, k) { return Math.abs(v - nums[k + 1]) < 3 * VW_PPT_EMU; });
  }
  /*
   * What only [body], the newer form of [text], says of its letters: the room between them and which are
   * small capitals, and where each paragraph begins, which the old form has only by the level. The rest is the old form's to say, and it often has only blanks here for the words
   * themselves: "_" for a small letter.
   */
  function finer(body, text) {
    var words = text.words.split("\r"), list = vwAll(body, "p"), looks = [], start = 0;
    if (words.length > list.length && !words[words.length - 1]) words.pop();
    if (words.length !== list.length) return;
    var edges = [], fit = list.every(function (p, k) {
      var at = start, pPr = vwAt(p, "pPr");
      if (pPr && pPr.hasAttribute("marL")) edges[k] = { left: vwNum(pPr, "marL", 0) / VW_PPT_EMU, first: (vwNum(pPr, "marL", 0) + vwNum(pPr, "indent", 0)) / VW_PPT_EMU };
      [].forEach.call(p.children, function (r) {
        if (!/^(r|br|fld)$/.test(r.localName)) return;
        var t = vwAt(r, "t"), n = r.localName === "r" ? t ? t.textContent.length : 0 : 1, pr = vwAt(r, "rPr"), look = pr && { space: vwNum(pr, "spc", 0), caps: pr.getAttribute("cap") === "small" };
        if (look && (look.space || look.caps)) for (var i = 0; i < n; i++) looks[at + i] = { space: look.space, caps: look.caps, small: look.caps && t && t.textContent.charAt(i) === "_" };
        at += n;
      });
      var ok = at - start === words[k].length;
      start += words[k].length + 1;
      return ok;
    });
    if (fit) { text.looks = looks; text.edges = edges; }
  }
  function said(body) {
    return [].map.call(body.getElementsByTagNameNS(VW_DRAWING, "t"), function (t) { return t.textContent; }).join("").replace(/\s+/g, "");
  }

  function boxOf(node) {
    var head = node.t === 0xF003 ? node.kids[0] : node, at = head && vwArtKid(head, 0xF010);
    if (!at || at.d.length < 8) return null;
    var r = new VwBytes(at.d), wide = at.d.length >= 16, t = wide ? r.i32() : r.i16(), l = wide ? r.i32() : r.i16(), right = wide ? r.i32() : r.i16(), b = wide ? r.i32() : r.i16();
    return { x: l * VW_PPT_EMU, y: t * VW_PPT_EMU, w: (right - l) * VW_PPT_EMU, h: (b - t) * VW_PPT_EMU };
  }
  function top(node, master) {
    var box = (node.t === 0xF003 || node.t === 0xF004) && boxOf(node);
    if (!box || master && node.t === 0xF004 && place(node)) return "";
    prepare(node);
    var props = node.t === 0xF003 && node.kids[0].props, whole = props && props[0x3A9] && props[0x3A9].d && modern[props[0x3A9].d.byteOffset];
    return whole && /^[^]{0,200}<\w+:E2oFrame/.test(whole.xml) && newer(whole, vwArtFrame(box, 0, false, false), props, node) || writer.shape(node, box);
  }

  return {
    top: top,
    /* A sheet's background, [node] being the shape that says it */
    back: function (node) {
      prepare(node);
      var more = node.props[0x3A9], got = more && more.d && modern[more.d.byteOffset], ref = got && /<p:bg(Ref|Pr)[\s>][^]*<\/p:bg\1>/.exec(got.xml);
      if (ref) {
        ref = ref[0].replace(/\sr:(embed|link)="([^"]*)"/g, function (all, how, id) {
          var link = new RegExp('<Relationship\\s(?=[^>]*\\bId="' + id + '")[^>]*\\bTarget="([^"]*)"').exec(got.rels), path = link && got.folder + ("drs/" + link[1]).replace(/^drs\/\//, "").replace(/[^\/]+\/\.\.\//g, "");
          return " r:" + how + '="' + (path && path in self.files ? rels.add("image", path) : "") + '"';
        });
      }
      return "<p:bg>" + (ref || "<p:bgPr>" + writer.fill(node.props).replace('scaled="1"', 'scaled="0"') + "<a:effectLst/></p:bgPr>") + "</p:bg>";
    },
    /* The date, number and words at a slide's foot, which it shows as its master has them where it has none itself */
    feet: function (nodes) {
      var own = {}, out = "", on = sheet.under;
      nodes.forEach(function (node) { if (node.t === 0xF004) own[place(node)] = true; });
      var dg = on && vwPptArt(on), all = dg && vwArtKid(dg, 0xF003);
      if (!all) return "";
      all.kids.forEach(function (node) {
        var what = node.t === 0xF004 && place(node);
        if (!(what >= 7 && what <= 9) || own[what] || !{ 7: feet.date, 8: feet.number, 9: feet.footer && feet.says }[what]) return;
        out += top(Object.assign({}, node, { props: undefined, text: undefined }), false);
      });
      return out;
    }
  };
};

/* A shape's settings over those it takes from another. Of several answers in one, each that is said counts */
function vwPptMerge(under, over) {
  var out = Object.assign({}, under);
  Object.keys(over).forEach(function (id) {
    var mine = over[id], had = out[id];
    if (!mine) return;
    if ((id & 0x3F) === 0x3F && had) {
      var says = mine.v >>> 16;
      mine = { v: (((had.v >>> 16 | says) << 16 | had.v & 0xFFFF & ~says | mine.v & says & 0xFFFF) >>> 0), d: null };
    }
    out[id] = mine;
  });
  return out;
}
