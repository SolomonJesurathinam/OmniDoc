"use strict";

/*
 * What the readers of Office's files before 2007 share: bytes read in turn, and the compound
 * file, a small filesystem that .doc, .xls and .ppt files all are.
 */

/* Bytes read in turn */
function VwBytes(b, at) {
  this.b = b;
  this.at = at || 0;
}
VwBytes.prototype = {
  u8: function () { return this.b[this.at++]; },
  u16: function () { this.at += 2; return this.b[this.at - 2] | this.b[this.at - 1] << 8; },
  i16: function () { return this.u16() << 16 >> 16; },
  u32: function () { return this.u16() + this.u16() * 0x10000; },
  i32: function () { return this.u32() | 0; },
  f64: function () { this.at += 8; return new DataView(this.b.buffer, this.b.byteOffset + this.at - 8, 8).getFloat64(0, true); },
  skip: function (n) { this.at += n; return this; },
  left: function () { return this.b.length - this.at; },
  /* [n] characters, two bytes each where [wide] */
  chars: function (n, wide) {
    var out = "";
    for (var i = 0; i < n && this.at < this.b.length; i++) out += String.fromCharCode(wide ? this.u16() : this.u8());
    return out;
  },
  /* A string with its length before it, in [size] bytes */
  text: function (size) {
    var n = size === 1 ? this.u8() : this.u16();
    return n ? this.chars(n, this.u8() & 1) : "";
  },
  /* A string that says how it is written even when it is empty */
  marked: function () {
    var n = this.u16(), wide = this.u8() & 1;
    return this.chars(n, wide);
  }
};

/* Several runs of bytes as one */
function vwJoined(parts) {
  if (parts.length === 1) return parts[0];
  var out = new Uint8Array(parts.reduce(function (sum, p) { return sum + p.length; }, 0)), at = 0;
  parts.forEach(function (p) { out.set(p, at); at += p.length; });
  return out;
}

function vwXmlEscape(text) {
  return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, "");
}

/* ------------------------------------------------------------------------------------
 * Bytes
 * ---------------------------------------------------------------------------------- */

function docU16(b, at) { return b[at] | (b[at + 1] << 8); }
function docI16(b, at) { var v = docU16(b, at); return v & 0x8000 ? v - 0x10000 : v; }
function docU32(b, at) { return (b[at] | (b[at + 1] << 8) | (b[at + 2] << 16)) + b[at + 3] * 0x1000000; }
function docI32(b, at) { return b[at] | (b[at + 1] << 8) | (b[at + 2] << 16) | (b[at + 3] << 24); }

function docFail(why) {
  throw new Error(why);
}

/* ------------------------------------------------------------------------------------
 * The compound file
 * ---------------------------------------------------------------------------------- */

/*
 * Reads the streams out of a compound file: the FAT from the header's list of FAT
 * sectors, the directory from its chain, and each stream from its own chain, or from
 * the mini stream when it is small.
 *
 * Each of the file's numbers is held to what a file of its length could mean: no more
 * FAT sectors than it has sectors, no stream longer than it is, and no chain through
 * the same sector twice, since a damaged FAT can point at itself for ever. Believed,
 * an eight-kilobyte file held the reader for seconds, and a directory that led back
 * to itself was read sixty-five thousand times over into hundreds of megabytes.
 */
function docCompound(bytes, what) {
  what = what || "Word document";
  if (bytes.length < 512 || bytes[0] !== 0xD0 || bytes[1] !== 0xCF || bytes[2] !== 0x11 || bytes[3] !== 0xE0) {
    docFail("This is not a " + what + ".");
  }
  var sectorSize = 1 << docU16(bytes, 0x1E);
  var miniSize = 1 << docU16(bytes, 0x20);
  var fatCount = docU32(bytes, 0x2C);
  var firstDir = docU32(bytes, 0x30);
  var cutoff = docU32(bytes, 0x38);
  var firstMiniFat = docU32(bytes, 0x3C);
  var firstDifat = docU32(bytes, 0x44);
  // The format's sectors are 512 bytes, or 4,096 in its fourth version, and no other size
  if ((sectorSize !== 512 && sectorSize !== 4096) || miniSize > sectorSize) docFail("This " + what + " is damaged.");
  var perSector = sectorSize / 4;
  var sectorCount = Math.max(0, Math.floor((bytes.length - sectorSize) / sectorSize));
  var room = sectorCount * sectorSize;

  function sector(n) {
    var at = (n + 1) * sectorSize;
    return at + sectorSize <= bytes.length ? at : -1;
  }

  // The FAT, from the sector list in the header and in the DIFAT chain after it
  fatCount = Math.min(fatCount, sectorCount);
  var fatSectors = [];
  var i;
  for (i = 0; i < 109 && fatSectors.length < fatCount; i++) fatSectors.push(docU32(bytes, 0x4C + i * 4));
  var difat = firstDifat;
  var walked = new Uint8Array(sectorCount);
  while (difat < sectorCount && !walked[difat] && fatSectors.length < fatCount) {
    walked[difat] = 1;
    var at = sector(difat);
    if (at < 0) break;
    for (i = 0; i < perSector - 1 && fatSectors.length < fatCount; i++) fatSectors.push(docU32(bytes, at + i * 4));
    difat = docU32(bytes, at + (perSector - 1) * 4);
  }
  var fat = new Uint32Array(sectorCount + 1);
  fat.fill(0xFFFFFFFE);
  for (i = 0; i < fatSectors.length; i++) {
    var fs = sector(fatSectors[i]);
    if (fs < 0) continue;
    for (var j = 0; j < perSector; j++) {
      var n = i * perSector + j;
      if (n <= sectorCount) fat[n] = docU32(bytes, fs + j * 4);
    }
  }

  // A chain ends at its end mark, at a sector the table does not reach, or at a sector
  // it has already passed through
  function chain(start, table, limit) {
    var out = [];
    var seen = new Uint8Array(table.length);
    var n = start;
    while (n < table.length && !seen[n] && out.length < limit) {
      seen[n] = 1;
      out.push(n);
      n = table[n];
    }
    return out;
  }

  function readChain(start, size) {
    var out = new Uint8Array(size);
    var sectors = chain(start, fat, Math.ceil(size / sectorSize) + 1);
    var done = 0;
    for (var s = 0; s < sectors.length && done < size; s++) {
      var at = sector(sectors[s]);
      if (at < 0) break;
      var take = Math.min(sectorSize, size - done);
      out.set(bytes.subarray(at, at + take), done);
      done += take;
    }
    return out;
  }

  // The directory: 128-byte entries, the root first, each kept at its id so that the
  // tree's sibling and child links can be followed
  var dirSectors = chain(firstDir, fat, sectorCount);
  var entries = [];
  var ids = [];
  for (i = 0; i < dirSectors.length; i++) {
    var ds = sector(dirSectors[i]);
    if (ds < 0) break;
    for (var e = 0; e + 128 <= sectorSize; e += 128) {
      var at2 = ds + e;
      var id = i * (sectorSize / 128) + e / 128;
      var nameLen = docU16(bytes, at2 + 64);
      var type = bytes[at2 + 66];
      if (!type || nameLen < 2 || nameLen > 64) continue;
      var name = "";
      for (var c = 0; c < nameLen - 2; c += 2) name += String.fromCharCode(docU16(bytes, at2 + c));
      var entry = { name: name, type: type, start: docU32(bytes, at2 + 116), size: docU32(bytes, at2 + 120),
        left: docU32(bytes, at2 + 68), right: docU32(bytes, at2 + 72), child: docU32(bytes, at2 + 76), path: null };
      entries.push(entry);
      ids[id] = entry;
    }
  }
  if (!entries.length) docFail("This " + what + " is damaged.");

  // Each entry's path from the root, "Storage/Stream", walking every storage's tree of
  // children once; a damaged tree that loops is cut where it meets an entry again
  var named = new Uint8Array(ids.length);
  function place(id, prefix, depth) {
    var stack = [id];
    while (stack.length) {
      var n = stack.pop();
      var it = ids[n];
      if (!it || named[n]) continue;
      named[n] = 1;
      it.path = prefix + it.name;
      stack.push(it.left, it.right);
      if (it.type === 1 && depth < 8) place(it.child, it.path + "/", depth + 1);
    }
  }
  if (ids[0]) place(ids[0].child, "", 0);

  // Small streams live inside the root entry's stream, in mini sectors
  var root = entries[0];
  var mini = null;
  var miniFat = null;
  function miniStream() {
    if (mini) return;
    mini = readChain(root.start, Math.min(root.size, room));
    var raw = readChain(firstMiniFat, Math.ceil(mini.length / miniSize) * 4);
    miniFat = new Uint32Array(raw.length / 4);
    for (var k = 0; k < miniFat.length; k++) miniFat[k] = docU32(raw, k * 4);
  }

  // A stream by its path; a bare name is the root's stream of that name, or failing
  // that the first of that name anywhere, as a damaged tree may leave it unplaced
  function find(path, placed) {
    var k;
    for (k = 1; k < entries.length; k++) {
      if (entries[k].type === 2 && entries[k].path === path) return entries[k];
    }
    if (placed || path.indexOf("/") >= 0) return null;
    for (k = 1; k < entries.length; k++) {
      if (entries[k].type === 2 && entries[k].name === path) return entries[k];
    }
    return null;
  }

  return {
    // Whether there is such a stream, without reading it: how prose.js tells a
    // presentation from a Word document. placed counts only one at that very path
    has: function (path, placed) {
      return !!find(path, placed);
    },
    stream: function (path) {
      var s = find(path);
      if (s) {
        if (s.size > 256 * 1024 * 1024) docFail("This " + what + " is too large to open here.");
        if (s.size >= cutoff) return readChain(s.start, Math.min(s.size, room));
        miniStream();
        var size = Math.min(s.size, mini.length);
        var out = new Uint8Array(size);
        var sectors = chain(s.start, miniFat, Math.ceil(size / miniSize) + 1);
        var done = 0;
        for (var m = 0; m < sectors.length && done < size; m++) {
          var at = sectors[m] * miniSize;
          var take = Math.min(miniSize, size - done);
          if (at + take > mini.length) break;
          out.set(mini.subarray(at, at + take), done);
          done += take;
        }
        return out;
      }
      return null;
    },
    // Writes [data], as long as the stream was, over it in the bytes this file was read from
    put: function (path, data) {
      var s = find(path), inMini = s.size < cutoff, size = inMini ? miniSize : sectorSize;
      if (inMini) miniStream();
      var sectors = chain(s.start, inMini ? miniFat : fat, Math.ceil(data.length / size) + 1);
      var holders = inMini ? chain(root.start, fat, sectorCount) : null;
      for (var k = 0; k < sectors.length && k * size < data.length; k++) {
        var in1 = sectors[k] * miniSize;
        var at = inMini ? sector(holders[Math.floor(in1 / sectorSize)]) + in1 % sectorSize : sector(sectors[k]);
        if (at >= 0) bytes.set(data.subarray(k * size, Math.min(data.length, (k + 1) * size)), at);
      }
    }
  };
}
