"use strict";

/*
 * An .xlsb holds what an .xlsx does, in the same parts under the same names, but its workbook, its
 * sheets, their tables and its styles are lists of records, as MS-XLSB describes, where an .xlsx has
 * XML. SheetJS reads its values and no more. Each of those parts is written over here as the XML it
 * would be, as far as xlsx-styles.js reads it, so that one page draws both.
 */

/* Records, by the numbers MS-XLSB gives them */
var VW_XLSB_CELLS = { 1: 1, 2: 1, 3: 1, 4: 1, 5: 1, 6: 1, 7: 1, 8: 1, 9: 1, 10: 1, 11: 1, 62: 1 };

/* Calls [each] with every record in [b], its number and what it holds, a VwBytes */
function vwXlsbRecords(b, each) {
  var at = 0;
  while (at < b.length) {
    var type = b[at++], size = 0, shift = 0, more;
    if (type & 0x80) type = type & 0x7F | (b[at++] & 0x7F) << 7;
    do {
      more = b[at++];
      size |= (more & 0x7F) << shift;
      shift += 7;
    } while (more & 0x80 && shift < 28);
    if (size < 0 || at + size > b.length) return;
    if (each(type, new VwBytes(b.subarray(at, at + size))) === false) return;
    at += size;
  }
}

/* A string with its length before it, four bytes, all ones for none */
function vwXlsbText(r) {
  var n = r.u32();
  return n === 0xFFFFFFFF ? null : r.chars(Math.min(n, r.left() >> 1), true);
}

function vwXlsbAttr(name, value) {
  return value === null || value === undefined ? "" : " " + name + '="' + vwXmlEscape(value) + '"';
}

/* A colour, as the element [tag], or "" for one left out */
function vwXlsbColour(r, tag) {
  var kind = r.u8() >> 1, number = r.u8(), tint = r.i16(), red = r.u8(), green = r.u8(), blue = r.u8();
  r.skip(1);
  var said = kind === 0 ? ' auto="1"' : kind === 1 ? ' indexed="' + number + '"' : kind === 2 ? ' rgb="FF' + vwXlHex([red, green, blue]) + '"' :
    kind === 3 ? ' theme="' + number + '"' : null;
  return said === null ? "" : "<" + tag + said + (tint ? ' tint="' + tint / 32767 + '"' : "") + "/>";
}

function vwXlsbRef(r0, r1, c0, c1) {
  var first = XLSX.utils.encode_cell({ r: r0, c: c0 });
  return r0 === r1 && c0 === c1 ? first : first + ":" + XLSX.utils.encode_cell({ r: r1, c: c1 });
}

/* [n] ranges, each its rows and then its columns, as a list */
function vwXlsbRanges(r, n) {
  var out = [];
  while (n-- > 0 && r.left() >= 16) out.push([r.u32(), r.u32(), r.u32(), r.u32()]);
  return out;
}

function vwXlsbSqref(ranges) {
  return ranges.map(function (g) { return vwXlsbRef(g[0], g[1], g[2], g[3]); }).join(" ");
}

/* ---------------------------------------------------------------------------------------------
 * Styles
 * --------------------------------------------------------------------------------------------- */

function vwXlsbFont(r) {
  var height = r.u16(), flags = r.u16(), weight = r.u16(), script = r.u16(), under = r.u8();
  r.skip(3);
  var colour = vwXlsbColour(r, "color");
  r.skip(1);
  var name = vwXlsbText(r);
  return (weight >= 700 ? "<b/>" : "") + (flags & 2 ? "<i/>" : "") + (flags & 8 ? "<strike/>" : "") + vwXlsbUnder(under) +
    (script === 1 || script === 2 ? '<vertAlign val="' + (script === 1 ? "superscript" : "subscript") + '"/>' : "") +
    '<sz val="' + height / 20 + '"/>' + (/auto=/.test(colour) ? "" : colour) + "<name" + vwXlsbAttr("val", name) + "/>";
}

function vwXlsbUnder(under) {
  return under ? '<u val="' + (under === 2 ? "double" : under === 0x22 ? "doubleAccounting" : under === 0x21 ? "singleAccounting" : "single") + '"/>' : "";
}

function vwXlsbFill(r) {
  var kind = r.u32(), front = vwXlsbColour(r, "fgColor"), back = vwXlsbColour(r, "bgColor");
  if (kind !== 0x28) return '<fill><patternFill patternType="' + (VW_XLS_PATTERNS[kind] || "none") + '">' + front + back + "</patternFill></fill>";
  var path = r.u32(), turn = r.f64(), left = r.f64(), right = r.f64(), top = r.f64(), bottom = r.f64(), stops = "";
  for (var n = r.u32(); n > 0 && r.left() >= 16; n--) {
    var colour = vwXlsbColour(r, "color");
    stops += '<stop position="' + r.f64() + '">' + colour + "</stop>";
  }
  return "<fill><gradientFill" + (path ? ' type="path"' + vwXlsbAttr("left", left) + vwXlsbAttr("right", right) + vwXlsbAttr("top", top) +
    vwXlsbAttr("bottom", bottom) : vwXlsbAttr("degree", turn)) + ">" + stops + "</gradientFill></fill>";
}

function vwXlsbLine(name, kind, colour) {
  return "<" + name + (kind ? ' style="' + VW_XLS_LINES[kind] + '"' : "") + ">" + colour + "</" + name + ">";
}

function vwXlsbBorder(r) {
  var flags = r.u8(), sides = {};
  ["top", "bottom", "left", "right", "diagonal"].forEach(function (name) {
    var kind = r.u8();
    r.skip(1);
    sides[name] = vwXlsbLine(name, kind, vwXlsbColour(r, "color"));
  });
  return "<border" + (flags & 1 ? ' diagonalDown="1"' : "") + (flags & 2 ? ' diagonalUp="1"' : "") + ">" + sides.left + sides.right + sides.top + sides.bottom + sides.diagonal + "</border>";
}

function vwXlsbXf(r) {
  r.skip(2);
  var format = r.u16(), font = r.u16(), fill = r.u16(), border = r.u16(), turn = r.u8(), indent = r.u8(), flags = r.u16();
  return '<xf numFmtId="' + format + '" fontId="' + font + '" fillId="' + fill + '" borderId="' + border + '"><alignment horizontal="' + (VW_XLS_ALIGN[flags & 7] || "general") +
    '" vertical="' + (VW_XLS_VALIGN[flags >> 3 & 7] || "bottom") + '" textRotation="' + turn + '" indent="' + indent + '"' +
    (flags & 0x40 ? ' wrapText="1"' : "") + (flags & 0x100 ? ' shrinkToFit="1"' : "") + "/></xf>";
}

/* A format that sets only some things, for a rule or a table's style: a list of what it sets */
function vwXlsbDxf(r) {
  var lines = { 6: "top", 7: "bottom", 8: "left", 9: "right", 10: "diagonal", 11: "vertical", 12: "horizontal" };
  var font = "", border = {}, kind = null, front = "", back = "", gradient = null, stops = "";
  r.skip(4);
  for (var n = r.u16(); n > 0 && r.left() >= 4; n--) {
    var type = r.u16(), end = r.at + r.u16() - 2;
    if (type === 0) kind = r.u8();
    else if (type === 1) front = vwXlsbColour(r, "fgColor");
    else if (type === 2) back = vwXlsbColour(r, "bgColor");
    else if (type === 3) {
      var path = r.u32(), turn = r.f64(), left = r.f64();
      r.skip(8);
      gradient = path ? ' type="path"' + vwXlsbAttr("left", left) + vwXlsbAttr("top", r.f64()) : vwXlsbAttr("degree", turn);
    } else if (type === 4) {
      r.skip(2);
      var place = r.f64();
      stops += '<stop position="' + place + '">' + vwXlsbColour(r, "color") + "</stop>";
    } else if (type === 5) font += vwXlsbColour(r, "color");
    else if (lines[type]) {
      var colour = vwXlsbColour(r, "color");
      border[lines[type]] = vwXlsbLine(lines[type], r.u16(), colour);
    } else if (type === 0x19) font += '<b val="' + (r.u16() >= 700 ? 1 : 0) + '"/>';
    else if (type === 0x1A) font += vwXlsbUnder(r.u16()) || '<u val="none"/>';
    else if (type === 0x1C) font += '<i val="' + r.u8() + '"/>';
    else if (type === 0x1D) font += '<strike val="' + r.u8() + '"/>';
    r.at = end;
  }
  var fill = gradient !== null ? "<gradientFill" + gradient + ">" + stops + "</gradientFill>" :
    kind !== null || front || back ? "<patternFill" + (kind !== null ? ' patternType="' + (VW_XLS_PATTERNS[kind] || "none") + '"' : "") + ">" + front + back + "</patternFill>" : "";
  var sides = ["left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"].map(function (side) { return border[side] || ""; }).join("");
  return "<dxf>" + (font ? "<font>" + font + "</font>" : "") + (fill ? "<fill>" + fill + "</fill>" : "") + (sides ? "<border>" + sides + "</border>" : "") + "</dxf>";
}

/* The styles part: { xml, fonts, dxfs }, the last two lists to look in from elsewhere */
function vwXlsbStyles(b) {
  var formats = "", fonts = [], fills = "", borders = "", xfs = "", dxfs = [], colours = "", tables = "", cells = false, own = false;
  vwXlsbRecords(b, function (type, r) {
    if (type === 44) formats += '<numFmt numFmtId="' + r.u16() + '"' + vwXlsbAttr("formatCode", vwXlsbText(r)) + "/>";
    else if (type === 43) fonts.push(vwXlsbFont(r));
    else if (type === 45) fills += vwXlsbFill(r);
    else if (type === 46) borders += vwXlsbBorder(r);
    else if (type === 617 || type === 618) cells = type === 617;
    else if (type === 47 && cells) xfs += vwXlsbXf(r);
    else if (type === 507) dxfs.push(vwXlsbDxf(r));
    else if (type === 565 || type === 566) own = type === 565;
    else if (type === 475 && own) colours += '<rgbColor rgb="FF' + vwXlHex([r.u8(), r.u8(), r.u8()]) + '"/>';
    else if (type === 510) {
      r.skip(6);
      tables += "<tableStyle" + vwXlsbAttr("name", vwXlsbText(r)) + ">";
    } else if (type === 512) {
      var kind = r.u32(), size = r.u32();
      tables += '<tableStyleElement type="' + VW_XLS_PARTS[kind] + '" size="' + size + '" dxfId="' + r.u32() + '"/>';
    } else if (type === 511) tables += "</tableStyle>";
  });
  return {
    xml: "<styleSheet><numFmts>" + formats + "</numFmts><fonts>" + fonts.map(function (f) { return "<font>" + f + "</font>"; }).join("") + "</fonts><fills>" + fills + "</fills><borders>" + borders +
      "</borders><cellXfs>" + xfs + "</cellXfs><dxfs>" + dxfs.join("") + "</dxfs><tableStyles>" + tables + "</tableStyles>" +
      (colours ? "<colors><indexedColors>" + colours + "</indexedColors></colors>" : "") + "</styleSheet>",
    fonts: fonts, dxfs: dxfs
  };
}

/* ---------------------------------------------------------------------------------------------
 * The workbook
 * --------------------------------------------------------------------------------------------- */

/* The workbook part: { xml, book }, with what its formulas go by, as vwXlsNames has it */
function vwXlsbBook(b) {
  var sheets = "", listed = [], names = [], books = [], externs = [], again = false;
  vwXlsbRecords(b, function (type, r) {
    if (type === 156) {
      var state = r.u32();
      r.skip(4);
      var id = vwXlsbText(r), name = vwXlsbText(r) || "";
      listed.push(name);
      sheets += "<sheet" + vwXlsbAttr("name", name) + (state ? ' state="' + (state === 1 ? "hidden" : "veryHidden") + '"' : "") + vwXlsbAttr("r:id", id) + "/>";
    } else if (type === 39) {
      r.skip(9);
      names.push(vwXlsbText(r) || "");
    } else if (type >= 355 && type <= 358 || type === 667) books.push(type === 357 || type === 358);
    else if (type === 362) for (var n = r.u32(); n > 0 && r.left() >= 12; n--) externs.push([r.u32(), r.i32(), r.i32()]);
  });
  return { xml: "<workbook><sheets>" + sheets + "</sheets></workbook>", book: vwXlsNames(listed, books, externs, names) };
}

/* The runs of each of the workbook's strings that has any, as a cell's r is in an .xlsx, by its number */
function vwXlsbStrings(b, fonts) {
  var out = {}, n = 0;
  vwXlsbRecords(b, function (type, r) {
    if (type !== 19) return;
    var flags = r.u8(), text = vwXlsbText(r) || "";
    if (flags & 1) out[n] = vwXlsbRuns(text, r, fonts);
    n++;
  });
  return out;
}

function vwXlsbRuns(text, r, fonts) {
  var runs = [];
  for (var n = r.u32(); n > 0 && r.left() >= 4; n--) runs.push([r.u16(), r.u16()]);
  if (!runs.length || runs[0][0] > 0) runs.unshift([0, null]);
  return runs.map(function (run, i) {
    var piece = text.slice(run[0], i + 1 < runs.length ? runs[i + 1][0] : text.length);
    return piece && "<r>" + (run[1] !== null && fonts[run[1]] ? "<rPr>" + fonts[run[1]] + "</rPr>" : "") + '<t xml:space="preserve">' + vwXmlEscape(piece) + "</t></r>";
  }).join("");
}

/* ---------------------------------------------------------------------------------------------
 * Rules
 * --------------------------------------------------------------------------------------------- */

/* A rule's kinds that go by their second number alone */
var VW_XLSB_RULES = { 7: "uniqueValues", 9: "containsBlanks", 10: "notContainsBlanks", 11: "containsErrors", 12: "notContainsErrors", 27: "duplicateValues" };

/* The formulas before a record Excel 2010 added, with its ranges, both of which it may have */
function vwXlsbAhead(r) {
  var flags = r.u32(), out = { ranges: [], formulas: [] }, n;
  if (flags & 2) for (n = r.u32(); n > 0 && r.left() >= 8; n--) {
    r.skip(4);
    out.ranges = out.ranges.concat(vwXlsbRanges(r, r.u32()));
  }
  if (flags & 4) for (n = r.u32(); n > 0 && r.left() >= 12; n--) {
    r.skip(4);
    var size = r.u32(), extra = r.u32();
    out.formulas.push(r.b.subarray(r.at, r.at + size));
    r.skip(size + extra);
  }
  return out;
}

function vwXlsbGuid(r) {
  function hex(n, size) { return ("0000000" + n.toString(16)).slice(-size).toUpperCase(); }
  var out = hex(r.u32(), 8) + "-" + hex(r.u16(), 4) + "-" + hex(r.u16(), 4) + "-";
  for (var i = 0; i < 8; i++) out += (i === 2 ? "-" : "") + hex(r.u8(), 2);
  return "{" + out + "}";
}

/*
 * A sheet's conditional formatting, taking each of its records in turn. [newer] those Excel 2010 added, which
 * keep their ranges and their formulas ahead of them, and go in the sheet's extension.
 */
function VwXlsbRules(book, dxfs) {
  this.book = book;
  this.dxfs = dxfs;
  this.old = this.newer = "";
  this.ranges = [];
  this.rule = null;
}

VwXlsbRules.prototype.formula = function (bytes) {
  var g = this.ranges[0] || [0, 0, 0, 0];
  return vwXlsFormula(bytes, { r: g[0], c: g[2] }, this.book, null, true);
};

VwXlsbRules.prototype.take = function (type, r) {
  var newer = type > 1000, rule = this.rule, self = this, ahead, pre = newer ? "x14:" : "";
  if (type === 461 || type === 1046) {
    if (newer) this.ranges = vwXlsbAhead(r).ranges;
    else {
      r.skip(8);
      this.ranges = vwXlsbRanges(r, r.u32());
    }
  } else if (type === 463 || type === 1048) {
    ahead = newer ? vwXlsbAhead(r) : null;
    var kind = r.u32(), sort = r.u32(), dxf = r.u32(), order = r.u32(), param = r.u32();
    r.skip(8);
    var flags = r.u16(), sizes = [r.u32(), r.u32(), r.u32()], text = vwXlsbText(r), a = "", name, list = [];
    if (ahead) list = ahead.formulas;
    else sizes.forEach(function (size) {
      if (!size || r.left() < 8) return;
      var n = r.u32();
      list.push(r.b.subarray(r.at, r.at + n));
      r.skip(n);
      r.skip(r.u32());
    });
    if (kind === 1) {
      name = "cellIs";
      a = vwXlsbAttr("operator", VW_XLS_COMPARES[param]);
    } else if (kind === 3) name = "colorScale";
    else if (kind === 4) name = "dataBar";
    else if (kind === 6) name = "iconSet";
    else if (kind === 5) {
      name = "top10";
      a = ' rank="' + param + '"' + (flags & 8 ? ' bottom="1"' : "") + (flags & 16 ? ' percent="1"' : "");
    } else if (sort === 25 || sort === 26 || sort === 29 || sort === 30) {
      name = "aboveAverage";
      a = (flags & 4 ? "" : ' aboveAverage="0"') + (sort > 28 ? ' equalAverage="1"' : "") + (param ? ' stdDev="' + param + '"' : "");
    } else if (sort === 8) {
      name = VW_XLS_TEXTS[param] || "containsText";
      a = vwXlsbAttr("text", text);
    } else if (VW_XLS_PERIODS[sort]) {
      name = "timePeriod";
      a = vwXlsbAttr("timePeriod", VW_XLS_PERIODS[sort]);
    } else name = VW_XLSB_RULES[sort] || "expression";
    var said = list.map(function (one) { return self.formula(one); });
    // One with something in it that is not known asks for nothing, rather than for another thing
    this.rule = rule = { skip: said.some(function (f) { return f === null; }), body: "", id: null, end: "" };
    var tag = newer ? "f" : "formula";
    rule.body = said.map(function (f) { return "<" + tag + ">" + vwXmlEscape(f) + "</" + tag + ">"; }).join("");
    if (newer && r.b.length >= 20) rule.id = vwXlsbGuid(new VwBytes(r.b, r.b.length - 20));
    if (newer && this.dxfs[dxf]) rule.body += this.dxfs[dxf];
    rule.head = "<" + pre + 'cfRule type="' + name + '"' + (!newer && dxf !== 0xFFFFFFFF ? ' dxfId="' + dxf + '"' : "") + (order ? ' priority="' + order + '"' : "") +
      (flags & 2 ? ' stopIfTrue="1"' : "") + (rule.id ? ' id="' + rule.id + '"' : "") + a + ">";
  } else if (!rule) return;
  else if (type === 464 || type === 1049) {
    if (!rule.skip && this.ranges.length) {
      var whole = rule.head + rule.body + rule.end + "</" + pre + "cfRule>", where = vwXlsbSqref(this.ranges);
      if (newer) this.newer += "<x14:conditionalFormatting>" + whole + "<xm:sqref>" + where + "</xm:sqref></x14:conditionalFormatting>";
      else this.old += '<conditionalFormatting sqref="' + where + '">' + whole + "</conditionalFormatting>";
    }
    this.rule = null;
  } else if (type === 469) rule.body += "<colorScale>";
  else if (type === 470) rule.body += "</colorScale>";
  else if (type === 467) {
    var least = r.u8(), most = r.u8();
    rule.body += '<dataBar minLength="' + least + '" maxLength="' + most + '"' + (r.u8() ? "" : ' showValue="0"') + ">";
  } else if (type === 468) rule.body += "</dataBar>";
  else if (type === 465 || type === 1052) {
    if (newer) r.skip(4);
    var set = r.u32(), how = r.u16();
    rule.body += "<" + pre + 'iconSet iconSet="' + (VW_XLS_ICONS[set] || "3TrafficLights1") + '"' + (how & 1 ? ' custom="1"' : "") + (how & 2 ? ' showValue="0"' : "") + (how & 4 ? ' reverse="1"' : "") + ">";
  } else if (type === 466 || type === 1155) rule.body += "</" + pre + "iconSet>";
  else if (type === 1112) {
    r.skip(4);
    var from = r.i32();
    rule.body += '<x14:cfIcon iconSet="' + (VW_XLS_ICONS[from] || "NoIcons") + '" iconId="' + r.u32() + '"/>';
  } else if (type === 471 || type === 1050) {
    ahead = newer ? vwXlsbAhead(r) : null;
    var what = r.u32(), number = r.f64();
    r.skip(4);
    var from2 = r.u32(), size = r.u32(), own = ahead && ahead.formulas[0];
    if (!own && size && r.left() >= 4) {
      var len = r.u32();
      own = r.b.subarray(r.at, r.at + len);
    }
    var f = own ? this.formula(own) : null, sort2 = VW_XLS_THRESHOLDS[what] || { 8: "autoMin", 9: "autoMax" }[what] || "num", bound = /^(min|max|auto)/.test(sort2) ? "" : f === null ? String(number) : f;
    rule.body += "<" + pre + 'cfvo type="' + sort2 + '"' + (newer ? "" : bound === "" ? "" : vwXlsbAttr("val", bound)) + (from2 ? "" : ' gte="0"') + (newer && bound !== "" ? "><xm:f>" + vwXmlEscape(bound) + "</xm:f></x14:cfvo>" : "/>");
  } else if (type === 564) rule.body += vwXlsbColour(r, "color");
  else if (type === 1146) {
    r.skip(4);
    rule.end = "<extLst><ext><x14:id>" + vwXlsbGuid(r) + "</x14:id></ext></extLst>";
  } else if (type === 1051) {
    r.skip(4);
    var min = r.u8(), max = r.u8(), shows = r.u8(), way = r.u8(), axis = r.u8(), bits = r.u16();
    rule.colours = (bits & 1 ? ["borderColor"] : []).concat(bits & 4 ? ["negativeFillColor"] : [], bits & 8 ? ["negativeBorderColor"] : [], axis === 2 ? [] : ["axisColor"]);
    rule.body += '<x14:dataBar minLength="' + min + '" maxLength="' + max + '"' + (shows ? "" : ' showValue="0"') + (bits & 1 ? ' border="1"' : "") + (bits & 2 ? "" : ' gradient="0"') +
      (way ? ' direction="' + (way === 1 ? "leftToRight" : "rightToLeft") + '"' : "") + (bits & 4 ? "" : ' negativeBarColorSameAsPositive="1"') + (bits & 8 ? ' negativeBarBorderColorSameAsPositive="0"' : "") +
      (axis ? ' axisPosition="' + (axis === 1 ? "middle" : "none") + '"' : "") + ">";
  } else if (type === 1055 && rule.colours) {
    r.skip(4);
    var part = rule.colours.shift();
    if (part) rule.body += vwXlsbColour(r, "x14:" + part);
  } else if (type === 1156) rule.body += "</x14:dataBar>";
};

/* ---------------------------------------------------------------------------------------------
 * Sheets
 * --------------------------------------------------------------------------------------------- */

var VW_XLSB_SPARKS = ["colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst", "colorLast", "colorHigh", "colorLow"];

/* A group of small charts as its element's start, with its colours */
function vwXlsbSparkGroup(r) {
  r.skip(4);
  var flags = r.u16(), colours = VW_XLSB_SPARKS.map(function (name) { return vwXlsbColour(r, "x14:" + name); }).join(""), most = r.f64(), least = r.f64(), weight = r.f64(), kind = r.u32();
  function on(bit, name) { return flags & bit ? " " + name + '="1"' : ""; }
  function end(name, alone, group, value) {
    return flags & alone ? "" : flags & group ? " " + name + 'AxisType="group"' : " " + name + 'AxisType="custom" manual' + (name === "min" ? "Min" : "Max") + '="' + value + '"';
  }
  return "<x14:sparklineGroup" + (kind ? ' type="' + (kind === 1 ? "column" : "stacked") + '"' : "") + ' lineWeight="' + weight + '" displayEmptyCellsAs="' + (["zero", "gap", "span"][flags >> 1 & 3] || "gap") + '"' +
    on(8, "markers") + on(0x10, "high") + on(0x20, "low") + on(0x40, "first") + on(0x80, "last") + on(0x100, "negative") + on(0x200, "displayXAxis") + on(0x8000, "rightToLeft") +
    end("max", 0x800, 0x2000, most) + end("min", 0x1000, 0x4000, least) + ">" + colours + "<x14:sparklines>";
}

/*
 * A sheet's part as XML. Its cells are written with their looks alone, their values being SheetJS's, and
 * [rich] gives [cells], what SheetJS has of the sheet, the runs of those whose text has any.
 */
function vwXlsbSheet(b, book, styles, rich, cells) {
  var top = "", view = "", format = "", cols = "", rows = [], row = -1, open = false, sparks = "", legacy = "", celled = false;
  var rules = new VwXlsbRules(book, styles.dxfs);
  vwXlsbRecords(b, function (type, r) {
    if (VW_XLSB_CELLS[type]) {
      var col = r.u32(), style = r.u16() | r.u8() << 16;
      r.skip(1);
      rows.push('<c r="' + XLSX.utils.encode_col(col) + (row + 1) + '" s="' + style + '"/>');
      var runs = type === 7 ? rich[r.u32()] : null;
      if (type === 62 && r.u8() & 1) runs = vwXlsbRuns(vwXlsbText(r) || "", r, styles.fonts);
      if (!runs || !cells) return;
      var cell = Array.isArray(cells) || cells["!data"] ? ((cells["!data"] || cells)[row] || [])[col] : cells[XLSX.utils.encode_cell({ r: row, c: col })];
      if (!cell) return;
      cell.r = runs;
      // The page looks here first for whether a cell's text is all of one kind
      cell.h = "<span>" + vwXmlEscape(cell.v) + "</span>";
    } else if (type === 0) {
      if (open) rows.push("</row>");
      open = true;
      row = r.u32();
      var own = r.u32(), height = r.u16();
      r.skip(1);
      var flags = r.u8();
      rows.push('<row r="' + (row + 1) + '"' + (flags & 0x40 ? ' s="' + own + '" customFormat="1"' : "") + ' ht="' + height / 20 + '"' + (flags & 0x20 ? ' customHeight="1"' : "") + (flags & 0x10 ? ' hidden="1"' : "") + ">");
    } else if (type === 147) {
      r.skip(3);
      var tab = vwXlsbColour(r, "tabColor");
      top = "<sheetPr>" + (/auto=|indexed="64"/.test(tab) ? "" : tab) + "</sheetPr>";
    } else if (type === 137 && !view) {
      var shows = r.u16();
      r.skip(4);
      var first = r.u32();
      view = "<sheetView" + (shows & 4 ? "" : ' showGridLines="0"') + (shows & 8 ? "" : ' showRowColHeaders="0"') + (shows & 0x10 ? "" : ' showZeros="0"') + (shows & 0x20 ? ' rightToLeft="1"' : "") +
        ' topLeftCell="' + XLSX.utils.encode_cell({ r: first, c: r.u32() }) + '">';
    } else if (type === 151 && view && view.indexOf("<pane") < 0) {
      var x = r.f64(), y = r.f64();
      r.skip(12);
      view += '<pane xSplit="' + x + '" ySplit="' + y + '"' + (r.u8() & 3 ? ' state="frozen"' : "") + "/>";
    } else if (type === 485) {
      var wide = r.u32(), base = r.u16();
      format = "<sheetFormatPr" + (wide !== 0xFFFFFFFF ? ' defaultColWidth="' + wide / 256 + '"' : "") + ' baseColWidth="' + base + '" defaultRowHeight="' + r.u16() / 20 + '"/>';
    } else if (type === 60) {
      var c0 = r.u32(), c1 = r.u32(), width = r.u32(), look = r.u32();
      cols += '<col min="' + (c0 + 1) + '" max="' + (c1 + 1) + '" width="' + width / 256 + '" style="' + look + '"' + (r.u16() & 1 ? ' hidden="1"' : "") + "/>";
    } else if (type === 551) legacy = "<legacyDrawing" + vwXlsbAttr("r:id", vwXlsbText(r)) + "/>";
    else if (type === 145) celled = true;
    else if (type === 1041) sparks += vwXlsbSparkGroup(r);
    else if (type === 1042) sparks += "</x14:sparklines></x14:sparklineGroup>";
    else if (type === 1043) {
      var spark = vwXlsbAhead(r), from = spark.formulas[0] && vwXlsFormula(spark.formulas[0], { r: 0, c: 0 }, book, null, true);
      if (from && spark.ranges.length) sparks += "<x14:sparkline><xm:f>" + vwXmlEscape(from) + "</xm:f><xm:sqref>" + vwXlsbSqref(spark.ranges) + "</xm:sqref></x14:sparkline>";
    } else if (type >= 461 && type <= 471 || type === 564 || type >= 1046 && type <= 1055 || type === 1112 || type === 1146 || type === 1155 || type === 1156) rules.take(type, r);
  });
  if (open) rows.push("</row>");
  // One that is all chart has no cells
  if (!celled) return "<chartsheet>" + top + "</chartsheet>";
  return "<worksheet>" + top + (view ? "<sheetViews>" + view + "</sheetView></sheetViews>" : "") + format + "<cols>" + cols + "</cols><sheetData>" + rows.join("") + "</sheetData>" + rules.old + legacy +
    "<extLst>" + rules.newer + sparks + "</extLst></worksheet>";
}

/* ---------------------------------------------------------------------------------------------
 * Tables and pivot tables
 * --------------------------------------------------------------------------------------------- */

function vwXlsbTable(b) {
  var head = null, columns = "", style = "";
  vwXlsbRecords(b, function (type, r) {
    if (type === 343 && !head) {
      var g = vwXlsbRanges(r, 1)[0];
      r.skip(8);
      var heads = r.u32(), totals = r.u32();
      r.skip(32);
      var name = vwXlsbText(r);
      head = '<table ref="' + vwXlsbRef(g[0], g[1], g[2], g[3]) + '" headerRowCount="' + heads + '" totalsRowCount="' + totals + '"' + vwXlsbAttr("name", name) + vwXlsbAttr("displayName", vwXlsbText(r)) + ">";
    } else if (type === 347) {
      r.skip(24);
      var own = vwXlsbText(r), caption = r.left() >= 4 ? vwXlsbText(r) : null;
      columns += "<tableColumn" + vwXlsbAttr("name", caption || own || "") + "/>";
    } else if (type === 513) {
      var flags = r.u16(), on = function (bit) { return flags & bit ? 1 : 0; };
      style = "<tableStyleInfo" + vwXlsbAttr("name", vwXlsbText(r)) + ' showFirstColumn="' + on(1) + '" showLastColumn="' + on(2) + '" showRowStripes="' + on(4) + '" showColumnStripes="' + on(8) + '"/>';
    }
  });
  return head ? head + "<tableColumns>" + columns + "</tableColumns>" + style + "</table>" : "";
}

function vwXlsbPivot(b) {
  var place = "", fields = "", levels = "", lists = { 299: "", 301: "" }, list = null, style = "";
  vwXlsbRecords(b, function (type, r) {
    if (type === 314) {
      var g = vwXlsbRanges(r, 1)[0], head = r.u32(), data = r.u32(), names = r.u32();
      place = '<location ref="' + vwXlsbRef(g[0], g[1], g[2], g[3]) + '" firstHeaderRow="' + (head - g[0]) + '" firstDataRow="' + (data - g[0]) + '" firstDataCol="' + (names - g[2]) + '"/>';
    } else if (type === 285) {
      r.skip(8);
      fields += "<pivotField" + (r.u32() & VW_XLSB_OUTLINE ? "" : ' outline="0"') + "/>";
    } else if (type === 309) for (var n = r.u32(); n > 0 && r.left() >= 4; n--) levels += '<field x="' + r.i32() + '"/>';
    else if (lists[type] !== undefined) list = type;
    else if (type === 300 || type === 302) list = null;
    else if (type === 297 && list) {
      var from = r.u16(), kind = r.u16(), count = r.u32(), xs = "";
      while (count-- > 0 && xs.length < 4000) xs += "<x/>";
      lists[list] += '<i r="' + from + '"' + (kind ? ' t="' + (kind === 13 ? "grand" : kind === 14 ? "blank" : "default") + '"' : "") + ">" + xs + "</i>";
    } else if (type === 513) {
      var flags = r.u16(), on = function (bit) { return flags & bit ? 1 : 0; };
      style = "<pivotTableStyleInfo" + vwXlsbAttr("name", vwXlsbText(r)) + ' showRowHeaders="' + on(16) + '" showColHeaders="' + on(32) + '" showRowStripes="' + on(4) + '" showColStripes="' + on(8) + '" showLastColumn="' + on(2) + '"/>';
    }
  });
  return "<pivotTableDefinition>" + place + "<pivotFields>" + fields + "</pivotFields><rowFields>" + levels + "</rowFields><rowItems>" + lists[299] + "</rowItems><colItems>" + lists[301] + "</colItems>" + style + "</pivotTableDefinition>";
}

/* Whether a pivot table's field is laid out as an outline */
var VW_XLSB_OUTLINE = 0x40;

/* Writes [wb]'s parts over as an .xlsx's, for vwXlsxStyles, if it is an .xlsb. SheetJS has read its values. */
function vwXlsbAsXlsx(wb) {
  var dir = wb.Directory, files = wb.files;
  if (!files || !dir || !dir.workbooks || !/\.bin$/i.test(dir.workbooks[0] || "")) return;
  var coder = new TextEncoder(), book, styles = { fonts: [], dxfs: [] }, rich = {};
  function find(path) {
    path = String(path || "").replace(/^\//, "").toLowerCase();
    for (var key in files) if (key.toLowerCase() === path) return files[key];
    return null;
  }
  function bytes(file) { return file.content instanceof Uint8Array ? file.content : new Uint8Array(file.content); }
  function rewrite(file, xml) { file.content = coder.encode(xml); }
  function each(paths, make) {
    (paths || []).forEach(function (path) {
      var file = find(path);
      if (file && /\.bin$/i.test(path)) try {
        rewrite(file, make(bytes(file), path));
      } catch (e) {
        console.warn("xlsb: " + path, e);
        rewrite(file, "");
      }
    });
  }
  each(dir.workbooks.slice(0, 1), function (b) {
    book = vwXlsbBook(b);
    return book.xml;
  });
  if (dir.style && /\.bin$/i.test(dir.style)) {
    each([dir.style], function (b) {
      styles = vwXlsbStyles(b);
      return styles.xml;
    });
    files["xl/styles-as.xml"] = find(dir.style);
    dir.style = "/xl/styles-as.xml";
  }
  var strings = find(dir.sst || "/xl/sharedStrings.bin");
  if (strings) rich = vwXlsbStrings(bytes(strings), styles.fonts);

  function part(path) { var file = find(path); return file && file.content; }
  var at = dir.workbooks[0].replace(/^\//, ""), targets = vwRelations(at, part), named = {}, others = { table: [], pivotTable: [] };
  vwXmlAll(book.xml, "sheet").forEach(function (sheet, i) {
    var id = targets[vwXmlAttr(sheet[0], "r:id")];
    if (id) named[id.path] = wb.SheetNames[i];
  });
  Object.keys(named).forEach(function (path) {
    var rels = vwRelations(path, part);
    Object.keys(rels).forEach(function (id) {
      var kind = /\/(table|pivotTable)$/.exec(rels[id].type);
      if (kind) others[kind[1]].push(rels[id].path);
    });
  });
  each(Object.keys(named), function (b, path) { return vwXlsbSheet(b, book.book, styles, rich, wb.Sheets[named[path]]); });
  each(others.table, vwXlsbTable);
  each(others.pivotTable, vwXlsbPivot);
}
