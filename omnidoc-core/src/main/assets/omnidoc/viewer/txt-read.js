"use strict";

/*
 * A plain text file as the parts of a .docx, so that it has pages, search, the reading view, night
 * mode, highlights and reading aloud as a Word document has. Set as Notepad and Word print one:
 * every letter of one width, so that columns made with spaces stand under each other.
 */

/* In half points, and the paper's edges in twentieths of a point: a line has room for 85 letters */
var VW_TXT_SIZE = 21, VW_TXT_EDGE = 720;

/* Lines after which it is told that the rest is left out: a page of so many is more than a phone can hold */
var VW_TXT_LINES = 40000;

function vwTxtText(bytes) {
  var marked = vwEncodingOf(bytes, null);
  if (marked !== "utf-8") return vwDecoder(marked).decode(bytes);
  for (var i = 0; i < bytes.length && i < 1024; i++) if (!bytes[i]) throw new Error("This is not a text file, whatever its name says.");
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch (e) {
    return vwDecoder("windows-1252").decode(bytes);
  }
}

function vwTxtAsDocx(buffer) {
  var lines = vwTxtText(new Uint8Array(buffer)).replace(/[\r\n\u001a]+$/, "").split(/\r\n|\r|\n/), all = lines.length;
  if (all > VW_TXT_LINES) lines = lines.slice(0, VW_TXT_LINES).concat("", "[ The first " + VW_TXT_LINES.toLocaleString("en") + " of " + all.toLocaleString("en") + " lines are shown. ]");
  var parts = new VwWordParts(), body = parts.part("document.xml", "document.main"), styles = parts.part("styles.xml", "styles"), fonts = parts.part("fontTable.xml", "fontTable");
  var out = lines.map(function (line) {
    // A form feed starts a page, as it does on a printer
    var cut = line.lastIndexOf("\f") + 1, words = cut ? line.replace(/\f/g, "") : line;
    var runs = words.split("\t").map(function (text) { return text && '<w:t xml:space="preserve">' + vwXmlEscape(text) + "</w:t>"; }).join("<w:tab/>");
    return "<w:p>" + (cut ? "<w:pPr><w:pageBreakBefore/></w:pPr>" : "") + (runs && "<w:r>" + runs + "</w:r>") + "</w:p>";
  }).join("");
  var font = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="' + VW_TXT_SIZE + '"/><w:szCs w:val="' + VW_TXT_SIZE + '"/>';
  styles.write("<w:styles" + VW_WORD_SPACES + "><w:docDefaults><w:rPrDefault><w:rPr>" + font + '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>');
  fonts.write("<w:fonts" + VW_WORD_SPACES + '><w:font w:name="Courier New"><w:family w:val="modern"/><w:pitch w:val="fixed"/></w:font></w:fonts>');
  parts.part("settings.xml", "settings").write("<w:settings" + VW_WORD_SPACES + '><w:defaultTabStop w:val="' + 8 * 0.6 * VW_TXT_SIZE * 10 + '"/></w:settings>');
  ["styles", "fontTable", "settings"].forEach(function (name) { body.rel(name, name + ".xml"); });
  var edge = ["top", "right", "bottom", "left"].map(function (side) { return "w:" + side + '="' + VW_TXT_EDGE + '"'; }).join(" ");
  body.write("<w:document" + VW_WORD_SPACES + "><w:body>" + out + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar ' + edge + ' w:header="540" w:footer="540" w:gutter="0"/></w:sectPr></w:body></w:document>');
  return parts.zip();
}
