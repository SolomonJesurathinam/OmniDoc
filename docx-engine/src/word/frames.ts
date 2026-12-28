/*
 * Frames, which are how Word before 2000 set text in a place of its own on the page, and still does
 * for an old document's cover or letterhead. Each is a paragraph, or several one after the other,
 * that say the same place. Such a frame is written here as the text box Word would make of it, for
 * the code that draws those to place.
 */
import { vwKids, vwVal } from "./xml";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const SPACES = 'xmlns:w="' + W + '" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';

/* A paragraph's frame, unless it is a big first letter or only sets the text to a side, which vwReadParagraph sees to */
function vwFrameOf(p: any) {
  if (!p || p.localName !== "p") return null;
  var props = vwKids(p, "pPr")[0], frame = props && vwKids(props, "framePr")[0];
  if (!frame || vwVal(frame, "dropCap") && vwVal(frame, "dropCap") !== "none") return null;
  return vwVal(frame, "w") || /^(page|margin)$/.test(vwVal(frame, "vAnchor") || "") && (vwVal(frame, "y") || vwVal(frame, "yAlign")) ? frame : null;
}

const SAYS = ["w", "h", "hRule", "x", "y", "xAlign", "yAlign", "hAnchor", "vAnchor", "wrap", "hSpace", "vSpace"];

function vwSameFrame(a: any, b: any) {
  return SAYS.every(function (k) { return vwVal(a, k) === vwVal(b, k); });
}

/* How wide the text is set where [p] is, in twentieths of a point */
function vwTextWidth(p: any) {
  var all = p.ownerDocument.getElementsByTagNameNS(W, "sectPr"), found = null;
  for (var i = 0; i < all.length && !found; i++) if (p.compareDocumentPosition(all[i]) & 4 && all[i].getElementsByTagNameNS(W, "pgSz").length) found = all[i];
  var size = found && vwKids(found, "pgSz")[0], edge = found && vwKids(found, "pgMar")[0];
  return size && edge ? Number(vwVal(size, "w")) - Number(vwVal(edge, "left")) - Number(vwVal(edge, "right")) : 9360;
}

export function vwFramesAsBoxes(body: any) {
  if (!/^(body|hdr|ftr)$/.test(body.localName)) return;
  for (var p = body.firstElementChild, next, count = 0; p; p = next) {
    next = p.nextElementSibling;
    var frame = vwFrameOf(p);
    if (!frame) continue;
    var held = [p];
    while (vwFrameOf(next) && vwSameFrame(frame, vwFrameOf(next))) { held.push(next); next = next.nextElementSibling; }
    var home = next;
    while (vwFrameOf(home)) home = home.nextElementSibling;
    /* What comes next holds it, or a line of no height where that is no paragraph */
    if (!home || home.localName !== "p") {
      home = p.ownerDocument.createElementNS(W, "w:p");
      home.appendChild(vwFrameXml(p, '<w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>'));
      body.insertBefore(home, next);
      next = home;
    }
    vwBoxFrame(frame, held, home, ++count);
  }
}

function vwFrameXml(p: any, text: string) {
  var made = new DOMParser().parseFromString("<x " + SPACES + ">" + text + "</x>", "application/xml");
  return p.ownerDocument.importNode(made.documentElement.firstElementChild, true);
}

function vwBoxFrame(frame: any, held: any[], home: any, n: number) {
  function v(k) { return Number(vwVal(frame, k)) || 0; }
  var across = vwTextWidth(held[0]), w = v("w") || across, h = v("h"), wrap = vwVal(frame, "wrap"), beside = wrap !== "notBeside" && wrap !== "none" && w < across * 0.95;
  function place(name, anchor, align, at) {
    return "<wp:position" + name + ' relativeFrom="' + anchor + '">' + (align ? "<wp:align>" + align + "</wp:align>" : "<wp:posOffset>" + at * 635 + "</wp:posOffset>") + "</wp:position" + name + ">";
  }
  var run = vwFrameXml(held[0], '<w:r><w:drawing><wp:anchor distT="' + v("vSpace") * 635 + '" distB="' + v("vSpace") * 635 + '" distL="' + v("hSpace") * 635 + '" distR="' + v("hSpace") * 635 +
    '" simplePos="0" relativeHeight="' + n + '" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>' +
    place("H", { page: "page", margin: "margin" }[vwVal(frame, "hAnchor")] || "column", vwVal(frame, "xAlign"), v("x")) +
    place("V", { page: "page", margin: "margin" }[vwVal(frame, "vAnchor")] || "paragraph", vwVal(frame, "yAlign") === "inline" ? null : vwVal(frame, "yAlign"), v("y")) +
    '<wp:extent cx="' + w * 635 + '" cy="' + (h || held.length * 280) * 635 + '"/>' + (beside ? '<wp:wrapSquare wrapText="bothSides"/>' : "<wp:wrapTopAndBottom/>") + '<wp:docPr id="' + n + '" name="Frame ' + n +
    '"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + w * 635 + '" cy="' + (h || held.length * 280) * 635 +
    '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent/></wps:txbx><wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" vertOverflow="overflow">' +
    (h ? "<a:noAutofit/>" : "<a:spAutoFit/>") + "</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>");
  var content = run.getElementsByTagNameNS(W, "txbxContent")[0], props = vwKids(home, "pPr")[0];
  held.forEach(function (p) {
    var pPr = vwKids(p, "pPr")[0];
    pPr.removeChild(vwKids(pPr, "framePr")[0]);
    content.appendChild(p);
  });
  /* After the frames already there, which are above it */
  var at = props ? props.nextSibling : home.firstChild;
  while (at && at.vwFramed) at = at.nextSibling;
  run.vwFramed = true;
  home.insertBefore(run, at);
}
