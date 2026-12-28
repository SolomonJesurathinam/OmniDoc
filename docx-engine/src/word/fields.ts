/*
 * Fields and form boxes, written so the pages can follow them.
 */
import { vwIsOn, vwKids, vwVal } from "./xml";

/*
 * Fields, written as docx-preview and vwNumberPages can follow them. A w:fldSimple in a
 * paragraph was left out with the value in it, and so was all of a run that held any mark of a
 * field: some writers put "Page ", the field and " of " in one run. The first becomes the marks
 * it is short for, and the second a run for each mark and each stretch between.
 */
export function vwPlainFields(parent: any) {
  for (var c = parent.firstElementChild, next; c; c = next) {
    next = c.nextElementSibling;
    if (c.localName === "fldSimple") {
      next = vwUnfoldField(c) || next;
    } else if (c.localName === "r") {
      vwFormField(c);
      vwSplitFieldRun(c);
    }
  }
}

/*
 * A form's tick box and its list of choices, which are said in the field's own settings and not as
 * text after it, so docx-preview draws nothing. A run is put before the field that says them.
 */
export function vwFormField(run: any) {
  var begin = vwKids(run, "fldChar").filter(function (c) { return vwKids(c, "ffData").length; })[0];
  if (!begin) return;
  var form = vwKids(begin, "ffData")[0], box = vwKids(form, "checkBox")[0], list = vwKids(form, "ddList")[0], made = null;
  if (box) {
    var set = vwKids(box, "checked")[0] || vwKids(box, "default")[0], size = vwKids(box, "size")[0];
    made = run.ownerDocument.createElementNS(run.namespaceURI, "w:vwCheck");
    made.setAttribute("on", set && vwIsOn(set) ? "1" : "");
    made.setAttribute("size", size ? vwVal(size) : "");
  } else if (list) {
    var pick = vwKids(list, "result")[0] || vwKids(list, "default")[0], entry = vwKids(list, "listEntry")[pick ? Number(vwVal(pick)) : 0];
    if (!entry) return;
    made = run.ownerDocument.createElementNS(run.namespaceURI, "w:t");
    made.textContent = vwVal(entry) || "";
  }
  if (!made) return;
  var shown = run.ownerDocument.createElementNS(run.namespaceURI, "w:r"), props = vwKids(run, "rPr")[0];
  if (props) shown.appendChild(props.cloneNode(true));
  shown.appendChild(made);
  run.parentNode.insertBefore(shown, run);
}

export function vwFormBox(node: any) {
  var el = document.createElement("span"), ns = "http://www.w3.org/2000/svg", svg = document.createElementNS(ns, "svg"), path = document.createElementNS(ns, "path");
  el.className = "vw-check";
  if (Number(node.size) > 0) el.style.fontSize = Number(node.size) / 2 + "pt";
  svg.setAttribute("viewBox", "0 0 20 20");
  path.setAttribute("d", "M1 1H19V19H1Z" + (node.on ? "M1 1L19 19M19 1L1 19" : ""));
  path.setAttribute("fill", "none");
  path.setAttribute("stroke", "currentColor");
  path.setAttribute("stroke-width", "1.2");
  svg.appendChild(path);
  el.appendChild(svg);
  return el;
}

export function vwUnfoldField(field: any) {
  var parent = field.parentNode, ns = field.namespaceURI, doc = field.ownerDocument;
  function run(name, attr?, value?, text?) {
    var r = doc.createElementNS(ns, "w:r"), mark = doc.createElementNS(ns, "w:" + name);
    /* The field's look is that of the text it shows */
    var shown = field.getElementsByTagNameNS(ns, "rPr")[0];
    if (shown && shown.parentNode.localName === "r") r.appendChild(shown.cloneNode(true));
    if (attr) mark.setAttributeNS(ns, "w:" + attr, value);
    if (text) mark.textContent = text;
    r.appendChild(mark);
    parent.insertBefore(r, field);
    return r;
  }
  run("fldChar", "fldCharType", "begin");
  run("instrText", null, null, vwVal(field, "instr") || "");
  run("fldChar", "fldCharType", "separate");
  var first = field.firstElementChild, end;
  while (field.firstElementChild) parent.insertBefore(field.firstElementChild, field);
  end = run("fldChar", "fldCharType", "end");
  parent.removeChild(field);
  /* What was inside is read next, since it can hold a field too */
  return first || end;
}

export function vwSplitFieldRun(run: any) {
  var props = null, groups = [], field = false, other = false;
  for (var c = run.firstElementChild; c; c = c.nextElementSibling) {
    if (c.localName === "rPr") { props = c; continue; }
    var isField = c.localName === "fldChar" || c.localName === "instrText";
    if (isField) field = true; else other = true;
    var last = groups[groups.length - 1];
    if (last && last.field === isField) last.parts.push(c);
    else groups.push({ field: isField, parts: [c] });
  }
  if (!field || !other) return;
  groups.slice(1).reduce(function (after, group) {
    var r = run.cloneNode(false);
    if (props) r.appendChild(props.cloneNode(true));
    group.parts.forEach(function (part) { r.appendChild(part); });
    after.parentNode.insertBefore(r, after.nextSibling);
    return r;
  }, run);
}
