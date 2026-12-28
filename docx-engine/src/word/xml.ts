/*
 * Reading Word's XML.
 */

export function vwKids(el: any, name: any) {
  var found = [];
  for (var c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (c.localName === name && c.namespaceURI === el.namespaceURI) found.push(c);
  }
  return found;
}

export function vwVal(el: any, name?: any) {
  return el.getAttributeNS(el.namespaceURI, name || "val");
}

/* A setting such as w:b: on when it is there, unless it says otherwise */
export function vwIsOn(el: any) {
  return !/^(0|false|off|none)$/.test(vwVal(el) || "");
}

export function vwAddClass(node: any, name: any) {
  node.className = [node.className, name].filter(Boolean).join(" ");
}

export let VW_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/* A length to a thousandth, as the stylesheet writes it */
export function vwR(n: any) { return +(+n).toFixed(3) || 0; }
