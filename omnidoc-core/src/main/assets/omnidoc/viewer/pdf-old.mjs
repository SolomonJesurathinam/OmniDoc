/*
 * What PDF.js uses and a WebView from before 2025 does not have. PDF.js brings most such things along
 * itself, but not these. Read before it, on the page and in its worker.
 */
function add(on, name, value) {
  if (!(name in on)) Object.defineProperty(on, name, { value, writable: true, configurable: true });
}

// Chromium 110
add(Array.prototype, "toSpliced", function (...how) {
  const copy = Array.from(this);
  copy.splice(...how);
  return copy;
});

// Chromium 114
add(ArrayBuffer.prototype, "transferToFixedLength", function (length = this.byteLength) {
  const to = new ArrayBuffer(length);
  new Uint8Array(to).set(new Uint8Array(this, 0, Math.min(length, this.byteLength)));
  return to;
});

// Chromium 119
add(Promise, "withResolvers", function () {
  let resolve, reject;
  const promise = new this((yes, no) => { resolve = yes; reject = no; });
  return { promise, resolve, reject };
});

// Chromium 132
for (const kind of [Response, Blob]) {
  add(kind.prototype, "bytes", async function () { return new Uint8Array(await this.arrayBuffer()); });
}
