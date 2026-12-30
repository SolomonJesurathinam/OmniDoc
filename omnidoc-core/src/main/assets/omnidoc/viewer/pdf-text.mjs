/*
 * The words of a PDF, page by page: for a search and for highlights as one string a page, in the shape
 * find.js reads a document in, and for reading aloud as sentences. A PDF says where each run of letters
 * stands and nothing of lines or paragraphs, so those are worked out from the places. The words are read
 * from the file, not off the page, since only the pages near the screen are drawn.
 */

/* Letters written without spaces, whose lines are joined with none between */
const TIGHT = /[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff\uff00-\uff9f]/;

/* Ends a sentence, with a bracket or a quotation mark after it or none */
const END = /[.!?:;।॥。！？…]["'”’)\]]*$/;

/* The page's number, alone or as "Page 3 of 12" */
const NUMBER = /^\W*(page\s*)?[\divxlc]{1,5}(\s*(of|\/)\s*\d{1,5})?\W*$/i;

const LISTED = /^\s*([•▪◦·●○■□➢✓❖➔–—*-]|\(?(\d{1,3}|[a-z]|[ivx]{1,4})[.)])\s/i;

/*
 * The texts of [doc]. A page's flat text is { text, folded, nodes, starts, spaced, exact } as find.js has it,
 * where nodes are the page's own once drawn() has given them, and empty before the page was read.
 * [fold] is find.js's, and [more] is called as pages are read.
 */
export function pdfTexts(doc, fold, more, idle) {
  const count = doc.numPages, flats = new Array(count), asked = new Array(count);
  const NONE = { text: "", folded: fold(""), nodes: [], starts: [], spaced: [], exact: [], runs: [], items: [] };
  let left = count, going = false;

  /* The items of a page as one string. A run's own spaces are one, and the end of a line is one too. */
  function flatten(items) {
    const flat = { nodes: [], starts: [], spaced: [], exact: [], runs: [], items };
    const pieces = [];
    let length = 0, last = " ";
    items.forEach((item, i) => {
      const raw = item.str;
      let text = raw.replace(/\s+/g, " ");
      const spaced = last === " ", dropped = spaced && text.startsWith(" ");
      if (dropped) text = text.slice(1);
      if (text) {
        flat.nodes.push(null);
        flat.starts.push(length);
        flat.spaced.push(spaced);
        flat.exact.push(!dropped && text.length === raw.length);
        flat.runs.push(i);
        pieces.push(text);
        length += text.length;
        last = text.charAt(text.length - 1);
      }
      if (item.hasEOL && last !== " ") {
        const next = items.slice(i + 1, i + 4).find((it) => it.str.trim());
        if (TIGHT.test(last) && next && TIGHT.test(next.str.trim().charAt(0))) return;
        pieces.push(" ");
        length++;
        last = " ";
      }
    });
    flat.text = pieces.join("");
    flat.folded = fold(flat.text);
    return flat;
  }

  /* Reads page [i], counted from nought, once */
  function read(i) {
    if (!asked[i]) {
      asked[i] = doc.getPage(i + 1).then((page) => page.getTextContent().then((content) => {
        flats[i] = flatten(content.items.filter((item) => item.str !== undefined));
        idle(i, page);
      })).catch(() => { flats[i] = NONE; }).then(() => {
        left--;
        return flats[i];
      });
    }
    return asked[i];
  }

  /* Reads every page, from page [from] on and then those before it, so that a search finds first what is ahead */
  async function readAll(from) {
    if (going || !left) return;
    going = true;
    let told = 0;
    for (let k = 0; k < count; k++) {
      await read((from + k) % count);
      // The first soon, and then not for each of thousands
      if (performance.now() - told > 150) { more(); told = performance.now(); }
    }
    going = false;
    more();
  }

  /* The page is drawn, with [divs] holding the letters of its items in their order, or with null gone again */
  function drawn(i, divs) {
    const flat = flats[i];
    if (!flat) return;
    flat.nodes = flat.runs.map((run) => divs && divs[run] && divs[run].firstChild);
  }

  /* How far down page [i] the letter [at] of its text is, from 0 to 1, or null */
  function downOf(i, at, viewport) {
    const flat = flats[i];
    if (!flat || !flat.starts.length) return null;
    let k = 0;
    while (k + 1 < flat.starts.length && flat.starts[k + 1] <= at) k++;
    const place = flat.items[flat.runs[k]].transform;
    return Math.min(1, Math.max(0, viewport.convertToViewportPoint(place[4], place[5])[1] / viewport.height));
  }

  /* ---- Sentences ---- */

  /* The lines of a page: { from, to, text, x0, x1, y, size }, from and to in its flat text */
  function linesOf(flat) {
    const lines = [];
    let line = null;
    flat.runs.forEach((run, k) => {
      const item = flat.items[run], m = item.transform, size = Math.hypot(m[2], m[3]) || item.height || 1;
      const to = k + 1 < flat.starts.length ? flat.starts[k + 1] : flat.text.length;
      if (!line || Math.abs(m[5] - line.y) > size * 0.6 || m[4] < line.x1 - size * 3) {
        line = { from: flat.starts[k], x0: m[4], x1: m[4], y: m[5], size };
        lines.push(line);
      }
      line.to = to;
      line.x0 = Math.min(line.x0, m[4]);
      line.x1 = Math.max(line.x1, m[4] + item.width);
      line.size = Math.max(line.size, size);
    });
    lines.forEach((l) => { l.text = flat.text.slice(l.from, l.to); });
    return lines.filter((l) => l.text.trim());
  }

  /* A line at the top or foot of its page with its numbers left out, by which it is known again on the next page */
  const bare = (line) => line.text.replace(/\d+/g, "#").replace(/\s+/g, " ").trim();

  function edges(lines) {
    const down = lines.slice().sort((a, b) => b.y - a.y);
    return down.length > 4 ? down.slice(0, 2).concat(down.slice(-2)) : [];
  }

  /* The paragraphs of page [i]: { text, runs: [[at in text, part, at in its flat text]] }. What stands on every page is left out. */
  function parasOf(i) {
    const lines = linesOf(flats[i]), edge = edges(lines), before = i ? edges(linesOf(flats[i - 1])).map(bare) : [];
    const body = lines.filter((l) => !(edge.includes(l) && (NUMBER.test(l.text.trim()) || before.includes(bare(l)))));
    const pitches = [];
    body.forEach((l, k) => { const gap = k ? body[k - 1].y - l.y : 0; if (gap > 0 && gap < l.size * 3) pitches.push(gap / l.size); });
    pitches.sort((a, b) => a - b);
    const pitch = pitches[pitches.length >> 1] || 1.2, right = Math.max(...body.map((l) => l.x1), 0), left = Math.min(...body.map((l) => l.x0), Infinity);
    const paras = [];
    body.forEach((l, k) => {
      const was = body[k - 1], para = paras[paras.length - 1];
      let apart = !was;
      if (was) {
        const gap = was.y - l.y, ended = END.test(was.text.trim());
        apart = l.size > was.size * 1.15 || l.size < was.size * 0.85 || LISTED.test(l.text) ||
          (gap < -l.size ? ended : gap > l.size * pitch * 1.35) ||
          ended && (was.x1 < right - (right - left) * 0.15 || Math.abs(l.x0 - was.x0) > l.size * 0.8);
      }
      if (apart) paras.push({ text: "", runs: [] });
      const into = paras[paras.length - 1];
      // A word parted at the end of a line is one word to the ear
      if (!apart && /\p{L}[-\u2010\u00ad]\s*$/u.test(into.text) && /^\p{Ll}/u.test(l.text)) into.text = into.text.replace(/[-\u2010\u00ad]\s*$/, "");
      into.runs.push([into.text.length, i, l.from]);
      into.text += l.text;
      if (!/\s$/.test(into.text) && !TIGHT.test(into.text.slice(-1))) into.text += " ";
    });
    return paras;
  }

  /* Whether the last paragraph of a page goes on in the first of the next */
  function goesOn(paras, next) {
    const a = paras[paras.length - 1], b = next[0];
    return !!a && !!b && !END.test(a.text.trim()) && /^[\p{Ll}\p{Lo}]/u.test(b.text);
  }

  /* A heading's number, which its full stop makes a sentence of, goes with the heading */
  function numbered(some) {
    const out = [];
    some.forEach((one) => {
      const was = out[out.length - 1];
      if (was && /^\(?[\dA-Z][\d.]{0,7}\)?$/.test(was.text)) out[out.length - 1] = { from: was.from, to: one.to, text: was.text + " " + one.text };
      else out.push(one);
    });
    return out;
  }

  /* The sentences that begin on page [i], as { text, page, runs: [[part, from, to]] }. [cut] is marks.js's. */
  async function sentences(i, cut) {
    await Promise.all([i - 1, i, i + 1].filter((n) => n >= 0 && n < count).map(read));
    const before = i ? parasOf(i - 1) : [], paras = parasOf(i), after = i + 1 < count ? parasOf(i + 1) : [];
    const whole = (a, b) => ({ text: a.text + b.text, runs: a.runs.concat(b.runs.map((r) => [r[0] + a.text.length, r[1], r[2]])) });
    if (paras.length && goesOn(paras, after)) paras.push(whole(paras.pop(), after[0]));
    if (goesOn(before, paras)) paras.unshift(whole(before.pop(), paras.shift()));
    const out = [];
    paras.forEach((para) => numbered(cut(para.text)).forEach((some) => {
      const runs = [];
      para.runs.forEach((run, k) => {
        const end = k + 1 < para.runs.length ? para.runs[k + 1][0] : para.text.length;
        const a = Math.max(some.from, run[0]), b = Math.min(some.to, end);
        if (a < b) runs.push([run[1], run[2] + a - run[0], run[2] + b - run[0]]);
      });
      if (runs.length && runs[0][0] === i) out.push({ text: some.text, page: i + 1, runs });
    }));
    return out;
  }

  return { flat: (i) => flats[i] || NONE, read, readAll, drawn, downOf, sentences, busy: () => left > 0 };
}
