"use strict";

/*
 * Lines as Word sets them. Word spaces lines as a multiple of the font's own single line, where
 * docx-preview multiplies the size alone, and Android has none of Word's fonts, so the common ones
 * are drawn in free fonts whose letters are each as wide (fonts/), and the others in a phone font
 * sized to set text as wide as Word's. A page then holds what it held in Word.
 */

/*
 * Per Word font: its single line over its size, the phone font drawn for it, the size that font
 * needs to set Latin and Cyrillic text as wide, and its ascent, descent and line gap over its
 * size, as Windows gives them. From the fonts or their metric twins, over real documents' text.
 */
var VW_WORD_FONTS = {
  "calibri": [1.2207, "sans", 0.920, 0.895, 0.952, 0.269, 0],
  "calibri light": [1.2207, "sans", 0.920, 0.895, 0.952, 0.269, 0],
  "cambria": [1.1720, "serif", 0.910, 0.910, 0.950, 0.222, 0],
  "times new roman": [1.1499, "serif", 0.871, 0.824, 0.891, 0.216, 0.042],
  "times": [1.1499, "serif", 0.871, 0.824, 0.891, 0.216, 0.042],
  "liberation serif": [1.1499, "serif", 0.871, 0.824, 0.891, 0.216, 0.042],
  "arial": [1.1499, "sans", 1.014, 0.975, 0.905, 0.212, 0.033],
  "liberation sans": [1.1499, "sans", 1.014, 0.975, 0.905, 0.212, 0.033],
  "arial narrow": [1.1475, "sans", 0.831, 0.800, 0.922, 0.210, 0.015],
  "courier new": [1.1328, "mono", 0.991, 0.991, 0.833, 0.300, 0],
  "liberation mono": [1.1328, "mono", 0.991, 0.991, 0.833, 0.300, 0],
  "georgia": [1.1362, "serif", 0.945, 0.913, 0.917, 0.219, 0],
  "tahoma": [1.2070, "sans", 1.019, 0.955, 1.000, 0.207, 0],
  "verdana": [1.2153, "sans", 1.171, 1.077, 1.005, 0.210, 0],
  "trebuchet ms": [1.1611, "sans", 1.026, 0.960, 0.939, 0.222, 0],
  "segoe ui": [1.3301, "sans", 1.008, 0.970, 1.079, 0.251, 0],
  "arial black": [1.4110, "sans", 1.258, 1.201, 1.101, 0.310, 0],
  "bahnschrift": [1.2000, "sans", 1.024, 0.978, 0.794, 0.206, 0.200],
  "book antiqua": [1.2420, "serif", 0.962, 0.919, 0.960, 0.282, 0],
  "bookman old style": [1.1740, "serif", 1.062, 1.015, 0.894, 0.231, 0.049],
  "bradley hand itc": [1.2470, "sans", 0.961, 0.917, 0.849, 0.398, 0],
  "candara": [1.2207, "sans", 0.959, 0.916, 0.952, 0.269, 0],
  "candara light": [1.2207, "sans", 0.944, 0.901, 0.952, 0.269, 0],
  "century": [1.2020, "serif", 1.004, 0.959, 0.986, 0.216, 0],
  "century gothic": [1.2260, "sans", 1.102, 1.053, 0.971, 0.220, 0.035],
  "century schoolbook": [1.2020, "serif", 1.004, 0.959, 0.986, 0.216, 0],
  "comic sans ms": [1.3940, "sans", 1.066, 1.018, 1.102, 0.292, 0],
  "consolas": [1.1710, "mono", 0.908, 0.908, 0.920, 0.251, 0],
  "constantia": [1.2207, "serif", 0.935, 0.893, 0.952, 0.269, 0],
  "corbel": [1.2207, "sans", 0.937, 0.894, 0.952, 0.269, 0],
  "corbel light": [1.2207, "sans", 0.900, 0.860, 0.952, 0.269, 0],
  "franklin gothic medium": [1.1340, "sans", 0.979, 0.935, 0.917, 0.217, 0],
  "garamond": [1.1250, "serif", 0.839, 0.801, 0.862, 0.263, 0],
  "gill sans mt": [1.1590, "sans", 0.937, 0.895, 0.929, 0.230, 0],
  "impact": [1.2200, "sans", 0.923, 0.881, 1.009, 0.211, 0],
  "lucida bright": [1.1390, "serif", 1.054, 1.007, 0.928, 0.211, 0],
  "lucida console": [1.0000, "mono", 0.995, 0.995, 0.789, 0.211, 0],
  "lucida sans unicode": [1.5370, "sans", 1.117, 1.067, 1.097, 0.440, 0],
  "microsoft sans serif": [1.1320, "sans", 1.010, 0.965, 0.922, 0.210, 0],
  "monotype corsiva": [1.1220, "serif", 0.760, 0.726, 0.790, 0.303, 0.029],
  "palatino linotype": [1.3490, "serif", 0.962, 0.919, 1.050, 0.299, 0],
  "segoe print": [1.7650, "sans", 1.190, 1.136, 1.248, 0.495, 0.022],
  "segoe script": [1.5840, "sans", 1.248, 1.191, 1.089, 0.495, 0],
  "segoe ui light": [1.3301, "sans", 0.956, 0.913, 1.079, 0.251, 0],
  "segoe ui semibold": [1.3301, "sans", 1.040, 0.993, 1.079, 0.251, 0],
  "segoe ui semilight": [1.3301, "sans", 0.982, 0.938, 1.079, 0.251, 0],
  "sylfaen": [1.3170, "serif", 0.908, 0.867, 1.007, 0.310, 0],
  "tw cen mt": [1.0890, "sans", 0.921, 0.880, 0.856, 0.233, 0],
  "tw cen mt condensed": [1.0680, "sans", 0.689, 0.658, 0.827, 0.241, 0],
  "aptos": [1.2847, "sans", 0.965, 0.954, 1.010, 0.275, 0],
  "aptos display": [1.2847, "sans", 0.910, 0.893, 1.010, 0.275, 0],
  "aptos light": [1.2847, "sans", 0.945, 0.926, 1.010, 0.275, 0],
  "aptos narrow": [1.2847, "sans", 0.893, 0.875, 1.010, 0.275, 0],
  "aptos serif": [1.2847, "serif", 0.954, 0.935, 1.010, 0.275, 0]
};

/*
 * What Word draws a font in that the computer does not have: one it knows is much the same, as it
 * draws DejaVu Sans in Verdana, or the other name the file gives for it, or its kind's usual one.
 */
var VW_SAME_FONTS = {
  "dejavu sans": "verdana", "bitstream vera sans": "verdana", "helvetica": "arial", "helvetica neue": "arial", "arimo": "arial",
  "nimbus sans l": "arial", "carlito": "calibri", "caladea": "cambria", "tinos": "times new roman", "nimbus roman no9 l": "times new roman",
  "courier": "courier new", "cousine": "courier new", "dejavu sans mono": "courier new"
};
var VW_KIND_FONTS = { swiss: "arial", roman: "times new roman", modern: "courier new" };

/* Reads the file's list of its fonts before anything is drawn in them */
function vwLearnFonts(doc) {
  var part = doc.fontTablePart, learnt = [];
  (part && part.fonts || []).forEach(function (font) {
    var name = String(font.name || "").toLowerCase(), other = String(font.altName || "").toLowerCase();
    /* An Asian or a symbol font has its own letters, and one the file brings along is drawn as it is */
    if (!name || VW_WORD_FONTS[name] || /[^ -~]/.test(name) || (font.embedFontRefs || []).length) return;
    var same = VW_SAME_FONTS[name] || (VW_WORD_FONTS[other] ? other : /symbol|dings|(ms|yu|malgun|hg|ex|un).*gothic|mincho|math|emoji|ming|song|batang/.test(name) ? null : VW_KIND_FONTS[font.family]);
    if (!same) return;
    VW_WORD_FONTS[name] = VW_WORD_FONTS[same];
    if (VW_STARS[same]) VW_STARS[name] = VW_STARS[same];
    learnt.push([name, same]);
  });
  if (!learnt.length) return;
  var style = document.createElement("style");
  style.textContent = /Android/.test(navigator.userAgent) ? vwStandInCss(learnt.map(function (l) { return l[0]; })) : learnt.map(function (l) {
    return [["400", "normal", ""], ["700", "normal", " Bold"], ["400", "italic", " Italic"], ["700", "italic", " Bold Italic"]].map(function (face) {
      return "@font-face { font-family: \"" + l[0] + "\"; font-weight: " + face[0] + "; font-style: " + face[1] + "; src: local(\"" + l[0] + face[2] + "\"), local(\"" + l[1] + face[2] + "\"); }";
    }).join("\n");
  }).join("\n");
  document.head.appendChild(style);
}

/* A font not listed gets about the middle of Word's common ones; docx.html falls back to the same */
var VW_LINE = 1.2;

function vwFirstFamily(value) {
  return String(value).split(",")[0].trim().replace(/^["']|["']$/g, "").toLowerCase();
}

/* The single line of a font-family value, through the theme's own fonts for a theme font */
function vwLineFactor(value) {
  var first = vwFirstFamily(value);
  var theme = /^var\(--docx-(\w+)-font\)$/.exec(first);
  if (theme) return "var(--vw-f-" + theme[1] + ", " + VW_LINE + ")";
  var font = VW_WORD_FONTS[first];
  return String(font ? font[0] : VW_LINE);
}

/* The phone's fonts by the names Android gives them; its Roboto is one variable font, so its italic is an axis */
var VW_STAND_INS = {
  sans: [
    ["local('Roboto'), local('Roboto-Regular')", "100 900", "normal", ""],
    ["local('Roboto-Italic'), local('Roboto')", "100 900", "italic", "font-variation-settings: 'ital' 1; "]
  ],
  serif: [
    ["local('Noto Serif'), local('NotoSerif')", "400", "normal", ""],
    ["local('Noto Serif Bold'), local('NotoSerif-Bold')", "700", "normal", ""],
    ["local('Noto Serif Italic'), local('NotoSerif-Italic')", "400", "italic", ""],
    ["local('Noto Serif Bold Italic'), local('NotoSerif-BoldItalic')", "700", "italic", ""]
  ],
  mono: [["local('Cutive Mono Regular'), local('CutiveMono-Regular')", "400", "normal", ""]]
};

/* The fonts that are with this viewer: letter for letter as wide as the Word font they stand in for */
var VW_TWINS = { "arial": "LiberationSans", "calibri": "Carlito" };
Object.keys(VW_TWINS).forEach(function (name) { VW_WORD_FONTS[name].twin = VW_TWINS[name]; });
VW_WORD_FONTS["liberation sans"] = VW_WORD_FONTS.arial;
var VW_TWIN_FACES = [["Regular", "400", "normal", ""], ["Bold", "700", "normal", ""], ["Italic", "400", "italic", ""], ["BoldItalic", "700", "italic", ""]];

/* Has the twins of [names] read before anything is measured in them. Off Android there are none to wait for */
function vwTwinsReady(names) {
  if (!/Android/.test(navigator.userAgent)) return Promise.resolve();
  return Promise.all(names.filter(function (name) { return (VW_WORD_FONTS[name] || {}).twin; }).map(function (name) {
    return Promise.all(VW_TWIN_FACES.map(function (face) { return document.fonts.load(face[2] + " " + face[1] + " 16px \"" + name + "\""); }));
  })).catch(function () {});
}

var VW_CYRILLIC = "U+0400-052F, U+1C80-1C8F, U+2DE0-2DFF, U+A640-A69F";

/* An asterisk is half as wide again in some, and there are texts made of them where the words are kept secret */
var VW_STARS = { "verdana": 1.476 };

/* A face for each Word font in the table under its own name, Cyrillic after Latin so it wins there */
function vwStandInCss(names) {
  var css = "";
  function pct(x) { return (100 * x).toFixed(2) + "%"; }
  (names || Object.keys(VW_WORD_FONTS)).forEach(function (name) {
    var f = VW_WORD_FONTS[name];
    if (f.twin) {
      VW_TWIN_FACES.forEach(function (face) {
        css += "@font-face { font-family: \"" + name + "\"; src: url(\"fonts/" + f.twin + "-" + face[0] + ".ttf\"); font-weight: " + face[1] + "; font-style: " + face[2] +
          "; ascent-override: " + pct(f[4]) + "; descent-override: " + pct(f[5]) + "; line-gap-override: " + pct(f[6]) + "; }\n";
      });
      return;
    }
    [[f[2], ""], [f[3], "unicode-range: " + VW_CYRILLIC + "; "]].concat(VW_STARS[name] ? [[VW_STARS[name], "unicode-range: U+2A; "]] : []).forEach(function (script) {
      var size = script[0];
      VW_STAND_INS[f[1]].forEach(function (face) {
        css += "@font-face { font-family: \"" + name + "\"; src: " + face[0] + "; font-weight: " + face[1] +
          "; font-style: " + face[2] + "; " + face[3] + script[1] + "size-adjust: " + pct(size) +
          "; ascent-override: " + pct(f[4] / size) + "; descent-override: " + pct(f[5] / size) +
          "; line-gap-override: " + pct(f[6] / size) + "; }\n";
      });
    });
  });
  return css;
}

/* The stand-ins are Android's fonts; elsewhere a Word font is drawn as the system has it */
if (/Android/.test(navigator.userAgent)) {
  (function () {
    var style = document.createElement("style");
    style.textContent = vwStandInCss();
    document.head.appendChild(style);
  })();
}
