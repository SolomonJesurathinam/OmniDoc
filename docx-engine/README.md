# OmniDoc's .docx engine

This reads a Word file and turns it into the page the viewer shows. It started as
[docx-preview](https://github.com/VolodymyrBaydalka/docxjs) 0.4.1 (commit `c533f38`), Copyright
Volodymyr Baydalka, under the Apache License 2.0 (`LICENSE`). This is a changed version, and not
the official one. Our name for it is "docx engine"; please do not call it docx-preview.

| Folder | What is in it |
| --- | --- |
| `upstream/` | docx-preview 0.4.1 as it was published. Never edit it: it is what we compare with. |
| `src/` | Our engine. Files changed from upstream say so in their first line. |
| `src/word/` | Our own files: how Word reads styles, tables, fields, borders and line spacing. |
| `src/viewer.ts` | The list of jobs the engine leaves to the viewer. |

Pages, columns, notes, drawings, charts and equations are in
`omnidoc-core/src/main/assets/omnidoc/viewer/` (`docx-*.js` and `drawml*.js`). The drawing files are
apart so that other formats can use them.

## Build

```
npm install
npm run check
npm run build
```

The build writes `omnidoc-core/src/main/assets/omnidoc/viewer/lib/docx-engine.min.js`, the file the app
loads. Build again after any change in `src/`, or the app keeps the old one.

## See our changes

```
git diff --no-index upstream/src src
```

## When docx-preview has a new version

1. Get the new source into a folder outside this project.
2. See what they changed: `git diff --no-index upstream/src <new>/src`
3. Take only the changes that help, by hand, into `src/`.
4. Build, and draw the test documents before and after to see that nothing else moved.
5. Put the new source in `upstream/`, and write the version here.

## Taken from upstream after 0.4.1

From commit `aaa4cb0`: a no-break hyphen is drawn as a hyphen, and a style's own paragraph and run
settings win over those of the style it is based on.
