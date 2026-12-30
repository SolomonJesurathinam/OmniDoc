# OmniDoc

**Show Word, Excel, PowerPoint and PDF files inside your Android app, offline.** A 5.2 MB library with a ready viewer in Android views and in Jetpack Compose. No server, no `INTERNET` permission, no other app needed.

- **Old files and new:** `.docx`, `.xlsx`, `.pptx`, and the `.doc`, `.xls` and `.ppt` of Office 97 to 2003
- **PDF in the same viewer:** no second library, and the same search, bookmarks and reading aloud
- **A whole viewer:** search, zoom, night mode, thumbnails, slide show, bookmarks, highlights, notes, reading aloud, printing; turn off what you don't want
- **Safe with damaged files:** documents are drawn in a WebView's own process, apart from your app
- **Plain text and previews too:** for a search index and for file lists
- **MIT licence:** free in any app, paid ones as well

Android 8.0 (API 26) and up.

![A Word document, a workbook, slides and night mode in the viewer](docs/viewer.png)

## Formats

| | Opens |
| --- | --- |
| **Word** | `.docx` `.docm` `.dotx` `.dotm` `.doc` `.dot` `.odt` `.rtf` |
| **Excel** | `.xlsx` `.xlsm` `.xlsb` `.xltx` `.xltm` `.xls` `.xlt` `.ods` `.csv` `.tsv` |
| **PowerPoint** | `.pptx` `.pptm` `.ppsx` `.ppsm` `.potx` `.potm` `.ppt` `.pps` `.pot` |
| **PDF** | `.pdf` |
| **Text** | `.txt` |

A file is known by what is in it, so a `.docx` named `.doc`, or a bank's web page named `.xls`, opens as well. Files with a password ask for it.

**What it does not do:** it shows documents and does not edit them. Slides have no animations. Highlights and reading aloud are not for workbooks. Word 6/95 files show text only. Locked `.odt`, `.ods` and Excel 95 files cannot be opened. PDF forms are shown with what is filled in, and cannot be typed into; a PDF needs a WebView of version 98 (2022) or newer, and says so on an older one. Pages follow Word closely, but a line or page may break in another place, most of all where a font is not on the phone.

## The Parts

| Part | What it is |
|---|---|
| `omnidoc-core` | Reads and draws every format. Comes along with either viewer, and is enough for text extraction alone |
| `omnidoc-view` | The viewer in plain Android views, with a ready screen. No Compose |
| `omnidoc-compose` | The same viewer in Jetpack Compose |
| `demo` | An app to try both in, with a switch for each feature. Never published |

## Using It

### 1. Add the library
From Maven Central, in `app/build.gradle.kts`, one of:
```kotlin
implementation("com.solomonj.omnidoc:omnidoc-view:1.0.0")     // Android views
implementation("com.solomonj.omnidoc:omnidoc-compose:1.0.0")  // Compose
```

### 2. Android views, from Java or Kotlin
```java
// A screen of its own
OmniDocViewerActivity.open(this, OmniDocSource.fromUri(uri, fileName));
```
For menu lines of the app's own, make a class of `OmniDocViewerActivity`, answer `onMenuItem(int id)`, name it in the manifest as `OmniDocViewerActivity` is named in this library's, and start `OmniDocViewerActivity.intent(...)`. To put the viewer in a layout, use the `OmniDocViewer` view: `open()`, `back()`, `close()`, and `setFooter()` for a banner.

### 3. Compose
```kotlin
OmniDocViewer(
    source = OmniDocSource.fromFile(File(path)),
    onClose = { finish() },
    nightMode = isDark,
    onNightChanged = { isDark = it },
    footer = { MyBanner() }          // optional
)
```
Show it edge to edge, in an activity with `android:configChanges="orientation|screenSize|smallestScreenSize|screenLayout"`, so that a slide show may turn the phone.

### 4. Choosing features
```kotlin
val config = OmniDocConfig()
    .without(OmniDocFeature.PRINT, OmniDocFeature.SHARE)
    .with(OmniDocFeature.HIDE_BARS_ON_SCROLL)
```
`OmniDocFeature`: search, contents, page counter, scroll handle, zoom buttons, double-tap zoom, full screen, view modes (continuous or one page, up and down or sideways, page width or whole page), reading view with text size, thumbnails, speaker notes, slide show, night mode, share, open in another app, print, reopen at last place, a list of all search results, bookmarks, highlights with notes, reading aloud with the phone's own voice, and saving a page, a slide or a view of a sheet as a picture; and, only where asked for, hide bars on scroll and keep screen on. `OmniDocConfig` also takes `menuItems` and an `accentColor`. Every word shown is an `omnidoc_...` string an app can translate.

Bookmarks, highlights and notes are kept in the app's own files, by the document's name and size, and the document is never changed. `OmniDocMarks(context)` lists or forgets those of a file. Highlights and reading aloud are for Word documents, slides and PDFs with text in them, not scans; workbooks have bookmarks. A picture is saved to the phone from Android 10 on, and only shared before that.

A long Word document shows its first pages while the rest is still being drawn. A PDF draws only the pages near the reader, and a large one is read piece by piece, so it opens at once.

A PDF is printed as the file itself, and one with a password is not printed.

Files with a password ask for it. Slides are shown without their animations.

An app that wants none of these bars can use `OmniDocView` and `OmniDocController` from the core.

### 5. Plain Text for Search (`OmniDocText`)
```kotlin
val text = OmniDocText.extract(File(path))              // "" where there is none; never throws

val result = OmniDocText.read(File(path), maxChars = 200_000)
result.status       // OK, PASSWORD_PROTECTED, UNSUPPORTED or DAMAGED
result.isTruncated  // true where the text was cut at maxChars (1,000,000 unless given)

OmniDocText.read(context, OmniDocSource.fromUri(uri))   // content:// links
OmniDocText.canExtract("report.odt")                    // true for every format listed above
```
Pure Kotlin with no WebView and no other library; call it on a background thread. A paragraph or a row is one line, and cells are parted by tabs. Dates and percentages read as the cell shows them; other numbers are left as saved (`1250.50`, not `$1,250.50`). Headers, footnotes, comments, speaker notes, text boxes, WordArt and SmartArt are included; hidden and deleted text is not.

In a PDF a line of the page is a line of the text, in the order the file draws them, and a scan has no text.

### 6. Pictures for a File List (`OmniDocPreviews`)
```kotlin
val picture: Bitmap? = OmniDocPreviews.of(context, OmniDocSource.fromFile(file), widthPx = 220)
```
```java
Job job = OmniDocPreviews.load(context, source, 220, picture -> imageView.setImageBitmap(picture));
// job.cancel(null) when the row goes off the list
```
The first page, slide or sheet, drawn off the screen, one file at a time, and kept in the app's cache till the file changes. `null` for a file with a password or one that cannot be opened: show the app's own icon there, and till the picture comes. `OmniDocPreviews.clear(context)` empties the cache.

## What It Is Built On

OmniDoc stands on other people's open source work, and is grateful for it.

| Project | What it does here |
| --- | --- |
| [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) by Volodymyr Baydalka (Apache-2.0) | Our Word engine began as its version 0.4.1 and is a changed version of it. The original is kept in `docx-engine/upstream` |
| [SheetJS Community Edition](https://sheetjs.com) (Apache-2.0) | Reads the cells of workbooks |
| [PPTXjs](https://github.com/meshesha/PPTXjs) by Meshesha (MIT) | Part of its table of symbol characters |
| emf-converter (Apache-2.0) | Draws the old Windows pictures (EMF and WMF) found in documents |
| [JSZip](https://stuk.github.io/jszip/) with pako (MIT) | Opens the zip that newer Office files are |
| [PDF.js](https://mozilla.github.io/pdf.js/) by Mozilla (Apache-2.0) | Draws PDF pages, with the parts it ships: OpenJPEG, the JBIG2 decoder of PDFium, qcms, the Foxit fonts and Adobe's character maps |
| [Apache PDFBox](https://pdfbox.apache.org) (Apache-2.0) | Its rules for words and lines guided our reader of PDF text |
| [KaTeX](https://katex.org) (MIT) | Sets equations |
| Liberation Sans and Carlito (OFL 1.1) | Stand in for Arial and Calibri |

Part of the viewer page is by Arjun Maniyani (MIT).

Written for OmniDoc: the page layout and drawing round the Word engine, the slide viewer, the way sheets, charts and shapes are drawn, the readers for `.doc`, `.rtf`, `.odt`, `.ods` and `.ppt`, the text extraction, PDFs included, and the Android side with both viewers.

Every notice in full: [THIRD_PARTY_LICENSES.md](omnidoc-core/src/main/assets/omnidoc/THIRD_PARTY_LICENSES.md). It is also inside the library, at `assets/omnidoc/`, for an app's own licences screen.

## What's Next

More is planned, and what people report decides the order. Ideas and documents that look wrong are welcome as [issues](https://github.com/SolomonJesurathinam/OmniDoc/issues).

## Helping Out

See [CONTRIBUTING.md](CONTRIBUTING.md), and [SECURITY.md](SECURITY.md) for reporting a security problem.

## Licence

[MIT](LICENSE) for OmniDoc's own code. The Word engine in `docx-engine` is Apache-2.0, and the libraries and fonts above keep their own licences.

Word, Excel and PowerPoint are trademarks of Microsoft. OmniDoc is not made or endorsed by Microsoft.
