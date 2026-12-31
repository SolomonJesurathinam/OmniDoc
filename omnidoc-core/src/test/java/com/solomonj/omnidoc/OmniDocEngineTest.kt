package com.solomonj.omnidoc

import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertTrue
import org.junit.Test

class OmniDocEngineTest {

    @Test
    fun formatResolutionHandlesOfficeFormats() {
        assertEquals(OmniDocKind.WORD_OOXML, OmniDocFormat.resolve("Contract_2026.docx").kind)
        assertEquals(OmniDocKind.SPREADSHEET, OmniDocFormat.resolve("Budget.xlsx").kind)
        assertEquals(OmniDocKind.SPREADSHEET, OmniDocFormat.resolve("Data.ods").kind)
        assertEquals(OmniDocKind.SPREADSHEET, OmniDocFormat.resolve("Transactions.csv").kind)
        assertEquals(OmniDocKind.PRESENTATION_OOXML, OmniDocFormat.resolve("PitchDeck.pptx").kind)
        assertEquals(OmniDocKind.LEGACY_OR_ODF_PROSE, OmniDocFormat.resolve("Notes.odt").kind)
        assertEquals(OmniDocKind.LEGACY_OR_ODF_PROSE, OmniDocFormat.resolve("Letter.rtf").kind)
    }

    @Test
    fun formatsOfOtherKindsAreLeftToTheAppsOwnViewers() {
        for (ext in listOf("epub", "md", "markdown", "dxf", "stl", "html", "htm", "log", "json", "xml", "yaml", "yml")) {
            assertFalse(OmniDocFormat.isSupported("a.$ext"))
            assertEquals(OmniDocKind.UNSUPPORTED, OmniDocFormat.resolve("a.$ext").kind)
        }
    }

    @Test
    fun magicBytesRescueMisnamedOfficeFiles() {
        val zipHeader = byteArrayOf(0x50, 0x4B, 0x03, 0x04, 0x14, 0x00, 0x06, 0x00)
        val rtfHeader = "{\\rtf1\\ansi\\deff0".toByteArray(Charsets.US_ASCII)
        val htmlBankTable = "<html><body><table><tr><td>1500.00</td></tr></table>".toByteArray(Charsets.UTF_8)

        // Modern .docx renamed .doc -> must route to WORD_OOXML (docx.html) instead of crashing binary .doc parser!
        val rescuedDocx = OmniDocFormat.resolve("MisnamedReport.doc", zipHeader)
        assertEquals(OmniDocKind.WORD_OOXML, rescuedDocx.kind)
        assertEquals("docx", rescuedDocx.effectiveExtension)

        // RTF renamed .doc -> must route to RTF prose parser
        val rescuedRtf = OmniDocFormat.resolve("LegalNotice.doc", rtfHeader)
        assertEquals(OmniDocKind.LEGACY_OR_ODF_PROSE, rescuedRtf.kind)
        assertEquals("rtf", rescuedRtf.effectiveExtension)

        // Modern .pptx renamed .ppt -> must route to PRESENTATION_OOXML
        val rescuedPptx = OmniDocFormat.resolve("Slides.ppt", zipHeader)
        assertEquals(OmniDocKind.PRESENTATION_OOXML, rescuedPptx.kind)
        assertEquals("pptx", rescuedPptx.effectiveExtension)

        // Indian bank HTML statement exported as Statement.xls -> routes safely to SPREADSHEET HTML table handler
        val bankXls = OmniDocFormat.resolve("BankStatement.xls", htmlBankTable)
        assertEquals(OmniDocKind.SPREADSHEET, bankXls.kind)
    }

    @Test
    fun aTextFileIsKnownByItsNameAlone() {
        assertTrue(OmniDocFormat.isSupported("notes.TXT"))
        assertFalse(OmniDocFormat.isOfficeExtension("notes.txt"))
        assertEquals(ResolvedOmniDoc(OmniDocKind.WORD_OOXML, "txt"), OmniDocFormat.resolve("notes.txt", "Hello <b>".toByteArray()))
        assertEquals("rtf", OmniDocFormat.resolve("notes.txt", "{\\rtf1".toByteArray()).effectiveExtension)
    }

    @Test
    fun aFileIsKnownByWhatIsInsideIt() {
        fun zip(vararg names: String) = java.io.ByteArrayOutputStream().also { out ->
            java.util.zip.ZipOutputStream(out).use { z -> for (name in names) { z.putNextEntry(java.util.zip.ZipEntry(name)); z.write("application/vnd.oasis.opendocument.spreadsheet".toByteArray()); z.closeEntry() } }
        }.toByteArray().inputStream()
        assertEquals("pptx", OmniDocFormat.insideZip(zip("[Content_Types].xml", "_rels/.rels", "ppt/presentation.xml", "ppt/embeddings/a.xlsx")))
        assertEquals("xlsx", OmniDocFormat.insideZip(zip("[Content_Types].xml", "xl/workbook.xml")))
        assertEquals("docx", OmniDocFormat.insideZip(zip("word/document.xml")))
        assertEquals("ods", OmniDocFormat.insideZip(zip("mimetype", "content.xml")))
        assertEquals(null, OmniDocFormat.insideZip(zip("photo.jpg")))
        assertEquals(null, OmniDocFormat.insideZip("PK\u0003\u0004 cut".toByteArray().inputStream()))
        fun ole(name: String) = ByteArray(512 * 4).also { b ->
            b[30] = 9; b[48] = 1
            "Root Entry".toByteArray(Charsets.UTF_16LE).copyInto(b, 1024)
            name.toByteArray(Charsets.UTF_16LE).copyInto(b, 1024 + 128)
        }.inputStream()
        assertEquals("doc", OmniDocFormat.insideOle(ole("WordDocument")))
        assertEquals("xls", OmniDocFormat.insideOle(ole("Workbook")))
        assertEquals("ppt", OmniDocFormat.insideOle(ole("PowerPoint Document")))
        assertEquals(null, OmniDocFormat.insideOle(ole("EncryptedPackage")))
        assertEquals(null, OmniDocFormat.insideOle(ByteArray(40).inputStream()))
    }

    @Test
    fun aPdfIsKnownByItsNameOrItsFirstBytes() {
        assertEquals(ResolvedOmniDoc(OmniDocKind.PDF, "pdf"), OmniDocFormat.resolve("Bill.PDF"))
        assertTrue(OmniDocFormat.isSupported("a.pdf"))
        assertFalse(OmniDocFormat.isOfficeExtension("a.pdf"))
        val first = "%PDF-1.7\n%".toByteArray(Charsets.ISO_8859_1)
        for (name in listOf("scan", "Bill.docx", "Bill.doc", "Bill.xls", "download.bin")) assertEquals(OmniDocKind.PDF, OmniDocFormat.resolve(name, first).kind)
        assertEquals(OmniDocKind.PDF, OmniDocKind.ofPage("/viewer/pdf.html"))
        assertEquals(OmniDocInboundEvent.Locked, OmniDocProtocol.parseInboundMessage("locked"))
    }

    @Test
    fun everyPartThePdfPageAsksForIsInTheLibraryWithItsNotice() {
        val viewer = java.io.File("src/main/assets/omnidoc/viewer")
        val parts = listOf("pdf.html", "pdf.mjs", "pdf-text.mjs", "pdf-setup.js", "pdf-old.mjs", "pdf-worker.mjs", "lib/pdf.min.mjs", "lib/pdf.worker.min.mjs", "lib/wasm/jbig2.wasm", "lib/wasm/openjpeg.wasm", "lib/wasm/qcms_bg.wasm",
            "lib/iccs/CGATS001Compat-v2-micro.icc", "lib/cmaps/UniJIS-UTF16-H.bcmap", "lib/wasm/LICENSE_JBIG2", "lib/wasm/LICENSE_OPENJPEG", "lib/wasm/LICENSE_QCMS", "lib/iccs/LICENSE", "fonts/LICENSE_FOXIT.txt")
        for (part in parts) assertTrue(part, java.io.File(viewer, part).length() > 0)
        // PDF.js's page and its worker refuse each other unless they are of one version
        val versions = listOf("lib/pdf.min.mjs", "lib/pdf.worker.min.mjs").map { Regex("pdfjsVersion = (\\S+)").find(java.io.File(viewer, it).readText())?.groupValues?.get(1) }
        assertTrue(versions.toString(), versions[0] != null && versions[0] == versions[1])
        val worker = java.io.File(viewer, "lib/pdf.worker.min.mjs").readText()
        for (font in java.io.File(viewer, "fonts").list().orEmpty().filter { it.startsWith("Foxit") }) assertTrue(font, font in worker)
        for (font in Regex("Foxit\\w+\\.pfb").findAll(worker)) assertTrue(font.value, java.io.File(viewer, "fonts/${font.value}").exists())
    }

    @Test
    fun aPieceOfADocumentIsTheBytesAskedFor() {
        assertEquals(0L..65535L, OmniDocInterceptor.pieceAsked("0", "65536", 100_000))
        assertEquals(65536L..99_999L, OmniDocInterceptor.pieceAsked("65536", "131072", 100_000))
        for ((from, to) in listOf(null to null, "5" to null, "-1" to "5", "7" to "7", "100000" to "100001", "x" to "9")) assertEquals(null, OmniDocInterceptor.pieceAsked(from, to, 100_000))
        assertEquals(null, OmniDocInterceptor.pieceAsked("0", "9", -1))
    }

    @Test
    fun templatesAndShowsOpenAsTheirFormatDoes() {
        for (ext in listOf("xltx", "xltm", "xlt")) assertEquals(OmniDocKind.SPREADSHEET, OmniDocFormat.resolve("a.$ext").kind)
        for (ext in listOf("ppsx", "ppsm", "potx", "potm")) assertEquals(OmniDocKind.PRESENTATION_OOXML, OmniDocFormat.resolve("a.$ext").kind)
        for (ext in listOf("pps", "pot")) assertEquals("ppt", OmniDocFormat.resolve("a.$ext").effectiveExtension)
        for (ext in listOf("dotx", "dotm", "dot", "xltm", "xlt", "ppsm", "potm", "pot")) assertTrue(OmniDocFormat.isOfficeExtension(ext))
    }

    @Test
    fun protocolParsesSearchProgressAndOutlineCorrectly() {
        val progress = OmniDocProtocol.parseInboundMessage("3 14 1") as OmniDocInboundEvent.SearchProgress
        assertEquals(3, progress.current)
        assertEquals(14, progress.total)
        assertTrue(progress.isComplete)

        val partial = OmniDocProtocol.parseInboundMessage("0 0 0") as OmniDocInboundEvent.SearchProgress
        assertFalse(partial.isComplete)

        val outlineMsg = "contents\n0 1 auto en Executive Summary\n1 4 ltr - Financial Projections"
        val outline = OmniDocProtocol.parseInboundMessage(outlineMsg) as OmniDocInboundEvent.OutlineReady
        assertEquals(2, outline.entries.size)
        assertEquals("Executive Summary", outline.entries[0].title)
        assertEquals(1, outline.entries[0].place)
        assertEquals(1, outline.entries[1].depth)
        assertEquals("Financial Projections", outline.entries[1].title)

        assertEquals("qinvoice", OmniDocProtocol.cmdSearch("invoice"))
        assertEquals("i1", OmniDocProtocol.cmdNightMode(true))
        assertEquals("i0", OmniDocProtocol.cmdNightMode(false))
    }

    @Test
    fun whatThePageSaysOfItsView() {
        fun said(message: String) = OmniDocProtocol.parseInboundMessage(message)
        assertEquals(OmniDocInboundEvent.Shown, said("shown"))
        assertEquals(OmniDocInboundEvent.AskingPassword, said("asking"))
        assertEquals(OmniDocInboundEvent.ViewMoved(125, 0.5f, 0.25f), said("view 125 5000 2500"))
        assertEquals(OmniDocInboundEvent.PlaceChanged(2, 340), said("at 2 340"))
        assertEquals(OmniDocInboundEvent.Tapped(0.8f), said("tap 80"))
        assertEquals(OmniDocInboundEvent.Notes(3, "One\nTwo"), said("notes 3\nOne\nTwo"))
        assertEquals(OmniDocInboundEvent.Notes(4, ""), said("notes 4\n"))
        assertEquals(OmniDocInboundEvent.SlideColors(listOf(0xFF102030.toInt())), said("tints\n#102030"))
        assertEquals("11000 100", OmniDocViewSettings(onePage = true, sideways = true).encoded())
        assertEquals("00011 250", OmniDocViewSettings(reading = true, textSize = 900).encoded(slideShow = true))
    }

    @Test
    fun searchHitsKeepTheirPageSheetAndWords() {
        val said = OmniDocProtocol.parseInboundMessage("found\n3 4 5 \tthe quick fox\n2 0 3 Sheet one\tfox\t9") as OmniDocInboundEvent.SearchHits
        assertEquals(OmniDocSearchHit(0, 3, "", "the quick fox", 4, 9), said.hits[0])
        assertEquals("Sheet one", said.hits[1].label)
        assertEquals("fox\t9", said.hits[1].text)
        assertEquals(emptyList<OmniDocSearchHit>(), (OmniDocProtocol.parseInboundMessage("found\n") as OmniDocInboundEvent.SearchHits).hits)
    }

    @Test
    fun readingAloudAndPicturesAreUnderstood() {
        assertEquals(OmniDocInboundEvent.Say(5, 75, 2, "Hello there."), OmniDocProtocol.parseInboundMessage("say 5 75 2\nHello there."))
        assertEquals(OmniDocInboundEvent.Say(75, 75, 0, ""), OmniDocProtocol.parseInboundMessage("say 75 75 0\n"))
        assertEquals(OmniDocInboundEvent.Frame(82, -3996, 9837, 12730), OmniDocProtocol.parseInboundMessage("frame 82 -3996 9837 12730"))
        assertEquals(OmniDocInboundEvent.MarkTapped(1766900000000), OmniDocProtocol.parseInboundMessage("mark 1766900000000"))
        assertEquals("ta", OmniDocReadAloud.languageOf("1. தமிழ்"))
        assertEquals(null, OmniDocReadAloud.languageOf("Hello"))
    }

    @Test
    fun marksSurviveBeingWrittenDown() {
        val mark = OmniDocMark(7, 3, "words", "a \"note\"", 2, "", 0, 0, 120, 5)
        assertEquals(mark, OmniDocMark.fromJson(org.json.JSONObject(mark.toJson().toString())))
        val picked = OmniDocProtocol.parseInboundMessage("picked\n{\"part\":0,\"at\":238,\"len\":8,\"text\":\"The quick\",\"place\":4}") as OmniDocInboundEvent.Picked
        assertEquals(4, picked.mark?.page)
        assertEquals(238, picked.mark?.at)
        assertEquals(null, (OmniDocProtocol.parseInboundMessage("picked\n") as OmniDocInboundEvent.Picked).mark)
    }
}
