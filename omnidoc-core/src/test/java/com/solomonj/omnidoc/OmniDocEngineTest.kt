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
        for (ext in listOf("epub", "md", "markdown", "dxf", "stl", "html", "htm", "txt", "log", "json", "xml", "yaml", "yml", "pdf")) {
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
