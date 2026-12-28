package com.solomonj.omnidoc

import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertTrue
import org.junit.Rule
import org.junit.Test
import org.junit.rules.TemporaryFolder

class OmniDocTextTest {

    @get:Rule
    val folder = TemporaryFolder()

    private fun file(name: String, bytes: ByteArray) = folder.newFile(name).also { it.writeBytes(bytes) }

    private fun packed(name: String, vararg parts: Pair<String, String>): File {
        val file = folder.newFile(name)
        ZipOutputStream(file.outputStream()).use { zip ->
            for ((path, text) in parts) {
                zip.putNextEntry(ZipEntry(path))
                zip.write(text.toByteArray())
                zip.closeEntry()
            }
        }
        return file
    }

    private fun office(name: String, main: String, vararg parts: Pair<String, String>) = packed(
        name, "[Content_Types].xml" to "<Types/>",
        "_rels/.rels" to """<Relationships><Relationship Id="a" Type="x/officeDocument" Target="$main"/></Relationships>""", *parts
    )

    @Test
    fun wordKeepsSplitWordsWholeAndLeavesOutWhatIsNotShown() {
        val file = office(
            "a.docx", "word/document.xml",
            "word/document.xml" to """<w:document xmlns:w="w"><w:body>
                <w:p><w:pPr><w:tabs><w:tab w:val="left"/></w:tabs></w:pPr><w:r><w:t>Inv</w:t></w:r><w:r><w:t>oice &amp; more</w:t></w:r></w:p>
                <w:p><w:del><w:r><w:delText>gone</w:delText></w:r></w:del><w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r><w:r><w:instrText>PAGE</w:instrText><w:t>kept</w:t></w:r></w:p>
                <w:tbl><w:tr><w:tc><w:p/></w:tc><w:tc><w:p><w:r><w:t>one</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>two</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                </w:body></w:document>""",
            "word/_rels/document.xml.rels" to """<Relationships><Relationship Id="h1" Type="x/header" Target="h.xml"/><Relationship Id="h2" Type="x/header" Target="h2.xml"/><Relationship Id="f" Type="x/footnotes" Target="/word/f.xml"/></Relationships>""",
            "word/h.xml" to "<w:hdr xmlns:w='w'><w:p><w:r><w:t>Head</w:t></w:r></w:p></w:hdr>",
            "word/h2.xml" to "<w:hdr xmlns:w='w'><w:p><w:r><w:t>Head</w:t></w:r></w:p></w:hdr>",
            "word/f.xml" to "<w:footnotes xmlns:w='w'><w:p><w:r><w:t>A note</w:t></w:r></w:p></w:footnotes>"
        )
        assertEquals("Invoice & more\nkept\none\ttwo\nHead\nA note", OmniDocText.extract(file))
    }

    @Test
    fun excelShowsDatesAndPercentagesAsItsCellsDo() {
        val file = office(
            "a.xlsx", "/xl/workbook.xml",
            "xl/workbook.xml" to """<workbook xmlns:r="r"><sheets><sheet name="Bills" sheetId="1" r:id="s"/></sheets></workbook>""",
            "xl/_rels/workbook.xml.rels" to """<Relationships><Relationship Id="s" Type="x/worksheet" Target="worksheets/s.xml"/><Relationship Id="t" Type="x/styles" Target="styles.xml"/><Relationship Id="u" Type="x/sharedStrings" Target="ss.xml"/></Relationships>""",
            "xl/styles.xml" to """<styleSheet><numFmts><numFmt numFmtId="170" formatCode="dd/mm/yyyy h:mm"/></numFmts><cellXfs><xf numFmtId="0"/><xf numFmtId="170"/><xf numFmtId="10"/></cellXfs></styleSheet>""",
            "xl/ss.xml" to "<sst><si><t>Total</t></si><si><r><t>Amount </t></r><r><t>USD</t></r><rPh><t>x</t></rPh></si></sst>",
            "xl/worksheets/s.xml" to """<worksheet><sheetData><row r="1"><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row>
                <row r="2"><c s="1"><v>44185.5</v></c><c><f>A1</f><v>1250.50</v></c><c s="2"><v>0.125</v></c><c><v>0.30000000000000004</v></c><c t="b"><v>1</v></c></row></sheetData></worksheet>"""
        )
        assertEquals("Bills\nTotal\tAmount USD\n20/12/2020 12:00\t1250.50\t12.50%\t0.3\tTRUE", OmniDocText.extract(file))
    }

    @Test
    fun powerPointReadsSlidesInTheirOrderWithNotes() {
        fun slide(text: String) = "<p:sld xmlns:p='p' xmlns:a='a'><a:p><a:r><a:t>$text</a:t></a:r><a:fld type='slidenum'><a:t>7</a:t></a:fld></a:p></p:sld>"
        val file = office(
            "a.pptx", "ppt/presentation.xml",
            "ppt/presentation.xml" to """<p:presentation xmlns:p="p" xmlns:r="r"><p:sldIdLst><p:sldId id="256" r:id="b"/><p:sldId id="257" r:id="a"/></p:sldIdLst></p:presentation>""",
            "ppt/_rels/presentation.xml.rels" to """<Relationships><Relationship Id="a" Type="x/slide" Target="slides/slide1.xml"/><Relationship Id="b" Type="x/slide" Target="slides/slide2.xml"/></Relationships>""",
            "ppt/slides/slide1.xml" to slide("Second"), "ppt/slides/slide2.xml" to slide("First"),
            "ppt/slides/_rels/slide2.xml.rels" to """<Relationships><Relationship Id="n" Type="x/notesSlide" Target="../notesSlides/n.xml"/></Relationships>""",
            "ppt/notesSlides/n.xml" to slide("Say this")
        )
        assertEquals("First\nSay this\nSecond", OmniDocText.extract(file))
    }

    @Test
    fun richTextReadsLettersOfOldCodePagesAndUnicode() {
        val rtf = "{\\rtf1\\ansi\\ansicpg1252{\\fonttbl{\\f0 Arial;}{\\f1\\fcharset204 Arial;}}{\\info{\\title no}}{\\header Top\\par}" +
            "caf\\'e9 \\u2980?\\u2990? {\\f1\\'cf\\'f0}\\par{\\v hidden}{\\*\\unknown no}{\\field{\\*\\fldinst HYPERLINK x}{\\fldrslt link}}\\cell b\\row {\\pict 00ff}end}"
        assertEquals("caf\u00E9 \u0BA4\u0BAE \u041F\u0440\nTop\nlink\tb\nend", OmniDocText.extract(file("a.rtf", rtf.toByteArray())))
    }

    @Test
    fun openDocumentReadsParagraphsNotesAndCells() {
        val head = "xmlns:office='o' xmlns:text='t' xmlns:table='b'"
        val text = packed(
            "a.odt", "mimetype" to "application/vnd.oasis.opendocument.text",
            "content.xml" to """<office:document-content $head><office:body><office:text><text:tracked-changes><text:p>old</text:p></text:tracked-changes>
                <text:p>One<text:s text:c="2"/>two<text:note><text:note-citation>1</text:note-citation><text:note-body><text:p>Noted</text:p></text:note-body></text:note>, three</text:p></office:text></office:body></office:document-content>"""
        )
        assertEquals("One  two, three\nNoted", OmniDocText.extract(text))
        val sheet = packed(
            "a.ods", "content.xml" to """<office:document-content $head><office:body><office:spreadsheet><table:table table:name="Data"><table:table-row>
                <table:table-cell/><table:table-cell><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"""
        )
        assertEquals("Data\na\tb", OmniDocText.extract(sheet))
    }

    @Test
    fun oldOfficeFilesAreRead() {
        val docs = File("src/test/resources/old")
        assertTrue(OmniDocText.extract(File(docs, "letter.doc")).contains("The meeting is on the first Monday of the month."))
        assertEquals("Seeds\nPlant\tPackets\nTomato\t12", OmniDocText.extract(File(docs, "seeds.xls")))
        assertTrue(OmniDocText.extract(File(docs, "slides.ppt")).contains("Tomatoes go out in May"))
        assertEquals(OmniDocTextStatus.PASSWORD_PROTECTED, OmniDocText.read(File(docs, "locked.xlsx")).status)
    }

    @Test
    fun namesDoNotDecideAndNothingThrows() {
        assertEquals("a,b\n1,\u0BA4", OmniDocText.extract(file("a.csv", "\uFEFFa,b\n1,\u0BA4\n".toByteArray())))
        assertEquals("Date\tAmount\n1 & 2", OmniDocText.extract(file("bank.xls", "<html><style>x{}</style><table><tr><td>Date</td><td>Amount</td></tr><tr><td>1 &amp; 2</td></tr></table>".toByteArray())))
        assertEquals("in rtf", OmniDocText.extract(file("b.doc", "{\\rtf1 in rtf}".toByteArray())))
        assertEquals(OmniDocTextStatus.UNSUPPORTED, OmniDocText.read(file("c.doc", "plain".toByteArray())).status)
        assertEquals(OmniDocTextStatus.DAMAGED, OmniDocText.read(file("d.docx", "PK\u0003\u0004 and no more".toByteArray())).status)
        assertEquals(OmniDocTextStatus.DAMAGED, OmniDocText.read(File(folder.root, "missing.docx")).status)
        val cut = OmniDocText.read(file("e.csv", "abcdefgh".toByteArray()), 3)
        assertEquals("abc", cut.text)
        assertTrue(cut.isTruncated)
        assertFalse(OmniDocText.canExtract("a.pdf"))
        assertTrue(OmniDocText.canExtract("a.ODS"))
    }
}
