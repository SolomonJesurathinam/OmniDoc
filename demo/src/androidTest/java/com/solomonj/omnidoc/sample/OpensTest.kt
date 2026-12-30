package com.solomonj.omnidoc.sample

import com.solomonj.omnidoc.OmniDocKind
import org.junit.Assert.assertEquals
import org.junit.Before
import org.junit.Test
import org.junit.runner.RunWith
import org.junit.runners.Parameterized

/** One small file of every kind opens as what it is, with all its pages and its words. A new case is one line of [files]. */
@RunWith(Parameterized::class)
class OpensTest(private val case: Case) {

    /** [pages] are pages, slides or sheets. [name] is what the file is called, where that is not [from]. */
    data class Case(val from: String, val kind: OmniDocKind, val pages: Int, val words: String, val name: String = from) {
        override fun toString() = name
    }

    @Before
    fun clear() = TestFiles.clear()

    @Test
    fun opens() = OpenViewer(TestFiles.copy(case.from, case.name)).use { viewer ->
        viewer.awaitShown()
        viewer.awaitWords(case.words)
        viewer.waitFor("${case.pages} pages, not ${viewer.controller.pagePosition.value}") { viewer.controller.pagePosition.value?.second == case.pages }
        assertEquals(case.kind, viewer.controller.resolvedKind.value)
    }

    companion object {
        @JvmStatic
        @Parameterized.Parameters(name = "{0}")
        fun files() = listOf(
            Case("01_Report.docx", OmniDocKind.WORD_OOXML, 1, "OmniDoc sample report"),
            Case("letter.doc", OmniDocKind.WORD_OOXML, 1, "The meeting is on the first Monday"),
            Case("08_OpenDocument.odt", OmniDocKind.WORD_OOXML, 1, "Who uses it"),
            Case("07_Rich_Text.rtf", OmniDocKind.WORD_OOXML, 1, "Rich text sample"),
            Case("02_Workbook.xlsx", OmniDocKind.SPREADSHEET, 2, "Market Square"),
            Case("seeds.xls", OmniDocKind.SPREADSHEET, 1, "Tomato"),
            Case("06_Sales_Data.csv", OmniDocKind.SPREADSHEET, 1, "Blue notebook"),
            Case("03_Slides.pptx", OmniDocKind.PRESENTATION_OOXML, 3, "How it is drawn"),
            Case("slides.ppt", OmniDocKind.PRESENTATION_OOXML, 1, "Tomatoes go out in May"),
            Case("09_Portable_Document.pdf", OmniDocKind.PDF, 3, "What is in it"),
            Case("10_Plain_Text.txt", OmniDocKind.WORD_OOXML, 1, "தமிழ் எழுத்துகள்"),

            // Known by what is inside, whatever the name says
            Case("04_Bank_Statement_Misnamed.xls", OmniDocKind.SPREADSHEET, 1, "Fiber Broadband"),
            Case("05_Misnamed_Docx_As_Doc.doc", OmniDocKind.WORD_OOXML, 1, "OmniDoc sample report"),
            Case("03_Slides.pptx", OmniDocKind.PRESENTATION_OOXML, 3, "How it is drawn", name = "slides.doc"),
            Case("02_Workbook.xlsx", OmniDocKind.SPREADSHEET, 2, "Market Square", name = "workbook.pdf"),
            Case("01_Report.docx", OmniDocKind.WORD_OOXML, 1, "OmniDoc sample report", name = "report.xlsx"),
        )
    }
}
