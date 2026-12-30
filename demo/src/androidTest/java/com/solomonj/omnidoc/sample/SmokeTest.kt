package com.solomonj.omnidoc.sample

import androidx.test.ext.junit.runners.AndroidJUnit4
import androidx.test.uiautomator.By
import androidx.test.uiautomator.Direction
import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Before
import org.junit.Test
import org.junit.runner.RunWith
import java.io.ByteArrayOutputStream
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream
import kotlin.random.Random
import com.solomonj.omnidoc.R as Words

/** What a reader does in the first minute, by real taps: a password, a search, a zoom; and files that are not right. */
@RunWith(AndroidJUnit4::class)
class SmokeTest {

    @Before
    fun clear() = TestFiles.clear()

    @Test
    fun lockedWordFileAsksUntilThePasswordIsRight(): Unit = password("locked.docx", "OmniDoc sample report")

    @Test
    fun lockedPdfAsksUntilThePasswordIsRight(): Unit = password("locked.pdf", "What is in it")

    private fun password(file: String, words: String): Unit = OpenViewer(TestFiles.copy(file)).use { viewer ->
        viewer.awaitPassword()
        viewer.typePassword("wrong")
        viewer.awaitPassword(wrong = true)
        viewer.typePassword("omnitest")
        viewer.awaitShown()
        viewer.awaitWords(words)
    }

    @Test
    fun searchFindsAndCounts(): Unit = OpenViewer(TestFiles.copy("06_Sales_Data.csv")).use { viewer ->
        viewer.awaitShown()
        viewer.tap(Words.string.omnidoc_search)
        viewer.find(By.clazz("android.widget.EditText")).text = "Blue notebook"
        viewer.waitFor("3 matches") { viewer.controller.searchState.value.totalMatches == 3 }
        viewer.find(By.textContains("of 3"))
        Unit
    }

    @Test
    fun buttonsZoom(): Unit = OpenViewer(TestFiles.copy("01_Report.docx")).use { viewer ->
        viewer.awaitShown()
        viewer.tap(Words.string.omnidoc_zoom_in)
        viewer.waitFor("a larger page") { viewer.controller.zoomPercent.value >= 120 }
        viewer.tap(Words.string.omnidoc_zoom_out)
        viewer.waitFor("the page as it was") { viewer.controller.zoomPercent.value in 95..105 }
    }

    @Test
    fun aPinchedPageMovesSideways(): Unit = OpenViewer(TestFiles.copy("09_Portable_Document.pdf")).use { viewer ->
        viewer.awaitShown()
        val page = viewer.find(By.clazz("android.webkit.WebView"))
        page.setGestureMarginPercentage(0.2f)
        page.pinchOpen(0.6f)
        viewer.waitFor("a larger page") { viewer.controller.zoomPercent.value >= 130 }
        val side = { viewer.js("Math.round(visualViewport.pageLeft)").toInt() }
        page.scroll(Direction.LEFT, 0.6f)
        val left = side()
        page.scroll(Direction.RIGHT, 0.6f)
        viewer.waitFor("the page to move from $left") { side() > left + 20 }
    }

    @Test
    fun theComposeViewerShowsAWordFile(): Unit = compose("01_Report.docx", "OmniDoc sample report")

    @Test
    fun theComposeViewerShowsAPdf(): Unit = compose("09_Portable_Document.pdf", "What is in it")

    private fun compose(file: String, words: String): Unit = OpenViewer(TestFiles.copy(file), compose = true).use { viewer ->
        viewer.awaitShown()
        viewer.awaitWords(words)
        viewer.find(By.text(file))
        Unit
    }

    @Test
    fun aFileCutOffIsToldToBeDamaged() {
        for (from in listOf("01_Report.docx", "02_Workbook.xlsx", "03_Slides.pptx")) {
            val whole = TestFiles.bytes(from)
            OpenViewer(TestFiles.write("cut_$from", whole.copyOf(whole.size / 2))).use { damaged(it.awaitError()) }
        }
    }

    @Test
    fun randomBytesAreToldToBeDamaged() {
        for (name in listOf("noise.xls", "noise.pdf")) OpenViewer(TestFiles.write(name, Random(4).nextBytes(20_000))).use { damaged(it.awaitError()) }
    }

    private fun damaged(message: String) = assertTrue(message, message.contains("damaged"))

    /** A phone set to smaller text once broke pages elsewhere than Word does. */
    @Test
    fun thePhonesTextSizeIsNotTheDocuments(): Unit = OpenViewer(TestFiles.copy("01_Report.docx")).use { viewer ->
        viewer.awaitShown()
        assertEquals(100, viewer.onPage { it.settings.textZoom })
    }

    /** Each drawing was once measured after the one before it was moved, which took most of a minute here; now it is a few seconds. */
    @Test
    fun aPageOfManyDrawingsOpensSoon(): Unit = OpenViewer(TestFiles.write("drawings.docx", manyDrawings(4000))).use { viewer ->
        viewer.awaitShown(60)
        assertEquals("4000", viewer.js("document.querySelectorAll('.vw-anchor').length"))
        val took = viewer.js("Math.round(performance.now())").toInt()
        assertTrue("Took $took ms", took < 15_000)
    }

    private fun manyDrawings(count: Int): ByteArray {
        val shapes = (1..count).joinToString("") { n ->
            """<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="$n" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="column"><wp:posOffset>${n % 50 * 100_000}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${n / 50 * 200_000}</wp:posOffset></wp:positionV>
            <wp:extent cx="80000" cy="80000"/><wp:wrapNone/><wp:docPr id="$n" name="Dot $n"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr>
            <a:xfrm><a:off x="0" y="0"/><a:ext cx="80000" cy="80000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4488CC"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"""
        }
        val office = "http://schemas.openxmlformats.org"
        val parts = mapOf(
            "[Content_Types].xml" to """<Types xmlns="$office/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>""",
            "_rels/.rels" to """<Relationships xmlns="$office/package/2006/relationships"><Relationship Id="rId1" Type="$office/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            "word/document.xml" to """<w:document xmlns:w="$office/wordprocessingml/2006/main" xmlns:wp="$office/drawingml/2006/wordprocessingDrawing" xmlns:a="$office/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body><w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:p>$shapes<w:r><w:t>Many dots</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:body></w:document>"""
        )
        val out = ByteArrayOutputStream()
        ZipOutputStream(out).use { zip -> for ((name, text) in parts) { zip.putNextEntry(ZipEntry(name)); zip.write(text.toByteArray()); zip.closeEntry() } }
        return out.toByteArray()
    }
}
