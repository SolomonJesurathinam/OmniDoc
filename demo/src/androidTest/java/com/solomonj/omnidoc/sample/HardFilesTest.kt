package com.solomonj.omnidoc.sample

import androidx.test.ext.junit.runners.AndroidJUnit4
import com.solomonj.omnidoc.OmniDocView
import org.junit.Assert.assertTrue
import org.junit.Before
import org.junit.Test
import org.junit.runner.RunWith
import java.lang.ref.WeakReference
import kotlin.random.Random

/** Long files, broken ones, and many after one another. The limits are about three times what a phone of 2023 takes. */
@Regression
@RunWith(AndroidJUnit4::class)
class HardFilesTest {

    @Before
    fun clear() = TestFiles.clear()

    /** Opens it in [seconds], goes to its end, and finds its last words there. */
    private fun long(name: String, bytes: ByteArray, seconds: Int, pages: Int?, last: String): Unit = OpenViewer(TestFiles.write(name, bytes)).use { viewer ->
        val took = viewer.awaitShown(60)
        assertTrue("$name took $took ms", took < seconds * 1000)
        if (pages != null) viewer.waitFor("$pages pages, not ${viewer.controller.pagePosition.value}") { viewer.controller.pagePosition.value?.second == pages }
        instrumentation.runOnMainSync { viewer.controller.scrollTo(1f) }
        if (pages != null) viewer.awaitPage(pages)
        viewer.awaitWords(last)
    }

    @Test
    fun aLongWordFile(): Unit = long("long.docx", TestFiles.chapters(300, 12), 20, 300, "Line 12 of chapter 300")

    @Test
    fun aLongPdf(): Unit = long("long.pdf", TestFiles.pdf(1500), 6, 1500, "page 1500 of the long one")

    @Test
    fun aLongSheet(): Unit = long("long.csv", TestFiles.rows(50_000), 12, null, "Lantern 50000")

    @Test
    fun aLongText(): Unit = long("long.txt", (1..20_000).joinToString("\n") { "Line $it of a long text" }.toByteArray(), 20, null, "Line 20000 of")

    @Test
    fun brokenFilesAreToldToBeDamaged() {
        val wrong = ArrayList<String>()
        val files = mapOf(
            "01_Report.docx" to "", "letter.doc" to "meeting", "08_OpenDocument.odt" to "", "02_Workbook.xlsx" to "", "seeds.xls" to "Tomato",
            "03_Slides.pptx" to "", "slides.ppt" to "Tomatoes", "09_Portable_Document.pdf" to "What is in it"
        )
        // Half of a file that is not a zip may still have its words, which are then shown
        for ((from, words) in files) {
            val whole = TestFiles.bytes(from)
            for ((how, bytes) in listOf("empty" to ByteArray(0), "cut" to whole.copyOf(whole.size / 2), "noise" to Random(7).nextBytes(20_000))) {
                OpenViewer(TestFiles.write("${how}_$from", bytes)).use { viewer ->
                    viewer.waitFor("an answer about ${how}_$from") { viewer.controller.hasError.value || viewer.controller.isShown.value || viewer.controller.rendererCrashed.value }
                    val fine = !viewer.controller.rendererCrashed.value && (viewer.controller.hasError.value && viewer.words().length > 20 || how == "cut" && words != "" && viewer.words().contains(words))
                    if (!fine) wrong += "${how}_$from: ${viewer.words().take(80)}"
                }
            }
        }
        assertTrue(wrong.joinToString("\n"), wrong.isEmpty())
    }

    /** Whether a document that was closed is let go of, or each one opened would take more of the phone's memory. */
    @Test
    fun closedDocumentsAreLetGo() {
        val views = ArrayList<WeakReference<OmniDocView>>()
        val files = listOf("01_Report.docx", "02_Workbook.xlsx", "03_Slides.pptx", "09_Portable_Document.pdf", "letter.doc")
        repeat(20) { i ->
            OpenViewer(TestFiles.copy(files[i % files.size]), compose = i % 2 == 1).use { viewer ->
                viewer.awaitShown()
                views += WeakReference(viewer.view)
            }
        }
        var left = 0
        for (i in 1..20) {
            Runtime.getRuntime().gc()
            Runtime.getRuntime().runFinalization()
            Thread.sleep(250)
            left = views.count { it.get() != null }
            if (left <= 2) return
        }
        assertTrue("$left of 20 closed documents are still in memory", false)
    }
}
