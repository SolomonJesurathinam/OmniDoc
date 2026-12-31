package com.solomonj.omnidoc.sample

import androidx.test.uiautomator.By
import androidx.test.uiautomator.Direction
import com.solomonj.omnidoc.OmniDocKind
import com.solomonj.omnidoc.OmniDocText
import org.junit.Assert.assertTrue
import org.junit.Before
import org.junit.Test
import org.junit.runner.RunWith
import org.junit.runners.Parameterized
import com.solomonj.omnidoc.R as Words

/** Left out of the smoke tests, which are for every change, and run before a release: see CONTRIBUTING.md. */
@Target(AnnotationTarget.CLASS)
@Retention(AnnotationRetention.RUNTIME)
annotation class Regression

/** One file of every kind, in both viewers: zoomed, moved by hand, searched, darkened and turned on its side. */
@Regression
@RunWith(Parameterized::class)
class EveryFormatTest(private val file: String, private val search: String, private val compose: Boolean, @Suppress("unused") name: String) {

    @Before
    fun clear() = TestFiles.clear()

    @Test
    fun isRead(): Unit = OpenViewer(TestFiles.copy(file), compose).use { viewer ->
        viewer.awaitShown()
        viewer.awaitWords(search)

        // Zoomed and moved
        zoom(viewer, Words.string.omnidoc_zoom_in)
        viewer.waitFor("a larger page") { viewer.controller.zoomPercent.value >= 200 }
        val page = viewer.find(By.clazz("android.webkit.WebView"))
        page.setGestureMarginPercentage(0.25f)
        for (way in listOf(Direction.RIGHT, Direction.LEFT)) {
            val was = viewer.moved()
            page.scroll(way, 0.5f)
            viewer.waitFor("the page to move ${way.name.lowercase()} from $was") { (viewer.moved().first - was.first) * (if (way == Direction.RIGHT) 1 else -1) > 10 }
        }
        zoom(viewer, Words.string.omnidoc_zoom_out)
        viewer.waitFor("the page as it was") { viewer.controller.zoomPercent.value in 90..110 }

        // Searched, with as many found as the text reader, which has no page, counts
        val text = OmniDocText.extract(TestFiles.copy(file, "text_$file"))
        val count = Regex(Regex.escape(search), RegexOption.IGNORE_CASE).findAll(text).count()
        assertTrue("\"$search\" is not in the text read without a page", count > 0)
        viewer.tap(Words.string.omnidoc_search)
        viewer.find(By.clazz("android.widget.EditText")).text = search
        viewer.waitFor("$count found") { viewer.controller.searchState.value.let { it.isComplete && it.totalMatches == count } }
        viewer.tap(Words.string.omnidoc_back)
        viewer.waitFor("the search to end") { viewer.controller.searchState.value.totalMatches == 0 }

        // By night, and by day again
        // Slides keep their own colours by night
        if (viewer.controller.resolvedKind.value != OmniDocKind.PRESENTATION_OOXML) for (night in listOf(true, false)) {
            viewer.menu(Words.string.omnidoc_night)
            viewer.waitFor("night $night") { viewer.js("document.documentElement.classList.contains('vw-night')") == "$night" }
            Thread.sleep(500)
            viewer.back()
            viewer.awaitGone(By.text(instrumentation.targetContext.getString(Words.string.omnidoc_night)))
        }

        // On its side, and up again
        for (side in listOf(true, false)) {
            viewer.turn(side)
            viewer.awaitWords(search)
            assertTrue(viewer.controller.isShown.value)
        }
    }

    private fun zoom(viewer: OpenViewer, button: Int) = repeat(4) {
        val was = viewer.controller.zoomPercent.value
        viewer.tap(button)
        viewer.waitFor("another zoom than $was") { viewer.controller.zoomPercent.value != was }
        Thread.sleep(300)
    }

    companion object {
        @JvmStatic
        @Parameterized.Parameters(name = "{3}")
        fun files() = listOf(
            "01_Report.docx" to "OmniDoc",
            "letter.doc" to "Monday",
            "08_OpenDocument.odt" to "Who uses it",
            "07_Rich_Text.rtf" to "italics",
            "10_Plain_Text.txt" to "Tomato",
            "02_Workbook.xlsx" to "Market Square",
            "seeds.xls" to "Tomato",
            "06_Sales_Data.csv" to "Blue notebook",
            "03_Slides.pptx" to "file",
            "slides.ppt" to "Tomatoes",
            "09_Portable_Document.pdf" to "page"
        ).flatMap { (file, search) -> listOf(false, true).map { arrayOf<Any>(file, search, it, file + if (it) "_Compose" else "") } }
    }
}
