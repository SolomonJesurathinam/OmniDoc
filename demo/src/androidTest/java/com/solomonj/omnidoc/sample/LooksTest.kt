package com.solomonj.omnidoc.sample

import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.webkit.WebView
import androidx.test.platform.app.InstrumentationRegistry
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertTrue
import org.junit.Assume.assumeTrue
import org.junit.Before
import org.junit.Test
import org.junit.runner.RunWith
import org.junit.runners.Parameterized
import java.io.File
import kotlin.math.abs

/**
 * Whether a page still looks as it did, against a picture of it from before, in `assets/looks/<width of the screen>`.
 * Phones draw letters each in their own way, so there are pictures for one phone's screen, and on another
 * the test is left out. Every run writes its own pictures too: see CONTRIBUTING.md for how one is made the new standard.
 */
@Regression
@RunWith(Parameterized::class)
class LooksTest(private val file: String, private val page: Int, private val night: Boolean, private val name: String) {

    @Before
    fun clear() = TestFiles.clear()

    @Test
    fun looksAsItDid(): Unit = OpenViewer(TestFiles.copy(file)).use { viewer ->
        viewer.awaitShown()
        if (night) {
            instrumentation.runOnMainSync { viewer.controller.setNightMode(true) }
            viewer.waitFor("night") { viewer.js("document.documentElement.classList.contains('vw-night')") == "true" }
        }
        viewer.waitFor("the letters' shapes") { viewer.js("document.fonts.status") == "loaded" }
        Thread.sleep(500)
        val large = runBlocking(Dispatchers.Main) { viewer.view.pictureOf(page) } ?: throw AssertionError("No picture could be made")
        val now = Bitmap.createScaledBitmap(large, WIDE, large.height * WIDE / large.width, true)
        val screen = viewer.onPage { it.width }
        File(folder(), "looks/$screen/$name.png").apply { parentFile!!.mkdirs() }.outputStream().use { now.compress(Bitmap.CompressFormat.PNG, 100, it) }

        val assets = instrumentation.context.assets
        assumeTrue("No pictures for a screen $screen wide", assets.list("looks/$screen").orEmpty().isNotEmpty())
        val was = assets.open("looks/$screen/$name.png").use(BitmapFactory::decodeStream)
        assertTrue("$name was ${was.width} by ${was.height} and is ${now.width} by ${now.height}", was.width == now.width && abs(was.height - now.height) <= 1)
        val part = different(was, now)
        assertTrue("$name: %.1f%% of what is on it looks different, in WebView ${WebView.getCurrentWebViewPackage()?.versionName}".format(part * 100), part < 0.04)
    }

    /**
     * How much of what is on the page, the paper itself left out, is not as it was. It goes by the mean
     * of each two by two dots, so that the edge of a letter does not count.
     */
    private fun different(a: Bitmap, b: Bitmap): Double {
        val wide = a.width / 2
        val high = minOf(a.height, b.height) / 2
        fun of(p: Bitmap): IntArray {
            val dots = IntArray(p.width * high * 2).also { p.getPixels(it, 0, p.width, 0, 0, p.width, high * 2) }
            return IntArray(wide * high * 3) { i ->
                val x = i / 3 % wide * 2
                val y = i / 3 / wide * 2
                val shift = 16 - i % 3 * 8
                (0..3).sumOf { dots[(y + it / 2) * p.width + x + it % 2] shr shift and 255 } / 4
            }
        }
        fun unlike(one: IntArray, i: Int, two: IntArray, k: Int) = (0..2).any { abs(one[i * 3 + it] - two[k * 3 + it]) > 48 }
        val one = of(a)
        val two = of(b)
        val all = 0 until wide * high
        val paper = all.groupingBy { (one[it * 3] shl 16) + (one[it * 3 + 1] shl 8) + one[it * 3 + 2] }.eachCount().maxBy { it.value }.key
        val blank = intArrayOf(paper shr 16 and 255, paper shr 8 and 255, paper and 255)
        val drawn = all.count { unlike(one, it, blank, 0) || unlike(two, it, blank, 0) }
        return all.count { unlike(one, it, two, it) } / drawn.coerceAtLeast(1).toDouble()
    }

    /** Where Gradle fetches files from after the tests. */
    @Suppress("DEPRECATION")
    private fun folder(): File = InstrumentationRegistry.getArguments().getString("additionalTestOutputDir")?.let(::File) ?: instrumentation.targetContext.externalMediaDirs.first()

    companion object {
        private const val WIDE = 360

        @JvmStatic
        @Parameterized.Parameters(name = "{3}")
        fun pages() = (listOf(
            "01_Report.docx", "letter.doc", "08_OpenDocument.odt", "07_Rich_Text.rtf", "10_Plain_Text.txt", "02_Workbook.xlsx", "seeds.xls",
            "06_Sales_Data.csv", "slides.ppt", "03_Slides.pptx", "09_Portable_Document.pdf"
        ).map { Triple(it, 1, false) } + listOf(
            Triple("03_Slides.pptx", 2, false), Triple("09_Portable_Document.pdf", 2, false), Triple("09_Portable_Document.pdf", 3, false),
            Triple("01_Report.docx", 1, true), Triple("02_Workbook.xlsx", 1, true), Triple("09_Portable_Document.pdf", 1, true)
        )).map { (file, page, night) -> arrayOf<Any>(file, page, night, "${file}_$page${if (night) "_night" else ""}") }
    }
}
