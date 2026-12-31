package com.solomonj.omnidoc.sample

import android.speech.tts.TextToSpeech
import androidx.core.view.ViewCompat
import androidx.core.view.WindowInsetsCompat
import androidx.test.uiautomator.By
import androidx.test.uiautomator.Direction
import androidx.test.uiautomator.Until
import com.solomonj.omnidoc.OmniDocFeature
import com.solomonj.omnidoc.OmniDocPreviews
import com.solomonj.omnidoc.OmniDocSource
import kotlinx.coroutines.runBlocking
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Assert.assertNotNull
import org.junit.Assert.assertNull
import org.junit.Assert.assertTrue
import org.junit.Assume.assumeTrue
import org.junit.Before
import org.junit.Test
import org.junit.runner.RunWith
import org.junit.runners.Parameterized
import java.io.File
import java.util.concurrent.CountDownLatch
import java.util.concurrent.TimeUnit
import com.solomonj.omnidoc.R as Words

/** All the viewer offers a reader, by real taps, in both viewers, which are to do the same. */
@Regression
@RunWith(Parameterized::class)
class ReaderTest(private val compose: Boolean, @Suppress("unused") name: String) {

    private val app get() = instrumentation.targetContext

    @Before
    fun clear() = TestFiles.clear()

    private fun open(file: File, features: Set<OmniDocFeature> = OmniDocFeature.standard(), read: OpenViewer.() -> Unit) =
        OpenViewer(file, compose, features).use { it.awaitShown(); it.read() }

    private fun slides() = TestFiles.copy("03_Slides.pptx")
    private fun pdf() = TestFiles.write("forty.pdf", TestFiles.pdf(40))
    private fun word() = TestFiles.write("chapters.docx", TestFiles.chapters(12))

    private fun OpenViewer.keyboard() = onPage { ViewCompat.getRootWindowInsets(it)?.isVisible(WindowInsetsCompat.Type.ime()) == true }

    private fun OpenViewer.goTo(page: Int) {
        waitFor("the page counter") { controller.pagePosition.value != null }
        tapWords("${controller.pagePosition.value!!.first} / ${controller.pagePosition.value!!.second}")
        find(By.clazz("android.widget.EditText")).text = "$page"
        tapWords(Words.string.omnidoc_go)
        awaitPage(page)
        // And stays there as the keyboard goes
        waitFor("the keyboard to go") { !keyboard() }
        awaitStill()
        assertEquals(page, controller.pagePosition.value?.first)
    }

    /* ---- Finding a place ---- */

    @Test
    fun goesToAPage() = open(pdf()) {
        awaitPage(1)
        goTo(25)
        awaitWords("page 25 of the long one")
        goTo(40)
    }

    @Test
    fun goesToAHeading() = open(word()) {
        tap(Words.string.omnidoc_contents)
        tapWords("Chapter 7")
        awaitPage(7)
    }

    @Test
    fun goesToASheet() = open(TestFiles.copy("02_Workbook.xlsx")) {
        tap(Words.string.omnidoc_contents)
        tapWords("Expenses")
        awaitPage(2)
        awaitWords("Flour")
    }

    @Test
    fun staysAtItsPageWhenThePhoneIsTurned() {
        for (file in listOf(pdf(), word())) open(file) {
            goTo(7)
            for (side in listOf(true, false)) {
                turn(side)
                awaitStill()
                awaitPage(7)
            }
        }
    }

    @Test
    fun reopensWhereItWasLeft() {
        val file = pdf()
        open(file) { goTo(20) }
        open(file) { awaitPage(20) }
    }

    @Test
    fun searchListsWhatItFound() = open(pdf()) {
        tap(Words.string.omnidoc_search)
        find(By.clazz("android.widget.EditText")).text = "lantern"
        waitFor("40 found") { controller.searchState.value.totalMatches == 40 }
        tap(Words.string.omnidoc_next)
        waitFor("the second") { controller.searchState.value.currentMatch == 2 }
        tap(Words.string.omnidoc_previous)
        waitFor("the first") { controller.searchState.value.currentMatch == 1 }
        tap(Words.string.omnidoc_results)
        find(By.textContains("lantern on page 5 ")).click()
        awaitPage(5)
    }

    /** The keyboard once stayed over the document, and took the next Back for itself. */
    @Test
    fun closingTheSearchPutsTheKeyboardAway() = open(word()) {
        tap(Words.string.omnidoc_search)
        waitFor("the keyboard") { keyboard() }
        tap(Words.string.omnidoc_back)
        waitFor("the keyboard to go") { !keyboard() }
        menu(Words.string.omnidoc_night)
        Thread.sleep(500)
        back()
        awaitGone(By.text(app.getString(Words.string.omnidoc_night)))
    }

    /* ---- What a reader leaves in it ---- */

    @Test
    fun keepsABookmark() {
        val file = pdf()
        open(file) {
            goTo(10)
            tap(Words.string.omnidoc_bookmark_add)
            find(By.desc(app.getString(Words.string.omnidoc_bookmark_remove)))
            goTo(30)
            menu(Words.string.omnidoc_marks)
            find(By.textContains("Page 10")).click()
            awaitPage(10)
        }
        open(file) {
            awaitPage(10)
            tap(Words.string.omnidoc_bookmark_remove)
            find(By.desc(app.getString(Words.string.omnidoc_bookmark_add)))
        }
    }

    @Test
    fun keepsAHighlightAndItsNote() {
        val file = word()
        val painted = "[...CSS.highlights.keys()].filter(k => /^vw-mark-\\d/.test(k)).length"
        open(file) {
            assumeTrue("This WebView cannot draw highlights", js("!!(window.CSS && CSS.highlights)") == "true")
            val word = placeOf(rectOf("lantern"))
            device.swipe(word.x, word.y, word.x, word.y, 100)
            tapWords(Words.string.omnidoc_highlight)
            awaitPage("a highlight", "$painted === 1")
        }
        open(file) {
            awaitPage("the highlight kept", "$painted === 1")
            tapAt(rectOf("lantern"))
            find(By.desc(app.getString(Words.string.omnidoc_color_3))).click()
            awaitPage("it in blue", "CSS.highlights.has('vw-mark-2')")
            find(By.clazz("android.widget.EditText")).text = "Ask about this"
            tapWords(Words.string.omnidoc_done)
            awaitPage("a note", "CSS.highlights.has('vw-mark-note')")
        }
        open(file) {
            menu(Words.string.omnidoc_marks)
            find(By.textContains("Ask about this"))
            tap(Words.string.omnidoc_note)
            tapWords(Words.string.omnidoc_remove)
            awaitPage("no highlight", "$painted === 0")
        }
    }

    /* ---- How it is set out ---- */

    @Test
    fun setsTheTextToThePhone() = open(word()) {
        tap(Words.string.omnidoc_view)
        tapWords(Words.string.omnidoc_fit_text)
        awaitPage("the reading view", "document.documentElement.classList.contains('vw-reading')")
        back()
        val size = "parseFloat(document.querySelector('.docx-wrapper').style.getPropertyValue('--vw-read'))"
        val was = js(size).toDouble()
        tap(Words.string.omnidoc_zoom_in)
        awaitPage("larger letters", "$size > $was * 1.05")
    }

    @Test
    fun turnsPagesOneAtATime() {
        val file = word()
        open(file) {
            tap(Words.string.omnidoc_view)
            tapWords(Words.string.omnidoc_one_page)
            tapWords(Words.string.omnidoc_sideways)
            awaitPage("one page at a time", "document.documentElement.classList.contains('vw-single')")
            back()
            awaitGone(By.text(app.getString(Words.string.omnidoc_sideways)))
            val page = find(By.clazz("android.webkit.WebView")).visibleBounds
            // Each one from a page that has come to rest
            for ((way, to) in listOf(Direction.LEFT to 2, Direction.LEFT to 3, Direction.RIGHT to 2, Direction.RIGHT to 1, Direction.LEFT to 2)) {
                // As a finger does it, in 80 ms: UiObject2.swipe now and then goes on for a page more
                val from = page.width() * (if (way == Direction.LEFT) 8 else 2) / 10
                device.swipe(from, page.centerY(), page.width() - from, page.centerY(), 16)
                awaitPage(to)
                awaitStill()
                assertEquals(to, controller.pagePosition.value?.first)
            }
        }
        // The next one opens as this one was left
        open(TestFiles.write("other.docx", TestFiles.chapters(3))) { awaitPage("the setting kept", "document.documentElement.classList.contains('vw-single')") }
    }

    /** One page at a time and zoomed in, a page once moved up and down alone. */
    @Test
    fun aZoomedPageMovesEveryWay() {
        for (file in listOf(word(), pdf())) open(file) {
            tap(Words.string.omnidoc_view)
            tapWords(Words.string.omnidoc_one_page)
            Thread.sleep(500)
            back()
            awaitGone(By.text(app.getString(Words.string.omnidoc_one_page)))
            repeat(4) { tap(Words.string.omnidoc_zoom_in); Thread.sleep(400) }
            waitFor("a larger page") { controller.zoomPercent.value >= 200 }
            val page = find(By.clazz("android.webkit.WebView"))
            page.setGestureMarginPercentage(0.25f)
            for (way in listOf(Direction.RIGHT, Direction.LEFT, Direction.DOWN, Direction.UP)) {
                val was = moved()
                page.scroll(way, 0.4f)
                waitFor("${file.name} to move ${way.name.lowercase()} from $was") {
                    val now = moved()
                    when (way) {
                        Direction.RIGHT -> now.first > was.first + 10
                        Direction.LEFT -> now.first < was.first - 10
                        Direction.DOWN -> now.second > was.second + 10
                        else -> now.second < was.second - 10
                    }
                }
            }
        }
    }

    @Test
    fun showsAWholePage() = open(word()) {
        tap(Words.string.omnidoc_view)
        tapWords(Words.string.omnidoc_whole_page)
        awaitPage("the whole page", "document.querySelector('section.docx').getBoundingClientRect().height <= innerHeight")
    }

    @Test
    fun goesByThumbnails() {
        for (file in listOf(slides(), TestFiles.copy("09_Portable_Document.pdf"))) open(file) {
            tap(Words.string.omnidoc_view)
            tapWords(Words.string.omnidoc_thumbnails)
            back()
            awaitPage("three small pages", "document.querySelectorAll('#vw-strip > button').length === 3")
            awaitGone(By.text(app.getString(Words.string.omnidoc_thumbnails)))
            tapAt("document.querySelector('#vw-strip > button:nth-child(3)').getBoundingClientRect()")
            awaitPage(3)
        }
    }

    @Test
    fun fitsASheetToTheScreen() = open(TestFiles.copy("06_Sales_Data.csv")) {
        val was = controller.zoomPercent.value
        tap(Words.string.omnidoc_view)
        tapWords(Words.string.omnidoc_sheet_width)
        waitFor("another zoom than $was") { controller.zoomPercent.value != was }
        tapWords(Words.string.omnidoc_normal_size)
        waitFor("the zoom as it was") { controller.zoomPercent.value == was }
    }

    @Test
    fun fillsTheScreen() = open(word()) {
        tap(Words.string.omnidoc_full_screen)
        awaitGone(By.desc(app.getString(Words.string.omnidoc_search)))
        tap(Words.string.omnidoc_full_screen_exit)
        find(By.desc(app.getString(Words.string.omnidoc_search)))
    }

    @Test
    fun aDoubleTapZoomsInAndOut() = open(word()) {
        fun twice() = onPage { it.width / 2 to it.height / 2 }.let { (x, y) ->
            device.click(x, y)
            Thread.sleep(60)
            device.click(x, y)
        }
        twice()
        waitFor("a larger page") { controller.zoomPercent.value > 180 }
        Thread.sleep(600)
        twice()
        waitFor("the page as it was") { controller.zoomPercent.value in 95..105 }
    }

    /* ---- Slides ---- */

    @Test
    fun runsASlideShow() = open(slides()) {
        tap(Words.string.omnidoc_view)
        tapWords(Words.string.omnidoc_slide_show)
        awaitPage("the show", "document.documentElement.classList.contains('vw-show') && innerWidth > innerHeight")
        awaitGone(By.desc(app.getString(Words.string.omnidoc_search)))
        device.waitForIdle()
        fun tapSide(part: Float) = device.click((device.displayWidth * part).toInt(), device.displayHeight / 3)
        tapSide(0.8f)
        awaitPage(2)
        tapSide(0.8f)
        awaitPage(3)
        tapSide(0.1f)
        awaitPage(2)
        back()
        awaitPage("the slides as they were", "!document.documentElement.classList.contains('vw-show') && innerWidth < innerHeight")
    }

    @Test
    fun showsSpeakerNotes() = open(slides()) {
        tap(Words.string.omnidoc_view)
        tapWords(Words.string.omnidoc_notes)
        find(By.text(app.getString(Words.string.omnidoc_notes_none)))
        back()
        awaitGone(By.text(app.getString(Words.string.omnidoc_notes_none)))
    }

    /* ---- Out of it ---- */

    @Test
    fun readsAloud() = open(word()) {
        val ready = CountDownLatch(1)
        var voice = false
        val tts = TextToSpeech(app) { voice = it == TextToSpeech.SUCCESS; ready.countDown() }
        ready.await(10, TimeUnit.SECONDS)
        tts.shutdown()
        assumeTrue("This phone has no voice", voice)

        val at = "(() => { const h = CSS.highlights.get('vw-read'); return h ? [...h].map(r => r.toString()).join(' ') : '' })()"
        menu(Words.string.omnidoc_read_aloud)
        awaitPage("a sentence marked", "$at !== ''")
        tap(Words.string.omnidoc_read_pause)
        val first = js(at)
        tap(Words.string.omnidoc_read_on)
        waitFor("the next sentence") { js(at) != first }
        tap(Words.string.omnidoc_read_back)
        waitFor("the first again") { js(at) == first }
        tap(Words.string.omnidoc_read_play)
        find(By.desc(app.getString(Words.string.omnidoc_read_pause)))
        tap(Words.string.omnidoc_close)
        awaitPage("nothing marked", "$at === ''")
    }

    @Test
    fun makesAPictureOfAPage() = open(slides()) {
        menu(Words.string.omnidoc_picture_slide)
        // Not saved, which would leave it on the phone
        find(By.text(app.getString(Words.string.omnidoc_picture_save)))
        back()
        awaitGone(By.text(app.getString(Words.string.omnidoc_picture_save)))
    }

    /** Opens what the phone itself shows for this, and comes back from it with nothing sent or printed. */
    private fun OpenViewer.outAndBack(line: Int) {
        menu(line)
        assertTrue("Nothing came up", device.wait(Until.hasObject(By.pkg(java.util.regex.Pattern.compile("(?!${Regex.escape(app.packageName)}$|com\\.android\\.systemui$).*")).depth(0)), 15_000) == true)
        Thread.sleep(1000)
        back()
        if (!shows(By.desc(app.getString(Words.string.omnidoc_more)))) back()
        find(By.desc(app.getString(Words.string.omnidoc_more)))
        assertTrue(controller.isShown.value)
    }

    @Test
    fun offersToPrint() {
        open(word()) { outAndBack(Words.string.omnidoc_print) }
        open(pdf()) { outAndBack(Words.string.omnidoc_print_pdf) }
    }

    @Test
    fun offersToShare() = open(word()) { outAndBack(Words.string.omnidoc_share) }

    @Test
    fun asksBeforeALink() {
        val link = TestFiles.word("<w:p><w:hyperlink r:id=\"rId2\"><w:r><w:t>A link to tap</w:t></w:r></w:hyperlink></w:p>")
        open(TestFiles.write("link.docx", link)) {
            tapAt(rectOf("A link to tap"))
            find(By.text(app.getString(Words.string.omnidoc_link_title)))
            find(By.textContains("https://example.com/"))
            tapWords(Words.string.omnidoc_cancel)
            awaitGone(By.text(app.getString(Words.string.omnidoc_link_title)))
        }
    }

    /* ---- For the app ---- */

    @Test
    fun offersOnlyWhatTheAppWants() = open(word(), setOf(OmniDocFeature.ZOOM_BUTTONS)) {
        find(By.desc(app.getString(Words.string.omnidoc_zoom_in)))
        for (gone in listOf(Words.string.omnidoc_search, Words.string.omnidoc_bookmark_add, Words.string.omnidoc_view, Words.string.omnidoc_contents, Words.string.omnidoc_full_screen))
            assertFalse(app.getString(gone), device.hasObject(By.desc(app.getString(gone))))
        assertFalse("The page counter", device.hasObject(By.text("1 / 12")))
    }

    @Test
    fun makesPreviewsForAList() {
        assumeTrue("The same for both viewers", !compose)
        OmniDocPreviews.clear(app)
        for (from in listOf("01_Report.docx", "02_Workbook.xlsx", "03_Slides.pptx", "09_Portable_Document.pdf")) {
            val picture = runBlocking { OmniDocPreviews.of(app, OmniDocSource.fromFile(TestFiles.copy(from)), 200) }
            assertNotNull("No preview of $from", picture)
            assertEquals(200, picture!!.width)
        }
        assertNull("A preview of a locked file", runBlocking { OmniDocPreviews.of(app, OmniDocSource.fromFile(TestFiles.copy("locked.docx")), 200) })
    }

    companion object {
        @JvmStatic
        @Parameterized.Parameters(name = "{1}")
        fun viewers() = listOf(arrayOf<Any>(false, "views"), arrayOf<Any>(true, "Compose"))
    }
}
