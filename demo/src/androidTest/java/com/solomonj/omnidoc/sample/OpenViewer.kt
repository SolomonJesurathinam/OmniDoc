package com.solomonj.omnidoc.sample

import android.app.Activity
import android.content.Intent
import android.content.pm.ActivityInfo
import android.graphics.Bitmap
import android.graphics.Point
import android.os.SystemClock
import android.view.View
import android.view.ViewGroup
import android.webkit.WebView
import androidx.test.core.app.ActivityScenario
import androidx.test.platform.app.InstrumentationRegistry
import androidx.test.uiautomator.By
import androidx.test.uiautomator.Configurator
import androidx.test.uiautomator.BySelector
import androidx.test.uiautomator.UiDevice
import androidx.test.uiautomator.UiObject2
import com.solomonj.omnidoc.OmniDocConfig
import com.solomonj.omnidoc.OmniDocController
import com.solomonj.omnidoc.OmniDocFeature
import com.solomonj.omnidoc.OmniDocSource
import com.solomonj.omnidoc.OmniDocView
import com.solomonj.omnidoc.view.OmniDocViewerActivity
import org.junit.Assert.assertFalse
import org.junit.Assert.assertTrue
import org.junit.Assert.fail
import java.io.Closeable
import java.io.File
import java.util.concurrent.CountDownLatch
import java.util.concurrent.TimeUnit
import java.util.regex.Pattern
import com.solomonj.omnidoc.R as Words

internal val instrumentation get() = InstrumentationRegistry.getInstrumentation()

/** Where Gradle fetches files from after the tests. */
@Suppress("DEPRECATION")
internal fun testOutput(): File = InstrumentationRegistry.getArguments().getString("additionalTestOutputDir")?.let(::File) ?: instrumentation.targetContext.externalMediaDirs.first()

/** A document in one of the two viewers, seen as a person sees it (taps and words) and from inside (its controller and page). */
class OpenViewer(file: File, compose: Boolean = false, features: Set<OmniDocFeature> = OmniDocFeature.standard()) : Closeable {
    private val context = instrumentation.targetContext
    private val screen: ActivityScenario<Activity>
    val view: OmniDocView
    val device: UiDevice = UiDevice.getInstance(instrumentation)
    val controller: OmniDocController get() = view.controller

    init {
        // It would wait up to ten seconds for a page to be still, which the tests wait for themselves
        Configurator.getInstance().waitForIdleTimeout = 1000
        // The Compose screen of the demo has its features from here
        Settings(context).features = features + OmniDocFeature.KEEP_SCREEN_ON
        val config = OmniDocConfig(features + OmniDocFeature.KEEP_SCREEN_ON)
        screen = ActivityScenario.launch(
            if (compose) Intent(context, ComposeActivity::class.java).putExtra("path", file.path)
            else OmniDocViewerActivity.intent(context, ViewsActivity::class.java, OmniDocSource.fromFile(file), config)
        )
        var found: OmniDocView? = null
        waitFor("the viewer") {
            screen.onActivity { found = it.window.decorView.first(OmniDocView::class.java) }
            found != null
        }
        view = found!!
    }

    /** Waits for the document, and says how long that took. */
    fun awaitShown(seconds: Int = WAIT): Long {
        val start = SystemClock.elapsedRealtime()
        waitFor("the document", seconds) { controller.isShown.value || controller.hasError.value || controller.rendererCrashed.value }
        assertFalse("The page crashed", controller.rendererCrashed.value)
        if (controller.hasError.value) fail("Not opened: ${words()}")
        return SystemClock.elapsedRealtime() - start
    }

    /** Waits for the card that says why a file cannot be opened, and gives its words. */
    fun awaitError(): String {
        waitFor("a message") { controller.hasError.value || controller.isShown.value }
        assertTrue("A bad file was shown as if it were a good one", controller.hasError.value)
        return words()
    }

    fun awaitWords(what: String) = waitFor("the words \"$what\"") { words().contains(what) }

    fun awaitPassword(wrong: Boolean = false) = waitFor("the password card") {
        js("!!document.querySelector('.vw-ask')") == "true" && (!wrong || words().contains("did not work"))
    }

    fun typePassword(password: String) {
        val field = find(By.clazz("android.widget.EditText"))
        field.click()
        field.text = password
        find(By.text("Open")).click()
    }

    fun words(): String = js("document.body.innerText.replace(/\\s+/g, ' ')")

    /** Taps the button with this label. */
    fun tap(label: Int) = find(By.desc(context.getString(label))).click()

    /** Taps a line or a choice with these words. */
    fun tapWords(words: Int) = tapWords(context.getString(words))

    /** In the viewer's own parts, and not in the document. A dialog's buttons may be in capitals. */
    fun tapWords(words: String) {
        val what = By.text(Pattern.compile(Pattern.quote(words), Pattern.CASE_INSENSITIVE)).pkg(context.packageName)
        fun line() = device.findObjects(what).firstOrNull { found -> generateSequence(found) { it.parent }.none { it.className == "android.webkit.WebView" } }
        // Where it is once the panel it is on has come to a stop
        val at = looking(WAIT * 1000L) {
            runCatching { line()?.visibleBounds?.let { was -> SystemClock.sleep(150); was.takeIf { it == line()?.visibleBounds } } }.getOrNull()
        } ?: throw AssertionError("Not on the screen: \"$words\"")
        device.click(at.centerX(), at.centerY())
    }

    /** Opens the menu and taps one of its lines. */
    fun menu(line: Int) {
        tap(Words.string.omnidoc_more)
        tapWords(line)
    }

    fun back() = device.pressBack()

    /** Whether this comes on the screen soon. */
    fun shows(what: BySelector, millis: Long = 3000): Boolean = looking(millis) { device.findObject(ours(what)) } != null

    fun shows(words: Int): Boolean = shows(By.text(context.getString(words)))

    /** Waits till [what], which was on the screen, has gone. */
    fun awaitGone(what: BySelector) = assertTrue("Still on the screen: $what", looking(WAIT * 1000L) { if (device.hasObject(ours(what))) null else true } == true)

    fun awaitPage(page: Int) = waitFor("page $page, not ${controller.pagePosition.value}") { controller.pagePosition.value?.first == page }

    /** Waits until [script] is true in the page. */
    fun awaitPage(what: String, script: String) = waitFor(what) { js("!!($script)") == "true" }

    /** Turns the screen on its side or up again, for this activity alone. */
    fun turn(side: Boolean) {
        screen.onActivity { it.requestedOrientation = if (side) ActivityInfo.SCREEN_ORIENTATION_LANDSCAPE else ActivityInfo.SCREEN_ORIENTATION_PORTRAIT }
        waitFor("the screen to turn") { onPage { it.width > it.height } == side && js("innerWidth > innerHeight") == "$side" }
    }

    /** Where on the screen the middle of what [rect] gives, a DOMRect of the page, is. */
    fun placeOf(rect: String): Point {
        val at = js("(() => { const r = $rect, v = visualViewport; return [(r.left + r.width / 2 - v.offsetLeft) / v.width, (r.top + r.height / 2 - v.offsetTop) / v.width].join(' ') })()").split(' ').map { it.toDouble() }
        return onPage { page ->
            val corner = IntArray(2).also(page::getLocationOnScreen)
            Point(corner[0] + (at[0] * page.width).toInt(), corner[1] + (at[1] * page.width).toInt())
        }
    }

    /** Waits till nothing of the document moves any more. */
    fun awaitStill() {
        var at = moved()
        waitFor("the page to be still") { SystemClock.sleep(250); moved().let { now -> (now == at).also { at = now } } }
    }

    /** Taps the middle of [rect], once it stays where it is. */
    fun tapAt(rect: String) {
        var at = placeOf(rect)
        waitFor("the page to be still") { SystemClock.sleep(200); placeOf(rect).let { now -> (now == at).also { at = now } } }
        device.click(at.x, at.y)
    }

    /** The DOMRect of the first [words] in the page's text, for [placeOf]. */
    fun rectOf(words: String) = """(() => { const w = document.createTreeWalker(document.body, 4); let n;
        while (n = w.nextNode()) { const i = n.data.indexOf('$words'); if (i < 0 || n.parentElement.closest('script, style')) continue;
        const r = document.createRange(); r.setStart(n, i); r.setEnd(n, i + ${words.length}); const b = r.getBoundingClientRect(); if (b.width) return b; } })()"""

    /** How far the document has been moved sideways and down, in whatever of the page moves it. */
    fun moved(): Pair<Int, Int> = js(
        "(() => { let x = visualViewport.pageLeft, y = visualViewport.pageTop; for (const e of document.querySelectorAll('body *')) { x += e.scrollLeft; y += e.scrollTop } return Math.round(x) + ' ' + Math.round(y) })()"
    ).split(' ').let { it[0].toInt() to it[1].toInt() }

    private fun ours(what: BySelector) = By.copy(what).pkg(context.packageName)

    fun find(what: BySelector): UiObject2 =
        looking(WAIT * 1000L) { device.findObject(ours(what)) } ?: throw AssertionError("Not on the screen: $what, but ${inFront()}")

    /** The windows on the screen, from the front, for a test that does not find what it looks for. A picture of it is kept too. */
    private fun inFront(): String {
        instrumentation.uiAutomation.takeScreenshot()?.let { picture ->
            File(testOutput(), "failed").apply { mkdirs() }.resolve("${System.currentTimeMillis()}.png").outputStream().use { picture.compress(Bitmap.CompressFormat.PNG, 100, it) }
        }
        return instrumentation.uiAutomation.windows.joinToString { "${it.title} (${it.root?.packageName})" }
    }

    /** What [look] finds, within [millis]. The tests' own copy of the screen, which can fall behind it, is thrown away now and then. */
    private fun <T : Any> looking(millis: Long, look: () -> T?): T? {
        val until = SystemClock.elapsedRealtime() + millis
        var tries = 0
        while (true) {
            look()?.let { return it }
            if (SystemClock.elapsedRealtime() > until) return null
            SystemClock.sleep(100)
            if (++tries % 5 == 0) instrumentation.uiAutomation.run { serviceInfo = serviceInfo }
        }
    }

    /** What [script] comes to in the document's page, as text. */
    fun js(script: String): String {
        // Asked again where there is no answer, as a page that is just then left for the next gives none
        repeat(WAIT / 3) {
            val done = CountDownLatch(1)
            var answer = ""
            screen.onActivity {
                val page = view.first(WebView::class.java)
                if (page == null) done.countDown() else page.evaluateJavascript("String($script)") { answer = it; done.countDown() }
            }
            if (done.await(3, TimeUnit.SECONDS)) return if (answer.startsWith("\"")) org.json.JSONTokener(answer).nextValue() as String else answer
        }
        throw AssertionError("The page does not answer")
    }

    fun <T> onPage(read: (WebView) -> T): T {
        var out: T? = null
        screen.onActivity { out = read(view.first(WebView::class.java)!!) }
        return out!!
    }

    fun waitFor(what: String, seconds: Int = WAIT, ready: () -> Boolean) {
        val until = SystemClock.elapsedRealtime() + seconds * 1000L
        while (!ready()) {
            if (SystemClock.elapsedRealtime() > until) throw AssertionError("Waited $seconds seconds for $what")
            SystemClock.sleep(50)
        }
    }

    override fun close() = screen.close()

    private fun <T : View> View.first(type: Class<T>): T? {
        if (type.isInstance(this)) return type.cast(this)
        if (this is ViewGroup) for (i in 0 until childCount) getChildAt(i).first(type)?.let { return it }
        return null
    }

    private companion object {
        /** Long enough for a slow emulator; a test goes on as soon as it can. */
        const val WAIT = 30
    }
}
