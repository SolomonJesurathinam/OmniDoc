package com.solomonj.omnidoc.sample

import android.app.Activity
import android.content.Intent
import android.os.SystemClock
import android.view.View
import android.view.ViewGroup
import android.webkit.WebView
import androidx.test.core.app.ActivityScenario
import androidx.test.platform.app.InstrumentationRegistry
import androidx.test.uiautomator.By
import androidx.test.uiautomator.UiDevice
import androidx.test.uiautomator.UiObject2
import androidx.test.uiautomator.Until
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

private val instrumentation get() = InstrumentationRegistry.getInstrumentation()

/** Files the tests open, in a folder that is cleared before each of them. */
object TestFiles {
    private val folder get() = File(instrumentation.targetContext.cacheDir, "tests")

    fun clear() {
        folder.deleteRecursively()
        folder.mkdirs()
    }

    fun write(name: String, bytes: ByteArray) = File(folder, name).apply { writeBytes(bytes) }

    /** What is in a sample of the demo, or in one of the tests' own files. */
    fun bytes(from: String): ByteArray {
        val sample = from.first().isDigit()
        val assets = if (sample) instrumentation.targetContext.assets else instrumentation.context.assets
        return assets.open(if (sample) "samples/$from" else from).use { it.readBytes() }
    }

    fun copy(from: String, name: String = from) = write(name, bytes(from))
}

/** A document in one of the two viewers, seen as a person sees it (taps and words) and from inside (its controller and page). */
class OpenViewer(file: File, compose: Boolean = false) : Closeable {
    private val context = instrumentation.targetContext
    private val screen: ActivityScenario<Activity>
    private val view: OmniDocView
    val device: UiDevice = UiDevice.getInstance(instrumentation)
    val controller: OmniDocController get() = view.controller

    init {
        val config = OmniDocConfig(OmniDocFeature.standard() + OmniDocFeature.KEEP_SCREEN_ON)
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

    fun tap(label: Int) = find(By.desc(context.getString(label))).click()

    fun find(what: androidx.test.uiautomator.BySelector): UiObject2 =
        device.wait(Until.findObject(what.pkg(context.packageName)), WAIT * 1000L) ?: throw AssertionError("Not on the screen: $what")

    /** What [script] comes to in the document's page, as text. */
    fun js(script: String): String {
        val done = CountDownLatch(1)
        var answer = ""
        screen.onActivity {
            val page = view.first(WebView::class.java)
            if (page == null) done.countDown() else page.evaluateJavascript("String($script)") { answer = it; done.countDown() }
        }
        assertTrue("The page does not answer", done.await(WAIT.toLong(), TimeUnit.SECONDS))
        return if (answer.startsWith("\"")) org.json.JSONTokener(answer).nextValue() as String else answer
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
