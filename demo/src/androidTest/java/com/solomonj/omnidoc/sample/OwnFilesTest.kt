package com.solomonj.omnidoc.sample

import android.os.ParcelFileDescriptor
import androidx.test.ext.junit.runners.AndroidJUnit4
import org.junit.Assert.assertTrue
import org.junit.Assume.assumeTrue
import org.junit.Before
import org.junit.Test
import org.junit.runner.RunWith

/**
 * Files of your own, which are not in the repository: those put on the phone in `/data/local/tmp/omnidoc-own`.
 * Each has to open, or say why not. Told of by number, so that no name of theirs is in a report.
 */
@Regression
@RunWith(AndroidJUnit4::class)
class OwnFilesTest {

    @Before
    fun clear() = TestFiles.clear()

    private fun shell(command: String): ByteArray =
        ParcelFileDescriptor.AutoCloseInputStream(instrumentation.uiAutomation.executeShellCommand(command)).use { it.readBytes() }

    @Test
    fun eachOpensOrSaysWhyNot() {
        val names = String(shell("ls $FOLDER")).lines().filter { it.isNotBlank() }
        assumeTrue("No files of your own", names.isNotEmpty())
        val wrong = ArrayList<String>()
        names.forEachIndexed { i, name ->
            val file = TestFiles.write("own_${i + 1}.${name.substringAfterLast('.')}", shell("cat $FOLDER/${name.replace(" ", "\\ ")}"))
            runCatching {
                OpenViewer(file).use { viewer ->
                    viewer.waitFor("an answer", 60) {
                        viewer.controller.run { isShown.value || hasError.value || rendererCrashed.value } || viewer.js("!!document.querySelector('.vw-ask')") == "true"
                    }
                    assertTrue("the page crashed", !viewer.controller.rendererCrashed.value)
                }
            }.onFailure { wrong += "File ${i + 1}: ${it.message}" }
            file.delete()
        }
        assertTrue(wrong.joinToString("\n"), wrong.isEmpty())
    }

    private companion object {
        const val FOLDER = "/data/local/tmp/omnidoc-own"
    }
}
