package com.solomonj.omnidoc.sample

import androidx.test.uiautomator.By
import org.junit.Assert.assertEquals
import org.junit.Assert.assertFalse
import org.junit.Before
import org.junit.Test
import org.junit.runner.RunWith
import org.junit.runners.Parameterized
import com.solomonj.omnidoc.R as Words

/** Each way a file is locked: the old and the new Office ones, and the ciphers of PDF. All but one have the password `omnitest`. */
@Regression
@RunWith(Parameterized::class)
class LockedTest(private val file: String, private val words: String, private val password: String?) {

    @Before
    fun clear() = TestFiles.clear()

    @Test
    fun opensWithItsPassword(): Unit = OpenViewer(TestFiles.copy(file)).use { viewer ->
        if (password != null) {
            viewer.awaitPassword()
            viewer.typePassword("wrong")
            viewer.awaitPassword(wrong = true)
            viewer.typePassword(password)
        }
        viewer.awaitShown()
        viewer.awaitWords(words)

        // A locked PDF is not printed
        if (file.endsWith("pdf")) {
            assertEquals(password != null, viewer.controller.isLocked.value)
            viewer.tap(Words.string.omnidoc_more)
            viewer.find(By.text(instrumentation.targetContext.getString(Words.string.omnidoc_share)))
            if (password != null) assertFalse("It offers to print", viewer.device.hasObject(By.text(instrumentation.targetContext.getString(Words.string.omnidoc_print_pdf))))
        }
    }

    companion object {
        @JvmStatic
        @Parameterized.Parameters(name = "{0}")
        fun files() = listOf(
            arrayOf("locked.docx", "OmniDoc sample report", "omnitest"),
            arrayOf("locked.doc", "OmniDoc sample report", "omnitest"),
            arrayOf("locked_sheet.xlsx", "Market Square", "omnitest"),
            arrayOf("locked.xls", "Market Square", "omnitest"),
            arrayOf("locked.xlsb", "Market Square", "omnitest"),
            arrayOf("locked.pptx", "Tomatoes go out in May", "omnitest"),
            arrayOf("locked.ppt", "Tomatoes go out in May", "omnitest"),
            arrayOf("locked.pdf", "What is in it", "omnitest"),
            arrayOf("locked_aes128.pdf", "What is in it", "omnitest"),
            arrayOf("locked_rc4.pdf", "What is in it", "omnitest"),
            arrayOf("locked_tamil.pdf", "What is in it", "தமிழ் é1"),
            // Locked against changes alone, it opens without asking
            arrayOf("locked_owner_only.pdf", "What is in it", null)
        )
    }
}
