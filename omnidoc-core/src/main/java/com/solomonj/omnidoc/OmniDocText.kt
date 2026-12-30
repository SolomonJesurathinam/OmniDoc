package com.solomonj.omnidoc

import android.content.Context
import com.solomonj.omnidoc.text.OfficeText
import com.solomonj.omnidoc.text.TextOut
import java.io.File

/** How reading a file's text went. */
enum class OmniDocTextStatus {
    /** The text was read. It may still be empty, as a file of pictures alone has none. */
    OK,

    /** The file opens with a password only. */
    PASSWORD_PROTECTED,

    /** Not an Office, OpenDocument, RTF, CSV or PDF file, whatever its name says. */
    UNSUPPORTED,

    /** The file is broken. What was read before the broken part is kept. */
    DAMAGED
}

/** [isTruncated] says the text was cut at the most characters asked for. */
data class OmniDocTextResult(
    val text: String,
    val status: OmniDocTextStatus,
    val isTruncated: Boolean
)

/**
 * The plain text of any file the engine opens, and of a PDF, for search and indexing.
 *
 * It needs no WebView and no other library, reads the file only, and may be called on any background
 * thread, from several at once. The kind of file is told from what is in it, so a misnamed one is
 * read too. A paragraph or a row is a line, and the cells of a row are parted by tabs. A PDF has no
 * paragraphs, so there each line of the page is one, and a scanned one, being pictures, has no text.
 */
object OmniDocText {

    const val DEFAULT_MAX_CHARS = 1_000_000

    @JvmStatic
    fun canExtract(extensionOrFileName: String): Boolean =
        OmniDocFormat.isOfficeExtension(extensionOrFileName) || OmniDocFormat.extractExtension(extensionOrFileName) == "pdf"

    /** The text of [file], or an empty string where there is none to be had. Never throws. */
    @JvmStatic
    @JvmOverloads
    fun extract(file: File, maxChars: Int = DEFAULT_MAX_CHARS): String = read(file, maxChars).text

    /** The text of [file], and how reading it went. Never throws. */
    @JvmStatic
    @JvmOverloads
    fun read(file: File, maxChars: Int = DEFAULT_MAX_CHARS): OmniDocTextResult =
        read(file, OmniDocFormat.extractExtension(file.name), maxChars)

    /** As [read], for a `content://` address too, whose file is copied to the cache while it is read. */
    @JvmStatic
    @JvmOverloads
    fun read(context: Context, source: OmniDocSource, maxChars: Int = DEFAULT_MAX_CHARS): OmniDocTextResult {
        if (source is OmniDocSource.FromFile) return read(source.file, maxChars)
        var copy: File? = null
        return try {
            copy = File.createTempFile("omnidoc", ".tmp", context.cacheDir)
            val stream = source.openStream(context) ?: return OmniDocTextResult("", OmniDocTextStatus.DAMAGED, false)
            stream.use { from -> copy.outputStream().use { from.copyTo(it) } }
            read(copy, OmniDocFormat.extractExtension(source.displayName(context)), maxChars)
        } catch (_: Exception) {
            OmniDocTextResult("", OmniDocTextStatus.DAMAGED, false)
        } finally {
            copy?.delete()
        }
    }

    private fun read(file: File, extension: String, maxChars: Int): OmniDocTextResult {
        val out = TextOut(maxChars.coerceAtLeast(0))
        val status = OfficeText.read(file, extension, out)
        return OmniDocTextResult(out.finish(), status, out.isFull)
    }
}
