package com.solomonj.omnidoc

import android.content.Context
import java.io.BufferedInputStream
import java.io.InputStream
import java.util.Locale
import java.util.zip.ZipInputStream

/**
 * Supported document families and their corresponding sandboxed viewer entrypoints.
 * Includes magic-byte sniffing so misnamed files (e.g. an HTML bank statement saved as `.xls`,
 * an RTF saved as `.doc`, or a modern `.docx` ZIP renamed `.doc`) open without crashing.
 */
enum class OmniDocKind(
    val viewerHtml: String,
    val label: String,
    val supportsNightMode: Boolean,
    val supportsFind: Boolean = true,
    val supportsPrint: Boolean = true,
    val useWideViewport: Boolean = true
) {
    WORD_OOXML("docx.html", "Word Document", supportsNightMode = true, useWideViewport = true),
    SPREADSHEET("xlsx.html", "Spreadsheet", supportsNightMode = true, useWideViewport = false),
    PRESENTATION_OOXML("pptx.html", "Presentation", supportsNightMode = false, useWideViewport = true),
    LEGACY_OR_ODF_PROSE("prose.html", "Document", supportsNightMode = true, useWideViewport = true),
    PDF("pdf.html", "PDF Document", supportsNightMode = true, useWideViewport = true),
    UNSUPPORTED("unsupported.html", "Unsupported File", supportsNightMode = false, supportsFind = false, supportsPrint = false, useWideViewport = false);

    companion object {
        /** The kind drawn by the page at [path], which an old file is sent to once its first bytes show what it is. */
        internal fun ofPage(path: String?): OmniDocKind? = entries.firstOrNull { it.viewerHtml == path?.substringAfterLast('/') }
    }
}

data class ResolvedOmniDoc(
    val kind: OmniDocKind,
    val effectiveExtension: String
)

object OmniDocFormat {

    private val OFFICE_EXTENSIONS = setOf(
        "docx", "docm", "dotx", "dotm",
        "doc", "dot", "odt", "rtf",
        "xlsx", "xlsm", "xlsb", "xltx", "xltm", "xls", "xlt", "ods", "csv", "tsv",
        "pptx", "pptm", "ppsx", "ppsm", "potx", "potm", "ppt", "pps", "pot"
    )

    private val OTHER_EXTENSIONS = setOf("pdf", "txt")

    @JvmStatic
    fun isOfficeExtension(extensionOrFileName: String): Boolean {
        val ext = extractExtension(extensionOrFileName)
        return ext in OFFICE_EXTENSIONS
    }

    @JvmStatic
    fun isSupported(extensionOrFileName: String): Boolean = isOfficeExtension(extensionOrFileName) || extractExtension(extensionOrFileName) in OTHER_EXTENSIONS

    @JvmStatic
    fun extractExtension(fileNameOrExt: String): String {
        val trimmed = fileNameOrExt.trim()
        if (trimmed.isEmpty()) return ""
        val afterSlash = trimmed.substringAfterLast('/').substringAfterLast('\\')
        return if ('.' in afterSlash) {
            afterSlash.substringAfterLast('.').lowercase(Locale.US)
        } else {
            afterSlash.lowercase(Locale.US)
        }
    }

    /**
     * Resolves both the viewer page and effective extension using filename + optional 64-byte file header.
     * Protects against common real-world misnamed files (e.g. `.docx` renamed `.doc`, RTF renamed `.doc`,
     * HTML/CSV bank statements renamed `.xls`).
     */
    @JvmStatic
    @JvmOverloads
    fun resolve(fileNameOrExt: String, headerBytes: ByteArray? = null): ResolvedOmniDoc {
        val rawExt = extractExtension(fileNameOrExt)
        val isZip = isZipHeader(headerBytes)
        val isOle = isOleCompoundHeader(headerBytes)
        val isRtf = isRtfHeader(headerBytes)

        if (rawExt == "pdf" && !isRtf || isPdfHeader(headerBytes)) return ResolvedOmniDoc(OmniDocKind.PDF, "pdf")

        // Plain text is made pages for the Word page, by txt-read.js
        if (rawExt == "txt" && !isZip && !isOle && !isRtf) return ResolvedOmniDoc(OmniDocKind.WORD_OOXML, "txt")

        // Handle misnamed legacy extensions first using magic bytes
        if (rawExt == "doc" || rawExt == "dot") {
            if (isZip) return ResolvedOmniDoc(OmniDocKind.WORD_OOXML, "docx")
            if (isRtf) return ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "rtf")
            return ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "doc")
        }

        if (rawExt == "ppt" || rawExt == "pps" || rawExt == "pot") {
            if (isZip) return ResolvedOmniDoc(OmniDocKind.PRESENTATION_OOXML, "pptx")
            return ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "ppt")
        }

        if (rawExt in setOf("docx", "docm", "dotx", "dotm")) {
            if (isRtf) return ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "rtf")
            if (isOle) return ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "doc")
            return ResolvedOmniDoc(OmniDocKind.WORD_OOXML, "docx")
        }

        if (rawExt in setOf("pptx", "pptm", "ppsx", "ppsm", "potx", "potm")) {
            if (isOle) return ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "ppt")
            return ResolvedOmniDoc(OmniDocKind.PRESENTATION_OOXML, "pptx")
        }

        if (rawExt in setOf("xlsx", "xlsm", "xlsb", "xltx", "xltm", "xls", "xlt", "ods", "csv", "tsv")) {
            // Note: SheetJS + xlsx.js natively handles ZIP (.xlsx/.ods), OLE BIFF (.xls), CSV/TSV,
            // and even HTML/XML tables saved with an .xls extension by banking portals!
            val effective = if ((rawExt == "xls" || rawExt == "xlt") && !isOle && !isZip && looksLikeTextOrMarkup(headerBytes)) {
                // Let xlsx.js inspect text/HTML/CSV when non-binary .xls is encountered
                if (looksLikeHtmlTable(headerBytes)) "xls" else "csv"
            } else {
                rawExt
            }
            return ResolvedOmniDoc(OmniDocKind.SPREADSHEET, effective)
        }

        return when (rawExt) {
            "odt" -> ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "odt")
            "rtf" -> ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "rtf")
            else -> {
                when {
                    isRtf -> ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "rtf")
                    isOle -> ResolvedOmniDoc(OmniDocKind.LEGACY_OR_ODF_PROSE, "doc")
                    else -> ResolvedOmniDoc(OmniDocKind.UNSUPPORTED, rawExt)
                }
            }
        }
    }

    /** As the one above, and looks into a file that holds others, whose first bytes do not say which kind it is. */
    internal fun resolve(context: Context, source: OmniDocSource): ResolvedOmniDoc {
        val header = source.readHeaderBytes(context, 64)
        val name = source.displayName(context)
        val inside = when {
            isZipHeader(header) -> source.openStream(context)?.use(::insideZip)
            isOleCompoundHeader(header) -> source.openStream(context)?.use(::insideOle)
            else -> null
        }
        return resolve(if (inside == null || familyOf(inside) == familyOf(extractExtension(name))) name else inside, header)
    }

    private fun familyOf(ext: String): Int = when (ext) {
        "docx", "docm", "dotx", "dotm", "doc", "dot", "odt", "rtf" -> 1
        "pptx", "pptm", "ppsx", "ppsm", "potx", "potm", "ppt", "pps", "pot" -> 2
        else -> if (ext in OFFICE_EXTENSIONS) 3 else 0
    }

    /** What a zip is, by the names of its first files: "docx", "xlsx", "pptx", "odt", "ods", or null for none of them. */
    internal fun insideZip(from: InputStream): String? = try {
        val zip = ZipInputStream(from)
        var kind: String? = null
        var left = MOST_NAMES
        while (kind == null && left-- > 0) {
            val name = zip.nextEntry?.name ?: break
            kind = when {
                name.startsWith("word/", true) -> "docx"
                name.startsWith("xl/", true) -> "xlsx"
                name.startsWith("ppt/", true) -> "pptx"
                name == "mimetype" -> {
                    val said = ByteArray(64)
                    val n = zip.read(said).coerceAtLeast(0)
                    val type = String(said, 0, n, Charsets.US_ASCII)
                    if (type.contains("opendocument.text")) "odt" else if (type.contains("opendocument.spreadsheet")) "ods" else break
                }
                else -> null
            }
        }
        kind
    } catch (_: Exception) {
        null
    }

    /** What an Office 97-2003 file is, by the names at the start of its directory: "doc", "xls", "ppt", or null. */
    internal fun insideOle(from: InputStream): String? = try {
        val stream = BufferedInputStream(from)
        val head = ByteArray(512)
        if (!fill(stream, head)) null else {
            val sector = if (head[30].toInt() == 12) 4096 else 512
            val at = (0..3).fold(0L) { sum, i -> sum or ((head[48 + i].toLong() and 0xFF) shl (8 * i)) }
            // Past the header, which takes a sector of its own
            var skip = (at + 1) * sector - 512
            while (skip > 0) {
                val got = stream.skip(skip)
                if (got <= 0) break
                skip -= got
            }
            var kind: String? = null
            val entry = ByteArray(128)
            var left = sector / 128
            while (kind == null && skip == 0L && left-- > 0 && fill(stream, entry)) {
                kind = when (String(entry, 0, 64, Charsets.UTF_16LE).substringBefore('\u0000')) {
                    "WordDocument" -> "doc"
                    "Workbook", "Book" -> "xls"
                    "PowerPoint Document" -> "ppt"
                    else -> null
                }
            }
            kind
        }
    } catch (_: Exception) {
        null
    }

    private fun fill(from: InputStream, into: ByteArray): Boolean {
        var n = 0
        while (n < into.size) {
            val got = from.read(into, n, into.size - n)
            if (got < 0) return false
            n += got
        }
        return true
    }

    /** A document's own files come soon after the first ones of any such zip. */
    private const val MOST_NAMES = 24

    private fun isZipHeader(b: ByteArray?): Boolean =
        b != null && b.size >= 4 &&
            b[0] == 0x50.toByte() && b[1] == 0x4B.toByte() &&
            (b[2] == 0x03.toByte() || b[2] == 0x05.toByte() || b[2] == 0x07.toByte())

    private fun isOleCompoundHeader(b: ByteArray?): Boolean =
        b != null && b.size >= 8 &&
            b[0] == 0xD0.toByte() && b[1] == 0xCF.toByte() &&
            b[2] == 0x11.toByte() && b[3] == 0xE0.toByte() &&
            b[4] == 0xA1.toByte() && b[5] == 0xB1.toByte() &&
            b[6] == 0x1A.toByte() && b[7] == 0xE1.toByte()

    private fun isPdfHeader(b: ByteArray?): Boolean =
        b != null && String(b, 0, minOf(b.size, 16), Charsets.ISO_8859_1).trimStart('\uFEFF', '\u00EF', '\u00BB', '\u00BF', ' ', '\r', '\n', '\t').startsWith("%PDF-")

    private fun isRtfHeader(b: ByteArray?): Boolean {
        if (b == null || b.size < 5) return false
        val ascii = String(b, 0, minOf(b.size, 16), Charsets.US_ASCII).trimStart()
        return ascii.startsWith("{\\rtf", ignoreCase = true)
    }

    private fun looksLikeTextOrMarkup(b: ByteArray?): Boolean {
        if (b == null || b.isEmpty()) return false
        for (i in 0 until minOf(b.size, 64)) {
            if (b[i] == 0.toByte()) return false
        }
        return true
    }

    private fun looksLikeHtmlTable(b: ByteArray?): Boolean {
        if (b == null || b.isEmpty()) return false
        val head = String(b, 0, minOf(b.size, 64), Charsets.UTF_8).trimStart()
        return head.startsWith("<", ignoreCase = true)
    }
}
