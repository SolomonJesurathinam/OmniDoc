package com.solomonj.omnidoc.text

import com.solomonj.omnidoc.OmniDocTextStatus
import java.io.BufferedInputStream
import java.io.File
import java.io.InputStreamReader
import java.io.Reader
import java.nio.ByteBuffer
import java.nio.CharBuffer
import java.nio.charset.Charset
import java.nio.charset.CodingErrorAction
import java.util.Locale

/** Tells what a file is from what is in it, and has the reader for that kind read it. */
internal object OfficeText {

    fun read(file: File, extension: String, out: TextOut): OmniDocTextStatus = try {
        kindOf(file, extension, out)
    } catch (_: TextFull) {
        OmniDocTextStatus.OK
    } catch (_: Exception) {
        OmniDocTextStatus.DAMAGED
    } catch (_: StackOverflowError) {
        OmniDocTextStatus.DAMAGED
    } catch (_: OutOfMemoryError) {
        OmniDocTextStatus.DAMAGED
    }

    private fun kindOf(file: File, extension: String, out: TextOut): OmniDocTextStatus {
        val head = ByteArray(1024)
        val n = file.inputStream().use { from ->
            var n = 0
            while (n < head.size) {
                val got = from.read(head, n, head.size - n)
                if (got < 0) break
                n += got
            }
            n
        }
        if (n == 0) return OmniDocTextStatus.OK
        if (n > 4 && head[0] == 0x50.toByte() && head[1] == 0x4B.toByte()) return Parts(file).use { readParts(it, out) }
        if (n > 511 && head.i32(0) == 0xE011CFD0.toInt() && head.i32(4) == 0xE11AB1A1.toInt()) return OleFile(file).use { readOld(it, out) }
        if (String(head, 0, n, Charsets.ISO_8859_1).contains("%PDF-")) return PdfFile(file).use { if (PdfText(it, out).read()) OmniDocTextStatus.OK else OmniDocTextStatus.PASSWORD_PROTECTED }
        val start = String(head, 0, n, Charsets.ISO_8859_1).trimStart('\u00EF', '\u00BB', '\u00BF', ' ', '\r', '\n', '\t', '\u0000')
        if (start.startsWith("{\\rtf", true)) {
            file.inputStream().use { from ->
                // Past whatever comes before it
                from.skip(String(head, 0, n, Charsets.ISO_8859_1).indexOf('{').toLong())
                RtfText(from, out).read()
            }
            return OmniDocTextStatus.OK
        }
        val plain = String(head, 0, n, Charsets.ISO_8859_1).replace("\u0000", "")
        if (plain.trimStart('\u00EF', '\u00BB', '\u00BF', '\u00FF', '\u00FE', ' ', '\r', '\n', '\t').startsWith("<")) {
            when {
                plain.contains("urn:oasis:names:tc:opendocument") -> file.inputStream().use { OdfText.read(XmlScan(it), out, null) }
                plain.contains("schemas.microsoft.com/office/word/2003/wordml") -> file.inputStream().use { readOffice(XmlScan(it), out) }
                else -> readPage(file, out)
            }
            return OmniDocTextStatus.OK
        }
        // What is left has no mark of its own, so the name has to say it
        if (extension !in setOf("csv", "tsv", "xls", "xlt", "txt") || n > 8 && (0 until n).count { head[it].toInt() == 0 } > 2 && !isWide(head)) return OmniDocTextStatus.UNSUPPORTED
        textReader(file).use { from ->
            val block = CharArray(8192)
            while (true) {
                val got = from.read(block)
                if (got < 0) break
                for (i in 0 until got) out.add(block[i])
            }
        }
        return OmniDocTextStatus.OK
    }

    private fun readParts(parts: Parts, out: TextOut): OmniDocTextStatus {
        if (!parts.has("[Content_Types].xml")) {
            if (!parts.has("content.xml")) return OmniDocTextStatus.UNSUPPORTED
            if (OdfText.isLocked(parts)) return OmniDocTextStatus.PASSWORD_PROTECTED
            OdfText.read(parts, out)
            return OmniDocTextStatus.OK
        }
        val main = parts.links("").values.firstOrNull { it.type == "officeDocument" }?.path
            ?: listOf("word/document.xml", "xl/workbook.xml", "xl/workbook.bin", "ppt/presentation.xml").firstOrNull { parts.has(it) }
            ?: return OmniDocTextStatus.UNSUPPORTED
        val path = main.lowercase(Locale.ROOT)
        val type = parts.scan("[Content_Types].xml")?.use { x ->
            var type = ""
            while (type.isEmpty()) {
                val what = x.next()
                if (what == XmlScan.EOF) break
                if (what == XmlScan.START && x.name == "Override" && x.attr("PartName")?.trimStart('/')?.lowercase(Locale.ROOT) == path) type = x.attr("ContentType") ?: ""
            }
            type
        } ?: ""
        when {
            path.endsWith(".bin") -> XlsbText.read(parts, main, out)
            type.contains("wordprocessing") || type.contains("ms-word") || path.startsWith("word/") -> OoxmlText.readWord(parts, main, out)
            type.contains("spreadsheet") || type.contains("ms-excel") || path.startsWith("xl/") -> XlsxText.read(parts, main, out)
            type.contains("presentation") || type.contains("ms-powerpoint") || path.startsWith("ppt/") -> OoxmlText.readSlides(parts, main, out)
            else -> return OmniDocTextStatus.UNSUPPORTED
        }
        return OmniDocTextStatus.OK
    }

    private fun readOld(ole: OleFile, out: TextOut): OmniDocTextStatus {
        val open = when {
            ole.has("EncryptedPackage") -> false
            ole.has("WordDocument") -> DocText.read(ole, out)
            ole.has("Workbook") -> XlsText.read(ole.stream("Workbook")!!, out)
            ole.has("Book") -> XlsText.read(ole.stream("Book")!!, out)
            ole.has("PowerPoint Document") -> PptText(ole.stream("PowerPoint Document")!!, out).read(ole.stream("Current User"))
            else -> return OmniDocTextStatus.UNSUPPORTED
        }
        return if (open) OmniDocTextStatus.OK else OmniDocTextStatus.PASSWORD_PROTECTED
    }

    /** A web page, or a table saved as one, under the name of an Office file. */
    private fun readPage(file: File, out: TextOut) {
        val x = XmlScan(textReader(file))
        x.use {
            var spaced = true
            while (true) {
                when (x.next()) {
                    XmlScan.EOF -> return
                    XmlScan.TEXT -> for (c in x.text) {
                        val space = c == ' ' || c == '\n' || c == '\t' || c == '\r'
                        if (!space || !spaced) out.add(if (space) ' ' else c)
                        spaced = space
                    }
                    else -> when (x.name.lowercase(Locale.ROOT)) {
                        "style", "script", "head", "title" -> if (x.depth > 0) {
                            val name = x.name
                            while (true) {
                                val what = x.next()
                                if (what == XmlScan.EOF) return
                                if (what == XmlScan.END && x.name.equals(name, true)) break
                            }
                        }
                        "td", "th", "cell" -> {
                            if (!out.isLineStart && !spaced) out.add('\t')
                            spaced = true
                        }
                        "p", "div", "br", "tr", "row", "li", "table", "h1", "h2", "h3", "h4", "h5", "h6" -> {
                            out.line()
                            spaced = true
                        }
                    }
                }
            }
        }
    }

    private fun isWide(head: ByteArray) =
        head[0] == 0xFF.toByte() && head[1] == 0xFE.toByte() || head[0] == 0xFE.toByte() && head[1] == 0xFF.toByte()

    /** A text file's letters: Unicode where it is, and else Windows' own for the West. */
    private fun textReader(file: File): Reader {
        val from = BufferedInputStream(file.inputStream(), 65536)
        from.mark(65536)
        val head = ByteArray(65536)
        var n = 0
        while (n < head.size) {
            val got = from.read(head, n, head.size - n)
            if (got < 0) break
            n += got
        }
        from.reset()
        val charset: Charset = when {
            n > 1 && head[0] == 0xFF.toByte() && head[1] == 0xFE.toByte() -> Charsets.UTF_16LE
            n > 1 && head[0] == 0xFE.toByte() && head[1] == 0xFF.toByte() -> Charsets.UTF_16BE
            isUtf8(head, n) -> Charsets.UTF_8
            else -> Charset.forName("windows-1252")
        }
        return InputStreamReader(from, charset)
    }

    /** Whether the bytes are UTF-8, the last letter perhaps cut short. */
    private fun isUtf8(head: ByteArray, n: Int): Boolean {
        val decoder = Charsets.UTF_8.newDecoder().onMalformedInput(CodingErrorAction.REPORT).onUnmappableCharacter(CodingErrorAction.REPORT)
        return !decoder.decode(ByteBuffer.wrap(head, 0, n), CharBuffer.allocate(n + 1), false).isError
    }
}
