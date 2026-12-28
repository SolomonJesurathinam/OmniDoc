package com.solomonj.omnidoc.text

import java.nio.charset.Charset

/** The text of a .xls: Excel 97 to 2003, and Excel 5 and 95. */
internal object XlsText {

    private class Record(val type: Int, val at: Int, val size: Int, val next: Int)

    /** False where the file has a password. */
    fun read(data: ByteArray, out: TextOut): Boolean {
        val formats = CellFormats()
        val strings = SharedStrings()
        val names = HashMap<Int, String>()
        var charset = Charset.forName("windows-1252")
        var wide = true
        var at = 0
        // How deep in the file's parts, and which kind the outermost is: the book, a sheet or a chart
        var depth = 0
        var chart = 0
        var row = -1
        var pending = false

        fun text(from: Int, end: Int, longCount: Boolean): String {
            val count = if (longCount) 2 else 1
            if (from + count > end) return ""
            val n = if (longCount) data.u16(from) else data.u8(from)
            return if (wide) Strings(data, listOf(intArrayOf(from + count, end))).read(n)
            else String(data, from + count, minOf(n, end - from - count), charset)
        }

        fun put(r: Record, said: String) {
            val n = data.u16(r.at)
            if (n != row) out.line()
            row = n
            XlsxText.cell(said, out)
        }

        while (true) {
            val r = record(data, at) ?: break
            at = r.next
            val from = r.at
            val end = r.at + r.size
            if (depth > 0 && chart in 1..depth && r.type != BOF && r.type != EOF && r.type != SERIES_TEXT) continue
            when (r.type) {
                BOF -> {
                    if (r.size < 4) continue
                    // The book says how the whole file is written, whatever its sheets say of themselves
                    if (at == r.size + 4) wide = data.u16(from) >= 0x0600
                    if (depth == 0) {
                        out.line()
                        names[at - r.size - 4]?.let { out.add(it) }
                        out.line()
                        row = -1
                    }
                    depth++
                    if (chart == 0 && data.u16(from + 2) == 0x20) chart = depth
                }
                EOF -> if (depth > 0) {
                    if (chart == depth) chart = 0
                    depth--
                }
                0x2F -> return false
                0x42 -> if (r.size >= 2 && !wide) charset = codePage(data.u16(from)) ?: charset
                0x22 -> formats.from1904 = r.size >= 2 && data.u16(from) == 1
                0x85 -> if (r.size > 7) names[data.i32(from)] = text(from + 6, end, false)
                0x41E -> if (r.size > 3) formats.codes[data.u16(from)] = text(from + 2, end, wide)
                0xE0 -> if (r.size >= 4) formats.formats.add(data.u16(from + 2))
                0xFC -> {
                    val blocks = arrayListOf(intArrayOf(from + 8, end))
                    while (true) {
                        val more = record(data, at) ?: break
                        if (more.type != CONTINUE) break
                        blocks.add(intArrayOf(more.at, more.at + more.size))
                        at = more.next
                    }
                    if (r.size >= 8) {
                        val reader = Strings(data, blocks)
                        val count = data.i32(from + 4)
                        var i = 0
                        while (i++ < count && reader.hasMore) strings.add(reader.readRich())
                    }
                }
                0xFD -> if (r.size >= 10) put(r, strings[data.i32(from + 6)])
                0x204, 0xD6 -> if (r.size >= 8) put(r, text(from + 6, end, true))
                0x203 -> if (r.size >= 14) put(r, formats.show(data.f64(from + 6), data.u16(from + 4)))
                0x27E -> if (r.size >= 10) put(r, formats.show(rk(data.i32(from + 6)), data.u16(from + 4)))
                0xBD -> for (i in 0 until (r.size - 6) / 6) put(r, formats.show(rk(data.i32(from + 6 + i * 6)), data.u16(from + 4 + i * 6)))
                0x205 -> if (r.size >= 8 && data[from + 7].toInt() == 0) put(r, if (data[from + 6].toInt() == 0) "FALSE" else "TRUE")
                0x06, 0x406 -> if (r.size >= 14) {
                    pending = false
                    if (data.u16(from + 12) != 0xFFFF) put(r, formats.show(data.f64(from + 6), data.u16(from + 4)))
                    else when (data[from + 6].toInt()) {
                        0 -> {
                            // Its text comes in a record of its own
                            pending = true
                            put(r, "")
                        }
                        1 -> put(r, if (data[from + 8].toInt() == 0) "FALSE" else "TRUE")
                    }
                }
                0x207 -> if (pending) {
                    pending = false
                    val blocks = arrayListOf(intArrayOf(from + 2, end))
                    record(data, at)?.let { if (it.type == CONTINUE) blocks.add(intArrayOf(it.at, it.at + it.size)) }
                    XlsxText.cell(if (wide && r.size >= 2) Strings(data, blocks).read(data.u16(from)) else text(from, end, true), out)
                }
                0x14, 0x15 -> if (r.size > 1) {
                    out.line()
                    out.add(headerWords(text(from, end, wide)))
                    out.line()
                }
                // A shape's or a comment's words, in the record after its own
                0x1B6 -> if (wide && r.size >= 12) {
                    var left = data.u16(from + 10)
                    out.line()
                    while (left > 0) {
                        val more = record(data, at) ?: break
                        if (more.type != CONTINUE || more.size < 1) break
                        at = more.next
                        val here = minOf(left, if (data[more.at].toInt() and 1 == 1) (more.size - 1) / 2 else more.size - 1)
                        if (here <= 0) break
                        out.add(Strings(data, listOf(intArrayOf(more.at, more.at + more.size))).read(here))
                        left -= here
                    }
                    out.line()
                }
                // An older comment has them here
                0x1C -> if (!wide && r.size > 6) {
                    out.line()
                    out.add(String(data, from + 6, minOf(data.u16(from + 4), r.size - 6), charset))
                    out.line()
                }
                0xEC -> readArt(data, from, end, out)
                SERIES_TEXT -> if (r.size > 3) {
                    out.line()
                    out.add(text(from + 2, end, false))
                    out.line()
                }
            }
        }
        out.line()
        return true
    }

    private fun record(data: ByteArray, at: Int): Record? {
        if (at + 4 > data.size) return null
        val size = data.u16(at + 2)
        if (at + 4 + size > data.size) return null
        return Record(data.u16(at), at + 4, size, at + 4 + size)
    }

    private const val BOF = 0x809
    private const val EOF = 0x0A
    private const val CONTINUE = 0x3C
    private const val SERIES_TEXT = 0x100D

    private fun codePage(n: Int): Charset? = when (n) {
        0x8000, 10000 -> XmlScan.charsetOf("macintosh") ?: XmlScan.charsetOf("x-MacRoman")
        0x8001, 1252 -> null
        else -> charsetOfPage(n)
    }

    /** Strings that may run on from one record to the next, each stretch saying how wide its letters are. */
    private class Strings(private val data: ByteArray, private val blocks: List<IntArray>) {
        private var block = 0
        private var at = blocks[0][0]

        val hasMore: Boolean get() = block < blocks.size && (at < blocks[block][1] || block + 1 < blocks.size)

        private fun byte(): Int {
            while (block < blocks.size && at >= blocks[block][1]) {
                block++
                if (block < blocks.size) at = blocks[block][0]
            }
            return if (block < blocks.size) data.u8(at++) else 0
        }

        fun readRich(): String {
            val n = byte() or (byte() shl 8)
            val flags = byte()
            val runs = if (flags and 8 != 0) byte() or (byte() shl 8) else 0
            val more = if (flags and 4 != 0) byte() or (byte() shl 8) or (byte() shl 16) or (byte() shl 24) else 0
            val said = letters(n, flags and 1 != 0)
            var skip = runs * 4L + more.coerceAtLeast(0)
            while (skip > 0 && block < blocks.size) {
                val here = minOf(skip, (blocks[block][1] - at).toLong())
                at += here.toInt()
                skip -= here
                if (skip > 0 && ++block < blocks.size) at = blocks[block][0]
            }
            return said
        }

        /** [n] letters after the byte that says how wide they are, and, in a cell of its own, what else they have. */
        fun read(n: Int): String {
            val flags = byte()
            if (flags and 8 != 0) at += 2
            if (flags and 4 != 0) at += 4
            return letters(n, flags and 1 != 0)
        }

        private fun letters(n: Int, isWide: Boolean): String {
            var wide = isWide
            val out = StringBuilder(n)
            while (out.length < n) {
                if (block >= blocks.size) break
                if (at >= blocks[block][1]) {
                    if (++block >= blocks.size) break
                    at = blocks[block][0]
                    if (at < blocks[block][1]) wide = data[at++].toInt() and 1 != 0
                    continue
                }
                if (wide && at + 1 >= blocks[block][1]) {
                    at++
                    continue
                }
                out.append((if (wide) data.u16(at) else data.u8(at)).toChar())
                at += if (wide) 2 else 1
            }
            return out.toString()
        }
    }
}

/** The letters of a Windows code page. */
internal fun charsetOfPage(page: Int): Charset? {
    val name = when (page) {
        874 -> "x-windows-874"
        932 -> "Shift_JIS"
        936 -> "GBK"
        949 -> "EUC-KR"
        950 -> "Big5"
        1361 -> "x-Johab"
        10000 -> "x-MacRoman"
        65001 -> "UTF-8"
        in 1250..1258 -> "windows-$page"
        else -> "IBM$page"
    }
    return XmlScan.charsetOf(name) ?: XmlScan.charsetOf(name.removePrefix("x-")) ?: if (page == 10000) XmlScan.charsetOf("macintosh") else null
}
