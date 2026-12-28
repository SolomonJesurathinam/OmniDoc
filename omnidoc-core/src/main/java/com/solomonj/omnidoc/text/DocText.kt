package com.solomonj.omnidoc.text

import java.nio.charset.Charset

/** The text of a .doc: Word 97 to 2003, and Word 6 and 95. */
internal object DocText {

    /** False where the file has a password. */
    fun read(ole: OleFile, out: TextOut): Boolean {
        val main = ole.stream("WordDocument") ?: return true
        if (main.size < 0x200) return true
        val flags = main.u16(10)
        if (flags and 0x0100 != 0) return false
        val old = main.u16(2) < 0xC1
        val table = if (old) main else ole.stream(if (flags and 0x0200 != 0) "1Table" else "0Table") ?: ByteArray(0)
        // The document, its footnotes, headers, comments, endnotes and text boxes follow one another
        val counts = if (old) 0x34 else 0x4C
        val lengths = IntArray(8) { main.i32(counts + it * 4).coerceAtLeast(0) }
        val pieces = pieces(main, table, old, flags)
        val whole = lengths.sum()
        if (pieces.isEmpty()) pieces.add(Piece(0, whole, main.i32(0x18), false))
        val cut = if (old) emptyList() else unseen(main, table)
        val charset = if (old) charsetOf(main.u16(6)) else WINDOWS

        var start = 0
        for ((story, length) in lengths.withIndex()) {
            val headers = story == 2
            if (headers) out.open()
            readStory(main, pieces, start, start + length, charset, cut, out, headers)
            if (headers) out.close(once = true)
            out.line()
            start += length
        }
        if (!old) {
            val at = main.i32(0x22A)
            val end = at + main.i32(0x22E).toLong()
            if (at > 0 && end <= table.size) readDrawings(table, at, end.toInt(), out)
        }
        return true
    }

    private class Piece(val from: Int, val to: Int, val at: Int, val wide: Boolean)

    /** Where each stretch of the text lies: one a file saved whole has, and more where it was saved in haste. */
    private fun pieces(main: ByteArray, table: ByteArray, old: Boolean, flags: Int): MutableList<Piece> {
        val all = ArrayList<Piece>()
        if (old && flags and 4 == 0) return all
        val place = if (old) 0x160 else 0x1A2
        var at = main.i32(place)
        val end = at + main.i32(place + 4).toLong()
        if (at < 0 || end > table.size) return all
        while (at + 5 <= end) {
            if (table[at].toInt() == 1) {
                at += 3 + table.u16(at + 1)
                continue
            }
            if (table[at].toInt() != 2) break
            val n = (table.i32(at + 1) - 4) / 12
            at += 5
            if (n <= 0 || at + n * 12L + 4 > table.size) break
            for (i in 0 until n) {
                val fc = table.i32(at + (n + 1) * 4 + i * 8 + 2)
                val packed = fc and 0x40000000 != 0
                val place8 = if (packed) (fc and 0x3FFFFFFF) / 2 else fc and 0x3FFFFFFF
                all.add(Piece(table.i32(at + i * 4), table.i32(at + i * 4 + 4), place8, !packed && !old))
            }
            break
        }
        return all
    }

    private fun readStory(
        main: ByteArray, pieces: List<Piece>, from: Int, to: Int, charset: Charset, cut: List<IntArray>, out: TextOut, headers: Boolean
    ) {
        // For each field open, whether its code, which is not shown, is still being read
        val fields = ArrayList<Boolean>()
        var inCode = 0
        var last = ' '
        var next = 0
        for (piece in pieces) {
            val start = maxOf(piece.from, from)
            val stop = minOf(piece.to, to)
            if (start >= stop) continue
            val each = if (piece.wide) 2 else 1
            val at = piece.at + (start - piece.from).toLong() * each
            val end = minOf(at + (stop - start).toLong() * each, main.size.toLong())
            if (at < 0 || at >= end) continue
            val text = String(main, at.toInt(), (end - at).toInt(), if (piece.wide) Charsets.UTF_16LE else charset)
            next = 0
            for (i in text.indices) {
                val c = text[i]
                if (cut.isNotEmpty() && text.length.toLong() * each == end - at) {
                    val place = at + i.toLong() * each
                    if (next >= cut.size || i == 0) next = cut.binarySearch { if (it[1] <= place) -1 else 1 }.let { -it - 1 }
                    while (next < cut.size && cut[next][1] <= place) next++
                    // A paragraph's own end is kept, or the next would run on from this one
                    if (next < cut.size && cut[next][0] <= place && c != '\r' && c != '\u0007' && c !in '\u0013'..'\u0015') continue
                }
                when (c) {
                    '\u0013' -> {
                        fields.add(true)
                        inCode++
                    }
                    '\u0014' -> if (fields.isNotEmpty() && fields[fields.size - 1]) {
                        fields[fields.size - 1] = false
                        inCode--
                    }
                    '\u0015' -> if (fields.isNotEmpty() && fields.removeAt(fields.size - 1)) inCode--
                    else -> if (inCode == 0) when (c) {
                        // A cell's end, and a second one the row's
                        '\u0007' -> if (last == '\u0007') out.line() else out.add('\t')
                        '\r' -> {
                            out.line()
                            if (headers) {
                                // Each header is told apart, so that a section's copy of one is left out
                                out.close(once = true)
                                out.line()
                                out.open()
                            }
                        }
                        '\u001E' -> out.add('-')
                        '\u000E' -> out.line()
                        else -> out.add(c)
                    }
                }
                last = c
            }
        }
    }

    /** The stretches of the file whose text is hidden or was deleted while changes were tracked, in order. */
    private fun unseen(main: ByteArray, table: ByteArray): List<IntArray> {
        val at = main.i32(0xFA)
        val size = main.i32(0xFE)
        val all = ArrayList<IntArray>()
        if (at < 0 || size < 12 || at + size.toLong() > table.size) return all
        val n = (size - 4) / 8
        for (i in 0 until n) {
            val page = (table.i32(at + (n + 1) * 4 + i * 4) and 0x3FFFFF) * 512L
            if (page + 512 > main.size) continue
            val from = page.toInt()
            val runs = main.u8(from + 511)
            for (r in 0 until runs) {
                val where = main.u8(from + (runs + 1) * 4 + r) * 2
                if (where == 0) continue
                val length = main.u8(from + where)
                if (where + 1 + length > 511 || !isUnseen(main, from + where + 1, from + where + 1 + length)) continue
                val start = main.i32(from + r * 4)
                val stop = main.i32(from + r * 4 + 4)
                val before = all.lastOrNull()
                if (before != null && before[1] == start) before[1] = stop else if (stop > start) all.add(intArrayOf(start, stop))
            }
        }
        all.sortBy { it[0] }
        return all
    }

    private fun isUnseen(main: ByteArray, from: Int, to: Int): Boolean {
        var at = from
        while (at + 3 <= to) {
            val code = main.u16(at)
            if ((code == 0x0800 || code == 0x083C) && main[at + 2].toInt() and 1 == 1) return true
            at += 2 + when (code shr 13) {
                0, 1 -> 1
                2, 4, 5 -> 2
                3 -> 4
                6 -> 1 + main.u8(at + 2)
                else -> 3
            }
        }
        return false
    }

    private fun readDrawings(table: ByteArray, from: Int, end: Int, out: TextOut) {
        var at = from
        while (at + 8 <= end) {
            val size = table.i32(at + 4)
            if (size < 0 || at + 8 + size.toLong() > end) return
            readArt(table, at, at + 8 + size, out)
            // A byte says whether the drawings that follow are the document's or its headers'
            at += 8 + size + 1
        }
    }

    private val WINDOWS = Charset.forName("windows-1252")

    private fun charsetOf(language: Int): Charset {
        val name = when (language and 0x3FF) {
            0x19, 0x22, 0x23, 0x02, 0x2F -> "windows-1251"
            0x08 -> "windows-1253"
            0x1F -> "windows-1254"
            0x0D -> "windows-1255"
            0x01 -> "windows-1256"
            0x05, 0x0E, 0x15, 0x18, 0x1A, 0x1B, 0x24 -> "windows-1250"
            0x25, 0x26, 0x27 -> "windows-1257"
            0x2A -> "windows-1258"
            else -> return WINDOWS
        }
        return XmlScan.charsetOf(name) ?: WINDOWS
    }
}
