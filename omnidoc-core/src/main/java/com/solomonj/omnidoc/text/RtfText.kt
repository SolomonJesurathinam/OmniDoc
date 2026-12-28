package com.solomonj.omnidoc.text

import java.io.InputStream
import java.nio.charset.Charset

/** The text of a .rtf. */
internal class RtfText(private val from: InputStream, private val out: TextOut) {

    private class State {
        var skip = false
        /** What a skipped group is read for: a font's letters, or a property's name or value */
        var part = ""
        var hidden = false
        var deleted = false
        var letters = 1
        var font = -1
        var closes = 0
        var starred = false
        var isMath = false

        fun copy() = State().also {
            it.skip = skip
            it.part = part
            it.hidden = hidden
            it.deleted = deleted
            it.letters = letters
            it.font = font
        }
    }

    private val buffer = ByteArray(16384)
    private var pos = 0
    private var end = 0
    private var state = State()
    private val outer = ArrayList<State>()
    private val pages = HashMap<Int, Int>()
    private val symbols = HashSet<Int>()
    private var page = 1252
    private var bytes = ByteArray(1024)
    private var count = 0
    private var owed = 0
    private val property = StringBuilder()
    private val charsets = HashMap<Int, Charset>()
    private val word = StringBuilder()

    fun read() {
        while (true) {
            val c = next()
            if (c < 0) break
            when (c) {
                '{'.code -> {
                    flush()
                    owed = 0
                    outer.add(state)
                    state = state.copy()
                    if (outer.size > 5000) return
                }
                '}'.code -> {
                    flush()
                    owed = 0
                    close()
                    if (outer.isEmpty()) return
                }
                '\\'.code -> control()
                '\r'.code, '\n'.code, 0 -> Unit
                else -> letter(c)
            }
        }
        flush()
    }

    private fun close() {
        // The parts of an equation, which would otherwise read as one word
        if (state.isMath) put(' ')
        if (state.closes > 0) {
            out.line()
            out.close(once = state.closes == 2)
        }
        if (outer.isNotEmpty()) state = outer.removeAt(outer.size - 1)
    }

    private fun next(): Int {
        if (pos >= end) {
            end = from.read(buffer, 0, buffer.size)
            pos = 0
            if (end <= 0) {
                end = 0
                return -1
            }
        }
        return buffer[pos++].toInt() and 255
    }

    private fun letter(c: Int) {
        if (owed > 0) {
            owed--
            return
        }
        if (state.part == "sn") property.append(c.toChar())
        if (isUnseen()) return
        if (count == bytes.size) bytes = bytes.copyOf(count * 2)
        bytes[count++] = c.toByte()
    }

    private fun isUnseen() = state.skip || state.hidden || state.deleted

    private fun flush() {
        if (count == 0) return
        if (state.font !in symbols) {
            val number = pages[state.font] ?: page
            out.add(String(bytes, 0, count, charsets.getOrPut(number) { charsetOfPage(number) ?: Charset.forName("windows-1252") }))
        }
        count = 0
    }

    private fun put(c: Char) {
        if (isUnseen()) return
        flush()
        out.add(c)
    }

    private fun control() {
        var c = next()
        if (c < 0) return
        if (c == '\''.code) {
            val a = Character.digit(next(), 16)
            val b = Character.digit(next(), 16)
            if (a >= 0 && b >= 0) letter(a * 16 + b)
            return
        }
        if (c !in 'a'.code..'z'.code && c !in 'A'.code..'Z'.code) {
            when (c) {
                '*'.code -> state.starred = true
                '~'.code -> put(' ')
                '_'.code -> put('-')
                '\\'.code, '{'.code, '}'.code -> letter(c)
                '\r'.code, '\n'.code -> put('\n')
            }
            return
        }
        word.setLength(0)
        while (c in 'a'.code..'z'.code || c in 'A'.code..'Z'.code) {
            if (word.length < 40) word.append(c.toChar())
            c = next()
        }
        var number = 0L
        var has = false
        val minus = c == '-'.code
        if (minus) c = next()
        while (c in '0'.code..'9'.code) {
            has = true
            if (number < 100_000_000_000L) number = number * 10 + (c - '0'.code)
            c = next()
        }
        if (c != ' '.code && c >= 0) pos--
        val n = if (!has) null else (if (minus) -number else number).toInt()
        val name = word.toString()
        if (name == "bin") {
            skipBytes(n ?: 0)
            return
        }
        if (name == "u") {
            // What follows it is for a reader that knows no Unicode
            if (n != null && !isUnseen()) put((n and 0xFFFF).toChar())
            owed = state.letters
            return
        }
        if (owed > 0 && !name.startsWith("uc")) {
            owed--
            return
        }
        val starred = state.starred
        state.starred = false
        act(name, n, starred)
    }

    private fun skipBytes(n: Int) {
        var left = n
        while (left > 0) {
            if (pos >= end) {
                if (next() < 0) return
                pos--
            }
            val here = minOf(left, end - pos)
            pos += here
            left -= here
        }
    }

    private fun act(name: String, n: Int?, starred: Boolean) {
        when (name) {
            "par", "line", "sect", "page", "column", "row", "nestrow", "softline" -> put('\n')
            "tab" -> put('\t')
            "cell", "nestcell" -> put('\t')
            "emdash" -> put('\u2014')
            "endash" -> put('\u2013')
            "lquote" -> put('\u2018')
            "rquote" -> put('\u2019')
            "ldblquote" -> put('\u201C')
            "rdblquote" -> put('\u201D')
            "bullet" -> put('\u2022')
            "emspace", "enspace", "qmspace" -> put(' ')
            "ansicpg" -> n?.let { if (it > 0) page = it }
            "mac" -> page = 10000
            "pc" -> page = 437
            "pca" -> page = 850
            "uc" -> state.letters = (n ?: 1).coerceIn(0, 20)
            "f" -> {
                flush()
                state.font = n ?: 0
            }
            "fcharset" -> if (state.part == "fonttbl") {
                if (n == 2) symbols.add(state.font) else PAGES[n ?: 0]?.let { pages[state.font] = it }
            }
            "cpg" -> if (state.part == "fonttbl" && n != null && n > 0) pages[state.font] = n
            "plain" -> {
                flush()
                state.hidden = false
                state.deleted = false
            }
            "v" -> {
                flush()
                state.hidden = n != 0
            }
            "deleted" -> {
                flush()
                state.deleted = n != 0
            }
            "fonttbl" -> away("fonttbl")
            "sp" -> {
                property.setLength(0)
                away("")
            }
            "sn" -> away("sn")
            "sv" -> if (property.toString().trim() == "gtextUNICODE") {
                state.skip = false
                state.part = ""
                apart(1)
            } else away("")
            // The same words twice over: for an old reader, and in Unicode
            "upr" -> away("")
            "ud" -> {
                state.skip = false
                state.part = ""
            }
            "me", "mnum", "mden", "msub", "msup", "mfName", "mlim", "mdeg" -> state.isMath = true
            "footnote", "annotation", "shptxt", "dptxbxtext" -> apart(1)
            "header", "headerl", "headerr", "headerf", "footer", "footerl", "footerr", "footerf" -> apart(2)
            in AWAY -> away("")
            else -> if (starred && name !in KEPT || name.length > 3 && name[0] == 'm' && name.endsWith("Pr")) away("")
        }
    }

    private fun away(part: String) {
        flush()
        state.skip = true
        state.part = part
    }

    private fun apart(how: Int) {
        if (state.skip || state.closes > 0) return
        flush()
        out.open()
        state.closes = how
    }

    private companion object {
        val AWAY = hashSetOf(
            "colortbl", "stylesheet", "info", "pict", "nonshppict", "shprslt", "listtext", "pntext", "fldinst", "xe", "tc", "tcn",
            "txe", "rxe", "filetbl", "private", "nonesttables", "objdata", "objclass", "objname", "objalias", "objsect", "mmathPict",
            "listtable", "listoverridetable", "rsidtbl", "atnid", "atnauthor", "bkmkstart", "bkmkend", "ftnsep", "ftnsepc", "ftncn",
            "aftnsep", "aftnsepc", "aftncn", "formfield", "datafield", "pn", "phtext", "rubytext"
        )

        /** Groups an old reader may pass over that hold text all the same */
        val KEPT = hashSetOf("shpinst", "shpgrp", "do", "moMath", "moMathPara", "moMathParaPr", "fldrslt", "shpprop")

        /** The code page of each set of letters a font can say it has */
        val PAGES = mapOf(
            0 to 1252, 77 to 10000, 128 to 932, 129 to 949, 130 to 1361, 134 to 936, 136 to 950, 161 to 1253, 162 to 1254,
            163 to 1258, 177 to 1255, 178 to 1256, 186 to 1257, 204 to 1251, 222 to 874, 238 to 1250, 255 to 437
        )
    }
}
