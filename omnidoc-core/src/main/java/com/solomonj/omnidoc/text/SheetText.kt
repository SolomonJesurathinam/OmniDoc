package com.solomonj.omnidoc.text

import java.io.BufferedInputStream
import java.io.InputStream
import java.math.BigDecimal
import java.math.MathContext
import java.text.DateFormat
import java.text.SimpleDateFormat
import java.time.LocalDate
import java.time.format.TextStyle
import java.util.Locale
import kotlin.math.abs
import kotlin.math.roundToLong

/** The strings that cells share, kept in one block, as a large book has a million of them. */
internal class SharedStrings {
    private var bytes = ByteArray(8192)
    private var ends = IntArray(256)
    private var size = 0

    fun add(text: String) {
        val said = text.toByteArray(Charsets.UTF_8)
        val from = if (size == 0) 0 else ends[size - 1]
        if (from + said.size > bytes.size) bytes = bytes.copyOf(maxOf(bytes.size * 2, from + said.size))
        if (size == ends.size) ends = ends.copyOf(size * 2)
        said.copyInto(bytes, from)
        ends[size++] = from + said.size
    }

    operator fun get(n: Int): String {
        if (n < 0 || n >= size) return ""
        val from = if (n == 0) 0 else ends[n - 1]
        return String(bytes, from, ends[n] - from, Charsets.UTF_8)
    }
}

/** Shows a number as its cell does where that changes what is looked for: a date, a time or a percentage. */
internal class CellFormats {
    var from1904 = false
    val codes = HashMap<Int, String>()

    /** The number format of each cell format, in order. */
    val formats = ArrayList<Int>()
    private val known = HashMap<Int, Shape>()

    private class Shape(val code: String, val isDate: Boolean, val decimals: Int)

    fun show(value: Double, style: Int, raw: String? = null): String {
        val shape = known.getOrPut(formats.getOrElse(style) { 0 }) { shapeOf(formats.getOrElse(style) { 0 }) }
        if (shape.isDate && value >= 0 && value < 2958466) return date(value, shape.code)
        if (shape.decimals >= 0 && abs(value) < 1e12) return String.format(Locale.ROOT, "%.${shape.decimals}f%%", value * 100)
        if (raw != null && raw.length < 16 && raw.indexOf('E') < 0 && raw.indexOf('e') < 0) return raw
        if (value.isNaN() || value.isInfinite()) return ""
        if (abs(value) >= 1e21 || value != 0.0 && abs(value) < 1e-9) return value.toString()
        val plain = BigDecimal(value).round(MathContext(15)).stripTrailingZeros()
        return if (plain.signum() == 0) "0" else plain.toPlainString()
    }

    private fun shapeOf(id: Int): Shape {
        val code = codes[id] ?: when (id) {
            9 -> "0%"
            10 -> "0.00%"
            14 -> shortDate()
            15 -> "d-mmm-yy"
            16 -> "d-mmm"
            17 -> "mmm-yy"
            18 -> "h:mm AM/PM"
            19 -> "h:mm:ss AM/PM"
            20 -> "h:mm"
            21 -> "h:mm:ss"
            22 -> shortDate() + " h:mm"
            in 27..31, 36, in 50..58 -> "yyyy-mm-dd"
            in 32..35 -> "h:mm:ss"
            45 -> "mm:ss"
            46 -> "[h]:mm:ss"
            47 -> "mm:ss"
            else -> "General"
        }
        val first = StringBuilder()
        val bare = StringBuilder()
        var i = 0
        while (i < code.length) {
            val c = code[i]
            var stop = i + 1
            when (c) {
                '"' -> stop = code.indexOf('"', i + 1).let { if (it < 0) code.length else it + 1 }
                '\\', '_', '*' -> stop = minOf(i + 2, code.length)
                '[' -> {
                    stop = code.indexOf(']', i).let { if (it < 0) code.length else it + 1 }
                    val word = code.substring(i, stop).lowercase(Locale.ROOT)
                    if (word.matches(ELAPSED)) bare.append(word) else {
                        i = stop
                        continue
                    }
                }
                ';' -> break
                else -> bare.append(c.lowercaseChar())
            }
            first.append(code, i, stop)
            i = stop
        }
        val isDate = !bare.contains("general") && bare.any { it in "ymdhs" }
        val decimals = if (isDate || !bare.contains('%')) -1 else bare.toString().substringAfter('.', "").count { it == '0' || it == '#' }.coerceAtMost(10)
        return Shape(first.toString(), isDate, decimals)
    }

    /** The date Excel shows by the phone's own habit, with the whole year. */
    private fun shortDate(): String {
        val habit = (DateFormat.getDateInstance(DateFormat.SHORT) as? SimpleDateFormat)?.toPattern() ?: "yyyy-MM-dd"
        val code = habit.filter { it in "yMd/-. " }.lowercase(Locale.ROOT)
        return if (code.contains("yyyy") || !code.contains('y')) code else code.replace(Regex("y+"), "yyyy")
    }

    private fun date(value: Double, code: String): String {
        val seconds = (value * 86400).roundToLong()
        val whole = seconds / 86400
        val time = (seconds % 86400).toInt()
        // Excel counts a 29 February 1900 that never was
        val day = if (from1904) FIRST_1904.plusDays(whole) else FIRST_1900.plusDays(if (whole < 60) whole + 1 else whole)
        val noon = code.contains("AM/PM", true) || code.contains("A/P", true)
        val out = StringBuilder()
        var afterHour = false
        var i = 0
        while (i < code.length) {
            val c = code[i].lowercaseChar()
            if (c in "ymdhse") {
                var n = 1
                while (i + n < code.length && code[i + n].lowercaseChar() == c) n++
                i += n
                when (c) {
                    'y', 'e' -> out.append(if (n < 3 && c == 'y') two(day.year % 100) else day.year.toString())
                    'd' -> out.append(
                        when (n) {
                            1 -> day.dayOfMonth.toString()
                            2 -> two(day.dayOfMonth)
                            else -> day.dayOfWeek.getDisplayName(if (n == 3) TextStyle.SHORT else TextStyle.FULL, Locale.ENGLISH)
                        }
                    )
                    'h' -> {
                        val hour = if (noon) (time / 3600 + 11) % 12 + 1 else time / 3600
                        out.append(if (n > 1) two(hour) else hour.toString())
                    }
                    's' -> out.append(if (n > 1) two(time % 60) else (time % 60).toString())
                    else -> {
                        val minutes = n < 3 && (afterHour || nextIsSeconds(code, i))
                        val number = if (minutes) time / 60 % 60 else day.monthValue
                        out.append(
                            when (n) {
                                1 -> number.toString()
                                2 -> two(number)
                                3 -> day.month.getDisplayName(TextStyle.SHORT, Locale.ENGLISH)
                                5 -> day.month.getDisplayName(TextStyle.SHORT, Locale.ENGLISH).substring(0, 1)
                                else -> day.month.getDisplayName(TextStyle.FULL, Locale.ENGLISH)
                            }
                        )
                    }
                }
                afterHour = c == 'h'
                continue
            }
            when (c) {
                '"' -> {
                    val stop = code.indexOf('"', i + 1).let { if (it < 0) code.length else it }
                    out.append(code, i + 1, stop)
                    i = stop
                }
                '\\' -> if (++i < code.length) out.append(code[i])
                '_', '*' -> i++
                '[' -> {
                    val stop = code.indexOf(']', i).let { if (it < 0) code.length else it }
                    val unit = code.getOrElse(i + 1) { ' ' }.lowercaseChar()
                    out.append(if (unit == 'h') seconds / 3600 else if (unit == 'm') seconds / 60 else seconds)
                    afterHour = unit == 'h'
                    i = stop
                }
                'a' -> if (code.startsWith("AM/PM", i, true)) {
                    out.append(if (time < 43200) "AM" else "PM")
                    i += 4
                } else if (code.startsWith("A/P", i, true)) {
                    out.append(if (time < 43200) "A" else "P")
                    i += 2
                }
                '.' -> if (code.getOrNull(i + 1) == '0') while (code.getOrNull(i + 1) == '0') i++ else out.append('.')
                '@', '#', '0', '?' -> Unit
                else -> out.append(code[i])
            }
            i++
        }
        return out.toString().trim()
    }

    private fun nextIsSeconds(code: String, from: Int): Boolean {
        for (i in from until code.length) {
            val c = code[i].lowercaseChar()
            if (c == 's') return true
            if (c in "ymdhe") return false
        }
        return false
    }

    private fun two(n: Int) = if (n < 10) "0$n" else n.toString()

    private companion object {
        val ELAPSED = Regex("\\[(h+|m+|s+)]")
        val FIRST_1900: LocalDate = LocalDate.of(1899, 12, 30)
        val FIRST_1904: LocalDate = LocalDate.of(1904, 1, 1)
    }
}

/** A header's or footer's words, without the codes for its fonts, places, page numbers and dates. */
internal fun headerWords(code: String): String =
    code.replace(HEADER_CODES) { if (it.value == "&&") "&" else if (it.value.length == 2 && it.value[1].uppercaseChar() in "LCR") " " else "" }.trim()

private val HEADER_CODES = Regex("&(\"[^\"]*\"|K[0-9A-Fa-f]{6}|K\\d\\d[+-]\\d{3}|\\d{1,3}|.)", RegexOption.DOT_MATCHES_ALL)

private class Sheet(val name: String, val path: String)

internal object XlsxText {

    fun read(parts: Parts, main: String, out: TextOut) {
        val links = parts.links(main)
        val formats = CellFormats()
        val sheets = ArrayList<Sheet>()
        parts.scan(main)?.use { x ->
            while (true) {
                val what = x.next()
                if (what == XmlScan.EOF) break
                if (what != XmlScan.START) continue
                if (x.name == "workbookPr") formats.from1904 = x.attr("date1904").let { it != null && isOn(it) }
                if (x.name == "sheet") links[x.attr("id", prefixed = true)]?.let { sheets.add(Sheet(x.attr("name") ?: "", it.path)) }
            }
        }
        links.values.firstOrNull { it.type == "styles" }?.let { link -> parts.scan(link.path)?.use { readStyles(it, formats) } }
        val strings = SharedStrings()
        links.values.firstOrNull { it.type == "sharedStrings" }?.let { link ->
            parts.scan(link.path)?.use { x ->
                while (true) {
                    val what = x.next()
                    if (what == XmlScan.EOF) break
                    if (what == XmlScan.START && x.name == "si") strings.add(words(x))
                }
            }
        }
        for (sheet in sheets) {
            out.add(sheet.name)
            out.line()
            parts.scan(sheet.path)?.use { readSheet(it, strings, formats, out) }
            readBeside(parts, sheet.path, out)
        }
    }

    /** What lies on a sheet beside its cells: comments, shapes, charts and diagrams. */
    fun readBeside(parts: Parts, sheet: String, out: TextOut) {
        val links = parts.links(sheet).values
        val threaded = links.any { it.type == "threadedComment" }
        for (link in links) when (link.type) {
            // A threaded comment is kept a second time as a note, under a sentence of Excel's own
            "comments" -> if (!threaded && !link.path.endsWith(".bin")) parts.scan(link.path)?.use { readNotes(it, "comment", out) }
            "threadedComment" -> parts.scan(link.path)?.use { readNotes(it, "threadedComment", out) }
            "chartsheet" -> Unit
            "drawing" -> {
                parts.scan(link.path)?.use { readOffice(it, out) }
                out.line()
                for (more in parts.links(link.path).values) if (more.type == "chart" || more.type == "chartEx" || more.type == "diagramData") {
                    parts.scan(more.path)?.use { readOffice(it, out) }
                    out.line()
                }
            }
        }
    }

    private fun readNotes(x: XmlScan, each: String, out: TextOut) {
        while (true) {
            val what = x.next()
            if (what == XmlScan.EOF) return
            if (what == XmlScan.START && x.name == each) {
                out.add(words(x, if (each == "threadedComment") "text" else "t"))
                out.line()
            }
        }
    }

    /** The text of a string's runs, without the reading set over a word. */
    private fun words(x: XmlScan, holder: String = "t"): String {
        val to = x.depth - 1
        var all = ""
        var more: StringBuilder? = null
        while (x.depth > to) {
            val what = x.next()
            if (what == XmlScan.EOF) break
            if (what != XmlScan.START) continue
            if (x.name == "rPh") x.skip()
            else if (x.name == holder) {
                val said = x.inside()
                if (all.isEmpty()) all = said else (more ?: StringBuilder(all).also { more = it }).append(said)
            }
        }
        return more?.toString() ?: all
    }

    fun readStyles(x: XmlScan, formats: CellFormats) {
        var inCells = false
        while (true) {
            val what = x.next()
            if (what == XmlScan.EOF) return
            if (x.name == "cellXfs") inCells = what == XmlScan.START
            if (what != XmlScan.START) continue
            if (x.name == "dxfs") return
            if (x.name == "numFmt") x.attr("numFmtId")?.toIntOrNull()?.let { formats.codes[it] = x.attr("formatCode") ?: "" }
            if (x.name == "xf" && inCells) formats.formats.add(x.attr("numFmtId")?.toIntOrNull() ?: 0)
        }
    }

    private fun readSheet(x: XmlScan, strings: SharedStrings, formats: CellFormats, out: TextOut) {
        var type: String? = null
        var style = 0
        while (true) {
            when (x.next()) {
                XmlScan.EOF -> return
                XmlScan.START -> when (x.name) {
                    "c" -> {
                        type = x.attr("t")
                        style = x.attr("s")?.toIntOrNull() ?: 0
                    }
                    "v" -> {
                        val raw = x.inside().trim()
                        val said = when (type) {
                            "s" -> strings[raw.toIntOrNull() ?: -1]
                            "str" -> raw
                            "b" -> if (raw == "1") "TRUE" else "FALSE"
                            "e" -> ""
                            "d" -> raw
                            else -> raw.toDoubleOrNull()?.let { formats.show(it, style, raw) } ?: raw
                        }
                        cell(said, out)
                    }
                    "is" -> cell(words(x), out)
                    "f", "dataValidations", "conditionalFormatting", "extLst" -> x.skip()
                    "oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter" -> {
                        out.add(headerWords(x.inside()))
                        out.line()
                    }
                }
                XmlScan.END -> if (x.name == "row") out.line()
            }
        }
    }

    /** Lines within a cell stay on the row's line. */
    fun cell(said: String, out: TextOut) {
        if (said.isEmpty()) return
        for (c in said) out.add(if (c == '\n' || c == '\r') ' ' else c)
        out.add('\t')
    }
}

/** The records of a .xlsb: each a type, a length and its bytes. */
private class BinaryRecords(stream: InputStream) {
    private val from = BufferedInputStream(stream, 32768)
    var type = 0
        private set
    var size = 0
        private set
    var data = ByteArray(1024)
        private set

    fun next(): Boolean {
        val a = from.read()
        if (a < 0) return false
        type = a
        if (a and 0x80 != 0) type = (a and 0x7F) or ((from.read() and 0x7F) shl 7)
        size = 0
        for (i in 0 until 4) {
            val b = from.read()
            if (b < 0) return false
            size = size or ((b and 0x7F) shl (7 * i))
            if (b and 0x80 == 0) break
        }
        if (size > MOST) return false
        if (size > data.size) data = ByteArray(size)
        var n = 0
        while (n < size) {
            val got = from.read(data, n, size - n)
            if (got < 0) return false
            n += got
        }
        return true
    }

    fun u16(at: Int) = if (at + 2 <= size) data.u16(at) else 0
    fun i32(at: Int) = if (at + 4 <= size) data.i32(at) else 0

    /** The string at [at], after its length, or an empty one where there is none. */
    fun string(at: Int): String {
        val n = i32(at)
        return if (n <= 0 || at + 4L + n * 2L > size) "" else String(data, at + 4, n * 2, Charsets.UTF_16LE)
    }

    private companion object {
        const val MOST = 64_000_000
    }
}

internal object XlsbText {

    fun read(parts: Parts, main: String, out: TextOut) {
        val links = parts.links(main)
        val formats = CellFormats()
        val sheets = ArrayList<Sheet>()
        each(parts, main) { r ->
            if (r.type == 153) formats.from1904 = r.i32(0) and 1 != 0
            if (r.type == 156) {
                val id = r.string(8)
                links[id]?.let { sheets.add(Sheet(r.string(12 + id.length * 2), it.path)) }
            }
        }
        var inCells = false
        links.values.firstOrNull { it.type == "styles" }?.let { link ->
            each(parts, link.path) { r ->
                when (r.type) {
                    44 -> formats.codes[r.u16(0)] = r.string(2)
                    617 -> inCells = true
                    618 -> inCells = false
                    47 -> if (inCells) formats.formats.add(r.u16(2))
                }
            }
        }
        val strings = SharedStrings()
        links.values.firstOrNull { it.type == "sharedStrings" }?.let { link ->
            each(parts, link.path) { r -> if (r.type == 19) strings.add(r.string(1)) }
        }
        for (sheet in sheets) {
            out.add(sheet.name)
            out.line()
            each(parts, sheet.path) { r -> readCell(r, strings, formats, out) }
            out.line()
            for (link in parts.links(sheet.path).values) if (link.type == "comments") each(parts, link.path) { r ->
                if (r.type == 637) {
                    out.add(r.string(1))
                    out.line()
                }
            }
            XlsxText.readBeside(parts, sheet.path, out)
        }
    }

    private fun readCell(r: BinaryRecords, strings: SharedStrings, formats: CellFormats, out: TextOut) {
        val style = r.i32(4) and 0xFFFFFF
        val said = when (r.type) {
            0 -> {
                out.line()
                return
            }
            2 -> formats.show(rk(r.i32(8)), style)
            4, 10 -> if (r.size > 8 && r.data[8].toInt() != 0) "TRUE" else "FALSE"
            5, 9 -> if (r.size >= 16) formats.show(r.data.f64(8), style) else ""
            6, 8 -> r.string(8)
            7 -> strings[r.i32(8)]
            62 -> r.string(9)
            479 -> {
                out.line()
                var at = 2
                for (i in 0 until 6) {
                    val code = r.string(at)
                    at += 4 + code.length * 2
                    out.add(headerWords(code))
                    out.line()
                }
                return
            }
            else -> return
        }
        XlsxText.cell(said, out)
    }

    private inline fun each(parts: Parts, path: String, then: (BinaryRecords) -> Unit) {
        parts.stream(path)?.use { stream ->
            val records = BinaryRecords(stream)
            while (records.next()) then(records)
        }
    }
}

/** A number packed in four bytes: whole or the top half of a real one, and maybe a hundred times too large. */
internal fun rk(packed: Int): Double {
    val value = if (packed and 2 != 0) (packed shr 2).toDouble() else Double.fromBits((packed.toLong() and 0xFFFFFFFCL) shl 32)
    return if (packed and 1 != 0) value / 100 else value
}

internal fun ByteArray.u8(at: Int) = this[at].toInt() and 255
internal fun ByteArray.u16(at: Int) = u8(at) or (u8(at + 1) shl 8)
internal fun ByteArray.i32(at: Int) = u16(at) or (u16(at + 2) shl 16)
internal fun ByteArray.f64(at: Int) = Double.fromBits((i32(at).toLong() and 0xFFFFFFFFL) or (i32(at + 4).toLong() shl 32))
