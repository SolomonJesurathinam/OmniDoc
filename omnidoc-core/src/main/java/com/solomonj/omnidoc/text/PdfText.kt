package com.solomonj.omnidoc.text

import java.nio.ByteBuffer
import java.text.Normalizer
import kotlin.math.abs
import kotlin.math.hypot
import kotlin.math.max
import kotlin.math.min

/** Letters drawn at one place: where they begin, the way the line runs from there, and how far they take it on. */
internal class PdfLetter(
    var text: String, val x: Double, val y: Double,
    /** The way the line runs, and the way up from it. */
    val alongX: Double, val alongY: Double, val upX: Double, val upY: Double,
    var wide: Double, val tall: Double, val space: Double,
    /** What the file puts between any two letters, which parts no words. */
    val apart: Double, val font: PdfFont
)

/**
 * The text of a PDF. It holds no words or lines, only orders to draw letters at places, so the orders are
 * followed as for drawing, and where the letters fall says what is a word and a line. The rules for that
 * began from those of Apache PDFBox.
 */
internal class PdfText(private val file: PdfFile, private val out: TextOut, private val withForms: Boolean = true) {

    private class State(
        var ctm: DoubleArray, var font: PdfFont? = null, var size: Double = 0.0, var apart: Double = 0.0, var words: Double = 0.0,
        var stretch: Double = 1.0, var lead: Double = 0.0, var rise: Double = 0.0
    ) {
        fun copy() = State(ctm, font, size, apart, words, stretch, lead, rise)
    }

    /** A part marked in the drawing orders: [text] is what it says in words, from the letter [from] on. */
    private class Mark(val text: String?, val from: Int)

    private val fonts = HashMap<Any, PdfFont?>()
    private var letters = ArrayList<PdfLetter>()
    private var steps = 0

    /** Reads it all, and answers whether it could be opened without a password. */
    fun read(): Boolean {
        if (file.isLocked) return false
        var any = false
        for (page in file.pages()) {
            any = true
            letters = ArrayList()
            steps = 0
            try {
                readPage(page)
            } catch (e: TextFull) {
                throw e
            } catch (_: Exception) {
                // What was drawn before the broken part is kept
            } catch (_: StackOverflowError) {
            }
            PdfLines(out).write(letters)
            if (fonts.size > 200) fonts.clear()
        }
        if (!any && !file.isEmpty) throw java.io.IOException("No pages")
        return true
    }

    private fun readPage(page: PdfDict) {
        val parts = when (val c = file.of(page["Contents"])) { is PdfStream -> listOf(c); is List<*> -> c.mapNotNull { file.stream(it) }; else -> emptyList() }
        val whole = java.io.ByteArrayOutputStream()
        for (part in parts) file.unpack(part)?.let { whole.write(it); whole.write(10) }
        val start = doubleArrayOf(1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
        draw(whole.toByteArray(), file.dict(page["Resources"]), State(start), 0)
        if (withForms) for (note in file.list(page["Annots"]).orEmpty()) readNote(file.dict(note) ?: continue)
    }

    /** What is filled in on a form, or typed over the page. */
    private fun readNote(note: PdfDict) {
        if (file.name(note["Subtype"]).let { it != "Widget" && it != "FreeText" } || file.int(note["F"], 0) and 0x22 != 0) return
        var look = file.of(file.dict(note["AP"])?.get("N"))
        if (look is PdfDict) look = file.of(look[file.name(note["AS"]) ?: return])
        val form = look as? PdfStream ?: return
        val at = file.list(note["Rect"])?.map { file.num(it, 0.0) } ?: return
        val box = file.list(form.dict["BBox"])?.map { file.num(it, 0.0) } ?: return
        if (at.size < 4 || box.size < 4) return
        val bytes = file.unpack(form) ?: return
        val m = doubleArrayOf(1.0, 0.0, 0.0, 1.0, min(at[0], at[2]) - box[0], min(at[1], at[3]) - box[1])
        draw(bytes, file.dict(form.dict["Resources"]), State(m), 1)
    }

    /** What stands in for a font the file does not have. */
    private val plainFont by lazy { PdfFont(file, PdfDict()) }

    private fun fontOf(one: Any?): PdfFont? {
        val dict = file.dict(one) ?: return null
        return fonts.getOrPut(one as? PdfRef ?: dict) { runCatching { PdfFont(file, dict) }.getOrNull() }
    }

    private fun draw(bytes: ByteArray, res: PdfDict?, first: State, depth: Int) {
        val scan = PdfScan(ByteBuffer.wrap(bytes))
        val held = ArrayList<Any?>()
        val stack = ArrayList<State>()
        val marks = ArrayList<Mark>()
        var s = first
        var tm = doubleArrayOf(1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
        var line = tm
        val fontRes = file.dict(res?.get("Font"))
        val shapes = file.dict(res?.get("XObject"))
        val props = file.dict(res?.get("Properties"))
        val looks = file.dict(res?.get("ExtGState"))

        fun num(i: Int): Double = held.getOrNull(i) as? Double ?: 0.0
        fun move(x: Double, y: Double) { line = times(doubleArrayOf(1.0, 0.0, 0.0, 1.0, x, y), line); tm = line }
        fun shift(x: Double, y: Double) { tm = doubleArrayOf(tm[0], tm[1], tm[2], tm[3], x * tm[0] + y * tm[2] + tm[4], x * tm[1] + y * tm[3] + tm[5]) }

        fun show(text: ByteArray) {
            val font = s.font ?: return
            var i = 0
            while (i < text.size) {
                val n = font.lengthAt(text, i).coerceAtLeast(1)
                var code = 0
                for (k in 0 until n) code = code shl 8 or (text[i + k].toInt() and 255)
                i += n
                val wide = font.widthOf(code)
                run show@ {
                    val m = times(doubleArrayOf(s.size * s.stretch, 0.0, 0.0, s.size, 0.0, s.rise), times(tm, s.ctm))
                    val across = hypot(m[0], m[1])
                    val up = hypot(m[2], m[3])
                    val said = font.textOf(code)
                    if (said.isNullOrEmpty() && wide > 0) {
                        // A joined shape of an Indian script the file has no letters for leaves no gap in its word
                        val last = letters.lastOrNull() ?: return@show
                        if (last.font === font && last.text.last() in '\u0900'..'\u0DFF' && abs((m[4] - last.x) * last.alongX + (m[5] - last.y) * last.alongY - last.wide) < last.tall * 0.3) last.wide += wide * across
                        return@show
                    }
                    if (said != null && said.isNotEmpty() && across > 0 && up > 0) {
                        val between = s.apart * s.stretch * across / max(1e-9, abs(s.size * s.stretch))
                        letters.add(
                            if (font.isVertical) PdfLetter(said, m[4], m[5], -m[2] / up, -m[3] / up, m[0] / across, m[1] / across, up, across, up * 0.5, between, font)
                            else PdfLetter(said, m[4], m[5], m[0] / across, m[1] / across, m[2] / up, m[3] / up, wide * across, up * font.height, font.space * across, between, font)
                        )
                    }
                }
                val more = s.apart + if (n == 1 && code == 32) s.words else 0.0
                if (font.isVertical) shift(0.0, -s.size - more) else shift((wide * s.size + more) * s.stretch, 0.0)
            }
        }

        while (true) {
            val one = scan.next(false)
            if (one === PdfScan.END) break
            if (one !is PdfWord) { if (held.size < 100) held.add(one); continue }
            if (++steps > 20_000_000) return
            when (one.text) {
                "q" -> if (stack.size < 5000) stack.add(s.copy())
                "Q" -> if (stack.isNotEmpty()) s = stack.removeAt(stack.size - 1)
                "cm" -> s.ctm = times(DoubleArray(6) { num(it) }, s.ctm)
                "BT" -> { tm = doubleArrayOf(1.0, 0.0, 0.0, 1.0, 0.0, 0.0); line = tm }
                "Tf" -> { s.font = fontOf((held.getOrNull(0) as? PdfName)?.let { fontRes?.get(it.text) }) ?: plainFont; s.size = num(1) }
                "Tc" -> s.apart = num(0)
                "Tw" -> s.words = num(0)
                "Tz" -> s.stretch = num(0) / 100
                "TL" -> s.lead = num(0)
                "Ts" -> s.rise = num(0)
                "Td" -> move(num(0), num(1))
                "TD" -> { s.lead = -num(1); move(num(0), num(1)) }
                "Tm" -> { line = DoubleArray(6) { num(it) }; tm = line }
                "T*" -> move(0.0, -s.lead)
                "Tj" -> (held.lastOrNull() as? ByteArray)?.let { show(it) }
                "'" -> { move(0.0, -s.lead); (held.lastOrNull() as? ByteArray)?.let { show(it) } }
                "\"" -> { s.words = num(0); s.apart = num(1); move(0.0, -s.lead); (held.lastOrNull() as? ByteArray)?.let { show(it) } }
                "TJ" -> (held.lastOrNull() as? List<*>)?.forEach {
                    if (it is ByteArray) show(it)
                    else if (it is Double) { val by = -it / 1000 * s.size; if (s.font?.isVertical == true) shift(0.0, by) else shift(by * s.stretch, 0.0) }
                }
                "gs" -> file.list(file.dict((held.getOrNull(0) as? PdfName)?.let { looks?.get(it.text) })?.get("Font"))?.let { f -> s.font = fontOf(f.getOrNull(0)); s.size = file.num(f.getOrNull(1), s.size) }
                "BMC" -> marks.add(Mark(null, 0))
                "BDC" -> {
                    val said = held.getOrNull(1).let { if (it is PdfName) props?.get(it.text) else it }
                    marks.add(Mark((file.of(file.dict(said)?.get("ActualText")) as? ByteArray)?.let { words(it) }, letters.size))
                }
                "EMC" -> if (marks.isNotEmpty()) {
                    val mark = marks.removeAt(marks.size - 1)
                    if (mark.text != null) spoken(mark)
                }
                "Do" -> {
                    val form = (held.getOrNull(0) as? PdfName)?.let { file.stream(shapes?.get(it.text)) }
                    if (form != null && file.name(form.dict["Subtype"]) != "Image" && depth < 14) file.unpack(form)?.let {
                        val m = file.list(form.dict["Matrix"])
                        val inner = s.copy()
                        if (m != null && m.size >= 6) inner.ctm = times(DoubleArray(6) { i -> file.num(m[i], 0.0) }, s.ctm)
                        draw(it, file.dict(form.dict["Resources"]) ?: res, inner, depth + 1)
                    }
                }
                "BI" -> skipPicture(scan)
            }
            held.clear()
        }
    }

    /** Puts the words a part is said to stand for in the place of the shapes it was drawn with. */
    private fun spoken(mark: Mark) {
        if (letters.size <= mark.from) return
        val a = letters[mark.from]
        val z = letters[letters.size - 1]
        val far = (z.x - a.x) * a.alongX + (z.y - a.y) * a.alongY
        val off = abs((z.x - a.x) * a.upX + (z.y - a.y) * a.upY)
        // Said of more than a line, it would lose where the lines end
        if (off > a.tall || mark.text!!.isBlank()) return
        val left = if (far < 0) z else a
        val right = if (far < 0) a else z
        val wide = abs(far) + right.wide
        while (letters.size > mark.from) letters.removeAt(letters.size - 1)
        letters.add(PdfLetter(mark.text, left.x, left.y, a.alongX, a.alongY, a.upX, a.upY, wide, a.tall, a.space, a.apart, a.font))
    }

    /** Past a picture drawn in place, whose bytes may look like orders. */
    private fun skipPicture(scan: PdfScan) {
        while (true) { val one = scan.next(false); if (one === PdfScan.END) return; if (one is PdfWord && one.text == "ID") break }
        val b = scan.buf
        var i = scan.at + 1
        while (i + 2 < b.limit()) {
            if (b.get(i).toInt() == 'E'.code && b.get(i + 1).toInt() == 'I'.code && PdfScan.isSpace(b.get(i - 1).toInt()) && !PdfScan.isPlain(b.get(i + 2).toInt())) {
                // The picture's own bytes are seldom all letters for as long as this
                if ((i + 2 until min(b.limit(), i + 12)).all { val c = b.get(it).toInt(); c in 32..126 || PdfScan.isSpace(c) }) break
            }
            i++
        }
        scan.at = min(b.limit(), i + 2)
    }

    companion object {
        fun words(b: ByteArray): String = when {
            b.size > 1 && b[0] == 0xFE.toByte() && b[1] == 0xFF.toByte() -> String(b, 2, b.size - 2, Charsets.UTF_16BE)
            b.size > 1 && b[0] == 0xFF.toByte() && b[1] == 0xFE.toByte() -> String(b, 2, b.size - 2, Charsets.UTF_16LE)
            b.size > 2 && b[0] == 0xEF.toByte() && b[1] == 0xBB.toByte() -> String(b, 3, b.size - 3, Charsets.UTF_8)
            else -> String(b, Charsets.ISO_8859_1)
        }

        fun times(a: DoubleArray, b: DoubleArray) = doubleArrayOf(
            a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3], a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3],
            a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]
        )
    }
}

/** Makes words and lines of a page's letters, in the order they were drawn in. */
internal class PdfLines(private val out: TextOut) {

    fun write(all: List<PdfLetter>) {
        val letters = joined(once(all))
        var line = ArrayList<PdfLetter>()
        for (one in letters) {
            if (line.isNotEmpty() && !isBeside(line, one)) { writeLine(line); line = ArrayList() }
            line.add(one)
        }
        if (line.isNotEmpty()) writeLine(line)
    }

    /** Without what is drawn again a hair away to look bold, or as its own shadow. */
    private fun once(all: List<PdfLetter>): List<PdfLetter> {
        val seen = HashMap<String, ArrayList<PdfLetter>>()
        return all.filter { one ->
            if (one.text.isBlank()) return@filter true
            val near = one.wide / one.text.length / 3
            // Only the last few, since a page may have thousands of one letter
            val same = seen.getOrPut(one.text) { ArrayList() }
            val again = (same.size - 1 downTo max(0, same.size - 400)).any { abs(same[it].x - one.x) < near && abs(same[it].y - one.y) < near }
            if (!again) same.add(one)
            !again
        }
    }

    /** With accents drawn as letters of their own set on the letter they lie over. */
    private fun joined(all: List<PdfLetter>): List<PdfLetter> {
        val made = ArrayList<PdfLetter>(all.size)
        var waiting: PdfLetter? = null
        for (one in all) {
            val c = one.text[0]
            val accent = if (one.text.length == 1) ACCENTS[c] else null
            val last = made.lastOrNull()
            if (waiting != null) {
                if (accent == null && Character.isLetter(c) && isOver(waiting, one)) one.text = Normalizer.normalize(one.text + ACCENTS[waiting.text[0]], Normalizer.Form.NFC)
                else made.add(waiting)
                waiting = null
            } else if (accent != null && last != null && Character.isLetter(last.text.last()) && isOver(one, last)) {
                last.text = Normalizer.normalize(last.text + accent, Normalizer.Form.NFC)
                continue
            }
            if (accent != null) waiting = one else made.add(one)
        }
        if (waiting != null) made.add(waiting)
        return made
    }

    private fun isOver(mark: PdfLetter, letter: PdfLetter): Boolean {
        val far = (mark.x - letter.x) * letter.alongX + (mark.y - letter.y) * letter.alongY + mark.wide / 2
        return far > 0 && far < letter.wide && abs((mark.x - letter.x) * letter.upX + (mark.y - letter.y) * letter.upY) < letter.tall
    }

    private fun isBeside(line: List<PdfLetter>, one: PdfLetter): Boolean {
        val last = line[line.size - 1]
        if (last.alongX * one.alongX + last.alongY * one.alongY < 0.98) return false
        val off = (one.x - last.x) * last.upX + (one.y - last.y) * last.upY
        // How much of their heights is level with one another
        val a = last.tall * 0.7
        val b = one.tall * 0.7
        return min(a, off + b) - max(0.0, off) > 0.2 * min(a, b)
    }

    private fun writeLine(line: MutableList<PdfLetter>) {
        val d = line[0]
        fun at(l: PdfLetter) = (l.x - d.x) * d.alongX + (l.y - d.y) * d.alongY
        if (line.any { isLeftward(it.text) }) return writeLeftward(line, ::at)

        // Pieces drawn out of their order along the line go by where they are
        val pieces = ArrayList<ArrayList<PdfLetter>>()
        var end = 0.0
        for (one in line) {
            val x = at(one)
            if (pieces.isEmpty() || x < end - 0.6 * one.tall || x > end + one.tall) pieces.add(ArrayList())
            pieces.last().add(one)
            end = x + one.wide
        }
        if (pieces.size > 1) {
            val sorted = pieces.sortedBy { at(it[0]) }
            var clear = true
            for (i in 1 until sorted.size) if (at(sorted[i][0]) < sorted[i - 1].let { at(it.last()) + it.last().wide } - 0.6 * d.tall) clear = false
            // Over one another, they are lines of their own
            if (!clear) { for (p in pieces) { write(p, ::at); out.line() }; return }
            write(sorted.flatten(), ::at)
        } else write(line, ::at)
        out.line()
    }

    private fun write(line: List<PdfLetter>, at: (PdfLetter) -> Double) = parted(line, at) { out.add(it) }

    /** Gives [add] each piece of text of [line], with the spaces that only show as room. */
    private inline fun parted(line: List<PdfLetter>, at: (PdfLetter) -> Double, add: (String) -> Unit) {
        val spaced = line.any { it.text == " " }
        val spread = spread(line, at)
        var last: PdfLetter? = null
        var usual = -1.0
        var end = 0.0
        for (one in line) {
            val each = one.wide / max(1, one.text.length)
            if (last != null && (last.font !== one.font || last.tall != one.tall)) usual = -1.0
            if (each > 0) usual = if (usual < 0) each else (usual + each) / 2
            if (last != null && !last.text.last().isWhitespace() && !one.text[0].isWhitespace()) {
                val gap = at(one) - end - max(spread, last.apart)
                // Letters that join or carry signs are seldom set evenly, and their fonts always have a space
                val joins = last.text.last() in '\u0590'..'\u0DFF'
                val room = if (joins && spaced && one.text[0] in '\u0590'..'\u0DFF') one.tall * 0.8 else min((last.space + one.space) / 4, if (joins) 1e9 else usual * 0.3)
                if (gap > 2 * one.tall) add("\t")
                else if (gap > room && !(isWide(last.text) && isWide(one.text) && gap < one.tall * 0.5)) add(" ")
            }
            add(plain(one.text))
            end = if (last == null) at(one) + one.wide else max(end, at(one) + one.wide)
            last = one
        }
    }

    /** How far apart all letters of a line are set that is spread out for its looks, which parts no words. */
    private inline fun spread(line: List<PdfLetter>, at: (PdfLetter) -> Double): Double {
        var least = Double.MAX_VALUE
        var pairs = 0
        for (i in 1 until line.size) {
            val a = line[i - 1]
            val b = line[i]
            if (a.text.isBlank() || b.text.isBlank()) continue
            // Numbers so far apart are numbers of their own
            if (!Character.isLetter(a.text.last()) || !Character.isLetter(b.text[0])) continue
            least = min(least, (at(b) - at(a) - a.wide) / b.tall)
            pairs++
        }
        return if (pairs >= 4 && least > 0.03 && least < 0.45) least * line[0].tall else 0.0
    }

    /** Letters of the East are set apart with no space meant. */
    private fun isWide(text: String): Boolean = text[0] in '\u2E80'..'\u9FFF' || text[0] in '\uF900'..'\uFAFF' || text[0] in '\uFF00'..'\uFF60'

    /**
     * A line with Arabic or Hebrew in it, whichever way its letters were drawn: read off as it is seen, from
     * the left, and then turned to the order it is read in, numbers and Latin words staying as they are.
     */
    private fun writeLeftward(line: MutableList<PdfLetter>, at: (PdfLetter) -> Double) {
        // Vowel signs go with the letter they are on
        val isBack = at(line.last()) >= at(line[0])
        var i = 0
        while (i < line.size) {
            val one = line[i]
            if (line.size > 1 && one.text.all { Character.getType(it) == Character.NON_SPACING_MARK.toInt() }) {
                val middle = at(one) + one.wide / 2
                fun away(l: PdfLetter?) = if (l == null) 1e9 else max(0.0, max(at(l) - middle, middle - at(l) - l.wide))
                val before = line.getOrNull(i - 1)
                val after = line.getOrNull(i + 1)
                // Between two, it is on the one it comes after in reading
                val nearer = away(before) - away(after)
                val to = if (before != null && (nearer < -0.1 * one.tall || nearer <= 0.1 * one.tall && !isBack || after == null)) before else after!!
                to.text += one.text
                line.removeAt(i)
            } else i++
        }
        val seen = ArrayList<String>()
        parted(line.sortedBy { at(it) + if (it.wide == 0.0) 0.01 else 0.0 }, at) { seen.add(it) }
        val kinds = IntArray(seen.size) { k -> kindOf(seen[k]) }
        val base = if (kinds.count { it == LEFTWARD } >= kinds.count { it == RIGHTWARD }) LEFTWARD else RIGHTWARD
        // What stands between two of a kind is of that kind
        var k = 0
        while (k < seen.size) {
            if (kinds[k] != NEITHER) { k++; continue }
            var to = k
            while (to < seen.size && kinds[to] == NEITHER) to++
            val before = if (k > 0) kinds[k - 1] else base
            val after = if (to < seen.size) kinds[to] else base
            for (n in k until to) kinds[n] = if (before == after || before + after == NUMBER + RIGHTWARD) min(before, after) else base
            k = to
        }
        for (n in kinds.indices) if (kinds[n] == NUMBER) kinds[n] = RIGHTWARD
        val runs = ArrayList<IntRange>()
        // Some files have brackets as they are meant and not as they look, where the first to be read would then shut
        val first = seen.indices.reversed().firstOrNull { kinds[it] == LEFTWARD && seen[it].length == 1 && seen[it][0] in "()[]{}" }
        val isTurned = first == null || seen[first][0] in ")]}" || seen.none { it == turned(seen[first][0]) }
        k = 0
        while (k < seen.size) { var to = k; while (to + 1 < seen.size && kinds[to + 1] == kinds[k]) to++; runs.add(k..to); k = to + 1 }
        if (base == LEFTWARD) runs.reverse()
        for (run in runs) {
            if (kinds[run.first] == LEFTWARD) for (n in run.reversed()) out.add(if (isTurned && seen[n].length == 1) turned(seen[n][0]) else seen[n])
            else for (n in run) out.add(seen[n])
        }
        out.line()
    }

    private fun turned(c: Char): String = when (c) { '(' -> ")"; ')' -> "("; '[' -> "]"; ']' -> "["; '{' -> "}"; '}' -> "{"; '<' -> ">"; '>' -> "<"; '\u00AB' -> "\u00BB"; '\u00BB' -> "\u00AB"; else -> c.toString() }

    private fun isLeftward(text: String): Boolean = text.any { it in '\u0590'..'\u08FF' && Character.isLetter(it) || it in '\uFB1D'..'\uFDFF' || it in '\uFE70'..'\uFEFE' }

    private fun kindOf(text: String): Int = when {
        isLeftward(text) -> LEFTWARD
        text.any { Character.isDigit(it) } -> NUMBER
        text.any { Character.isLetter(it) } -> RIGHTWARD
        else -> NEITHER
    }

    /** Joined letters such as fi taken apart, and Arabic's shapes made the letters they are of. */
    private fun plain(text: String): String =
        if (text.any { it in '\uFB00'..'\uFDFF' || it in '\uFE70'..'\uFEFE' }) Normalizer.normalize(text, Normalizer.Form.NFKC).trim().ifEmpty { text } else text

    private companion object {
        const val LEFTWARD = 1
        const val RIGHTWARD = 2
        const val NUMBER = 3
        const val NEITHER = 9
        val ACCENTS = mapOf(
            '`' to '\u0300', '\u00B4' to '\u0301', '\u02C6' to '\u0302', '\u02DC' to '\u0303', '\u00AF' to '\u0304', '\u02D8' to '\u0306',
            '\u02D9' to '\u0307', '\u00A8' to '\u0308', '\u02DA' to '\u030A', '\u02DD' to '\u030B', '\u02C7' to '\u030C', '\u00B8' to '\u0327', '\u02DB' to '\u0328'
        )
    }
}
