package com.solomonj.omnidoc.text

import java.io.ByteArrayOutputStream
import java.io.Closeable
import java.io.File
import java.io.IOException
import java.io.RandomAccessFile
import java.nio.ByteBuffer
import java.nio.channels.FileChannel
import java.security.MessageDigest
import java.util.zip.Inflater
import javax.crypto.Cipher
import javax.crypto.spec.IvParameterSpec
import javax.crypto.spec.SecretKeySpec

/** A name such as /Font. */
internal data class PdfName(val text: String)

/** Where another object is to be found. */
internal data class PdfRef(val num: Int, val gen: Int)

/** A word of a page's drawing orders, or one that is no object at all. */
internal class PdfWord(val text: String)

internal class PdfDict(val its: HashMap<String, Any?> = HashMap()) {
    operator fun get(key: String): Any? = its[key]
}

/** Packed bytes with what is said of them. They lie in [from] at [start]. */
internal class PdfStream(val dict: PdfDict, val from: ByteBuffer, val start: Int, val length: Int, val num: Int, val gen: Int)

/** Reads the objects written in [buf]: numbers as Double, strings as ByteArray, arrays as List. */
internal class PdfScan(val buf: ByteBuffer, var at: Int = 0, private val end: Int = buf.limit()) {

    private var depth = 0

    fun peek(): Int = if (at < end) buf.get(at).toInt() and 255 else -1

    fun skipSpace() {
        while (at < end) {
            val c = buf.get(at).toInt()
            if (c == '%'.code) while (at < end && buf.get(at).toInt() != 10 && buf.get(at).toInt() != 13) at++
            else if (isSpace(c)) at++
            else return
        }
    }

    /** The next object, a [PdfWord] for what is none, or [END]. With [refs], "5 0 R" is one object. */
    fun next(refs: Boolean): Any? {
        skipSpace()
        if (at >= end) return END
        val c = buf.get(at).toInt() and 255
        when (c.toChar()) {
            '/' -> { at++; return PdfName(name()) }
            '(' -> return string()
            '[' -> {
                at++
                val list = ArrayList<Any?>()
                if (++depth > 200) throw IOException("Too deep")
                while (true) {
                    val one = next(refs)
                    if (one === END || one is PdfWord && one.text == "]") break
                    // An array never closed ends where its object does
                    if (one is PdfWord) { if (one.text == "endobj" || one.text == ">>") break else continue }
                    list.add(one)
                }
                depth--
                return list
            }
            ']' -> { at++; return CLOSE }
            '<' -> {
                if (at + 1 < end && buf.get(at + 1).toInt() == '<'.code) { at += 2; return dict(refs) }
                return hex()
            }
            '>' -> {
                at += if (at + 1 < end && buf.get(at + 1).toInt() == '>'.code) 2 else 1
                return SHUT
            }
            '{', '}', ')' -> { at++; return PdfWord(c.toChar().toString()) }
        }
        if (c in 48..57 || c == '-'.code || c == '+'.code || c == '.'.code) {
            val n = number()
            if (refs && n >= 0 && n < 1e9 && n == Math.floor(n)) {
                val back = at
                skipSpace()
                var gen = 0
                val was = at
                while (at < end && at - was < 6 && buf.get(at).toInt() in 48..57) gen = gen * 10 + buf.get(at++) - 48
                if (at > was) {
                    skipSpace()
                    if (peek() == 'R'.code && (at + 1 >= end || !isPlain(buf.get(at + 1).toInt()))) { at++; return PdfRef(n.toInt(), gen) }
                }
                at = back
            }
            return n
        }
        val from = at
        while (at < end && isPlain(buf.get(at).toInt())) at++
        if (at == from) { at++; return PdfWord("") }
        return when (val word = latin(from, at)) {
            "true" -> true
            "false" -> false
            "null" -> null
            else -> PdfWord(word)
        }
    }

    fun latin(from: Int, to: Int): String {
        val sb = StringBuilder(to - from)
        for (i in from until to) sb.append((buf.get(i).toInt() and 255).toChar())
        return sb.toString()
    }

    private fun name(): String {
        val sb = StringBuilder()
        while (at < end && isPlain(buf.get(at).toInt())) {
            val c = buf.get(at++).toInt() and 255
            if (c == '#'.code && at + 1 < end) {
                val a = hexOf(buf.get(at).toInt())
                val b = hexOf(buf.get(at + 1).toInt())
                if (a >= 0 && b >= 0) { sb.append((a * 16 + b).toChar()); at += 2; continue }
            }
            sb.append(c.toChar())
        }
        return sb.toString()
    }

    private fun number(): Double {
        var minus = false
        var whole = 0.0
        var part = 0.0
        var dot = false
        while (at < end) {
            val c = buf.get(at).toInt()
            if (c == '-'.code) { if (whole == 0.0 && !dot) minus = true }
            else if (c == '.'.code) { if (dot) { while (at < end && isPlain(buf.get(at).toInt())) at++; break }; dot = true; part = 1.0 }
            else if (c in 48..57) { if (dot) { part /= 10; whole += (c - 48) * part } else whole = whole * 10 + (c - 48) }
            else if ((c == 'e'.code || c == 'E'.code) && at + 1 < end && buf.get(at + 1).toInt().let { it in 48..57 || it == '-'.code || it == '+'.code }) {
                at++
                return (if (minus) -whole else whole) * Math.pow(10.0, number().coerceIn(-30.0, 30.0))
            } else if (c != '+'.code) break
            at++
        }
        return if (minus) -whole else whole
    }

    private fun string(): ByteArray {
        val out = ByteArrayOutputStream()
        var open = 1
        at++
        while (at < end) {
            var c = buf.get(at++).toInt() and 255
            if (c == '('.code) open++
            if (c == ')'.code && --open == 0) break
            if (c == '\\'.code && at < end) {
                c = buf.get(at++).toInt() and 255
                when (c.toChar()) {
                    'n' -> c = 10
                    'r' -> c = 13
                    't' -> c = 9
                    'b' -> c = 8
                    'f' -> c = 12
                    '\r' -> { if (peek() == 10) at++; continue }
                    '\n' -> continue
                    in '0'..'7' -> {
                        c -= 48
                        var n = 0
                        while (n++ < 2 && peek() in 48..55) c = c * 8 + buf.get(at++) - 48
                    }
                }
            }
            out.write(c)
        }
        return out.toByteArray()
    }

    private fun hex(): ByteArray {
        val out = ByteArrayOutputStream()
        var half = -1
        at++
        while (at < end) {
            val c = buf.get(at++).toInt()
            if (c == '>'.code) break
            val h = hexOf(c)
            if (h < 0) continue
            if (half < 0) half = h else { out.write(half * 16 + h); half = -1 }
        }
        if (half >= 0) out.write(half * 16)
        return out.toByteArray()
    }

    private fun dict(refs: Boolean): PdfDict {
        val dict = PdfDict()
        if (++depth > 200) throw IOException("Too deep")
        while (true) {
            val key = next(refs)
            if (key === END || key === SHUT || key is PdfWord && (key.text == "endobj" || key.text == "stream")) {
                if (key is PdfWord && key.text == "stream") at -= 6
                break
            }
            if (key !is PdfName) continue
            val value = next(refs)
            if (value === SHUT || value === END) break
            if (value !is PdfWord) dict.its[key.text] = value
        }
        depth--
        return dict
    }

    companion object {
        val END = Any()
        private val CLOSE = PdfWord("]")
        private val SHUT = PdfWord(">>")

        fun isSpace(c: Int) = c == 32 || c == 10 || c == 13 || c == 9 || c == 12 || c == 0

        fun isPlain(c: Int) = !isSpace(c) && c != '/'.code && c != '('.code && c != ')'.code && c != '<'.code && c != '>'.code &&
            c != '['.code && c != ']'.code && c != '{'.code && c != '}'.code && c != '%'.code

        fun hexOf(c: Int): Int = when (c) {
            in 48..57 -> c - 48
            in 65..70 -> c - 55
            in 97..102 -> c - 87
            else -> -1
        }
    }
}

/**
 * A PDF: finds its objects by the lists kept in it, or where those are wrong, as in a file cut short or
 * mended by hand, by looking through all of it. A file locked against changes alone is opened as any other.
 */
internal class PdfFile(file: File) : Closeable {
    private val raf = RandomAccessFile(file, "r")
    val buf: ByteBuffer
    private val shift: Int

    /** By an object's number: where it is, or, below nought, -(the packed stream it is in * 2^20 + its place there) - 1. */
    private val places = HashMap<Int, Long>()
    private var trailer = PdfDict()
    private var rebuilt = false
    private val kept = HashMap<Int, Any?>()
    private val packs = HashMap<Int, Map<Int, Any?>>()
    private val busy = HashSet<Int>()
    private var key: ByteArray? = null
    private var aes = false
    private var plain = false
    private var wholeKey = false

    /** Whether it opens with a password only. */
    var isLocked = false
        private set

    init {
        if (raf.length() > Int.MAX_VALUE) throw IOException("Too large")
        buf = raf.channel.map(FileChannel.MapMode.READ_ONLY, 0, raf.length())
        shift = find("%PDF-", 0, minOf(buf.limit(), 4096)).coerceAtLeast(0)
        val listed = runCatching { readLists() }.getOrDefault(false)
        // The list of pages may itself be locked away
        if (listed) unlock()
        if (!listed || !isLocked && catalog() == null) rebuild()
    }

    override fun close() = raf.close()

    fun find(word: String, from: Int, to: Int): Int {
        val last = minOf(to, buf.limit()) - word.length
        var i = from.coerceAtLeast(0)
        while (i <= last) {
            var k = 0
            while (k < word.length && buf.get(i + k).toInt() == word[k].code) k++
            if (k == word.length) return i
            i++
        }
        return -1
    }

    /** Whether it is a whole file that simply has no pages. */
    val isEmpty: Boolean get() = int(dict(catalog()?.get("Pages"))?.get("Count"), -1) == 0

    private fun catalog(): PdfDict? = dict(trailer["Root"])?.takeIf { dict(it["Pages"]) != null }

    /* ---- Finding objects ---- */

    private fun readLists(): Boolean {
        var at = -1
        var i = maxOf(0, buf.limit() - 2048)
        while (true) { i = find("startxref", i, buf.limit()); if (i < 0) break; at = i; i++ }
        if (at < 0) return false
        val waiting = arrayListOf(((PdfScan(buf, at + 9).next(false) as? Double) ?: return false).toLong())
        val seen = HashSet<Long>()
        while (waiting.isNotEmpty()) {
            val from = waiting.removeAt(0)
            if (!seen.add(from)) continue
            val start = from + shift
            if (start < 0 || start >= buf.limit()) return false
            val scan = PdfScan(buf, start.toInt())
            val first = scan.next(false)
            val said: PdfDict
            if (first is PdfWord && first.text == "xref") {
                while (true) {
                    val a = scan.next(false)
                    if (a is PdfWord && a.text == "trailer") break
                    var num = (a as? Double ?: return false).toInt()
                    val count = (scan.next(false) as? Double ?: return false).toInt()
                    repeat(count) {
                        val where = scan.next(false) as? Double ?: return false
                        scan.next(false)
                        val kind = scan.next(false) as? PdfWord ?: return false
                        if (kind.text == "n" && where > 0) places.getOrPut(num) { where.toLong() + shift }
                        num++
                    }
                }
                said = scan.next(true) as? PdfDict ?: return false
                (said["XRefStm"] as? Double)?.let { waiting.add(0, it.toLong()) }
            } else {
                val stream = objectAt(start.toInt(), -1) as? PdfStream ?: return false
                said = stream.dict
                readPackedList(stream)
            }
            (said["Prev"] as? Double)?.let { waiting.add(it.toLong()) }
            for ((k, v) in said.its) trailer.its.getOrPut(k) { v }
        }
        return trailer["Root"] != null
    }

    private fun readPackedList(stream: PdfStream) {
        val wide = (stream.dict["W"] as? List<*>)?.map { (it as Double).toInt() } ?: return
        val bytes = unpack(stream, false) ?: return
        val parts = (stream.dict["Index"] as? List<*>)?.map { (it as Double).toInt() } ?: listOf(0, int(stream.dict["Size"], 0))
        var at = 0
        fun take(n: Int): Long { var v = 0L; repeat(n) { v = v shl 8 or (bytes[at++].toLong() and 255) }; return v }
        for (p in 0 until parts.size / 2) for (num in parts[p * 2] until parts[p * 2] + parts[p * 2 + 1]) {
            if (at + wide.sum() > bytes.size) return
            val kind = if (wide[0] == 0) 1 else take(wide[0])
            val a = take(wide[1])
            val b = take(wide[2])
            if (kind == 1L) places.getOrPut(num) { a + shift } else if (kind == 2L) places.getOrPut(num) { -(a shl 20 or b) - 1 }
        }
    }

    /** Looks through the whole file for objects, the last of a number being the one that counts. */
    private fun rebuild() {
        if (rebuilt) return
        rebuilt = true
        places.clear()
        kept.clear()
        packs.clear()
        val streams = ArrayList<Int>()
        val was = trailer
        trailer = PdfDict()
        var i = 0
        val end = buf.limit() - 3
        while (i < end) {
            val c = buf.get(i).toInt()
            if (c == 'o'.code && buf.get(i + 1).toInt() == 'b'.code && buf.get(i + 2).toInt() == 'j'.code && i > 3) {
                var k = i - 1
                fun back(): Int { while (k >= 0 && PdfScan.isSpace(buf.get(k).toInt())) k--; val to = k; while (k >= 0 && buf.get(k).toInt() in 48..57) k--; return to - k }
                val gen = back()
                val spaced = k >= 0 && PdfScan.isSpace(buf.get(k).toInt())
                if (gen > 0 && spaced && back() in 1..9) {
                    val num = (PdfScan(buf, k + 1).next(false) as Double).toInt()
                    places[num] = (k + 1).toLong()
                    streams.add(num)
                }
                i += 3
            } else if (c == 't'.code && find("trailer", i, i + 7) == i) {
                val said = runCatching { PdfScan(buf, i + 7).next(true) as? PdfDict }.getOrNull()
                said?.its?.forEach { (k, v) -> trailer.its[k] = v }
                i += 7
            } else i++
        }
        for ((k, v) in was.its) if (k == "Encrypt" || k == "ID") trailer.its.getOrPut(k) { v }
        for (packed in listOf(false, true)) for (num in streams.distinct()) {
            if (packed && key == null) unlock()
            // Only a glance, since most objects are of no matter here
            val at = places[num]?.toInt() ?: continue
            if (at < 0) continue
            val near = PdfScan(buf).latin(at, minOf(buf.limit(), at + 400))
            if (near.contains("/ObjStm")) {
                if (!packed) continue
                val pack = runCatching { pack(num) }.getOrNull() ?: continue
                pack.keys.forEachIndexed { place, inner -> places.getOrPut(inner) { -(num.toLong() shl 20 or place.toLong()) - 1 } }
            } else if (packed) continue
            else if (near.contains("/XRef")) (runCatching { load(num) }.getOrNull() as? PdfStream)?.dict?.its?.forEach { (k, v) -> trailer.its.getOrPut(k) { v } }
            else if (near.contains("/Catalog") && dict(trailer["Root"]) == null) trailer.its["Root"] = PdfRef(num, 0)
        }
        for ((k, v) in was.its) trailer.its.getOrPut(k) { v }
        if (catalog() == null) for (num in places.keys.toList()) {
            val one = runCatching { load(num) }.getOrNull() as? PdfDict ?: continue
            if ((one["Type"] as? PdfName)?.text == "Catalog") trailer.its["Root"] = PdfRef(num, 0)
        }
    }

    private fun objectAt(at: Int, num: Int): Any? {
        val scan = PdfScan(buf, at)
        val said = scan.next(false) as? Double ?: throw IOException("No object")
        val gen = scan.next(false) as? Double ?: throw IOException("No object")
        if ((scan.next(false) as? PdfWord)?.text != "obj" || num >= 0 && said.toInt() != num) throw IOException("No object")
        val one = scan.next(true)
        if (num >= 0) opened(one, num, gen.toInt())?.let { return it }
        if (one !is PdfDict) return if (one is PdfWord) null else one
        scan.skipSpace()
        val from = scan.at
        if ((scan.next(false) as? PdfWord)?.text != "stream") return one
        var start = from + 6
        if (start < buf.limit() && buf.get(start).toInt() == 32) while (start < buf.limit() && buf.get(start).toInt() == 32) start++
        if (start < buf.limit() && buf.get(start).toInt() == 13) start++
        if (start < buf.limit() && buf.get(start).toInt() == 10) start++
        var length = int(one["Length"], -1)
        val ends = if (length >= 0 && start + length.toLong() <= buf.limit()) {
            val after = PdfScan(buf, start + length)
            after.skipSpace()
            find("endstream", after.at, after.at + 9) == after.at || find("endobj", after.at, after.at + 6) == after.at
        } else false
        if (!ends) {
            var to = find("endstream", start, buf.limit())
            if (to < 0) to = buf.limit()
            length = to - start
        }
        return PdfStream(one, buf, start, length, said.toInt(), gen.toInt())
    }

    /** Opens the strings within a locked file's object, and gives it back only if it is itself one. */
    private fun opened(one: Any?, num: Int, gen: Int): Any? {
        if (key == null || plain) return null
        fun open(it: Any?): Any? = when (it) {
            is ByteArray -> runCatching { decrypt(it, num, gen) }.getOrDefault(it)
            is List<*> -> it.map { inner -> open(inner) }
            is PdfDict -> { for (k in it.its.keys.toList()) it.its[k] = open(it.its[k]); it }
            else -> it
        }
        val now = open(one)
        return if (one is PdfDict) null else now.takeIf { it is ByteArray || it is List<*> }
    }

    private fun load(num: Int): Any? {
        val place = places[num] ?: return null
        if (place < 0) {
            val packed = -(place + 1)
            return pack((packed shr 20).toInt())[num]
        }
        return objectAt(place.toInt(), num)
    }

    /** The objects packed together in the stream [num], by their numbers. */
    private fun pack(num: Int): Map<Int, Any?> = packs.getOrPut(num) {
        val stream = objectAt((places[num] ?: throw IOException("No pack")).toInt(), num) as? PdfStream ?: throw IOException("No pack")
        val bytes = ByteBuffer.wrap(unpack(stream) ?: throw IOException("No pack"))
        val head = PdfScan(bytes)
        val first = int(stream.dict["First"], 0)
        val list = ArrayList<IntArray>()
        for (i in 0 until int(stream.dict["N"], 0)) list.add(intArrayOf((head.next(false) as? Double ?: break).toInt(), (head.next(false) as? Double ?: break).toInt()))
        val all = LinkedHashMap<Int, Any?>()
        for ((n, at) in list) if (first + at < bytes.limit()) all[n] = runCatching { PdfScan(bytes, first + at).next(true) }.getOrNull().takeIf { it !is PdfWord && it !== PdfScan.END }
        all
    }

    /** [one] itself, or what it points to. */
    fun of(one: Any?): Any? {
        var now = one
        var turns = 0
        while (now is PdfRef && turns++ < 20) {
            val num = now.num
            if (num in kept) { now = kept[num]; continue }
            if (!busy.add(num)) return null
            now = try {
                try { load(num) } catch (e: Exception) { if (rebuilt) null else { rebuild(); runCatching { load(num) }.getOrNull() } }
            } finally { busy.remove(num) }
            if (kept.size > 5000) { kept.clear(); packs.clear() }
            kept[num] = now
        }
        return if (now is PdfRef) null else now
    }

    fun dict(one: Any?): PdfDict? = when (val it = of(one)) { is PdfDict -> it; is PdfStream -> it.dict; else -> null }
    fun stream(one: Any?): PdfStream? = of(one) as? PdfStream
    fun list(one: Any?): List<Any?>? = of(one) as? List<Any?>
    fun name(one: Any?): String? = (of(one) as? PdfName)?.text
    fun num(one: Any?, other: Double): Double = of(one) as? Double ?: other
    fun int(one: Any?, other: Int): Int = (of(one) as? Double)?.toInt() ?: other

    /** Each page, with what it takes from those it stands under. */
    fun pages(): Sequence<PdfDict> = sequence {
        val seen = HashSet<Any>()
        var any = false
        suspend fun SequenceScope<PdfDict>.walk(node: Any?, above: PdfDict?, depth: Int) {
            if (depth > 60 || node is PdfRef && !seen.add(node)) return
            val one = dict(node) ?: return
            if (above != null) for (k in HANDED_DOWN) if (one[k] == null && above[k] != null) one.its[k] = above[k]
            if (above != null) dict(one["Resources"])?.let { its -> if (its["Font"] == null) dict(above["Resources"])?.get("Font")?.let { its.its["Font"] = it } }
            val kids = list(one["Kids"])
            if (kids != null && name(one["Type"]) != "Page") for (kid in kids) walk(kid, one, depth + 1)
            else if (one["Contents"] != null || name(one["Type"]) == "Page") { any = true; yield(one) }
        }
        walk(catalog()?.get("Pages"), null, 0)
        if (!any) {
            rebuild()
            walk(catalog()?.get("Pages"), null, 0)
            if (!any) for (num in places.keys.sorted()) {
                val one = of(PdfRef(num, 0)) as? PdfDict ?: continue
                if (name(one["Type"]) == "Page") yield(one)
            }
        }
    }

    /* ---- Unpacking ---- */

    /** The bytes of [stream] as they were before they were packed, or null for a picture's. */
    fun unpack(stream: PdfStream, locked: Boolean = true): ByteArray? {
        var bytes = ByteArray(stream.length)
        val from = stream.from.duplicate()
        from.position(stream.start)
        from.get(bytes)
        val filters = when (val f = of(stream.dict["Filter"] ?: stream.dict["F"])) { is PdfName -> listOf(f.text); is List<*> -> f.mapNotNull { name(it) }; else -> emptyList() }
        val how = of(stream.dict["DecodeParms"] ?: stream.dict["DP"])
        if (locked && key != null && !plain && name(stream.dict["Type"]) != "XRef" && filters.firstOrNull() != "Crypt") bytes = decrypt(bytes, stream.num, stream.gen)
        filters.forEachIndexed { i, filter ->
            val parms = if (how is List<*>) dict(how.getOrNull(i)) else if (i == 0 || filters.size == 1) how as? PdfDict else null
            bytes = when (filter) {
                "FlateDecode", "Fl" -> predicted(inflate(bytes), parms)
                "LZWDecode", "LZW" -> predicted(lzw(bytes, int(parms?.get("EarlyChange"), 1)), parms)
                "ASCII85Decode", "A85" -> ascii85(bytes)
                "ASCIIHexDecode", "AHx" -> asciiHex(bytes)
                "RunLengthDecode", "RL" -> runs(bytes)
                "Crypt" -> bytes
                else -> return null
            }
        }
        return bytes
    }

    private fun inflate(bytes: ByteArray): ByteArray {
        // Without its check at the end, which some files have wrong
        var broke = false
        fun go(from: Int, size: Int): ByteArray {
            val out = ByteArrayOutputStream(bytes.size * 3 + 64)
            val inflater = Inflater(true)
            broke = false
            try {
                inflater.setInput(bytes, from, bytes.size - from)
                val block = ByteArray(size)
                while (!inflater.finished()) {
                    val n = inflater.inflate(block)
                    if (n == 0 && (inflater.needsInput() || inflater.needsDictionary())) break
                    out.write(block, 0, n)
                    if (out.size() > MOST) break
                }
            } catch (_: Exception) {
                broke = true
            } finally {
                inflater.end()
            }
            return out.toByteArray()
        }
        var from = 0
        while (from < bytes.size && from < 4 && (bytes[from].toInt() == 10 || bytes[from].toInt() == 13)) from++
        if (bytes.size < from + 3) return ByteArray(0)
        for (start in intArrayOf(from + 2, from)) {
            var out = go(start, 16384)
            // All that came before the broken part is kept, and a block that breaks is lost whole
            if (broke) out = go(start, 16)
            if (out.isNotEmpty()) return out
        }
        return ByteArray(0)
    }

    private fun predicted(bytes: ByteArray, parms: PdfDict?): ByteArray {
        val kind = int(parms?.get("Predictor"), 1)
        if (kind < 2) return bytes
        val colors = int(parms?.get("Colors"), 1).coerceIn(1, 32)
        val bits = int(parms?.get("BitsPerComponent"), 8).coerceIn(1, 16)
        val row = (int(parms?.get("Columns"), 1).coerceAtLeast(1) * colors * bits + 7) / 8
        val back = maxOf(1, colors * bits / 8)
        if (kind == 2) {
            if (bits == 8) for (i in bytes.indices) if (i % row >= back) bytes[i] = (bytes[i] + bytes[i - back]).toByte()
            return bytes
        }
        val out = ByteArray((bytes.size + row) / (row + 1) * row)
        var from = 0
        var to = 0
        while (from < bytes.size) {
            val how = bytes[from++].toInt()
            for (k in 0 until row) {
                if (from >= bytes.size) return out.copyOf(to)
                val left = if (k >= back) out[to - back].toInt() and 255 else 0
                val up = if (to >= row) out[to - row].toInt() and 255 else 0
                val corner = if (k >= back && to >= row) out[to - row - back].toInt() and 255 else 0
                val add = when (how) {
                    1 -> left
                    2 -> up
                    3 -> (left + up) / 2
                    4 -> {
                        val p = left + up - corner
                        val a = Math.abs(p - left)
                        val b = Math.abs(p - up)
                        val c = Math.abs(p - corner)
                        if (a <= b && a <= c) left else if (b <= c) up else corner
                    }
                    else -> 0
                }
                out[to++] = (bytes[from++] + add).toByte()
            }
        }
        return out.copyOf(to)
    }

    private fun lzw(bytes: ByteArray, early: Int): ByteArray {
        val out = ByteArrayOutputStream()
        val table = arrayOfNulls<ByteArray>(4097)
        for (i in 0..255) table[i] = byteArrayOf(i.toByte())
        var size = 258
        var wide = 9
        var held = 0
        var bits = 0
        var last: ByteArray? = null
        for (b in bytes) {
            held = held shl 8 or (b.toInt() and 255)
            bits += 8
            if (bits < wide) continue
            bits -= wide
            val code = held shr bits and ((1 shl wide) - 1)
            held = held and ((1 shl bits) - 1)
            if (code == 257) break
            if (code == 256) { size = 258; wide = 9; last = null; continue }
            val was = last
            val now = if (code < size) table[code] ?: break else if (was != null) was + was[0] else break
            out.write(now)
            if (was != null && size < 4096) table[size++] = was + now[0]
            last = now
            wide = if (size + early >= 2048) 12 else if (size + early >= 1024) 11 else if (size + early >= 512) 10 else 9
            if (out.size() > MOST) break
        }
        return out.toByteArray()
    }

    private fun ascii85(bytes: ByteArray): ByteArray {
        val out = ByteArrayOutputStream()
        var n = 0
        var v = 0L
        for (b in bytes) {
            val c = b.toInt() and 255
            if (c == '~'.code) break
            if (c == 'z'.code && n == 0) { repeat(4) { out.write(0) }; continue }
            if (c !in 33..117) continue
            v = v * 85 + (c - 33)
            if (++n == 5) { for (s in 24 downTo 0 step 8) out.write((v shr s).toInt()); n = 0; v = 0 }
        }
        if (n > 1) {
            for (i in n until 5) v = v * 85 + 84
            for (i in 0 until n - 1) out.write((v shr (24 - i * 8)).toInt())
        }
        return out.toByteArray()
    }

    private fun asciiHex(bytes: ByteArray): ByteArray = PdfScan(ByteBuffer.wrap(byteArrayOf('<'.code.toByte()) + bytes)).next(false) as? ByteArray ?: ByteArray(0)

    private fun runs(bytes: ByteArray): ByteArray {
        val out = ByteArrayOutputStream()
        var i = 0
        while (i < bytes.size) {
            val n = bytes[i++].toInt() and 255
            if (n == 128) break
            if (n < 128) { val to = minOf(bytes.size, i + n + 1); out.write(bytes, i, to - i); i = to }
            else if (i < bytes.size) { repeat(257 - n) { out.write(bytes[i].toInt()) }; i++ }
        }
        return out.toByteArray()
    }

    /* ---- Files locked against changes, which open with no password ---- */

    private fun unlock() {
        val said = dict(trailer["Encrypt"]) ?: return
        // What was read before the key was known may have been read wrong
        packs.clear()
        kept.clear()
        val version = int(said["V"], 0)
        val revision = int(said["R"], 0)
        val owner = of(said["O"]) as? ByteArray
        val user = of(said["U"]) as? ByteArray
        if (name(said["Filter"]) != "Standard" || owner == null || user == null || version !in setOf(1, 2, 4, 5)) { isLocked = true; return }
        var length = int(said["Length"], 40)
        if (length < 40) length *= 8
        if (version >= 4) {
            val filter = dict(dict(said["CF"])?.get(name(said["StmF"]) ?: "Identity"))
            when (name(filter?.get("CFM"))) { "AESV2", "AESV3" -> aes = true; "V2" -> {}; else -> plain = true }
            if (version == 4) length = 128
        }
        if (version == 1) length = 40
        if (version == 5) {
            val sealed = of(said["UE"]) as? ByteArray
            if (user.size < 48 || sealed == null || sealed.size < 32) { isLocked = true; return }
            if (!hash5(user.copyOfRange(32, 40), revision).contentEquals(user.copyOf(32))) { isLocked = true; return }
            wholeKey = true
            key = cbc(hash5(user.copyOfRange(40, 48), revision), ByteArray(16), sealed.copyOf(32), Cipher.DECRYPT_MODE)
        } else {
            val id = (list(trailer["ID"])?.firstOrNull()?.let { of(it) } as? ByteArray) ?: ByteArray(0)
            val md = MessageDigest.getInstance("MD5")
            md.update(PADDING)
            md.update(owner.copyOf(32))
            val may = num(said["P"], 0.0).toLong().toInt()
            for (s in 0..24 step 8) md.update((may shr s).toByte())
            md.update(id)
            if (revision >= 4 && of(said["EncryptMetadata"]) == false) md.update(byteArrayOf(-1, -1, -1, -1))
            val n = if (revision >= 3) length / 8 else 5
            var hash = md.digest()
            if (revision >= 3) repeat(50) { hash = MessageDigest.getInstance("MD5").digest(hash.copyOf(n)) }
            val its = hash.copyOf(n)
            val good = if (revision >= 3) {
                val m = MessageDigest.getInstance("MD5")
                m.update(PADDING)
                var check = rc4(its, m.digest(id))
                for (i in 1..19) check = rc4(ByteArray(n) { (its[it].toInt() xor i).toByte() }, check)
                check.contentEquals(user.copyOf(16))
            } else rc4(its, PADDING).contentEquals(user.copyOf(32))
            if (!good) { isLocked = true; return }
            key = its
        }
    }

    private fun hash5(salt: ByteArray, revision: Int): ByteArray {
        var k = MessageDigest.getInstance("SHA-256").digest(salt)
        if (revision < 6) return k
        var i = 0
        while (true) {
            val block = ByteArray(k.size * 64) { k[it % k.size] }
            val e = cbc(k.copyOf(16), k.copyOfRange(16, 32), block, Cipher.ENCRYPT_MODE)
            var sum = 0
            for (n in 0 until 16) sum += e[n].toInt() and 255
            k = MessageDigest.getInstance(arrayOf("SHA-256", "SHA-384", "SHA-512")[sum % 3]).digest(e)
            if (++i >= 64 && (e[e.size - 1].toInt() and 255) <= i - 32) return k.copyOf(32)
        }
    }

    private fun cbc(key: ByteArray, iv: ByteArray, bytes: ByteArray, mode: Int, from: Int = 0): ByteArray {
        val cipher = Cipher.getInstance("AES/CBC/NoPadding")
        cipher.init(mode, SecretKeySpec(key, "AES"), IvParameterSpec(iv))
        return cipher.doFinal(bytes, from, (bytes.size - from) / 16 * 16)
    }

    fun decrypt(bytes: ByteArray, num: Int, gen: Int): ByteArray {
        val whole = key ?: return bytes
        val its = if (wholeKey) whole else {
            val md = MessageDigest.getInstance("MD5")
            md.update(whole)
            md.update(byteArrayOf(num.toByte(), (num shr 8).toByte(), (num shr 16).toByte(), gen.toByte(), (gen shr 8).toByte()))
            if (aes) md.update("sAlT".toByteArray())
            md.digest().copyOf(minOf(16, whole.size + 5))
        }
        if (!aes) return rc4(its, bytes)
        if (bytes.size < 32) return ByteArray(0)
        val out = cbc(its, bytes.copyOf(16), bytes, Cipher.DECRYPT_MODE, 16)
        val pad = out[out.size - 1].toInt()
        return if (pad in 1..16) out.copyOf(out.size - pad) else out
    }

    private fun rc4(key: ByteArray, bytes: ByteArray): ByteArray {
        val s = IntArray(256) { it }
        var j = 0
        for (i in 0..255) { j = (j + s[i] + key[i % key.size]) and 255; val t = s[i]; s[i] = s[j]; s[j] = t }
        var a = 0
        var b = 0
        return ByteArray(bytes.size) {
            a = (a + 1) and 255
            b = (b + s[a]) and 255
            val t = s[a]; s[a] = s[b]; s[b] = t
            (bytes[it].toInt() xor s[(s[a] + s[b]) and 255]).toByte()
        }
    }

    private companion object {
        /** A stream that comes to more is one made to fill the memory. */
        const val MOST = 200_000_000
        val HANDED_DOWN = arrayOf("Resources", "MediaBox", "CropBox", "Rotate")
        val PADDING = intArrayOf(
            0x28, 0xBF, 0x4E, 0x5E, 0x4E, 0x75, 0x8A, 0x41, 0x64, 0x00, 0x4E, 0x56, 0xFF, 0xFA, 0x01, 0x08,
            0x2E, 0x2E, 0x00, 0xB6, 0xD0, 0x68, 0x3E, 0x80, 0x2F, 0x0C, 0xA9, 0xFE, 0x64, 0x53, 0x69, 0x7A
        ).map { it.toByte() }.toByteArray()
    }
}
