package com.solomonj.omnidoc.text

import java.io.ByteArrayInputStream
import java.io.Closeable
import java.io.File
import java.io.IOException
import java.io.RandomAccessFile
import java.util.Locale
import java.util.zip.ZipInputStream

/** A compound file, the small file system Office 97 to 2003 keeps a document in. Reads only what is asked for. */
internal class OleFile(file: File) : Closeable {
    private val from = RandomAccessFile(file, "r")
    private val length = from.length()
    private val sector: Int
    private val fat: IntArray
    private val smallFat: IntArray
    private val smallFrom: Int
    private var small: ByteArray? = null
    private val smallStart: Int
    private val smallSize: Long
    private val entries = HashMap<String, Entry>()

    private class Entry(val start: Int, val size: Long)

    init {
        val head = ByteArray(512)
        from.readFully(head)
        sector = 1 shl head.u16(30).coerceIn(7, 16)
        smallFrom = head.i32(56)
        val most = (length / sector + 1).toInt()
        val fatAt = ArrayList<Int>()
        for (i in 0 until 109) head.i32(76 + i * 4).let { if (it >= 0) fatAt.add(it) }
        var more = head.i32(68)
        var turns = 0
        while (more >= 0 && turns++ < most) {
            val block = block(more) ?: break
            for (i in 0 until sector / 4 - 1) block.i32(i * 4).let { if (it >= 0) fatAt.add(it) }
            more = block.i32(sector - 4)
        }
        fat = table(fatAt)
        smallFat = table(chain(head.i32(60), fat))
        val folder = chain(head.i32(48), fat).mapNotNull { block(it) }
        val each = sector / 128
        fun entry(n: Int): ByteArray? = folder.getOrNull(n / each)?.copyOfRange(n % each * 128, n % each * 128 + 128)
        val root = entry(0) ?: throw IOException("No root")
        smallStart = root.i32(116)
        smallSize = root.i32(120).toLong() and 0xFFFFFFFFL
        // Only what lies at the top: a file set within this one has streams of the same names
        val seen = HashSet<Int>()
        val waiting = arrayListOf(root.i32(76))
        while (waiting.isNotEmpty()) {
            val n = waiting.removeAt(waiting.size - 1)
            if (n < 0 || !seen.add(n)) continue
            val one = entry(n) ?: continue
            val name = String(one, 0, (one.u16(64) - 2).coerceIn(0, 62), Charsets.UTF_16LE)
            if (one[66].toInt() == 2) entries[name.lowercase(Locale.ROOT)] = Entry(one.i32(116), one.i32(120).toLong() and 0xFFFFFFFFL)
            waiting.add(one.i32(68))
            waiting.add(one.i32(72))
        }
    }

    fun has(name: String) = entries.containsKey(name.lowercase(Locale.ROOT))

    fun stream(name: String): ByteArray? {
        val entry = entries[name.lowercase(Locale.ROOT)] ?: return null
        val size = minOf(entry.size, length, MOST).toInt()
        if (entry.size >= smallFrom) return read(entry.start, size)
        val all = small ?: read(smallStart, minOf(smallSize, length, MOST).toInt()).also { small = it }
        val out = ByteArray(size)
        var at = 0
        for (n in chain(entry.start, smallFat)) {
            if (at >= size) break
            val count = minOf(64, size - at)
            if (n * 64L + count > all.size) break
            all.copyInto(out, at, n * 64, n * 64 + count)
            at += count
        }
        return out
    }

    override fun close() = from.close()

    private fun read(start: Int, size: Int): ByteArray {
        val out = ByteArray(size)
        var at = 0
        for (n in chain(start, fat)) {
            if (at >= size) break
            val place = (n + 1L) * sector
            val count = minOf(sector.toLong(), (size - at).toLong(), length - place).toInt()
            if (count <= 0) break
            from.seek(place)
            from.readFully(out, at, count)
            at += count
        }
        return out
    }

    private fun block(n: Int): ByteArray? {
        val place = (n + 1L) * sector
        if (n < 0 || place >= length) return null
        val out = ByteArray(sector)
        from.seek(place)
        from.readFully(out, 0, minOf(sector.toLong(), length - place).toInt())
        return out
    }

    private fun chain(start: Int, table: IntArray): List<Int> {
        val all = ArrayList<Int>()
        var n = start
        while (n >= 0 && n < table.size && all.size <= table.size) {
            all.add(n)
            n = table[n]
        }
        return all
    }

    private fun table(at: List<Int>): IntArray {
        val all = IntArray(at.size * (sector / 4)) { -1 }
        for ((i, n) in at.withIndex()) {
            val block = block(n) ?: continue
            for (j in 0 until sector / 4) all[i * (sector / 4) + j] = block.i32(j * 4)
        }
        return all
    }

    private companion object {
        const val MOST = 256_000_000L
    }
}

/**
 * The words that old drawings keep among a shape's properties, from the records in [from] until [to]:
 * WordArt's, and those of SmartArt, whose newer form is packed there whole. The words of any other
 * shape's newer form are added to [newer], for a program that leaves them blank in the older one.
 */
internal fun readArt(data: ByteArray, from: Int, to: Int, out: TextOut, newer: MutableList<String>? = null) {
    var at = from
    while (at + 8 <= to) {
        val head = data.u16(at)
        val type = data.u16(at + 2)
        val size = data.i32(at + 4)
        val start = at + 8
        val end = if (size < 0 || start + size.toLong() > to) to else start + size
        if (type == 0xF00B || type == 0xF121 || type == 0xF122) {
            val count = head shr 4
            var more = start + count * 6
            for (i in 0 until count) {
                val p = start + i * 6
                if (p + 6 > end) break
                val id = data.u16(p)
                if (id and 0x8000 == 0) continue
                val n = data.i32(p + 2)
                if (n < 0 || more + n.toLong() > end) break
                if (id and 0x3FFF == 0xC0) {
                    out.add(String(data, more, n, Charsets.UTF_16LE).trimEnd('\u0000'))
                    out.line()
                } else if (id and 0x3FFF == 0x3A9) {
                    readPacked(data, more, n, out, newer)
                }
                more += n
            }
        }
        at = if (head and 15 == 15) start else end
    }
}

private fun readPacked(data: ByteArray, from: Int, size: Int, out: TextOut, newer: MutableList<String>?) {
    try {
        val zip = ZipInputStream(ByteArrayInputStream(data, from, size))
        while (true) {
            val entry = zip.nextEntry ?: return
            if (entry.name.contains("diagrams/data")) {
                readOffice(XmlScan(zip), out)
                out.line()
            } else if (newer != null && (entry.name.endsWith("shapexml.xml") || entry.name.endsWith("e2oDoc.xml"))) {
                val words = TextOut(MOST_WORDS)
                readOffice(XmlScan(zip), words)
                newer.add(words.finish())
            }
        }
    } catch (_: IOException) {
        // A broken package loses its own words only
    } catch (_: TextFull) {
        if (out.isFull) throw TextFull()
    }
}

private const val MOST_WORDS = 200_000
