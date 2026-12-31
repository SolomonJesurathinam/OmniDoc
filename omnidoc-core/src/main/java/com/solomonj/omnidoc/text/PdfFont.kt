package com.solomonj.omnidoc.text

import java.io.InputStream
import java.nio.ByteBuffer

/** The letters by the names fonts give them. */
internal object PdfNames {
    /** The names a compact font leaves out, as every reader knows them. */
    val known: List<String>
    private val letters = HashMap<String, String>(9000)

    init {
        val lines = PdfNames::class.java.classLoader!!.getResourceAsStream("omnidoc/letters.txt")!!.bufferedReader(Charsets.US_ASCII).readLines()
        known = lines[1].split(' ')
        for (i in 2 until lines.size) {
            val at = lines[i].indexOf(';')
            if (at > 0) letters[lines[i].substring(0, at)] = lines[i].substring(at + 1).split(' ').joinToString("") { String(Character.toChars(it.toInt(16))) }
        }
    }

    /** The name of an ornament, which other fonts use for shapes of their own. */
    fun ornament(name: String): String? = letters["*$name"]

    fun of(name: String): String? {
        letters[name]?.let { return it }
        if (name == ".notdef") return null
        val dot = name.indexOf('.')
        if (dot > 0) return of(name.substring(0, dot))
        if ('_' in name) return name.split('_').map { of(it) ?: return null }.joinToString("")
        if (name.startsWith("uni") && name.length >= 7) hex(name.substring(3, 7))?.let { return it }
        if (name.startsWith("u") && name.length in 5..7) hex(name.substring(1))?.let { return it }
        return null
    }

    private fun hex(text: String): String? {
        val n = text.toIntOrNull(16) ?: return null
        return if (n in 1..0x10FFFF && n !in 0xD800..0xDFFF) String(Character.toChars(n)) else null
    }
}

/** What the codes of a font stand for: numbers of its shapes, or letters. */
internal class PdfMap {
    /** Three to each: how many bytes, the lowest and the highest. */
    private val spaces = ArrayList<IntArray>()
    private val ranges = ArrayList<IntArray>()
    private var starts = IntArray(0)
    private val texts = HashMap<Int, String>()
    private var above: PdfMap? = null
    var vertical = false
        private set
    val hasTexts: Boolean get() = texts.isNotEmpty() || above?.hasTexts == true

    fun textOf(code: Int): String? = texts[code] ?: above?.textOf(code)

    /** The code that stands for [text], or -1. */
    fun codeOf(text: String): Int = texts.entries.firstOrNull { it.value == text }?.key ?: -1

    fun shapeOf(code: Int): Int {
        val s = starts
        var i = s.binarySearch(code)
        if (i < 0) i = -i - 2
        // One within another may come first
        var turns = 0
        while (i >= 0 && turns++ < 4) { val r = ranges[i]; if (code <= r[1]) return r[2] + code - r[0]; i-- }
        return above?.shapeOf(code) ?: -1
    }

    private fun allSpaces(): List<IntArray> = spaces.ifEmpty { above?.allSpaces() ?: spaces }

    /** How many bytes the code at [at] takes. */
    fun lengthAt(bytes: ByteArray, at: Int): Int {
        val all = allSpaces()
        if (all.isEmpty()) return 2
        var code = 0
        for (n in 1..4) {
            if (at + n > bytes.size) break
            code = code shl 8 or (bytes[at + n - 1].toInt() and 255)
            for (s in all) if (s[0] == n && (0 until n).all { k -> val sh = k * 8; (code shr sh and 255) in (s[1] shr sh and 255)..(s[2] shr sh and 255) }) return n
        }
        return all.minOf { it[0] }
    }

    /* ---- As written in a PDF ---- */

    fun read(bytes: ByteArray): PdfMap {
        val scan = PdfScan(ByteBuffer.wrap(bytes))
        var last: Any? = null
        var room = 100_000
        while (true) {
            val one = scan.next(false)
            if (one === PdfScan.END) return sorted()
            if (one is PdfWord) when (one.text) {
                "usecmap" -> (last as? PdfName)?.let { above = known(it.text) }
                "begincodespacerange" -> pairs(scan) { a, b -> spaces.add(intArrayOf(a.size, int(a), int(b))) }
                "begincidchar" -> while (true) {
                    val code = scan.next(false) as? ByteArray ?: break
                    val to = (scan.next(false) as? Double ?: break).toInt()
                    ranges.add(intArrayOf(int(code), int(code), to))
                }
                "begincidrange" -> while (true) {
                    val a = scan.next(false) as? ByteArray ?: break
                    val b = scan.next(false) as? ByteArray ?: break
                    ranges.add(intArrayOf(int(a), int(b), (scan.next(false) as? Double ?: break).toInt()))
                }
                "beginbfchar" -> while (true) {
                    val code = scan.next(false) as? ByteArray ?: break
                    letters(scan.next(false))?.let { texts[int(code)] = it }
                }
                "beginbfrange" -> while (true) {
                    val a = int(scan.next(false) as? ByteArray ?: break)
                    val b = int(scan.next(false) as? ByteArray ?: break)
                    val to = scan.next(false)
                    if (to is List<*>) to.forEachIndexed { i, it -> if (a + i <= b) letters(it)?.let { t -> texts[a + i] = t } }
                    else {
                        val first = letters(to) ?: continue
                        if (first.isEmpty()) continue
                        for (code in a..b) {
                            if (room-- < 0) break
                            texts[code] = if (code == a) first else first.dropLast(1) + (first.last() + (code - a))
                        }
                    }
                }
                "def" -> {}
            }
            if (last is PdfName && last.text == "WMode" && one == 1.0) vertical = true
            last = one
        }
    }

    private inline fun pairs(scan: PdfScan, each: (ByteArray, ByteArray) -> Unit) {
        while (true) each(scan.next(false) as? ByteArray ?: return, scan.next(false) as? ByteArray ?: return)
    }

    private fun int(b: ByteArray): Int { var n = 0; for (x in b) n = n shl 8 or (x.toInt() and 255); return n }

    private fun letters(one: Any?): String? = when (one) {
        is ByteArray -> if (one.size == 1) (one[0].toInt() and 255).toChar().toString() else String(one, Charsets.UTF_16BE)
        is PdfName -> PdfNames.of(one.text)
        else -> null
    }

    /* ---- As packed by PDF.js, for the sets of letters a PDF only names ---- */

    private fun unpack(from: InputStream): PdfMap {
        val b = from.use { it.readBytes() }
        var at = 1
        vertical = b[0].toInt() and 1 != 0
        fun number(): Long { var n = 0L; while (true) { val x = b[at++].toInt(); n = n shl 7 or (x and 127).toLong(); if (x and 128 == 0) return n } }
        fun signed(): Long { val n = number(); return if (n and 1 != 0L) (n ushr 1).inv() else n ushr 1 }
        fun whole(size: Int): Long { var n = 0L; repeat(size) { n = n shl 8 or (b[at++].toLong() and 255) }; return n }
        fun word(n: Long, size: Int): String = String(ByteArray(maxOf(2, size)) { i -> (n shr ((maxOf(2, size) - 1 - i) * 8)).toByte() }, Charsets.UTF_16BE)
        while (at < b.size) {
            val head = b[at++].toInt() and 255
            val type = head shr 5
            if (type == 7) {
                val said = StringBuilder()
                val n = number()
                for (i in 0 until n) said.append(number().toInt().toChar())
                if (head and 31 == 1) above = known(said.toString())
                continue
            }
            val follows = head and 16 != 0
            val size = (head and 15) + 1
            val key = if (type >= 4) 2 else size
            val count = number()
            var end = -1L
            var to = 0L
            for (i in 0 until count) {
                var start: Long
                if (type == 2 || type == 4) {
                    start = if (i == 0L) whole(key) else end + 1 + if (follows) 0 else number()
                    end = start
                } else {
                    start = if (i == 0L) whole(key) else end + 1 + if (follows && type != 0 && type != 1) 0 else number()
                    end = start + number()
                }
                when (type) {
                    0 -> spaces.add(intArrayOf(size, start.toInt(), end.toInt()))
                    1 -> number()
                    2 -> { to = if (i == 0L) number() else signed() + to + 1; ranges.add(intArrayOf(start.toInt(), start.toInt(), to.toInt())) }
                    3 -> ranges.add(intArrayOf(start.toInt(), end.toInt(), number().toInt()))
                    4 -> { to = if (i == 0L) whole(size) else to + 1 + signed(); texts[start.toInt()] = word(to, size) }
                    5 -> { to = whole(size); for (code in start..end) texts[code.toInt()] = word(to + code - start, size) }
                }
            }
        }
        return sorted()
    }

    /** Once and for all, since the known maps are read by many at a time. */
    private fun sorted(): PdfMap {
        ranges.sortBy { it[0] }
        starts = IntArray(ranges.size) { ranges[it][0] }
        return this
    }

    companion object {
        /** Where the packed maps are had from, by name. They are the ones the viewer page has. */
        var source: (String) -> InputStream? = { PdfMap::class.java.classLoader?.getResourceAsStream("assets/omnidoc/viewer/lib/cmaps/$it.bcmap") }

        private val read = HashMap<String, PdfMap?>()

        fun known(name: String): PdfMap? = synchronized(read) {
            if (name in read) return read[name]
            if (read.size > 6) read.clear()
            // Set down first, against one that names itself
            read[name] = null
            val map = if (name.any { !it.isLetterOrDigit() && it != '-' }) null else runCatching { source(name)?.let { PdfMap().unpack(it) } }.getOrNull()
            read[name] = map
            map
        }
    }
}

/** A font of a PDF: what its codes stand for and how far each takes the line on, in parts of the letter's size. */
internal class PdfFont(private val file: PdfFile, private val dict: PdfDict) {
    private val type = file.name(dict["Subtype"])
    private val base = file.name(dict["BaseFont"]).orEmpty().substringAfter('+')
    private val isWide = type == "Type0"
    private val under: PdfDict? = if (isWide) file.dict(file.list(dict["DescendantFonts"])?.firstOrNull() ?: dict["DescendantFonts"]) else null
    private val said = file.dict((under ?: dict)["FontDescriptor"])
    private val toLetters: PdfMap?
    private val codes: PdfMap?
    /** Whether a code is its letter's own number in Unicode. */
    private val isUnicode: Boolean
    private val cjk: String?
    private val widths = HashMap<Int, Double>()
    private var other = 0.0
    private val names = arrayOfNulls<String>(256)
    private val texts = arrayOfNulls<String>(256)
    val isVertical: Boolean

    /** What the font itself says its shapes are, had only where the PDF does not say. */
    private val shapes: PdfShapes? by lazy {
        val from = said ?: return@lazy null
        val key = listOf("FontFile2", "FontFile3", "FontFile").firstOrNull { file.stream(from[it]) != null } ?: return@lazy null
        val bytes = file.unpack(file.stream(from[key])!!) ?: return@lazy null
        runCatching { PdfShapes(bytes) }.getOrNull()
    }

    private val shapeNumbers: ByteArray? by lazy { file.stream(under?.get("CIDToGIDMap"))?.let { file.unpack(it) } }

    /** How tall its letters are and how wide its units, which a font of drawings says for itself. */
    val height: Double
    private val unit: Double

    init {
        val map = file.of(dict["ToUnicode"])
        var letters: PdfMap? = null
        var same = false
        if (map is PdfStream) letters = file.unpack(map)?.let { runCatching { PdfMap().read(it) }.getOrNull() }?.takeIf { it.hasTexts }
        else if (map is PdfName) same = map.text.startsWith("Identity")
        toLetters = letters

        var tall = 1.0
        var one = 0.001
        if (type == "Type3") {
            val m = file.list(dict["FontMatrix"])
            one = Math.abs(file.num(m?.getOrNull(0), 0.001)).takeIf { it > 0 } ?: 0.001
            val box = file.list(dict["FontBBox"])
            val high = Math.abs(file.num(box?.getOrNull(3), 0.0) - file.num(box?.getOrNull(1), 0.0)) * Math.abs(file.num(m?.getOrNull(3), 0.001))
            // Many say no true height
            val wide = file.list(dict["Widths"])?.map { file.num(it, 0.0) * one }?.filter { it > 0 }.orEmpty().let { if (it.isEmpty()) 0.0 else it.average() }
            tall = if (high > wide && high < wide * 8 || high > 0 && wide == 0.0) high else if (wide > 0) wide * 1.6 else 1.0
        }
        height = tall
        unit = one

        if (isWide) {
            val how = file.of(dict["Encoding"])
            val name = (how as? PdfName)?.text ?: file.name((how as? PdfStream)?.dict?.get("CMapName")).orEmpty()
            codes = when {
                how is PdfStream -> file.unpack(how)?.let { runCatching { PdfMap().read(it) }.getOrNull() }
                name.startsWith("Identity") || name.isEmpty() -> null
                else -> PdfMap.known(name)
            }
            isVertical = name.endsWith("-V") || codes?.vertical == true
            isUnicode = same || name.contains("UCS2") || name.contains("UTF16")
            val order = (file.of(file.dict(under?.get("CIDSystemInfo"))?.get("Ordering")) as? ByteArray)?.toString(Charsets.ISO_8859_1)
            cjk = order?.takeIf { it in setOf("Japan1", "GB1", "CNS1", "Korea1") } ?: when {
                name.startsWith("GB") || name.startsWith("UniGB") -> "GB1"
                name.startsWith("UniJIS") || name.contains("RKSJ") || name in setOf("H", "V", "EUC-H", "EUC-V") -> "Japan1"
                name.startsWith("KSC") || name.startsWith("UniKS") -> "Korea1"
                name.contains("B5") || name.startsWith("UniCNS") || name.startsWith("CNS") -> "CNS1"
                else -> null
            }
            other = file.num(under?.get("DW"), 1000.0) * unit
            file.list(under?.get("W"))?.let { w ->
                var i = 0
                while (i + 1 < w.size) {
                    val a = file.int(w[i], 0)
                    val b = file.of(w[i + 1])
                    if (b is List<*>) { b.forEachIndexed { k, v -> widths[a + k] = file.num(v, 1000.0) * unit }; i += 2 }
                    else {
                        val each = file.num(w.getOrNull(i + 2), 1000.0) * unit
                        for (k in a..minOf((b as? Double ?: 0.0).toInt(), a + 70000)) widths[k] = each
                        i += 3
                    }
                }
            }
        } else {
            codes = null
            cjk = null
            isVertical = false
            isUnicode = same
            val first = file.int(dict["FirstChar"], 0)
            file.list(dict["Widths"])?.forEachIndexed { i, w -> widths[first + i] = file.num(w, 0.0) * unit }
            other = file.num(said?.get("MissingWidth"), 0.0) * unit
            readNames()
            if (widths.isEmpty() && type != "Type3") {
                val lower = base.lowercase()
                val list = if ("courier" in lower || "mono" in lower) null else (if ("times" in lower || "serif" in lower && "sans" !in lower || "roman" in lower) PdfSets.TIMES else PdfSets.HELVETICA).trim().split(' ')
                for (code in 0..255) {
                    val c = texts[code]?.firstOrNull()?.code ?: 0
                    widths[code] = if (list == null) 0.6 else if (c in 32..126) list[c - 32].toInt() / 1000.0 else if (c in 0x2C6..0x2DD || c == 0xA8 || c == 0xAF || c == 0xB4 || c == 0xB8) 0.333 else 0.55
                }
            }
        }
    }

    private fun readNames() {
        val how = file.of(dict["Encoding"])
        val start = (how as? PdfName)?.text ?: file.name((how as? PdfDict)?.get("BaseEncoding"))
        val lower = base.lowercase()
        val flags = file.int(said?.get("Flags"), 0)
        val symbolic = flags and 4 != 0
        val set = when (start) {
            "WinAnsiEncoding" -> PdfSets.WINDOWS
            "MacRomanEncoding" -> PdfSets.MAC
            "StandardEncoding" -> PdfSets.STANDARD
            else -> when {
                lower == "symbol" || lower.startsWith("symbol,") -> PdfSets.SYMBOL
                "dingbats" in lower -> PdfSets.DINGBATS
                type == "TrueType" && flags and 32 == 0 -> if (symbolic) PdfSets.MAC else PdfSets.WINDOWS
                else -> PdfSets.STANDARD
            }
        }
        for (code in 32..255) set[code - 32].let { if (it != '\u0000') texts[code] = it.toString() }
        val own = start == null && type != "Type3" && (type != "TrueType" || symbolic) || start != null && type == "TrueType" && symbolic && how is PdfName
        if (own) shapes?.let { s ->
            for (code in 0..255) {
                val name = s.names[code]
                if (name != null) (PdfNames.of(name))?.let { texts[code] = it } else s.letterOf(code)?.let { if (start == null) texts[code] = it }
            }
        }
        val changes = file.list((how as? PdfDict)?.get("Differences")) ?: return
        var code = 0
        for (one in changes) {
            val it = file.of(one)
            if (it is Double) code = it.toInt()
            else if (it is PdfName) {
                if (code in 0..255) {
                    names[code] = it.text
                    texts[code] = (if (set === PdfSets.DINGBATS) PdfNames.ornament(it.text) else null) ?: PdfNames.of(it.text) ?: numbered(it.text)
                }
                code++
            }
        }
    }

    /** Names such as g37 and C0065 are the letter's number, in some fonts. */
    private fun numbered(name: String): String? {
        if (name.length < 2 || name.drop(1).any { it !in '0'..'9' } || type == "Type3") return null
        val n = name.drop(1).toIntOrNull() ?: return null
        return if (name[0] in "cCaB" && n in 32..255) PdfSets.WINDOWS[n - 32].toString() else null
    }

    fun lengthAt(bytes: ByteArray, at: Int): Int = if (!isWide) 1 else if (codes != null) minOf(codes.lengthAt(bytes, at), bytes.size - at) else minOf(2, bytes.size - at)

    private fun shape(code: Int): Int = if (codes == null) code else codes.shapeOf(code).coerceAtLeast(0)

    fun widthOf(code: Int): Double = widths[if (isWide) shape(code) else code] ?: other

    /** The letters [code] stands for, or null where there is no knowing. */
    fun textOf(code: Int): String? {
        toLetters?.textOf(code)?.let {
            // Said to be unknown, a guess from its number would be wrong
            if (it == "\u0000" && !isWide) return names.getOrNull(code)?.let { name -> PdfNames.of(name) }
            if (it.isNotEmpty() && it[0] >= ' ' && it != "\uFFFD") return it else if (code < 32 && it.isBlank()) return " "
        }
        if (isUnicode && code > 0) return code.toChar().toString()
        if (!isWide) return texts.getOrNull(code) ?: if (names.getOrNull(code) == ".notdef") null else if (code in 32..255) PdfSets.WINDOWS[code - 32].toString() else null
        val shape = shape(code)
        if (cjk != null) PdfMap.known("Adobe-$cjk-UCS2")?.textOf(shape)?.let { return it }
        val number = shapeNumbers?.let { if (shape * 2 + 1 < it.size) (it[shape * 2].toInt() and 255) * 256 + (it[shape * 2 + 1].toInt() and 255) else 0 } ?: shape
        shapes?.letterOfShape(number)?.let { return it }
        // Most fonts of Windows have their first shapes in the one order, but not its newer ones
        if (codes != null || toLetters != null || file.name(under?.get("Subtype")) != "CIDFontType2" || NEWER.any { base.startsWith(it, true) }) return null
        return when (number) { in 3..97 -> (number + 29).toChar().toString(); in 98..171 -> PdfSets.MAC[number - 2].toString(); in 172..208 -> PdfSets.MAC[number - 1].toString(); else -> null }
    }

    /** How wide a space is in it. */
    val space: Double by lazy {
        val code = toLetters?.codeOf(" ")?.takeIf { it >= 0 } ?: if (isWide) -1 else 32
        val w = if (code >= 0) widths[if (isWide) shape(code) else code] ?: 0.0 else 0.0
        if (w > 0) w else widths.values.filter { it > 0 }.let { if (it.isEmpty()) 0.25 else if (type == "Type3") it.average() * 0.5 else minOf(0.25, it.average() * 0.5) }
    }

    private companion object {
        val NEWER = arrayOf("Calibri", "Cambria", "Candara", "Consolas", "Constantia", "Corbel", "Segoe", "Aptos")
    }
}

/** What a font set within a PDF says of its own shapes: a TrueType, a compact, or an old PostScript one. */
internal class PdfShapes(private val b: ByteArray) {
    /** The name for each of 256 codes. */
    val names = arrayOfNulls<String>(256)
    private val shapeNames = HashMap<Int, String>()
    private val letters = HashMap<Int, Int>()
    private val codeShapes = HashMap<Int, Int>()

    private fun u8(i: Int) = b[i].toInt() and 255
    private fun u16(i: Int) = u8(i) * 256 + u8(i + 1)
    private fun u32(i: Int) = u16(i) * 65536 + u16(i + 2)

    init {
        when {
            b.size < 8 -> {}
            u32(0) == 0x00010000 || u32(0) == 0x74727565 || u32(0) == 0x4F54544F -> readTables()
            u8(0) == 1 && u8(1) < 5 -> runCatching { readCompact(0) }
            else -> readOld()
        }
    }

    fun letterOfShape(shape: Int): String? = letters[shape]?.let { String(Character.toChars(it)) } ?: shapeNames[shape]?.let { PdfNames.of(it) }

    fun letterOf(code: Int): String? = (codeShapes[code] ?: codeShapes[0xF000 + code])?.let { letterOfShape(it) }

    private fun readTables() {
        val at = HashMap<String, Int>()
        for (i in 0 until u16(4)) { val p = 12 + i * 16; if (p + 16 <= b.size) at[String(b, p, 4, Charsets.ISO_8859_1)] = u32(p + 8) }
        at["post"]?.let { runCatching { readPost(it) } }
        at["CFF "]?.let { runCatching { readCompact(it) } }
        val cmap = at["cmap"] ?: return
        for (i in 0 until u16(cmap + 2)) {
            val p = cmap + 4 + i * 8
            val kind = u16(p) * 16 + u16(p + 2)
            val isLetters = kind == 0x31 || kind == 0x3A || kind < 0x10
            runCatching {
                eachPair(cmap + u32(p + 4)) { code, shape ->
                    if (shape != 0) if (isLetters) { if (code !in 0xE000..0xF8FF && code >= 32) letters.getOrPut(shape) { code } } else codeShapes.getOrPut(code) { shape }
                }
            }
        }
    }

    private inline fun eachPair(p: Int, each: (Int, Int) -> Unit) {
        when (u16(p)) {
            0 -> for (c in 0..255) each(c, u8(p + 6 + c))
            4 -> {
                val n = u16(p + 6) / 2
                for (i in 0 until n) {
                    val end = u16(p + 14 + i * 2)
                    val start = u16(p + 16 + n * 2 + i * 2)
                    val add = u16(p + 16 + n * 4 + i * 2)
                    val where = p + 16 + n * 6 + i * 2
                    val far = u16(where)
                    if (start <= end) for (c in start..end) {
                        if (c == 0xFFFF) break
                        val g = if (far == 0) c + add and 0xFFFF else {
                            val q = where + far + (c - start) * 2
                            if (q + 1 >= b.size) 0 else u16(q).let { if (it == 0) 0 else it + add and 0xFFFF }
                        }
                        each(c, g)
                    }
                }
            }
            6 -> for (i in 0 until u16(p + 8)) each(u16(p + 6) + i, u16(p + 10 + i * 2))
            12 -> for (i in 0 until minOf(u32(p + 12), 20000)) {
                val q = p + 16 + i * 12
                for (c in u32(q)..minOf(u32(q + 4), u32(q) + 70000)) each(c, u32(q + 8) + c - u32(q))
            }
        }
    }

    private fun readPost(p: Int) {
        if (u32(p) != 0x00020000) return
        val n = u16(p + 32)
        var q = p + 34 + n * 2
        val own = ArrayList<String>()
        while (q < b.size && own.size < n) { val long = u8(q); if (q + 1 + long > b.size) break; own.add(String(b, q + 1, long, Charsets.ISO_8859_1)); q += 1 + long }
        for (g in 0 until n) { val k = u16(p + 34 + g * 2); if (k >= 258) own.getOrNull(k - 258)?.let { shapeNames[g] = it } }
    }

    private fun readOld() {
        val head = String(b, 0, minOf(b.size, 60000), Charsets.ISO_8859_1).substringBefore("eexec")
        if ("StandardEncoding def" in head) return
        for (m in Regex("dup\\s+(\\d+)\\s*/([^\\s/]+)\\s+put").findAll(head)) m.groupValues[1].toIntOrNull()?.let { if (it in 0..255) names[it] = m.groupValues[2] }
    }

    /** The places of the things in a list at [p], and lastly where the list ends. */
    private fun list(p: Int): IntArray {
        val n = u16(p)
        if (n == 0) return intArrayOf(p + 2)
        val size = u8(p + 2)
        val data = p + 2 + (n + 1) * size
        return IntArray(n + 1) { i -> var v = 0; for (k in 0 until size) v = v * 256 + u8(p + 3 + i * size + k); data + v }
    }

    private fun readCompact(from: Int) {
        val nameList = list(from + u8(from + 2))
        val tops = list(nameList.last())
        val strings = list(tops.last())
        val top = HashMap<Int, List<Int>>()
        var i = tops[0]
        val held = ArrayList<Int>()
        while (i < tops[1]) {
            val c = u8(i++)
            when {
                c <= 21 -> { top[if (c == 12) 1200 + u8(i++) else c] = held.toList(); held.clear() }
                c == 28 -> { held.add(u16(i).toShort().toInt()); i += 2 }
                c == 29 -> { held.add(u32(i)); i += 4 }
                c == 30 -> { while (u8(i) and 15 != 15 && u8(i) shr 4 != 15) i++; i++; held.add(0) }
                c in 32..246 -> held.add(c - 139)
                c in 247..250 -> held.add((c - 247) * 256 + u8(i++) + 108)
                c in 251..254 -> held.add(-(c - 251) * 256 - u8(i++) - 108)
            }
        }
        // By number and not by name, as the large fonts of the East are
        if (1230 in top) return
        fun name(n: Int): String? = PdfNames.known.getOrNull(n) ?: (n - 391).let { if (it >= 0 && it + 1 < strings.size) String(b, strings[it], strings[it + 1] - strings[it], Charsets.ISO_8859_1) else null }
        val count = list(from + (top[17]?.firstOrNull() ?: return)).size - 1
        val set = top[15]?.firstOrNull() ?: 0
        if (set > 2) {
            var p = from + set
            val how = u8(p++)
            var g = 1
            while (g < count) {
                val first = u16(p)
                p += 2
                val more = if (how == 0) 0 else if (how == 1) u8(p++) else { p += 2; u16(p - 2) }
                for (k in 0..more) { if (g < count) name(first + k)?.let { shapeNames[g] = it }; g++ }
            }
        } else for (g in 1 until minOf(count, 229)) name(g)?.let { shapeNames[g] = it }
        val codes = top[16]?.firstOrNull() ?: 0
        if (codes < 2) return
        var p = from + codes
        val how = u8(p++)
        val n = u8(p++)
        var g = 1
        if (how and 127 == 0) repeat(n) { names[u8(p++)] = shapeNames[g++] }
        else repeat(n) { val first = u8(p++); val more = u8(p++); for (k in 0..more) { if (first + k < 256) names[first + k] = shapeNames[g]; g++ } }
        if (how and 128 != 0) repeat(u8(p++)) { val code = u8(p); names[code] = name(u16(p + 1)); p += 3 }
    }
}
