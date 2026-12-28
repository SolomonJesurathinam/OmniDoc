package com.solomonj.omnidoc.text

/** The text of a .ppt, PowerPoint 97 to 2003: its slides in order, each with its notes and comments. */
internal class PptText(private val data: ByteArray, private val out: TextOut) {

    private class Record(val head: Int, val type: Int, val from: Int, val to: Int) {
        val holds: Boolean get() = head and 15 == 15
    }

    private class Slide(val place: Int, val id: Int) {
        val texts = ArrayList<String>()
    }

    /** Where each part of the last save lies, by its number. */
    private val places = HashMap<Int, Int>()

    /** The lines of the slide being read, and what the newer forms of its shapes say */
    private val shown = HashSet<String>()
    private val newer = ArrayList<String>()

    /** False where the file has a password. */
    fun read(user: ByteArray?): Boolean {
        var edit = if (user != null && user.size >= 20) user.i32(16) else -1
        if (user != null && user.size >= 16 && user.i32(12) == LOCKED) return false
        var documentAt = -1
        val seen = HashSet<Int>()
        while (edit >= 0 && seen.add(edit)) {
            val r = record(edit, data.size) ?: break
            if (r.type != 4085 || r.to - r.from < 20) break
            if (documentAt < 0) documentAt = data.i32(r.from + 16)
            readPlaces(data.i32(r.from + 12))
            edit = data.i32(r.from + 8)
            if (edit == 0) break
        }
        val document = places[documentAt]?.let { record(it, data.size) }?.takeIf { it.type == 1000 }
        if (document == null) {
            // The way in is broken, so whatever text there is, as it lies
            each(0, data.size) { readTexts(it, null) }
            return true
        }
        val slides = ArrayList<Slide>()
        val notes = HashMap<Int, Int>()
        each(document.from, document.to) { r ->
            if (r.type != 4080) return@each
            val kind = r.head shr 4
            if (kind == 1) return@each
            each(r.from, r.to) { one ->
                when (one.type) {
                    1011 -> if (one.to - one.from >= 16) {
                        if (kind == 0) slides.add(Slide(data.i32(one.from), data.i32(one.from + 12)))
                        else places[data.i32(one.from)]?.let { place ->
                            record(place, data.size)?.let { note ->
                                each(note.from, note.to) { if (it.type == 1009 && it.to - it.from >= 4) notes[data.i32(it.from)] = place }
                            }
                        }
                    }
                    3999 -> if (kind == 0) slides.lastOrNull()?.texts?.add("")
                    4000, 4008 -> if (kind == 0) slides.lastOrNull()?.texts?.let { if (it.isNotEmpty()) it[it.size - 1] = words(one) }
                }
            }
        }
        for (slide in slides) {
            shown.clear()
            shown.add("")
            newer.clear()
            places[slide.place]?.let { record(it, data.size) }?.let { readTexts(it, slide.texts) }
            putNewer()
            notes[slide.id]?.let { record(it, data.size) }?.let { readTexts(it, null) }
        }
        return true
    }

    private fun readPlaces(at: Int) {
        val r = record(at, data.size) ?: return
        if (r.type != 6002) return
        var i = r.from
        while (i + 4 <= r.to) {
            val said = data.i32(i)
            val first = said and 0xFFFFF
            val count = said ushr 20
            i += 4
            for (n in 0 until count) {
                if (i + 4 > r.to) return
                // The newest save is read first, and its places stand
                if (!places.containsKey(first + n)) places[first + n] = data.i32(i)
                i += 4
            }
        }
    }

    private fun readTexts(r: Record, outline: List<String>?) {
        when (r.type) {
            4000, 4008 -> put(words(r))
            3998 -> if (r.to - r.from >= 4) outline?.getOrNull(data.i32(r.from))?.let { put(it) }
            0xF00B, 0xF121, 0xF122 -> readArt(data, r.from - 8, r.to, out, newer)
            // A comment: who made it, what it says, and their initials
            12000 -> each(r.from, r.to) { if (it.type == 4026 && it.head shr 4 == 1) put(String(data, it.from, it.to - it.from, Charsets.UTF_16LE)) }
            4057 -> each(r.from, r.to) {
                if (it.type == 4026) {
                    out.open()
                    out.add(String(data, it.from, it.to - it.from, Charsets.UTF_16LE))
                    out.close(once = true)
                    out.line()
                }
            }
            // Sounds, pictures and the like, and the outline, which the slides point into
            4080, 1016 -> Unit
            else -> if (r.holds || r.type == 5003) each(r.from, r.to) { readTexts(it, outline) }
        }
    }

    private fun put(text: String) {
        // A field alone, such as the slide's number, shows as an asterisk
        if (text.trim() != "*") {
            out.add(text)
            for (line in text.split('\r', '\n', '\u000B')) shown.add(bare(line))
        }
        out.line()
    }

    /** The words of the slide that PowerPoint keeps only in the newer form of a shape, with blanks for the rest. */
    private fun putNewer() {
        for (text in newer) for (line in text.split('\n')) {
            if (line.contains("___") || !shown.add(bare(line))) continue
            out.add(line)
            out.line()
        }
    }

    private fun bare(line: String) = line.filter { it.isLetterOrDigit() }

    private fun words(r: Record): String =
        String(data, r.from, r.to - r.from, if (r.type == 4000) Charsets.UTF_16LE else Charsets.ISO_8859_1)

    private fun record(at: Int, end: Int): Record? {
        if (at < 0 || at + 8 > end) return null
        val size = data.i32(at + 4)
        if (size < 0) return null
        return Record(data.u16(at), data.u16(at + 2), at + 8, minOf(at + 8L + size, end.toLong()).toInt())
    }

    private fun each(from: Int, to: Int, then: (Record) -> Unit) {
        var at = from
        while (true) {
            val r = record(at, to) ?: return
            then(r)
            at = r.to
        }
    }

    private companion object {
        const val LOCKED = 0xF3D1C4DF.toInt()
    }
}
