package com.solomonj.omnidoc.text

import java.io.BufferedInputStream
import java.io.Closeable
import java.io.InputStream
import java.io.InputStreamReader
import java.io.Reader
import java.nio.charset.Charset

/**
 * Reads XML from its start to its end, a tag or a run of text at a time. Names come without their
 * prefix, and what is not well formed is passed over, where a parser would give the file up.
 */
internal class XmlScan(private val reader: Reader) : Closeable {

    constructor(stream: InputStream) : this(readerOf(stream))

    /** The tag's name without its prefix, after [START] and [END]. */
    var name = ""
        private set

    /** After [TEXT], the text, which the next call to [next] overwrites. */
    val text = StringBuilder()

    /** How many elements are open, counting one just started and not one just ended. */
    var depth = 0
        private set

    private val tag = StringBuilder()
    private val buffer = CharArray(16384)
    private var pos = 0
    private var end = 0
    private var left = MOST_CHARS
    private var ending = false
    private var prefix = 0
    private val names = arrayOfNulls<String>(512)

    /** The prefix of the tag's name, or an empty string. */
    fun prefix(): String = if (prefix > 0) tag.substring(0, prefix - 1) else ""

    fun next(): Int {
        if (ending) {
            ending = false
            depth--
            return END
        }
        while (true) {
            val c = read()
            if (c < 0) return EOF
            if (c != '<'.code) {
                pos--
                readText()
                return TEXT
            }
            when (val d = read()) {
                -1 -> return EOF
                '?'.code -> skipPast("?>")
                '!'.code -> if (readDeclaration()) return TEXT
                '/'.code -> {
                    readTag(read())
                    if (depth > 0) depth--
                    return END
                }
                else -> {
                    readTag(d)
                    depth++
                    if (tag.isNotEmpty() && tag[tag.length - 1] == '/') {
                        ending = true
                        tag.setLength(tag.length - 1)
                    }
                    return START
                }
            }
        }
    }

    /** Goes to the end of the element just started. */
    fun skip() {
        val to = depth - 1
        while (depth > to) if (next() == EOF) return
    }

    /** The text of the element just started, all of it, going to its end. */
    fun inside(): String {
        val to = depth - 1
        val all = StringBuilder()
        while (depth > to) when (next()) {
            EOF -> return all.toString()
            TEXT -> all.append(text)
        }
        return all.toString()
    }

    /** The attribute called [local], whatever its prefix, or with [prefixed] only one that has a prefix. */
    fun attr(local: String, prefixed: Boolean = false): String? {
        var i = 0
        val n = tag.length
        while (i < n && !tag[i].isWhitespace()) i++
        while (i < n) {
            while (i < n && tag[i].isWhitespace()) i++
            val from = i
            var name = i
            while (i < n && tag[i] != '=' && !tag[i].isWhitespace()) {
                if (tag[i] == ':') name = i + 1
                i++
            }
            val to = i
            while (i < n && tag[i] != '"' && tag[i] != '\'') i++
            if (i >= n) return null
            val quote = tag[i++]
            val value = i
            while (i < n && tag[i] != quote) i++
            if (to - name == local.length && (!prefixed || name > from) && tag.startsWith(local, name)) return unescape(tag, value, i)
            i++
        }
        return null
    }

    override fun close() = reader.close()

    private fun read(): Int {
        if (pos >= end) {
            if (left <= 0) return -1
            end = reader.read(buffer, 0, buffer.size)
            pos = 0
            if (end <= 0) {
                end = 0
                left = 0
                return -1
            }
            left -= end
        }
        return buffer[pos++].code
    }

    private fun readText() {
        text.setLength(0)
        var escaped = false
        while (true) {
            if (pos >= end) {
                if (read() < 0) break
                pos--
            }
            val from = pos
            while (pos < end && buffer[pos] != '<') {
                if (buffer[pos] == '&') escaped = true
                pos++
            }
            text.append(buffer, from, pos - from)
            if (pos < end || text.length > MOST_TEXT) break
        }
        if (escaped) {
            val plain = unescape(text, 0, text.length)
            text.setLength(0)
            text.append(plain)
        }
    }

    private fun readTag(first: Int) {
        tag.setLength(0)
        prefix = 0
        var c = first
        var quote = 0
        var named = false
        var hash = 0
        var nameEnd = -1
        while (c >= 0) {
            if (quote != 0) {
                if (c == quote) quote = 0
            } else if (c == '>'.code) {
                break
            } else if (named && (c == '"'.code || c == '\''.code)) {
                quote = c
            }
            if (!named) {
                if (c <= ' '.code || c == '/'.code) {
                    named = true
                    nameEnd = tag.length
                } else if (c == ':'.code) {
                    prefix = tag.length + 1
                    hash = 0
                } else {
                    hash = hash * 31 + c
                }
            }
            tag.append(c.toChar())
            c = read()
        }
        if (nameEnd < 0) nameEnd = tag.length
        // The same few names come again and again, so each is made once
        val slot = (hash xor (hash ushr 9)) and 511
        val kept = names[slot]
        name = if (kept != null && kept.length == nameEnd - prefix && tag.startsWith(kept, prefix)) kept
        else tag.substring(prefix, nameEnd).also { names[slot] = it }
    }

    /** Past a comment or a doctype. True for a CDATA section, whose text is kept. */
    private fun readDeclaration(): Boolean {
        val c = read()
        if (c == '-'.code) {
            skipPast("-->")
        } else if (c == '['.code) {
            for (i in 0 until 6) read()
            text.setLength(0)
            while (true) {
                val d = read()
                if (d < 0) return true
                text.append(d.toChar())
                val n = text.length
                if (d == '>'.code && n >= 3 && text[n - 2] == ']' && text[n - 3] == ']') {
                    text.setLength(n - 3)
                    return true
                }
            }
        } else {
            var deep = 0
            var d = c
            while (d >= 0) {
                if (d == '['.code) deep++
                if (d == ']'.code) deep--
                if (d == '>'.code && deep <= 0) break
                d = read()
            }
        }
        return false
    }

    private fun skipPast(mark: String) {
        var met = 0
        while (met < mark.length) {
            val c = read()
            if (c < 0) return
            met = when {
                c == mark[met].code -> met + 1
                // "--->" ends a comment as "-->" does
                met > 0 && c == mark[met - 1].code && (met < 2 || mark[0] == mark[1]) -> met
                c == mark[0].code -> 1
                else -> 0
            }
        }
    }

    companion object {
        const val EOF = 0
        const val START = 1
        const val END = 2
        const val TEXT = 3

        /** The most of one part that is read, and of one run of text: a bomb is packed far smaller than it opens. */
        private const val MOST_CHARS = 400_000_000
        private const val MOST_TEXT = 4_000_000

        private val DECLARED = Regex("encoding\\s*=\\s*[\"']([\\w.-]+)")

        fun readerOf(stream: InputStream): Reader {
            val from = BufferedInputStream(stream, 16384)
            from.mark(256)
            val head = ByteArray(200)
            var n = 0
            while (n < head.size) {
                val got = from.read(head, n, head.size - n)
                if (got < 0) break
                n += got
            }
            from.reset()
            val a = if (n > 1) head[0].toInt() and 255 else 0
            val b = if (n > 1) head[1].toInt() and 255 else 0
            val charset = when {
                a == 0xFE && b == 0xFF || a == 0 && b == '<'.code -> Charsets.UTF_16BE
                a == 0xFF && b == 0xFE || a == '<'.code && b == 0 -> Charsets.UTF_16LE
                else -> DECLARED.find(String(head, 0, n, Charsets.ISO_8859_1))?.let { charsetOf(it.groupValues[1]) } ?: Charsets.UTF_8
            }
            return InputStreamReader(from, charset)
        }

        fun charsetOf(name: String): Charset? = try {
            Charset.forName(name)
        } catch (_: IllegalArgumentException) {
            null
        }

        fun unescape(s: CharSequence, from: Int, to: Int): String {
            val out = StringBuilder(to - from)
            var i = from
            while (i < to) {
                val c = s[i]
                var stop = i + 1
                if (c == '&') while (stop < to && stop - i < 12 && s[stop] != ';') stop++
                if (c != '&' || stop >= to || s[stop] != ';') {
                    out.append(c)
                    i++
                    continue
                }
                val name = s.subSequence(i + 1, stop).toString()
                val code = when {
                    name.startsWith("#x") || name.startsWith("#X") -> name.substring(2).toIntOrNull(16)
                    name.startsWith("#") -> name.substring(1).toIntOrNull()
                    else -> ENTITIES[name]
                }
                if (code != null && Character.isValidCodePoint(code)) out.appendCodePoint(code)
                else out.append(s, i, stop + 1)
                i = stop + 1
            }
            return out.toString()
        }

        /** XML's own, and those that saved web pages use most */
        private val ENTITIES = mapOf(
            "lt" to 60, "gt" to 62, "amp" to 38, "quot" to 34, "apos" to 39, "nbsp" to 160, "copy" to 169, "reg" to 174,
            "deg" to 176, "pound" to 163, "euro" to 8364, "yen" to 165, "cent" to 162, "ndash" to 8211, "mdash" to 8212,
            "lsquo" to 8216, "rsquo" to 8217, "ldquo" to 8220, "rdquo" to 8221, "bull" to 8226, "hellip" to 8230,
            "trade" to 8482, "times" to 215, "middot" to 183, "eacute" to 233, "egrave" to 232, "agrave" to 224,
            "ccedil" to 231, "uuml" to 252, "ouml" to 246, "auml" to 228, "szlig" to 223, "ntilde" to 241
        )
    }
}

private fun CharSequence.startsWith(word: String, at: Int): Boolean {
    if (at + word.length > length) return false
    for (i in word.indices) if (this[at + i] != word[i]) return false
    return true
}
