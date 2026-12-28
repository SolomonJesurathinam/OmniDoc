package com.solomonj.omnidoc.text

/** Thrown to leave a file at once when there is room for no more of its text. */
internal class TextFull : RuntimeException(null, null, false, false)

/**
 * The text of a file as it is gathered: a paragraph or a row a line, no blank lines, and none of the
 * characters that would keep a word from being found, such as a hyphen shown only at a line's end.
 */
internal class TextOut(private val max: Int) {

    var isFull = false
        private set

    private var now = StringBuilder()
    private val outer = ArrayList<StringBuilder>()
    private var waiting = ArrayList<String>()
    private val outerWaiting = ArrayList<ArrayList<String>>()
    private val said = HashSet<String>()
    private var count = 0

    /** Where the text being written has got to, for [line] and [cell] to tell whether any was added. */
    val at: Int get() = now.length

    val isLineStart: Boolean get() = now.isEmpty() || now[now.length - 1] == '\n'

    fun add(c: Char) {
        val put = when {
            c == '\t' || c == '\u00A0' || c == '\u2007' || c == '\u202F' -> if (c == '\t') '\t' else ' '
            c == '\n' || c == '\r' || c == '\u000B' || c == '\u000C' || c == '\u2028' || c == '\u2029' || c == '\u0085' -> return line()
            c < ' ' || c in '\u007F'..'\u009F' || c == '\u00AD' || c == '\uFEFF' || c == '\uFFFC' || c == '\uFFFE' || c == '\uFFFF' -> return
            // Letters of a symbol font, which stand for no letter
            c in '\uF000'..'\uF0FF' -> return
            c == '\u2011' -> '-'
            else -> c
        }
        if (count >= max) {
            isFull = true
            throw TextFull()
        }
        count++
        now.append(put)
    }

    fun add(text: CharSequence) {
        for (i in text.indices) add(text[i])
    }

    /** Ends the line, unless nothing has been written since [from]. */
    fun line(from: Int = 0) {
        if (now.length > from) {
            var end = now.length
            while (end > from && (now[end - 1] == ' ' || now[end - 1] == '\t')) end--
            now.setLength(end)
            if (end > 0 && now[end - 1] != '\n') now.append('\n')
        }
        if (waiting.isNotEmpty()) {
            if (now.isNotEmpty() && now[now.length - 1] != '\n') now.append('\n')
            for (text in waiting) now.append(text).append('\n')
            waiting.clear()
        }
    }

    /** Ends a cell begun at [from]. An empty one leaves nothing. */
    fun cell(from: Int) {
        if (now.length <= from) return
        if (now[now.length - 1] == '\n') now.setLength(now.length - 1)
        if (now.length > from) now.append('\t')
    }

    /** Text set apart within a paragraph, a text box or a note, waits for the paragraph's end. */
    fun open() {
        outer.add(now)
        outerWaiting.add(waiting)
        now = StringBuilder()
        waiting = ArrayList()
    }

    /** With [once], text already met so, as each section's copy of a header, is left out. */
    fun close(once: Boolean = false) {
        if (outer.isEmpty()) return
        // What waited within it goes with it
        line()
        val text = now.toString().trim()
        now = outer.removeAt(outer.size - 1)
        waiting = outerWaiting.removeAt(outerWaiting.size - 1)
        if (text.isNotEmpty() && (!once || said.add(text))) waiting.add(text)
    }

    fun finish(): String {
        while (outer.isNotEmpty()) close()
        line()
        return now.toString().trim()
    }
}
