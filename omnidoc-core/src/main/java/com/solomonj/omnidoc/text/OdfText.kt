package com.solomonj.omnidoc.text

/** The text of a .odt or .ods, in its parts or in one flat file. */
internal object OdfText {

    fun read(parts: Parts, out: TextOut) {
        val objects = ArrayList<String>()
        val isSheet = parts.scan("content.xml")?.use { read(it, out, objects) } ?: false
        for (path in objects) {
            // A chart's own words, and from its table the names, not the figures
            parts.scan("$path/content.xml")?.use { read(it, out, null, inChart = true) }
            out.line()
        }
        if (!isSheet) parts.scan("styles.xml")?.use { readHeaders(it, out) }
    }

    /** Whether the file has a password, by its list of parts. */
    fun isLocked(parts: Parts): Boolean = parts.scan("META-INF/manifest.xml")?.use { x ->
        while (true) {
            val what = x.next()
            if (what == XmlScan.EOF) break
            if (what == XmlScan.START && x.name == "encryption-data") return true
        }
        false
    } ?: false

    /** Reads the document, putting the paths of its charts in [objects], and says whether it is a spreadsheet. */
    fun read(x: XmlScan, out: TextOut, objects: MutableList<String>?, inChart: Boolean = false): Boolean {
        val cells = ArrayList<Int>()
        // How many paragraphs are open, one within another where a box or a note is set in a line
        var open = 0
        var spaced = true
        var isSheet = false
        while (true) {
            when (x.next()) {
                XmlScan.EOF -> return isSheet
                XmlScan.TEXT -> if (open > 0) for (c in x.text) {
                    val space = c == ' ' || c == '\n' || c == '\t' || c == '\r'
                    if (!space || !spaced) out.add(if (space) ' ' else c)
                    spaced = space
                }
                XmlScan.START -> when (x.name) {
                    "p", "h" -> {
                        if (open++ > 0) {
                            out.open()
                            cells.add(0)
                        }
                        spaced = true
                    }
                    "s" -> {
                        for (i in 0 until (x.attr("c")?.toIntOrNull() ?: 1).coerceIn(1, 200)) out.add(' ')
                        spaced = true
                    }
                    "tab" -> if (open > 0) {
                        out.add('\t')
                        spaced = true
                    }
                    "line-break" -> {
                        if (cells.isEmpty() || !isSheet) out.line(cells.lastOrNull() ?: 0) else out.add(' ')
                        spaced = true
                    }
                    "spreadsheet" -> isSheet = true
                    "table" -> if (isSheet && cells.isEmpty()) {
                        out.add(x.attr("name") ?: "")
                        out.line()
                    }
                    "table-cell", "covered-table-cell" -> if (inChart && x.attr("value-type") != "string") x.skip() else cells.add(out.at)
                    "object" -> x.attr("href")?.let { objects?.add(it.removePrefix("./").trimEnd('/')) }
                    "title", "desc" -> if (x.prefix() == "svg") x.skip()
                    "creator", "date" -> if (x.prefix() == "dc") x.skip()
                    "math" -> readMath(x, out)
                    "tracked-changes", "creator-initials", "initial-creator", "note-citation", "ruby-text", "binary-data", "content-validations", "master-styles",
                    "page-number", "page-count" -> x.skip()
                }
                XmlScan.END -> when (x.name) {
                    "p", "h" -> if (open > 0) {
                        out.line(cells.lastOrNull() ?: 0)
                        if (--open > 0) {
                            out.close()
                            cells.removeAt(cells.size - 1)
                            spaced = false
                        }
                    }
                    "table-cell", "covered-table-cell" -> if (cells.isNotEmpty()) out.cell(cells.removeAt(cells.size - 1))
                    "table-row" -> out.line(cells.lastOrNull() ?: 0)
                }
            }
        }
    }

    /** An equation's letters and signs, one after another. */
    private fun readMath(x: XmlScan, out: TextOut) {
        val to = x.depth - 1
        while (x.depth > to) when (x.next()) {
            XmlScan.EOF -> return
            XmlScan.START -> when (x.name) {
                "annotation" -> x.skip()
                "mi", "mn", "mo", "mtext" -> {
                    out.add(x.inside().trim())
                    out.add(' ')
                }
            }
        }
    }

    private fun readHeaders(x: XmlScan, out: TextOut) {
        while (true) {
            val what = x.next()
            if (what == XmlScan.EOF) return
            if (what != XmlScan.START || !x.name.startsWith("header") && !x.name.startsWith("footer") || x.name.endsWith("style")) continue
            val to = x.depth - 1
            out.open()
            while (x.depth > to) when (x.next()) {
                XmlScan.EOF -> break
                XmlScan.TEXT -> out.add(x.text)
                XmlScan.START -> when (x.name) {
                    "tab" -> out.add('\t')
                    "s" -> out.add(' ')
                    "page-number", "page-count", "binary-data" -> x.skip()
                    "title", "desc" -> if (x.prefix() == "svg") x.skip()
                }
                XmlScan.END -> if (x.name == "p" || x.name == "h") out.line()
            }
            out.close(once = true)
            out.line()
        }
    }
}
