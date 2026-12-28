package com.solomonj.omnidoc.text

import java.io.Closeable
import java.io.File
import java.io.InputStream
import java.util.Locale
import java.util.zip.ZipEntry
import java.util.zip.ZipFile

/** What another part a part leads to: its type's last word, and its path. */
internal class Link(val type: String, val path: String)

/** The parts of a .docx, .xlsx, .pptx, .odt or .ods. */
internal class Parts(file: File) : Closeable {
    private val zip = ZipFile(file)
    private val byName: Map<String, ZipEntry> by lazy {
        val all = HashMap<String, ZipEntry>()
        val entries = zip.entries()
        while (entries.hasMoreElements()) {
            val entry = entries.nextElement()
            all[entry.name.replace('\\', '/').trimStart('/').lowercase(Locale.ROOT)] = entry
        }
        all
    }

    fun has(path: String) = byName.containsKey(path.lowercase(Locale.ROOT))

    fun stream(path: String): InputStream? = byName[path.lowercase(Locale.ROOT)]?.let { zip.getInputStream(it) }

    fun scan(path: String): XmlScan? = stream(path)?.let { XmlScan(it) }

    /** Where the part at [path] leads, by id, in the file's order. Addresses outside the file are left out. */
    fun links(path: String): Map<String, Link> {
        val slash = path.lastIndexOf('/')
        val folder = path.substring(0, slash + 1)
        val all = LinkedHashMap<String, Link>()
        scan(folder + "_rels/" + path.substring(slash + 1) + ".rels")?.use { x ->
            while (true) {
                val what = x.next()
                if (what == XmlScan.EOF) break
                if (what != XmlScan.START || x.name != "Relationship" || x.attr("TargetMode") == "External") continue
                val target = x.attr("Target") ?: continue
                all[x.attr("Id") ?: continue] = Link((x.attr("Type") ?: "").substringAfterLast('/'), resolve(folder, target))
            }
        }
        return all
    }

    override fun close() = zip.close()

    private fun resolve(folder: String, target: String): String {
        val whole = ArrayList<String>()
        for (step in (if (target.startsWith("/")) target else folder + target).split('/')) when (step) {
            "", "." -> Unit
            ".." -> if (whole.isNotEmpty()) whole.removeAt(whole.size - 1)
            else -> whole.add(step)
        }
        return whole.joinToString("/")
    }
}

/**
 * The text of a Word part, or of a drawing, chart, diagram or slide, which name their paragraphs,
 * runs and cells alike.
 */
internal fun readOffice(x: XmlScan, out: TextOut) {
    // Whether each open run is hidden, where each open cell began, and the element whose text is wanted
    val hidden = ArrayList<Boolean>()
    val cells = ArrayList<Int>()
    var wanted = -1
    while (true) {
        when (x.next()) {
            XmlScan.EOF -> return
            XmlScan.TEXT -> if (x.depth == wanted && hidden.lastOrNull() != true) out.add(x.text)
            XmlScan.START -> when (x.name) {
                "t" -> wanted = x.depth
                "r" -> hidden.add(false)
                "rPr" -> {
                    val to = x.depth - 1
                    while (x.depth > to) {
                        val what = x.next()
                        if (what == XmlScan.EOF) return
                        if (what == XmlScan.START && x.name == "vanish" && hidden.isNotEmpty() && isOn(x.attr("val"))) hidden[hidden.size - 1] = true
                    }
                }
                // Tab stops, text moved away, the older copy of a drawing, and a word's reading over it
                "pPr", "moveFrom", "Fallback", "rt", "tblPr", "sectPr", "binData" -> x.skip()
                "fld" -> if (x.attr("type")?.startsWith("slidenum") == true) x.skip()
                "tab", "ptab" -> out.add('\t')
                "br", "cr" -> out.line(cells.lastOrNull() ?: 0)
                "noBreakHyphen" -> out.add('-')
                "sym" -> x.attr("char")?.toIntOrNull(16)?.let { if (it in 33..0xEFFF) out.add(it.toChar()) }
                "tc" -> cells.add(out.at)
                "txbxContent" -> {
                    out.open()
                    cells.add(0)
                }
            }
            XmlScan.END -> when (x.name) {
                "t" -> wanted = -1
                "r" -> if (hidden.isNotEmpty()) hidden.removeAt(hidden.size - 1)
                "p" -> out.line(cells.lastOrNull() ?: 0)
                // The parts of an equation, which would otherwise read as one word
                "e", "num", "den", "sub", "sup", "fName", "lim" -> if (x.isMath()) out.add(' ')
                "tc" -> if (cells.isNotEmpty()) out.cell(cells.removeAt(cells.size - 1))
                "tr" -> out.line(cells.lastOrNull() ?: 0)
                "txbxContent" -> if (cells.isNotEmpty()) {
                    out.line()
                    out.close()
                    cells.removeAt(cells.size - 1)
                }
            }
        }
    }
}

/** A chart's titles, then the names of its series and categories, each once. Its figures are left out. */
private fun readChart(x: XmlScan, out: TextOut) {
    val names = LinkedHashSet<String>()
    var inNames = false
    while (true) {
        when (x.next()) {
            XmlScan.EOF -> break
            XmlScan.START -> when (x.name) {
                "strCache", "strLit", "strDim" -> inNames = true
                "v", "pt" -> if (inNames && (x.name == "v" || x.prefix() == "cx")) names.add(x.inside().trim())
                "p" -> {
                    val to = x.depth - 1
                    while (x.depth > to) {
                        val what = x.next()
                        if (what == XmlScan.EOF) break
                        if (what == XmlScan.START && x.name == "t") out.add(x.inside())
                    }
                    out.line()
                }
            }
            XmlScan.END -> if (x.name == "strCache" || x.name == "strLit" || x.name == "strDim") inNames = false
        }
    }
    for (name in names) if (name.isNotEmpty()) {
        out.add(name)
        out.add('\t')
    }
    out.line()
}

private fun XmlScan.isMath() = prefix() == "m"

internal fun isOn(value: String?) = value == null || value != "0" && value != "false" && value != "off"

internal object OoxmlText {

    fun readWord(parts: Parts, main: String, out: TextOut) {
        parts.scan(main)?.use { readOffice(it, out) }
        out.line()
        val links = parts.links(main).values
        for (type in listOf("header", "footer", "footnotes", "endnotes", "comments", "chart", "chartEx", "diagramData")) {
            for (link in links) if (link.type == type) apart(parts, link.path, type.startsWith("chart"), out)
        }
    }

    fun readSlides(parts: Parts, main: String, out: TextOut) {
        val links = parts.links(main)
        val slides = ArrayList<String>()
        parts.scan(main)?.use { x ->
            while (true) {
                val what = x.next()
                if (what == XmlScan.EOF) break
                if (what == XmlScan.START && x.name == "sldId") links[x.attr("id", prefixed = true)]?.let { slides.add(it.path) }
            }
        }
        for (slide in slides) {
            parts.scan(slide)?.use { readOffice(it, out) }
            out.line()
            val more = parts.links(slide).values
            for (type in listOf("diagramData", "chart", "chartEx", "notesSlide", "comments")) {
                for (link in more) if (link.type == type) {
                    if (type == "comments") readSlideComments(parts, link.path, out)
                    else parts.scan(link.path)?.use { if (type.startsWith("chart")) readChart(it, out) else readOffice(it, out) }
                    out.line()
                }
            }
        }
    }

    private fun readSlideComments(parts: Parts, path: String, out: TextOut) {
        parts.scan(path)?.use { x ->
            while (true) {
                val what = x.next()
                if (what == XmlScan.EOF) return
                // The older form has the words in a text element, the newer in paragraphs
                if (what != XmlScan.START) continue
                if (x.name == "text" || x.name == "t") {
                    out.add(x.inside())
                    out.line()
                }
            }
        }
    }

    private fun apart(parts: Parts, path: String, isChart: Boolean, out: TextOut) {
        out.open()
        parts.scan(path)?.use { if (isChart) readChart(it, out) else readOffice(it, out) }
        out.close(once = true)
        out.line()
    }
}
