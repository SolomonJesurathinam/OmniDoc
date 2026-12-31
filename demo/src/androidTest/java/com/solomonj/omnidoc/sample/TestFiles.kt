package com.solomonj.omnidoc.sample

import android.content.Context
import java.io.ByteArrayOutputStream
import java.io.File
import java.util.zip.ZipEntry
import java.util.zip.ZipOutputStream

/** Files the tests open, in a folder that is cleared before each of them. */
object TestFiles {
    private val app get() = instrumentation.targetContext
    private val folder get() = File(app.cacheDir, "tests")

    /** Clears it, and has the viewer forget the places, marks and settings of the test before. */
    fun clear() {
        folder.deleteRecursively()
        folder.mkdirs()
        for (name in listOf("omnidoc_places", "omnidoc_views")) app.getSharedPreferences(name, Context.MODE_PRIVATE).edit().clear().commit()
        File(app.filesDir, "omnidoc_marks").deleteRecursively()
    }

    fun write(name: String, bytes: ByteArray) = File(folder, name).apply { writeBytes(bytes) }

    /** What is in a sample of the demo, or in one of the tests' own files. */
    fun bytes(from: String): ByteArray {
        val sample = from.first().isDigit()
        val assets = if (sample) app.assets else instrumentation.context.assets
        return assets.open(if (sample) "samples/$from" else from).use { it.readBytes() }
    }

    fun copy(from: String, name: String = from) = write(name, bytes(from))

    /* ---- Files too large to keep, made here ---- */

    private const val OFFICE = "http://schemas.openxmlformats.org"

    fun zip(parts: Map<String, String>): ByteArray {
        val out = ByteArrayOutputStream()
        ZipOutputStream(out).use { zip -> for ((name, text) in parts) { zip.putNextEntry(ZipEntry(name)); zip.write(text.toByteArray()); zip.closeEntry() } }
        return out.toByteArray()
    }

    /** A Word file with this in its body. */
    fun word(body: String): ByteArray = zip(
        mapOf(
            "[Content_Types].xml" to """<Types xmlns="$OFFICE/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>""",
            "_rels/.rels" to """<Relationships xmlns="$OFFICE/package/2006/relationships"><Relationship Id="rId1" Type="$OFFICE/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            "word/_rels/document.xml.rels" to """<Relationships xmlns="$OFFICE/package/2006/relationships"><Relationship Id="rId1" Type="$OFFICE/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="$OFFICE/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>""",
            "word/styles.xml" to """<w:styles xmlns:w="$OFFICE/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style></w:styles>""",
            "word/document.xml" to """<w:document xmlns:w="$OFFICE/wordprocessingml/2006/main" xmlns:r="$OFFICE/officeDocument/2006/relationships" xmlns:wp="$OFFICE/drawingml/2006/wordprocessingDrawing" xmlns:a="$OFFICE/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><w:body>$body<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>"""
        )
    )

    fun paragraph(words: String) = "<w:p><w:r><w:t>$words</w:t></w:r></w:p>"

    /** Chapters of a page each, with "Chapter n" for a heading and [lines] paragraphs. */
    fun chapters(count: Int, lines: Int = 3): ByteArray = word((1..count).joinToString("") { n ->
        """<w:p><w:pPr><w:pStyle w:val="Heading1"/>${if (n > 1) "<w:pageBreakBefore/>" else ""}</w:pPr><w:r><w:t>Chapter $n</w:t></w:r></w:p>""" +
            (1..lines).joinToString("") { paragraph("Line $it of chapter $n, with a lantern in it and some more words after that.") }
    })

    /** A PDF with "Page n" and a line on each of its pages. */
    fun pdf(pages: Int): ByteArray {
        val objects = ArrayList<String>()
        objects += "<</Type/Catalog/Pages 2 0 R>>"
        objects += "<</Type/Pages/Kids[${(0 until pages).joinToString(" ") { "${4 + 2 * it} 0 R" }}]/Count $pages/Resources<</Font<</R 3 0 R>>>>>>"
        objects += "<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding>>"
        for (n in 1..pages) {
            val words = "BT /R 24 Tf 72 740 Td (Page $n) Tj 0 -40 Td /R 12 Tf (A lantern on page $n of the long one.) Tj ET\n"
            objects += "<</Type/Page/Parent 2 0 R/MediaBox[0 0 595 842]/Contents ${objects.size + 2} 0 R>>"
            objects += "<</Length ${words.length}>>stream\n${words}endstream"
        }
        val out = StringBuilder("%PDF-1.4\n")
        val places = objects.mapIndexed { i, body -> out.length.also { out.append("${i + 1} 0 obj\n$body\nendobj\n") } }
        val start = out.length
        out.append("xref\n0 ${objects.size + 1}\n0000000000 65535 f \n")
        places.forEach { out.append("%010d 00000 n \n".format(java.util.Locale.ROOT, it)) }
        out.append("trailer<</Size ${objects.size + 1}/Root 1 0 R>>\nstartxref\n$start\n%%EOF\n")
        return out.toString().toByteArray(Charsets.ISO_8859_1)
    }

    fun rows(count: Int): ByteArray = ("Row,Name,Amount\n" + (1..count).joinToString("\n") { "$it,Lantern $it,${it * 3}" }).toByteArray()
}
