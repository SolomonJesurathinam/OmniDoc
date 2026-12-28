package com.solomonj.omnidoc

import android.content.Context
import org.json.JSONArray
import org.json.JSONObject
import java.io.File
import java.util.concurrent.Executors

/** Something the reader marked in a document: a place to come back to, or words with a colour over them. */
data class OmniDocMark(
    val id: Long,
    /** The page, slide or sheet it is on, counted from one. */
    val page: Int,
    /** The words highlighted, or for a bookmark the first ones on the page. */
    val text: String,
    val note: String = "",
    /** Which of the four colours, or [BOOKMARK]. */
    val color: Int = BOOKMARK,
    /** The name of the sheet it is on. */
    val label: String = "",
    /** How far down its sheet a bookmark is. */
    val down: Long = 0,
    /** Where the words are in the document's text, as the page counts it. */
    internal val part: Int = 0,
    internal val at: Int = 0,
    internal val length: Int = 0
) {
    val isBookmark: Boolean get() = color == BOOKMARK

    internal fun toJson(): JSONObject = JSONObject()
        .put("id", id).put("page", page).put("text", text).put("note", note).put("color", color)
        .put("label", label).put("down", down).put("part", part).put("at", at).put("len", length)

    companion object {
        const val BOOKMARK = -1

        /** Yellow, green, blue and pink, as marks.js has them. */
        @JvmField
        val COLORS = intArrayOf(0xFFFFD84D.toInt(), 0xFF7FDB93.toInt(), 0xFF86BFFF.toInt(), 0xFFFF92AE.toInt())

        internal fun fromJson(o: JSONObject) = OmniDocMark(
            o.getLong("id"), o.getInt("page"), o.optString("text"), o.optString("note"), o.optInt("color", BOOKMARK),
            o.optString("label"), o.optLong("down"), o.optInt("part"), o.optInt("at"), o.optInt("len")
        )
    }
}

/**
 * The marks readers have made, kept in the app's own files and never in the document. As with
 * [OmniDocPlaces], a document is known by its name and size, so a changed one starts with none.
 */
class OmniDocMarks(context: Context) {
    private val app = context.applicationContext
    private val folder = File(app.filesDir, "omnidoc_marks")

    /** The marks of [source], in the order they come in it. */
    fun of(source: OmniDocSource): List<OmniDocMark> = read(key(source))

    /** Forgets every mark of [source]. */
    fun forget(source: OmniDocSource) = write(key(source), emptyList())

    internal fun key(source: OmniDocSource) = OmniDocPlaces.key(source.displayName(app), source.contentLength(app))

    internal fun read(key: String): List<OmniDocMark> = synchronized(lock) {
        runCatching {
            val all = JSONArray(File(folder, "$key.json").takeIf { it.exists() }?.readText() ?: return emptyList())
            (0 until all.length()).map { OmniDocMark.fromJson(all.getJSONObject(it)) }
        }.getOrDefault(emptyList())
    }

    internal fun write(key: String, marks: List<OmniDocMark>) {
        worker.execute {
            synchronized(lock) {
                runCatching {
                    val file = File(folder, "$key.json")
                    if (marks.isEmpty()) { file.delete(); return@runCatching }
                    folder.mkdirs()
                    // Whole or not at all, should the app be stopped meanwhile
                    val half = File(folder, "$key.tmp")
                    half.writeText(JSONArray().apply { marks.forEach { put(it.toJson()) } }.toString())
                    if (!half.renameTo(file)) { file.delete(); half.renameTo(file) }
                }
            }
        }
    }

    private companion object {
        val lock = Any()
        val worker = Executors.newSingleThreadExecutor()
    }
}
