package com.solomonj.omnidoc

import android.content.Context

/**
 * Where each document was left, and how the reader last had Word documents and decks set out, kept on
 * the phone. A document is known by a hash of its name and size, so no name is written down.
 */
internal class OmniDocPlaces(context: Context) {
    private val places = context.getSharedPreferences("omnidoc_places", Context.MODE_PRIVATE)
    private val views = context.getSharedPreferences("omnidoc_views", Context.MODE_PRIVATE)

    fun key(name: String, size: Long): String = Companion.key(name, size)

    /** A page ("12") or a sheet and how far down it ("2.340"), or null. */
    fun placeOf(key: String): String? = places.getString(key, null)?.substringAfter(' ')

    fun keep(key: String, place: String?) {
        val edit = places.edit()
        if (place == null) edit.remove(key) else edit.putString(key, "${System.currentTimeMillis()} $place")
        val all = places.all
        if (all.size > MOST) {
            all.entries.sortedBy { (it.value as? String)?.substringBefore(' ')?.toLongOrNull() ?: 0 }.take(all.size - MOST + 50).forEach { edit.remove(it.key) }
        }
        edit.apply()
    }

    /** The colour the reader last marked words in. */
    var lastColor: Int
        get() = views.getInt("mark_color", 0)
        set(value) = views.edit().putInt("mark_color", value).apply()

    fun viewOf(kind: OmniDocKind): OmniDocViewSettings {
        val said = views.getString(kind.name, null)?.split(' ') ?: return OmniDocViewSettings()
        if (said.size != 6) return OmniDocViewSettings()
        return OmniDocViewSettings(said[0] == "1", said[1] == "1", said[2] == "1", said[3] == "1", said[4].toIntOrNull() ?: 100, said[5] == "1")
    }

    fun keepView(kind: OmniDocKind, view: OmniDocViewSettings) {
        fun bit(on: Boolean) = if (on) 1 else 0
        views.edit().putString(kind.name, "${bit(view.onePage)} ${bit(view.sideways)} ${bit(view.wholePage)} ${bit(view.reading)} ${view.textSize} ${bit(view.thumbnails)}").apply()
    }

    companion object {
        private const val MOST = 500

        fun key(name: String, size: Long): String = java.security.MessageDigest.getInstance("SHA-256")
            .digest("$name|$size".toByteArray()).take(12).joinToString("") { "%02x".format(it) }
    }
}
