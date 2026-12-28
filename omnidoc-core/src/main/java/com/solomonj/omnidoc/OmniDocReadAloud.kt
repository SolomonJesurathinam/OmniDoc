package com.solomonj.omnidoc

import android.content.Context
import android.media.AudioAttributes
import android.media.AudioFocusRequest
import android.media.AudioManager
import android.os.Bundle
import android.os.Handler
import android.os.Looper
import android.speech.tts.TextToSpeech
import android.speech.tts.UtteranceProgressListener
import java.util.Locale

/** What reading aloud is doing, for the bar that drives it. */
data class OmniDocReading(val playing: Boolean = true, val page: Int = 0, val speed: Float = 1f)

/**
 * Reads a document aloud with the phone's own voice, a sentence at a time. The page is asked for each
 * sentence as the one before it begins, and marks the one being read: see marks.js.
 */
internal class OmniDocReadAloud(
    context: Context,
    private val ask: (String) -> Unit,
    private val changed: (OmniDocReading) -> Unit,
    private val ended: (failed: Boolean) -> Unit
) {
    private val handler = Handler(Looper.getMainLooper())
    private val audio = context.getSystemService(AudioManager::class.java)
    private val sound = AudioAttributes.Builder().setUsage(AudioAttributes.USAGE_MEDIA).setContentType(AudioAttributes.CONTENT_TYPE_SPEECH).build()
    private var voice: TextToSpeech? = null
    private var state = OmniDocReading()

    /** Counts the times it was stopped or moved, so that what comes late from before is let go. */
    private var turn = 0
    private var current = -1
    private var wanted: Int? = FIRST
    private var last = -1
    private val pages = HashMap<Int, Int>()

    private val focus = AudioFocusRequest.Builder(AudioManager.AUDIOFOCUS_GAIN).setAudioAttributes(sound)
        .setOnAudioFocusChangeListener({ now -> if (now < 0) pause() }, handler).build()

    init {
        // The answer may come on another thread, and before this is done making it
        voice = TextToSpeech(context.applicationContext) { status -> handler.post { ready(status == TextToSpeech.SUCCESS) } }
    }

    private fun ready(ok: Boolean) {
        val voice = voice ?: return
        if (!ok) { close(); ended(true); return }
        voice.setAudioAttributes(sound)
        voice.setOnUtteranceProgressListener(object : UtteranceProgressListener() {
            override fun onStart(id: String) { handler.post { began(id) } }
            override fun onDone(id: String) { handler.post { finished(id) } }
            @Deprecated("Deprecated in Java")
            override fun onError(id: String) { handler.post { finished(id) } }
        })
        audio.requestAudioFocus(focus)
        changed(state)
        ask(OmniDocProtocol.cmdSayFromHere())
    }

    /** The page's answer: piece [n] of [total], or [n] past the end where there is no more. */
    fun said(n: Int, total: Int, page: Int, text: String) {
        val voice = voice ?: return
        if (!state.playing || wanted == null || wanted != FIRST && wanted != n) return
        wanted = null
        if (n >= total || text.isBlank()) {
            last = n - 1
            if (current < 0 || current >= last && !voice.isSpeaking) finish()
            return
        }
        pages[n] = page
        speakIn(voice, text)
        voice.speak(text, TextToSpeech.QUEUE_ADD, Bundle(), "$turn:$n")
    }

    /** In the language its letters are of, where the phone has a voice for it, or else in the phone's own. */
    private fun speakIn(voice: TextToSpeech, text: String) {
        val locale = languageOf(text)?.let(::Locale) ?: Locale.getDefault()
        if (voice.voice?.locale?.language == locale.language) return
        if (voice.isLanguageAvailable(locale) >= TextToSpeech.LANG_AVAILABLE) voice.language = locale
    }

    private fun mine(id: String): Int? = id.split(':').let { if (it[0] == turn.toString()) it[1].toInt() else null }

    private fun began(id: String) {
        val n = mine(id) ?: return
        current = n
        ask(OmniDocProtocol.cmdSaying(n))
        set(state.copy(page = pages[n] ?: state.page))
        wanted = n + 1
        ask(OmniDocProtocol.cmdSay(n + 1))
    }

    private fun finished(id: String) {
        val n = mine(id) ?: return
        if (n == last) finish()
    }

    private fun finish() { close(); ended(false) }

    private fun set(now: OmniDocReading) { state = now; changed(now) }

    private fun from(n: Int) {
        turn++
        last = -1
        voice?.stop()
        wanted = n
        ask(OmniDocProtocol.cmdSay(n))
    }

    fun pause() {
        if (!state.playing) return
        turn++
        wanted = null
        voice?.stop()
        set(state.copy(playing = false))
    }

    fun play() {
        if (state.playing) return
        audio.requestAudioFocus(focus)
        set(state.copy(playing = true))
        from(current.coerceAtLeast(0))
    }

    /** A sentence on, or back. */
    fun step(forward: Boolean) {
        val to = (current + if (forward) 1 else -1).coerceAtLeast(0)
        if (state.playing) { from(to); return }
        current = to
        ask(OmniDocProtocol.cmdSaying(to))
    }

    fun setSpeed(speed: Float) {
        voice?.setSpeechRate(speed)
        set(state.copy(speed = speed))
        if (state.playing && current >= 0) from(current)
    }

    fun close() {
        turn++
        handler.removeCallbacksAndMessages(null)
        audio.abandonAudioFocusRequest(focus)
        voice?.stop()
        voice?.shutdown()
        voice = null
        ask(OmniDocProtocol.cmdSayNoMore())
    }

    internal companion object {
        /** Whichever piece the page says the reader is at. */
        private const val FIRST = -1

        /** The language of the first letters that are of one script and one language, or null for Latin letters and the like. */
        fun languageOf(text: String): String? {
            for (c in text) {
                if (!c.isLetter()) continue
                return when (Character.UnicodeScript.of(c.code)) {
                    Character.UnicodeScript.DEVANAGARI -> "hi"
                    Character.UnicodeScript.TAMIL -> "ta"
                    Character.UnicodeScript.TELUGU -> "te"
                    Character.UnicodeScript.KANNADA -> "kn"
                    Character.UnicodeScript.MALAYALAM -> "ml"
                    Character.UnicodeScript.BENGALI -> "bn"
                    Character.UnicodeScript.GUJARATI -> "gu"
                    Character.UnicodeScript.GURMUKHI -> "pa"
                    Character.UnicodeScript.ARABIC -> "ar"
                    Character.UnicodeScript.HEBREW -> "he"
                    Character.UnicodeScript.THAI -> "th"
                    Character.UnicodeScript.GREEK -> "el"
                    Character.UnicodeScript.CYRILLIC -> "ru"
                    Character.UnicodeScript.HANGUL -> "ko"
                    Character.UnicodeScript.HIRAGANA, Character.UnicodeScript.KATAKANA -> "ja"
                    Character.UnicodeScript.HAN -> if (text.any { it in '\u3040'..'\u30FF' }) "ja" else "zh"
                    else -> null
                }
            }
            return null
        }
    }
}
