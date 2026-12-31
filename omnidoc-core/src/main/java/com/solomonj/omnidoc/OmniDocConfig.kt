package com.solomonj.omnidoc

import androidx.annotation.ColorInt
import androidx.annotation.DrawableRes
import java.util.EnumSet

/** What a viewer can offer. An app takes the ones it wants: see [OmniDocConfig]. */
enum class OmniDocFeature {
    SEARCH,
    /** The headings of a document, the slides of a deck or the sheets of a workbook, as a list. */
    CONTENTS,
    /** The page, slide or sheet on screen, and Go to page. */
    PAGE_COUNTER,
    SCROLL_HANDLE,
    ZOOM_BUTTONS,
    DOUBLE_TAP_ZOOM,
    FULL_SCREEN,
    /** Continuous or one page at a time, up and down or sideways, page width or whole page. */
    VIEW_MODES,
    /** A Word document's text set to the phone's width, in a size the reader picks. */
    READING_VIEW,
    THUMBNAILS,
    SPEAKER_NOTES,
    SLIDE_SHOW,
    NIGHT_MODE,
    SHARE,
    OPEN_ELSEWHERE,
    PRINT,
    REOPEN_AT_LAST_PLACE,
    /** All that a search found in one list, each with its page. */
    SEARCH_RESULTS,
    BOOKMARKS,
    /** Words marked in a colour, with notes. They are kept by the app, and the document is left as it was. */
    HIGHLIGHTS,
    /** With the phone's own voice, for Word documents, slides and PDFs. */
    READ_ALOUD,
    /** A page, a slide or what is on screen of a sheet, as a picture. */
    SAVE_PICTURE,
    /** The bars go as the reader scrolls down, and come back as they scroll up. */
    HIDE_BARS_ON_SCROLL,
    KEEP_SCREEN_ON;

    companion object {
        /** All of them but [HIDE_BARS_ON_SCROLL] and [KEEP_SCREEN_ON], which an app asks for. */
        @JvmStatic
        fun standard(): Set<OmniDocFeature> = EnumSet.complementOf(EnumSet.of(HIDE_BARS_ON_SCROLL, KEEP_SCREEN_ON))
    }
}

/** A line an app adds to the viewer's menu. Its [id] comes back when it is tapped. */
data class OmniDocMenuItem @JvmOverloads constructor(
    val id: Int,
    val title: String,
    @DrawableRes val icon: Int = 0
)

/**
 * What a viewer shows: its [features], the app's own [menuItems], and one [accentColor] in place of
 * blue for Word, green for Excel, orange for PowerPoint and red for a PDF.
 */
data class OmniDocConfig @JvmOverloads constructor(
    val features: Set<OmniDocFeature> = OmniDocFeature.standard(),
    val menuItems: List<OmniDocMenuItem> = emptyList(),
    @ColorInt val accentColor: Int? = null
) {
    fun has(feature: OmniDocFeature): Boolean = feature in features

    fun with(vararg more: OmniDocFeature): OmniDocConfig = copy(features = features + more)

    fun without(vararg fewer: OmniDocFeature): OmniDocConfig = copy(features = features - fewer.toSet())
}

/** How a document's pages or slides are set out. */
data class OmniDocViewSettings(
    val onePage: Boolean = false,
    val sideways: Boolean = false,
    val wholePage: Boolean = false,
    /** Word alone: the text without its pages. */
    val reading: Boolean = false,
    /** The size of the text in [reading], in hundredths. */
    val textSize: Int = 100,
    /** Slides and a PDF's pages: small ones along the foot. */
    val thumbnails: Boolean = false
) {
    /** As the pages take it: see view.js. */
    internal fun encoded(slideShow: Boolean = false): String {
        fun bit(on: Boolean) = if (on) '1' else '0'
        return "${bit(onePage)}${bit(sideways)}${bit(wholePage)}${bit(reading)}${bit(slideShow)} ${textSize.coerceIn(MIN_TEXT, MAX_TEXT)}"
    }

    companion object {
        const val MIN_TEXT = 60
        const val MAX_TEXT = 250
    }
}

/** The colours of a viewer's own parts, by day or night, the same in both viewers. */
data class OmniDocPalette(
    val surface: Int,
    val ink: Int,
    val muted: Int,
    val line: Int,
    /** Behind a set of choices, of which the one taken is on [surface]. */
    val well: Int,
    val accent: Int,
    /** Behind what [accent] marks. */
    val accentSoft: Int,
    val onAccent: Int
) {
    companion object {
        @JvmStatic
        fun of(kind: OmniDocKind?, night: Boolean, @ColorInt accentColor: Int? = null): OmniDocPalette {
            val accent = accentColor ?: when (kind) {
                OmniDocKind.SPREADSHEET -> if (night) 0xFF7FD6A4.toInt() else 0xFF1E7A48.toInt()
                OmniDocKind.PDF -> if (night) 0xFFFFB3AC.toInt() else 0xFFC62F2F.toInt()
                OmniDocKind.PRESENTATION_OOXML -> if (night) 0xFFFFB596.toInt() else 0xFFBF3F16.toInt()
                else -> if (night) 0xFFA9C7FF.toInt() else 0xFF1F5FBF.toInt()
            }
            return if (night) {
                OmniDocPalette(0xFF1D222B.toInt(), 0xFFE7EAF0.toInt(), 0xFFA3AAB8.toInt(), 0xFF333A47.toInt(), 0xFF2B313C.toInt(),
                    accent, mix(accent, 0xFF1D222B.toInt(), 0.2f), if (bright(accent)) 0xFF10141B.toInt() else 0xFFFFFFFF.toInt())
            } else {
                OmniDocPalette(0xFFFFFFFF.toInt(), 0xFF1A1F29.toInt(), 0xFF5F6878.toInt(), 0xFFDDE2EA.toInt(), 0xFFE8EBF1.toInt(),
                    accent, mix(accent, 0xFFFFFFFF.toInt(), 0.11f), if (bright(accent)) 0xFF10141B.toInt() else 0xFFFFFFFF.toInt())
            }
        }

        private fun mix(a: Int, b: Int, part: Float): Int {
            fun one(shift: Int) = ((a shr shift and 255) * part + (b shr shift and 255) * (1 - part)).toInt() shl shift
            return (0xFF shl 24) or one(16) or one(8) or one(0)
        }

        private fun bright(c: Int): Boolean = (c shr 16 and 255) * 0.299 + (c shr 8 and 255) * 0.587 + (c and 255) * 0.114 > 150
    }
}
