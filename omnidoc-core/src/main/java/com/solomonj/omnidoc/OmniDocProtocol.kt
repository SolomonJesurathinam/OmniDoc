package com.solomonj.omnidoc

/**
 * Pure-Kotlin encoder & parser for the `vw-search-port` WebMessageChannel protocol
 * spoken by all bundled OmniDoc viewer runtimes (`app.js`, `find.js`, `night.js`, `docx.js`, `xlsx.js`).
 */
data class OmniDocSearchState(
    val query: String = "",
    val currentMatch: Int = 0,
    val totalMatches: Int = 0,
    val isComplete: Boolean = true
)

data class OmniDocOutlineEntry(
    val index: Int,
    val depth: Int,
    val place: Int,
    val dir: String,
    val lang: String,
    val title: String
)

/** One of the things a search found: the page, slide or sheet, and the words round it, of which [start] to [end] are what was looked for. */
data class OmniDocSearchHit(val index: Int, val page: Int, val label: String, val text: String, val start: Int, val end: Int)

sealed class OmniDocInboundEvent {
    data class SearchProgress(val current: Int, val total: Int, val isComplete: Boolean) : OmniDocInboundEvent()
    data class PageChanged(val currentPage: Int, val totalPages: Int) : OmniDocInboundEvent()
    data class OutlineReady(val entries: List<OmniDocOutlineEntry>) : OmniDocInboundEvent()
    data object OpenFailed : OmniDocInboundEvent()
    data object OpenElsewhereRequested : OmniDocInboundEvent()
    data object LegacySlideOutlineNotice : OmniDocInboundEvent()
    /** The document is on screen. */
    data object Shown : OmniDocInboundEvent()
    /** The document is being read again, now that its password is known. */
    data object Loading : OmniDocInboundEvent()
    /** The first pages of a long document are on screen, and the rest is still being drawn. */
    data object FirstPages : OmniDocInboundEvent()
    data class SearchHits(val hits: List<OmniDocSearchHit>) : OmniDocInboundEvent()
    /** The words selected, as a mark with no colour yet, or null where none are. */
    data class Picked(val mark: OmniDocMark?) : OmniDocInboundEvent()
    /** Where the reader is, as a bookmark. */
    data class Here(val mark: OmniDocMark) : OmniDocInboundEvent()
    data class MarkTapped(val id: Long) : OmniDocInboundEvent()
    /** A piece to read aloud, the [index]th of [total], which has no words past the last. */
    data class Say(val index: Int, val total: Int, val page: Int, val text: String) : OmniDocInboundEvent()
    /** Where a page to be drawn as a picture is on screen, in ten thousandths of the screen's width. */
    data class Frame(val left: Int, val top: Int, val width: Int, val height: Int) : OmniDocInboundEvent()
    /** The page is asking for the file's password. */
    data object AskingPassword : OmniDocInboundEvent()
    /** A PDF has a password, and so cannot be handed to a printer as it is. */
    data object Locked : OmniDocInboundEvent()
    /** The zoom in hundredths of the page's width, and how far down and how much of the document is on screen, each from 0 to 1. */
    data class ViewMoved(val zoom: Int, val progress: Float, val visible: Float) : OmniDocInboundEvent()
    /** A sheet, counted from one, and how far down it the reader is. Nought and nought is the start. */
    data class PlaceChanged(val part: Int, val past: Long) : OmniDocInboundEvent()
    /** A tap on nothing in particular, [across] the screen from 0 to 1. */
    data class Tapped(val across: Float) : OmniDocInboundEvent()
    data class Notes(val slide: Int, val text: String) : OmniDocInboundEvent()
    /** What each slide stands on. */
    data class SlideColors(val colors: List<Int>) : OmniDocInboundEvent()
    /** Whether a cell is selected, with the bar that shows it. */
    data class CellSelected(val selected: Boolean) : OmniDocInboundEvent()
    data class Unknown(val raw: String) : OmniDocInboundEvent()
}

object OmniDocProtocol {

    private val SEARCH_COUNT_REGEX = Regex("^(\\d+) (\\d+) ([01])$")
    private val PAGE_COUNT_REGEX = Regex("^p(?:age)?\\s+(\\d+)\\s+(\\d+).*$")

    private val NUMBERS_REGEX = Regex("^(view|at|tap) (\\d+)(?: (\\d+))?(?: (\\d+))?$")

    // Outbound commands (Kotlin -> WebView Port)
    fun cmdSearch(query: String): String = "q$query"
    fun cmdFindNext(): String = "n"
    fun cmdFindPrevious(): String = "p"
    fun cmdClearSearch(): String = "c"
    fun cmdNightMode(enabled: Boolean): String = if (enabled) "i1" else "i0"
    fun cmdGoToPage(pageOneBased: Int): String = "g${pageOneBased.coerceAtLeast(1)}"
    fun cmdGoToOutlineEntry(entryIndex: Int): String = "e${entryIndex.coerceAtLeast(0)}"
    fun cmdTopBarHeightDp(dp: Int): String = "t${dp.coerceAtLeast(0)}"
    fun cmdFootInsetDp(dp: Int): String = "f${dp.coerceAtLeast(0)}"
    fun cmdTopBarGoneDp(dp: Int): String = "b${dp.coerceAtLeast(0)}"
    fun cmdDismissOverlay(): String = "x"
    fun cmdView(encoded: String): String = "v$encoded"
    fun cmdThumbnails(shown: Boolean): String = if (shown) "k1" else "k0"
    fun cmdScrollTo(progress: Float): String = "s${(progress.coerceIn(0f, 1f) * 10000).toInt()}"
    fun cmdStep(forward: Boolean): String = if (forward) "+" else "-"
    fun cmdNotes(slide: Int): String = "o$slide"
    /** Of a sheet, and of a PDF's pages where they are to be smaller than the screen is wide. */
    fun cmdSheetZoom(percent: Int): String = "z$percent"
    fun cmdFitSheet(): String = "zf"

    fun cmdListHits(): String = "l"
    fun cmdGoToHit(index: Int): String = "m$index"
    fun cmdShowMarks(json: String): String = "a$json"
    fun cmdPickSelection(): String = "h0"
    fun cmdWhereAmI(): String = "h1"
    fun cmdGoToMark(id: Long): String = "j$id"
    fun cmdGoDownSheet(sheet: Int, down: Long): String = "w$sheet.$down"
    fun cmdSayFromHere(): String = "r@"
    fun cmdSay(index: Int): String = "r$index"
    fun cmdSaying(index: Int): String = "r=$index"
    fun cmdSayNoMore(): String = "r!"
    fun cmdFrame(page: Int, down: Int): String = "y$page $down"
    fun cmdFrameNoMore(): String = "y"

    // Inbound events (WebView Port -> Kotlin)
    fun parseInboundMessage(raw: String): OmniDocInboundEvent {
        val msg = raw.trim()
        if (msg == "failed") return OmniDocInboundEvent.OpenFailed
        if (msg == "elsewhere") return OmniDocInboundEvent.OpenElsewhereRequested
        if (msg == "outline") return OmniDocInboundEvent.LegacySlideOutlineNotice
        if (msg == "shown") return OmniDocInboundEvent.Shown
        if (msg == "loading") return OmniDocInboundEvent.Loading
        if (msg == "peek") return OmniDocInboundEvent.FirstPages
        if (msg == "asking") return OmniDocInboundEvent.AskingPassword
        if (msg == "locked") return OmniDocInboundEvent.Locked
        if (msg == "cover 1" || msg == "cover 0") return OmniDocInboundEvent.CellSelected(msg == "cover 1")
        if (msg == "found" || msg.startsWith("found\n")) return OmniDocInboundEvent.SearchHits(parseHits(msg))
        if (msg.startsWith("say ")) {
            val n = msg.substringBefore('\n').split(' ').drop(1).map { it.toIntOrNull() ?: 0 }
            if (n.size == 3) return OmniDocInboundEvent.Say(n[0], n[1], n[2], msg.substringAfter('\n', ""))
        }
        if (msg.startsWith("frame ")) {
            val n = msg.split(' ').drop(1).mapNotNull { it.toIntOrNull() }
            if (n.size == 4) return OmniDocInboundEvent.Frame(n[0], n[1], n[2], n[3])
        }
        if (msg.startsWith("mark ")) msg.substring(5).toLongOrNull()?.let { return OmniDocInboundEvent.MarkTapped(it) }
        if (msg == "picked" || msg.startsWith("picked\n")) return OmniDocInboundEvent.Picked(parseMark(msg.substringAfter('\n', "")))
        if (msg.startsWith("here\n")) parseMark(msg.substringAfter('\n'))?.let { return OmniDocInboundEvent.Here(it) }
        if (msg.startsWith("notes ")) {
            val slide = msg.substringAfter(' ').substringBefore('\n').trim().toIntOrNull() ?: return OmniDocInboundEvent.Unknown(msg)
            return OmniDocInboundEvent.Notes(slide, msg.substringAfter('\n', ""))
        }
        if (msg.startsWith("tints\n")) {
            return OmniDocInboundEvent.SlideColors(msg.lines().drop(1).map { line ->
                (line.removePrefix("#").toIntOrNull(16) ?: 0xFFFFFF) or (0xFF shl 24)
            })
        }
        NUMBERS_REGEX.matchEntire(msg)?.let { m ->
            val n = m.groupValues.drop(2).map { it.toLongOrNull() ?: 0 }
            when (m.groupValues[1]) {
                "view" -> return OmniDocInboundEvent.ViewMoved(n[0].toInt(), n[1] / 10000f, n[2] / 10000f)
                "at" -> return OmniDocInboundEvent.PlaceChanged(n[0].toInt(), n[1])
                "tap" -> return OmniDocInboundEvent.Tapped(n[0] / 100f)
            }
        }

        SEARCH_COUNT_REGEX.matchEntire(msg)?.let { m ->
            val current = m.groupValues[1].toIntOrNull() ?: 0
            val total = m.groupValues[2].toIntOrNull() ?: 0
            val done = m.groupValues[3] == "1"
            return OmniDocInboundEvent.SearchProgress(current, total, done)
        }

        if (msg.startsWith("contents\n")) {
            val entries = parseOutlineEntries(msg)
            return OmniDocInboundEvent.OutlineReady(entries)
        }

        PAGE_COUNT_REGEX.matchEntire(msg)?.let { m ->
            val cur = m.groupValues[1].toIntOrNull() ?: 1
            val tot = m.groupValues[2].toIntOrNull() ?: 1
            return OmniDocInboundEvent.PageChanged(cur, tot)
        }

        return OmniDocInboundEvent.Unknown(msg)
    }

    /** A mark as the page tells of one, which has yet to be given an id and a colour. */
    private fun parseMark(json: String): OmniDocMark? = runCatching {
        val o = org.json.JSONObject(json)
        OmniDocMark(
            0, o.getInt("place"), o.optString("text"), label = o.optString("label"), down = o.optLong("down"),
            part = o.optInt("part"), at = o.optInt("at"), length = o.optInt("len")
        )
    }.getOrNull()

    private fun parseHits(msg: String): List<OmniDocSearchHit> = msg.split('\n').drop(1).mapIndexedNotNull { i, line ->
        val head = line.substringBefore('\t').split(' ', limit = 4)
        val text = line.substringAfter('\t', "")
        val start = head.getOrNull(1)?.toIntOrNull() ?: return@mapIndexedNotNull null
        val long = head.getOrNull(2)?.toIntOrNull() ?: return@mapIndexedNotNull null
        OmniDocSearchHit(i, head[0].toIntOrNull() ?: 1, head.getOrElse(3) { "" }, text, start.coerceIn(0, text.length), (start + long).coerceIn(0, text.length))
    }

    fun parseOutlineEntries(rawContentsMessage: String): List<OmniDocOutlineEntry> {
        val lines = rawContentsMessage.lines().drop(1)
        val result = ArrayList<OmniDocOutlineEntry>(lines.size)
        var idx = 0
        for (line in lines) {
            if (line.isBlank()) continue
            val parts = line.split(' ', limit = 5)
            if (parts.size < 5) continue
            val depth = parts[0].toIntOrNull() ?: 0
            val place = parts[1].toIntOrNull() ?: 0
            val dir = parts[2]
            val lang = parts[3]
            val title = parts[4].trim()
            if (title.isEmpty()) continue
            result.add(
                OmniDocOutlineEntry(
                    index = idx++,
                    depth = depth.coerceIn(0, 12),
                    place = place,
                    dir = dir,
                    lang = lang,
                    title = title
                )
            )
        }
        return result
    }
}
