package com.solomonj.omnidoc

import android.app.Activity
import android.content.Context
import android.content.ContextWrapper
import android.content.Intent
import android.content.pm.ActivityInfo
import android.graphics.Bitmap
import android.net.Uri
import android.os.Handler
import android.os.Looper
import android.view.WindowManager
import android.widget.Toast
import androidx.core.view.WindowCompat
import androidx.core.view.WindowInsetsCompat
import androidx.core.view.WindowInsetsControllerCompat
import kotlinx.coroutines.CoroutineScope
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.SupervisorJob
import kotlinx.coroutines.cancel
import kotlinx.coroutines.delay
import kotlinx.coroutines.flow.MutableStateFlow
import kotlinx.coroutines.flow.StateFlow
import kotlinx.coroutines.flow.asStateFlow
import kotlinx.coroutines.flow.combine
import kotlinx.coroutines.flow.distinctUntilChanged
import kotlinx.coroutines.launch

/** What is up over the document. */
enum class OmniDocPanel {
    NONE, MENU, VIEW, CONTENTS, GO_TO_PAGE,
    /** All that a search found. */
    RESULTS,
    /** The reader's bookmarks and highlights. */
    MARKS,
    /** One of them, to be changed: [OmniDocScreenState.mark]. */
    MARK,
    /** A picture made of a page: [OmniDocScreenState.picture]. */
    PICTURE
}

/** What a viewer shows round the document. */
data class OmniDocScreenState(
    val title: String,
    val night: Boolean = false,
    val barsShown: Boolean = true,
    val fullScreen: Boolean = false,
    val slideShow: Boolean = false,
    /** The buttons over a slide show, which go after a while. */
    val slideButtons: Boolean = false,
    val searchOpen: Boolean = false,
    val notesOpen: Boolean = false,
    val panel: OmniDocPanel = OmniDocPanel.NONE,
    val view: OmniDocViewSettings = OmniDocViewSettings(),
    val sheetFitted: Boolean = false,
    /** The reader's bookmarks and highlights, in the order they come in the document. */
    val marks: List<OmniDocMark> = emptyList(),
    /** The one open to be changed. */
    val mark: OmniDocMark? = null,
    /** Whether it was opened for its note to be written at once. */
    val writing: Boolean = false,
    val picture: Bitmap? = null,
    /** What is being read aloud, or null where nothing is. */
    val reading: OmniDocReading? = null,
    /** The sheet the reader is on and how far down it, by which a sheet's bookmarks are known. */
    val sheetPlace: Pair<Int, Long> = 1 to 0L,
    /** A web or mail address tapped in the document, to be opened only if the reader says so. */
    val link: Uri? = null
) {
    /** Whether the bars are to be drawn. */
    val barsVisible: Boolean get() = barsShown && !fullScreen && !slideShow

    /** The bookmark at [page], or null. */
    fun bookmarkAt(page: Int, sheet: Boolean): OmniDocMark? = marks.firstOrNull {
        it.isBookmark && if (sheet) it.page == sheetPlace.first && kotlin.math.abs(it.down - sheetPlace.second) < 30 else it.page == page
    }
}

/**
 * One document on screen, for a viewer to draw: all that its buttons do, and [state], what they show. Both
 * viewers, in Android views and in Compose, are drawn from this, so that they do the same.
 */
class OmniDocScreen(
    private val context: Context,
    val source: OmniDocSource,
    val config: OmniDocConfig,
    night: Boolean
) {
    val controller = OmniDocController()

    private val _state = MutableStateFlow(OmniDocScreenState(source.displayName(context), night))
    val state: StateFlow<OmniDocScreenState> = _state.asStateFlow()

    /** Told when the reader turns night mode on or off, for an app that keeps it. */
    var onNightChanged: ((Boolean) -> Unit)? = null

    private val scope = CoroutineScope(SupervisorJob() + Dispatchers.Main.immediate)
    private val handler = Handler(Looper.getMainLooper())
    private val places = OmniDocPlaces(context)
    private val placeKey by lazy { places.key(source.displayName(context), source.contentLength(context)) }
    private val activity: Activity? = generateSequence(context) { (it as? ContextWrapper)?.baseContext }.filterIsInstance<Activity>().firstOrNull()

    private var view: OmniDocView? = null
    private var topDp = 0
    private var footDp = 0
    private var place: String? = null
    private var placeChanged = false
    private var orientation: Int? = null
    private var keptOn = false
    private var darkIcons: Pair<Boolean, Boolean>? = null

    /** How far, in screens, the reader has scrolled one way, for the bars to go or come. */
    private var travelled = 0f
    private var lastScroll = OmniDocScroll()

    val kind: OmniDocKind? get() = controller.resolvedKind.value
    val isSlides: Boolean get() = kind == OmniDocKind.PRESENTATION_OOXML
    val isSheet: Boolean get() = kind == OmniDocKind.SPREADSHEET
    val isWord: Boolean get() = kind == OmniDocKind.WORD_OOXML
    val isPdf: Boolean get() = kind == OmniDocKind.PDF

    /** Whether small pages can be shown along the foot. */
    val hasThumbnails: Boolean get() = has(OmniDocFeature.THUMBNAILS) && (isSlides || isPdf)

    /** Whether the document can be printed, as a PDF with a password cannot. */
    val canPrint: Boolean get() = has(OmniDocFeature.PRINT) && !controller.isLocked.value

    /** Whether the way this file is set out can be changed, or the slides have more to show. */
    val hasViewPanel: Boolean
        get() = has(OmniDocFeature.VIEW_MODES) || isWord && has(OmniDocFeature.READING_VIEW) ||
            hasThumbnails || isSlides && (has(OmniDocFeature.SPEAKER_NOTES) || has(OmniDocFeature.SLIDE_SHOW))

    fun has(feature: OmniDocFeature): Boolean = config.has(feature)

    /* ---- The document ---- */

    /** Opens the document in [into], under bars of these heights. */
    fun open(into: OmniDocView, topDp: Int, footDp: Int) {
        view = into
        this.topDp = topDp
        this.footDp = footDp
        into.controller = controller
        into.doubleTapZoom = has(OmniDocFeature.DOUBLE_TAP_ZOOM)
        into.onExternalLinkClicked = { uri -> set { it.copy(link = uri) } }
        into.onOpenInExternalAppRequested = { openElsewhere() }
        controller.onTapped = ::tapped
        controller.onPicked = ::picked
        controller.onHere = ::addBookmark
        controller.onMarkTapped = { id -> _state.value.marks.firstOrNull { it.id == id }?.let(::edit) }
        controller.onSay = { reader?.said(it.index, it.total, it.page, it.text) }
        if (has(OmniDocFeature.HIGHLIGHTS)) {
            into.selectionActions = listOf(HIGHLIGHT to context.getString(R.string.omnidoc_highlight), NOTE to context.getString(R.string.omnidoc_note))
            into.onSelectionAction = { id -> noting = id == NOTE; controller.send(OmniDocProtocol.cmdPickSelection()) }
        }
        if (has(OmniDocFeature.BOOKMARKS) || has(OmniDocFeature.HIGHLIGHTS)) set { it.copy(marks = store.read(placeKey)) }
        controller.onPlaceChanged = { part, past ->
            set { it.copy(sheetPlace = part.coerceAtLeast(1) to past) }
            keep(if (part == 0 && past == 0L) null else "$part.$past")
        }
        if (has(OmniDocFeature.KEEP_SCREEN_ON)) keepOn(true)
        phoneIcons(_state.value.night)

        val first = OmniDocFormat.resolve(source.displayName(context), source.readHeaderBytes(context)).kind
        val settings = settingsFor(if (first == OmniDocKind.LEGACY_OR_ODF_PROSE) guessed() else first)
        set { it.copy(view = settings) }
        into.setViewSettings(settings, false)
        into.openSource(source, _state.value.night, topDp, footDp, if (has(OmniDocFeature.REOPEN_AT_LAST_PLACE)) places.placeOf(placeKey) else null)

        scope.launch {
            controller.pagePosition.collect { at ->
                if (at == null) return@collect
                if (!isSheet) keep(if (at.first <= 1 || at.first >= at.second) null else at.first.toString())
                if (_state.value.notesOpen) loadNotes()
            }
        }
        scope.launch { controller.isShown.collect { if (it) showMarks() else stopReading() } }
        scope.launch {
            combine(controller.scroll, controller.isShown) { scroll, shown -> if (shown) scroll else null }.distinctUntilChanged().collect { if (it != null) scrolled(it) }
        }
    }

    /** Which of the two pages an older file goes to, by its name, for the settings it opens with. */
    private fun guessed(): OmniDocKind = when (OmniDocFormat.extractExtension(source.displayName(context))) {
        "ppt", "pps", "pot" -> OmniDocKind.PRESENTATION_OOXML
        else -> OmniDocKind.WORD_OOXML
    }

    private fun settingsFor(kind: OmniDocKind): OmniDocViewSettings {
        val kept = places.viewOf(kind)
        val modes = has(OmniDocFeature.VIEW_MODES)
        return OmniDocViewSettings(
            onePage = modes && kept.onePage,
            sideways = modes && kept.sideways,
            wholePage = modes && kept.wholePage,
            reading = kind == OmniDocKind.WORD_OOXML && has(OmniDocFeature.READING_VIEW) && kept.reading,
            textSize = kept.textSize,
            thumbnails = (kind == OmniDocKind.PRESENTATION_OOXML || kind == OmniDocKind.PDF) && has(OmniDocFeature.THUMBNAILS) && kept.thumbnails
        )
    }

    /** Lets go of the document. The place it was left at is kept. */
    fun close() {
        savePlace()
        stopReading()
        handler.removeCallbacksAndMessages(null)
        scope.cancel()
        if (_state.value.fullScreen || _state.value.slideShow) window(false, false)
        keepOn(false)
        phoneBars()?.let { bars ->
            darkIcons?.let { was ->
                bars.isAppearanceLightStatusBars = was.first
                bars.isAppearanceLightNavigationBars = was.second
            }
        }
        controller.onTapped = null
        controller.onPlaceChanged = null
        controller.onPicked = null
        controller.onHere = null
        controller.onMarkTapped = null
        controller.onSay = null
        view?.release()
        view = null
    }

    /** After the page that drew the document was stopped for want of memory. */
    fun reload() = controller.reload()

    private fun keep(at: String?) {
        if (!has(OmniDocFeature.REOPEN_AT_LAST_PLACE)) return
        place = at
        placeChanged = true
        handler.removeCallbacks(saver)
        handler.postDelayed(saver, 800)
    }

    private val saver = Runnable { savePlace() }

    /** Writes down where the reader is, which an app may ask for as it goes to the back. */
    fun savePlace() {
        if (!placeChanged) return
        placeChanged = false
        places.keep(placeKey, place)
    }

    /* ---- Bars ---- */

    /** The heights of the bars as they are now drawn, or would be were they not hidden. */
    fun setBarHeights(topDp: Int, footDp: Int) {
        this.topDp = topDp
        this.footDp = footDp
        applyBars()
    }

    private fun applyBars() {
        val now = _state.value
        // The bars gone, the foot's room is only what is still drawn there: a footer of the app's, or the notes
        view?.setBars(topDp, footDp, if (now.barsVisible) 0 else topDp)
    }

    private fun scrolled(now: OmniDocScroll) {
        val was = lastScroll
        lastScroll = now
        if (!has(OmniDocFeature.HIDE_BARS_ON_SCROLL) || _state.value.view.onePage || now.visible >= 1f || now.visible != was.visible) return
        val screens = (now.progress - was.progress) * (1 / now.visible - 1)
        travelled = if (screens > 0 == travelled > 0) travelled + screens else screens
        val state = _state.value
        when {
            now.progress <= 0f || travelled < -0.08f -> if (!state.barsShown) showBars(true)
            travelled > 0.08f -> if (state.barsShown && !state.searchOpen && !state.notesOpen) showBars(false)
        }
    }

    private fun showBars(shown: Boolean) {
        set { it.copy(barsShown = shown) }
        applyBars()
    }

    private fun tapped(across: Float) {
        val now = _state.value
        when {
            now.slideShow -> {
                if (across < 0.3f) controller.previousPage() else controller.nextPage()
                showSlideButtons()
            }
            now.fullScreen -> setFullScreen(false)
            !now.barsShown -> showBars(true)
        }
    }

    fun setFullScreen(on: Boolean) {
        if (on && !has(OmniDocFeature.FULL_SCREEN)) return
        set { it.copy(fullScreen = on, barsShown = true, panel = OmniDocPanel.NONE, searchOpen = it.searchOpen && !on) }
        if (on) controller.clearSearch()
        window(on, false)
        applyBars()
    }

    /* ---- Slides ---- */

    fun startSlideShow() {
        stopReading()
        set { it.copy(slideShow = true, fullScreen = false, panel = OmniDocPanel.NONE, searchOpen = false, notesOpen = false) }
        controller.clearSearch()
        controller.resetZoom()
        view?.setViewSettings(_state.value.view, true)
        window(true, true)
        applyBars()
        showSlideButtons()
    }

    fun endSlideShow() {
        handler.removeCallbacks(hideSlideButtons)
        set { it.copy(slideShow = false, slideButtons = false, notesOpen = false, barsShown = true) }
        view?.setViewSettings(_state.value.view, false)
        window(false, false)
        applyBars()
    }

    private val hideSlideButtons = Runnable { set { it.copy(slideButtons = false) } }

    fun showSlideButtons() {
        set { it.copy(slideButtons = true) }
        handler.removeCallbacks(hideSlideButtons)
        handler.postDelayed(hideSlideButtons, 3500)
    }

    fun setNotesOpen(open: Boolean) {
        set { it.copy(notesOpen = open, panel = OmniDocPanel.NONE) }
        if (open) loadNotes()
    }

    private fun loadNotes() = controller.loadNotes(controller.pagePosition.value?.first ?: 1)

    /* ---- Marks ---- */

    private val store by lazy { OmniDocMarks(context) }
    private var noting = false

    val hasMarks: Boolean get() = has(OmniDocFeature.BOOKMARKS) || has(OmniDocFeature.HIGHLIGHTS) && !isSheet

    private fun showMarks() {
        // The rows of a sheet come and go as it is scrolled, and only its bookmarks are kept
        if (isSheet) { view?.selectionActions = emptyList(); return }
        val json = org.json.JSONArray().apply { _state.value.marks.forEach { if (!it.isBookmark) put(it.toJson()) } }
        controller.send(OmniDocProtocol.cmdShowMarks(json.toString()))
    }

    private fun keepMarks(marks: List<OmniDocMark>) {
        val sorted = marks.sortedWith(compareBy({ it.page }, { it.at }, { it.down }))
        set { it.copy(marks = sorted) }
        store.write(placeKey, sorted)
        showMarks()
    }

    /** The words selected, which were asked for to be highlighted. */
    private fun picked(words: OmniDocMark?) {
        view?.endSelection()
        val color = places.lastColor
        val mark = (words ?: return).copy(id = System.currentTimeMillis(), color = color)
        keepMarks(_state.value.marks + mark)
        if (noting) set { it.copy(mark = mark, panel = OmniDocPanel.MARK, writing = true) }
    }

    /** Puts a bookmark where the reader is, or takes away the one there. */
    fun toggleBookmark() {
        val there = _state.value.bookmarkAt(controller.pagePosition.value?.first ?: 1, isSheet)
        if (there != null) removeMark(there) else controller.send(OmniDocProtocol.cmdWhereAmI())
    }

    private fun addBookmark(at: OmniDocMark) = keepMarks(_state.value.marks + at.copy(id = System.currentTimeMillis()))

    /** Opens [mark] for its colour and note to be changed. */
    fun edit(mark: OmniDocMark) = set { it.copy(mark = mark, panel = OmniDocPanel.MARK, writing = false) }

    fun changeMark(mark: OmniDocMark, color: Int = mark.color, note: String = mark.note) {
        if (color >= 0) places.lastColor = color
        val now = mark.copy(color = color, note = note.trim())
        keepMarks(_state.value.marks.map { if (it.id == mark.id) now else it })
        set { if (it.mark?.id == mark.id) it.copy(mark = now) else it }
    }

    fun removeMark(mark: OmniDocMark) {
        keepMarks(_state.value.marks.filter { it.id != mark.id })
        if (_state.value.panel == OmniDocPanel.MARK) show(OmniDocPanel.NONE)
    }

    fun goTo(mark: OmniDocMark) {
        show(OmniDocPanel.NONE)
        when {
            isSheet -> controller.send(OmniDocProtocol.cmdGoDownSheet(mark.page, mark.down))
            mark.isBookmark -> controller.goToPage(mark.page)
            else -> controller.send(OmniDocProtocol.cmdGoToMark(mark.id))
        }
    }

    /* ---- Search ---- */

    fun showResults() {
        controller.loadSearchHits()
        show(OmniDocPanel.RESULTS)
    }

    fun goTo(hit: OmniDocSearchHit) {
        show(OmniDocPanel.NONE)
        controller.goToSearchHit(hit.index)
    }

    /* ---- Reading aloud ---- */

    private var reader: OmniDocReadAloud? = null

    val canReadAloud: Boolean get() = has(OmniDocFeature.READ_ALOUD) && (isWord || isSlides || isPdf)

    /** Reads on from where the reader is, till the end or [stopReading]. */
    fun readAloud() {
        set { it.copy(panel = OmniDocPanel.NONE, searchOpen = false, barsShown = true, reading = OmniDocReading()) }
        controller.clearSearch()
        reader?.close()
        reader = OmniDocReadAloud(context, controller::send, { now -> set { it.copy(reading = now) } }) { failed ->
            reader = null
            set { it.copy(reading = null) }
            keepOn(has(OmniDocFeature.KEEP_SCREEN_ON))
            if (failed) Toast.makeText(context, R.string.omnidoc_no_voice, Toast.LENGTH_LONG).show()
        }
        keepOn(true)
    }

    fun stopReading() {
        val was = reader ?: return
        reader = null
        was.close()
        set { it.copy(reading = null) }
        keepOn(has(OmniDocFeature.KEEP_SCREEN_ON) && view != null)
    }

    fun toggleReading() {
        if (_state.value.reading?.playing == true) reader?.pause() else reader?.play()
    }

    fun stepReading(forward: Boolean) {
        reader?.step(forward)
    }

    /** The next of the speeds, and after the fastest the slowest. */
    fun nextReadingSpeed() {
        val now = _state.value.reading?.speed ?: return
        reader?.setSpeed(SPEEDS.firstOrNull { it > now } ?: SPEEDS.first())
    }

    /* ---- A picture of the page ---- */

    /** Not of a document read as words alone, which has no pages. */
    val canTakePicture: Boolean get() = has(OmniDocFeature.SAVE_PICTURE) && !(isWord && _state.value.view.reading)

    fun takePicture() {
        show(OmniDocPanel.NONE)
        val from = view ?: return
        scope.launch {
            controller.clearSearch()
            if (controller.zoomPercent.value != 100 && !isSheet) {
                controller.resetZoom()
                delay(350)
            }
            val picture = from.pictureOf(controller.pagePosition.value?.first ?: 1)
            if (picture == null) Toast.makeText(context, R.string.omnidoc_picture_failed, Toast.LENGTH_LONG).show()
            else set { it.copy(picture = picture, panel = OmniDocPanel.PICTURE) }
        }
    }

    private fun pictureName() = "${_state.value.title.substringBeforeLast('.')} - ${controller.pagePosition.value?.first ?: 1}.png"

    fun sharePicture() {
        val picture = _state.value.picture ?: return
        show(OmniDocPanel.NONE)
        OmniDocShare.sharePicture(activity ?: context, picture, pictureName())
    }

    fun savePicture() {
        val picture = _state.value.picture ?: return
        show(OmniDocPanel.NONE)
        if (android.os.Build.VERSION.SDK_INT >= 29) OmniDocShare.savePicture(context, picture, pictureName())
    }

    /* ---- Buttons ---- */

    fun show(panel: OmniDocPanel) = set {
        it.copy(panel = panel, mark = if (panel == OmniDocPanel.MARK) it.mark else null, picture = if (panel == OmniDocPanel.PICTURE) it.picture else null)
    }

    fun setSearchOpen(open: Boolean) {
        set { it.copy(searchOpen = open, panel = OmniDocPanel.NONE) }
        if (!open) controller.clearSearch()
    }

    /** The page counter: a page to go to, or the list of a workbook's sheets. */
    fun counterTapped() = show(if (isSheet) OmniDocPanel.CONTENTS else OmniDocPanel.GO_TO_PAGE)

    fun goTo(page: Int) {
        show(OmniDocPanel.NONE)
        controller.goToPage(page)
    }

    fun goTo(entry: OmniDocOutlineEntry) {
        show(OmniDocPanel.NONE)
        controller.goToOutlineEntry(entry.index)
    }

    /** What the zoom buttons say: the zoom, or the size of the text where that is what they change. */
    fun zoomShown(zoomPercent: Int): Int = if (_state.value.view.reading) _state.value.view.textSize else zoomPercent

    fun zoomIn() = zoom(true)

    fun zoomOut() = zoom(false)

    private fun zoom(larger: Boolean) {
        val now = _state.value.view
        when {
            now.reading -> setView(now.copy(textSize = now.textSize + if (larger) 10 else -10))
            larger -> controller.zoomIn()
            else -> controller.zoomOut()
        }
        if (isSheet) set { it.copy(sheetFitted = false) }
    }

    fun setView(settings: OmniDocViewSettings) {
        val now = settings.copy(textSize = settings.textSize.coerceIn(OmniDocViewSettings.MIN_TEXT, OmniDocViewSettings.MAX_TEXT))
        if (now.reading != _state.value.view.reading) controller.resetZoom()
        set { it.copy(view = now, barsShown = true) }
        view?.setViewSettings(now)
        kind?.let { places.keepView(it, now) }
        applyBars()
    }

    fun setSheetFitted(fitted: Boolean) {
        set { it.copy(sheetFitted = fitted) }
        if (fitted) controller.fitSheetWidth() else controller.resetZoom()
    }

    fun setNight(on: Boolean) {
        if (_state.value.night == on) return
        set { it.copy(night = on) }
        view?.setNightMode(on)
        if (view != null) phoneIcons(on)
        onNightChanged?.invoke(on)
    }

    fun share() {
        show(OmniDocPanel.NONE)
        OmniDocShare.share(activity ?: context, source)
    }

    fun openElsewhere() {
        show(OmniDocPanel.NONE)
        OmniDocShare.openElsewhere(activity ?: context, source)
    }

    fun print() {
        show(OmniDocPanel.NONE)
        activity?.let { controller.printOrSaveAsPdf(it, _state.value.title) }
    }

    fun dismissLink() = set { it.copy(link = null) }

    fun followLink() {
        val link = _state.value.link ?: return
        dismissLink()
        val go = Intent(Intent.ACTION_VIEW, link)
        if (activity == null) go.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
        runCatching { (activity ?: context).startActivity(go) }.onFailure { Toast.makeText(context, R.string.omnidoc_no_app, Toast.LENGTH_LONG).show() }
    }

    /** Whether Back has something to close before the viewer itself: see [back]. */
    fun wantsBack(state: OmniDocScreenState, cellSelected: Boolean): Boolean =
        state.panel != OmniDocPanel.NONE || state.searchOpen || state.reading != null || state.slideShow || state.notesOpen || state.fullScreen || cellSelected

    /** Closes the last thing opened over the document. Answers false where there is nothing but the document. */
    fun back(): Boolean {
        val now = _state.value
        when {
            now.panel != OmniDocPanel.NONE -> show(OmniDocPanel.NONE)
            now.searchOpen -> setSearchOpen(false)
            now.reading != null -> stopReading()
            now.slideShow && now.notesOpen -> setNotesOpen(false)
            now.slideShow -> endSlideShow()
            now.notesOpen -> setNotesOpen(false)
            now.fullScreen -> setFullScreen(false)
            controller.cellSelected.value -> controller.clearCellSelection()
            else -> return false
        }
        return true
    }

    /* ---- The phone ---- */

    private fun phoneBars(): WindowInsetsControllerCompat? = activity?.window?.let { WindowCompat.getInsetsController(it, it.decorView) }

    /** The clock and the like in a colour that shows on the bars under them. The app has its own back in [close]. */
    private fun phoneIcons(night: Boolean) {
        val bars = phoneBars() ?: return
        if (darkIcons == null) darkIcons = bars.isAppearanceLightStatusBars to bars.isAppearanceLightNavigationBars
        bars.isAppearanceLightStatusBars = !night
        bars.isAppearanceLightNavigationBars = !night
    }

    /** Takes the phone's own bars away and turns it on its side, or puts all back. */
    private fun window(whole: Boolean, landscape: Boolean) {
        val activity = activity ?: return
        val bars = phoneBars() ?: return
        if (whole) {
            bars.systemBarsBehavior = WindowInsetsControllerCompat.BEHAVIOR_SHOW_TRANSIENT_BARS_BY_SWIPE
            bars.hide(WindowInsetsCompat.Type.systemBars())
        } else {
            bars.show(WindowInsetsCompat.Type.systemBars())
        }
        if (landscape && orientation == null) {
            orientation = activity.requestedOrientation
            activity.requestedOrientation = ActivityInfo.SCREEN_ORIENTATION_SENSOR_LANDSCAPE
        } else if (!landscape) {
            orientation?.let { activity.requestedOrientation = it }
            orientation = null
        }
        keepOn(landscape || has(OmniDocFeature.KEEP_SCREEN_ON) && view != null)
    }

    private fun keepOn(on: Boolean) {
        if (on == keptOn) return
        keptOn = on
        val window = activity?.window ?: return
        if (on) window.addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON) else window.clearFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON)
    }

    private fun set(change: (OmniDocScreenState) -> OmniDocScreenState) {
        _state.value = change(_state.value)
    }

    private companion object {
        const val HIGHLIGHT = 0x6F6D01
        const val NOTE = 0x6F6D02
        val SPEEDS = floatArrayOf(0.75f, 1f, 1.25f, 1.5f, 2f)
    }
}
