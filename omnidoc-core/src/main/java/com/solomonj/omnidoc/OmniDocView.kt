package com.solomonj.omnidoc

import android.annotation.SuppressLint
import android.app.Activity
import android.content.Context
import android.graphics.Bitmap
import android.graphics.Canvas
import android.graphics.Color
import android.graphics.Rect
import android.net.Uri
import android.os.Build
import android.print.PrintAttributes
import android.print.PrintManager
import android.util.AttributeSet
import android.view.ActionMode
import android.view.GestureDetector
import android.view.Menu
import android.view.MenuItem
import android.view.MotionEvent
import android.view.View
import android.view.ViewGroup
import android.webkit.RenderProcessGoneDetail
import android.webkit.WebMessage
import android.webkit.WebMessagePort
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebSettings
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.FrameLayout
import kotlinx.coroutines.CompletableDeferred
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.flow.MutableStateFlow
import kotlinx.coroutines.flow.StateFlow
import kotlinx.coroutines.flow.asStateFlow
import kotlinx.coroutines.suspendCancellableCoroutine
import kotlinx.coroutines.withContext
import kotlinx.coroutines.withTimeoutOrNull
import java.io.File
import kotlin.coroutines.resume
import kotlin.math.roundToInt

/** How far down a document its reader is, [progress] from 0 to 1, and how much of it is on screen at once, [visible]. */
data class OmniDocScroll(val progress: Float = 0f, val visible: Float = 1f)

/**
 * Reactive controller for driving an [OmniDocView] from either Jetpack Compose
 * or classic Android Views/Activities.
 */
class OmniDocController {
    internal var attachedView: OmniDocView? = null

    private val _isLoading = MutableStateFlow(false)
    val isLoading: StateFlow<Boolean> = _isLoading.asStateFlow()

    private val _hasError = MutableStateFlow(false)
    val hasError: StateFlow<Boolean> = _hasError.asStateFlow()

    private val _rendererCrashed = MutableStateFlow(false)
    val rendererCrashed: StateFlow<Boolean> = _rendererCrashed.asStateFlow()

    private val _resolvedKind = MutableStateFlow<OmniDocKind?>(null)
    val resolvedKind: StateFlow<OmniDocKind?> = _resolvedKind.asStateFlow()

    private val _searchState = MutableStateFlow(OmniDocSearchState())
    val searchState: StateFlow<OmniDocSearchState> = _searchState.asStateFlow()

    private val _outline = MutableStateFlow<List<OmniDocOutlineEntry>>(emptyList())
    val outline: StateFlow<List<OmniDocOutlineEntry>> = _outline.asStateFlow()

    private val _pagePosition = MutableStateFlow<Pair<Int, Int>?>(null)
    val pagePosition: StateFlow<Pair<Int, Int>?> = _pagePosition.asStateFlow()

    /** Whether the document is on screen, and so can be searched, zoomed and printed. */
    private val _isShown = MutableStateFlow(false)
    val isShown: StateFlow<Boolean> = _isShown.asStateFlow()

    /** The zoom, with 100 for the size a document opens at. */
    private val _zoomPercent = MutableStateFlow(100)
    val zoomPercent: StateFlow<Int> = _zoomPercent.asStateFlow()

    private val _scroll = MutableStateFlow(OmniDocScroll())
    val scroll: StateFlow<OmniDocScroll> = _scroll.asStateFlow()

    /** Speaker's notes by slide, counted from one, once [loadNotes] has asked for them. */
    private val _notes = MutableStateFlow<Map<Int, String>>(emptyMap())
    val notes: StateFlow<Map<Int, String>> = _notes.asStateFlow()

    private val _slideColors = MutableStateFlow<List<Int>>(emptyList())
    val slideColors: StateFlow<List<Int>> = _slideColors.asStateFlow()

    private val _cellSelected = MutableStateFlow(false)
    val cellSelected: StateFlow<Boolean> = _cellSelected.asStateFlow()

    /** Whether the document is a PDF with a password, which is not printed. */
    private val _isLocked = MutableStateFlow(false)
    val isLocked: StateFlow<Boolean> = _isLocked.asStateFlow()

    /** A tap on nothing in particular in the document, with how far across the screen it was. */
    var onTapped: ((Float) -> Unit)? = null

    /** What the last search found, once [loadSearchHits] has asked for it: the first five hundred. */
    private val _searchHits = MutableStateFlow<List<OmniDocSearchHit>?>(null)
    val searchHits: StateFlow<List<OmniDocSearchHit>?> = _searchHits.asStateFlow()

    /** For the screen the document is on: marks, and reading aloud. */
    internal var onPicked: ((OmniDocMark?) -> Unit)? = null
    internal var onHere: ((OmniDocMark) -> Unit)? = null
    internal var onMarkTapped: ((Long) -> Unit)? = null
    internal var onSay: ((OmniDocInboundEvent.Say) -> Unit)? = null

    /** A sheet, and how far down it: what a workbook reopens at. */
    internal var onPlaceChanged: ((Int, Long) -> Unit)? = null

    fun search(query: String) {
        _searchState.value = _searchState.value.copy(query = query, isComplete = query.isEmpty())
        attachedView?.sendCommand(OmniDocProtocol.cmdSearch(query))
    }

    fun findNext() {
        attachedView?.sendCommand(OmniDocProtocol.cmdFindNext())
    }

    fun findPrevious() {
        attachedView?.sendCommand(OmniDocProtocol.cmdFindPrevious())
    }

    /** Asks for all that the search found, which then comes in [searchHits]. */
    fun loadSearchHits() {
        _searchHits.value = null
        attachedView?.sendCommand(OmniDocProtocol.cmdListHits())
    }

    fun goToSearchHit(index: Int) {
        attachedView?.sendCommand(OmniDocProtocol.cmdGoToHit(index))
    }

    internal fun send(command: String) {
        attachedView?.sendCommand(command)
    }

    fun clearSearch() {
        _searchState.value = OmniDocSearchState()
        attachedView?.sendCommand(OmniDocProtocol.cmdClearSearch())
    }

    fun setNightMode(enabled: Boolean) {
        attachedView?.setNightMode(enabled)
    }

    fun goToPage(pageOneBased: Int) {
        attachedView?.sendCommand(OmniDocProtocol.cmdGoToPage(pageOneBased))
    }

    fun goToOutlineEntry(entryIndex: Int) {
        attachedView?.sendCommand(OmniDocProtocol.cmdGoToOutlineEntry(entryIndex))
    }

    /** One step in or out. Only a sheet and a PDF go smaller than the screen is wide. */
    fun zoomIn() = zoomStep(1.25f)

    fun zoomOut() = zoomStep(0.8f)

    fun resetZoom() {
        val now = _zoomPercent.value
        if (now != 100 && now > 0) zoomStep(100f / now)
    }

    private fun zoomStep(factor: Float) {
        val now = _zoomPercent.value
        val to = (now * factor).roundToInt()
        when {
            _resolvedKind.value == OmniDocKind.SPREADSHEET -> attachedView?.sendCommand(OmniDocProtocol.cmdSheetZoom(to.coerceIn(10, 1000)))
            // Up to the width of the screen the page sets its pages smaller itself, and past it the WebView zooms
            _resolvedKind.value == OmniDocKind.PDF && now <= 100 && (now < 100 || to < 100) -> attachedView?.sendCommand(OmniDocProtocol.cmdSheetZoom(to.coerceIn(25, 100)))
            _resolvedKind.value == OmniDocKind.PDF && to < 100 -> attachedView?.zoomBy(100f / now)
            else -> attachedView?.zoomBy(factor)
        }
    }

    /** A sheet at the zoom that shows all its columns. */
    fun fitSheetWidth() {
        attachedView?.sendCommand(OmniDocProtocol.cmdFitSheet())
    }

    /** To a place in the document from 0, its start, to 1. */
    fun scrollTo(progress: Float) {
        attachedView?.sendCommand(OmniDocProtocol.cmdScrollTo(progress))
    }

    fun nextPage() {
        attachedView?.sendCommand(OmniDocProtocol.cmdStep(true))
    }

    fun previousPage() {
        attachedView?.sendCommand(OmniDocProtocol.cmdStep(false))
    }

    /** Asks for the notes of [slide], which then come in [notes]. */
    fun loadNotes(slide: Int) {
        if (slide !in _notes.value) attachedView?.sendCommand(OmniDocProtocol.cmdNotes(slide))
    }

    fun clearCellSelection() {
        attachedView?.sendCommand(OmniDocProtocol.cmdDismissOverlay())
    }

    fun reload() {
        attachedView?.reloadCurrentDocument()
    }

    /**
     * Exports or prints the currently rendered Word, Excel, PowerPoint, ODF or RTF
     * document directly to PDF / Printer using Android's system [PrintManager].
     * A PDF is handed to it as it is, but for one with a password.
     */
    fun printOrSaveAsPdf(activity: Activity, jobName: String = "Document") {
        attachedView?.printDocument(activity, jobName)
    }

    internal fun onDocumentLoadStarted(kind: OmniDocKind) {
        _resolvedKind.value = kind
        setLoading(true)
        _hasError.value = false
        _rendererCrashed.value = false
        _outline.value = emptyList()
        _pagePosition.value = null
        _searchState.value = OmniDocSearchState()
        _isShown.value = false
        _zoomPercent.value = 100
        _scroll.value = OmniDocScroll()
        _notes.value = emptyMap()
        _slideColors.value = emptyList()
        _cellSelected.value = false
        _searchHits.value = null
        _isLocked.value = false
    }

    private fun setLoading(loading: Boolean) {
        _isLoading.value = loading
        attachedView?.showLoading(if (loading) _resolvedKind.value else null)
    }

    /** The page of [kind] has loaded, and has yet to draw the document. */
    internal fun onPageFinished(kind: OmniDocKind?) {
        if (kind != null) _resolvedKind.value = kind
        if (kind == OmniDocKind.UNSUPPORTED) setLoading(false) else if (_isLoading.value) setLoading(true)
    }

    internal fun onInboundEvent(event: OmniDocInboundEvent) {
        when (event) {
            is OmniDocInboundEvent.SearchProgress -> {
                _searchState.value = _searchState.value.copy(
                    currentMatch = event.current,
                    totalMatches = event.total,
                    isComplete = event.isComplete
                )
            }
            is OmniDocInboundEvent.PageChanged -> {
                _pagePosition.value = event.currentPage to event.totalPages
            }
            is OmniDocInboundEvent.OutlineReady -> {
                _outline.value = event.entries
            }
            OmniDocInboundEvent.OpenFailed -> {
                setLoading(false)
                _hasError.value = true
            }
            OmniDocInboundEvent.OpenElsewhereRequested -> {
                attachedView?.onOpenInExternalAppRequested?.invoke()
            }
            OmniDocInboundEvent.Shown -> {
                setLoading(false)
                _isShown.value = true
            }
            OmniDocInboundEvent.FirstPages -> attachedView?.uncover()
            is OmniDocInboundEvent.SearchHits -> _searchHits.value = event.hits
            is OmniDocInboundEvent.Picked -> onPicked?.invoke(event.mark)
            is OmniDocInboundEvent.Here -> onHere?.invoke(event.mark)
            is OmniDocInboundEvent.MarkTapped -> onMarkTapped?.invoke(event.id)
            is OmniDocInboundEvent.Say -> onSay?.invoke(event)
            is OmniDocInboundEvent.Frame -> attachedView?.framed(event)
            OmniDocInboundEvent.AskingPassword -> setLoading(false)
            OmniDocInboundEvent.Locked -> _isLocked.value = true
            OmniDocInboundEvent.Loading -> setLoading(true)
            is OmniDocInboundEvent.ViewMoved -> {
                _zoomPercent.value = event.zoom
                _scroll.value = OmniDocScroll(event.progress, event.visible)
            }
            is OmniDocInboundEvent.PlaceChanged -> onPlaceChanged?.invoke(event.part, event.past)
            is OmniDocInboundEvent.Tapped -> onTapped?.invoke(event.across)
            is OmniDocInboundEvent.Notes -> _notes.value = _notes.value + (event.slide to event.text)
            is OmniDocInboundEvent.SlideColors -> _slideColors.value = event.colors
            is OmniDocInboundEvent.CellSelected -> _cellSelected.value = event.selected
            OmniDocInboundEvent.LegacySlideOutlineNotice,
            is OmniDocInboundEvent.Unknown -> Unit
        }
    }

    internal fun onRendererGone() {
        setLoading(false)
        _isShown.value = false
        _rendererCrashed.value = true
    }
}

/**
 * Sandboxed, crash-isolated Android View capable of rendering `.docx`, `.doc`, `.xlsx`, `.xls`,
 * `.csv`, `.ods`, `.pptx`, `.ppt`, `.odt`, `.rtf` and `.pdf` completely offline.
 *
 * Java & View apps can embed [OmniDocView] directly in XML or code;
 * the viewers with bars and menus, in Android views and in Compose, are built around it.
 */
class OmniDocView @JvmOverloads constructor(
    context: Context,
    attrs: AttributeSet? = null,
    defStyleAttr: Int = 0
) : FrameLayout(context, attrs, defStyleAttr) {

    private var webView: WebView? = null
    private var appPort: WebMessagePort? = null
    /** Whether the page has its end of the port. What it was to be told before that is told it then. */
    private var pageReady = false
    private var activeSource: OmniDocSource? = null
    private var nightModeEnabled: Boolean = false
    private var topInsetDp: Int = 0
    private var bottomInsetDp: Int = 0
    private var topGoneDp: Int = 0
    private var viewSettings = OmniDocViewSettings()
    private var slideShow = false

    /** Whether a double tap zooms in to where it was, and out again. */
    var doubleTapZoom: Boolean = true

    var controller: OmniDocController = OmniDocController()
        set(value) {
            field.attachedView = null
            field = value
            value.attachedView = this
        }

    var onExternalLinkClicked: ((Uri) -> Unit)? = null
    var onOpenInExternalAppRequested: (() -> Unit)? = null

    /** Lines added to the menu that comes up over selected words, by their ids, and told of in [onSelectionAction]. */
    internal var selectionActions: List<Pair<Int, String>> = emptyList()
    internal var onSelectionAction: ((Int) -> Unit)? = null
    private var selecting: ActionMode? = null

    private val mainThread = android.os.Handler(android.os.Looper.getMainLooper())

    /** Whether only a picture of the first page is wanted: see [OmniDocPreviews]. */
    private var preview = false

    private val interceptor = OmniDocInterceptor(context.applicationContext) { activeSource }

    private val loading = OmniDocLoadingView(context)

    init {
        controller.attachedView = this
        ensureWebView()
        addView(loading, LayoutParams(LayoutParams.MATCH_PARENT, LayoutParams.MATCH_PARENT))
    }

    @JvmOverloads
    fun openFile(file: File, nightMode: Boolean = nightModeEnabled) {
        openSource(OmniDocSource.FromFile(file), nightMode)
    }

    @JvmOverloads
    fun openUri(uri: Uri, displayName: String? = null, nightMode: Boolean = nightModeEnabled) {
        openSource(OmniDocSource.FromUri(uri, displayName), nightMode)
    }

    /** Opens just as much of [source] as its first page takes, off the screen. */
    internal fun openPreview(source: OmniDocSource) {
        preview = true
        openSource(source, false)
    }

    @JvmOverloads
    fun openSource(
        source: OmniDocSource,
        nightMode: Boolean = nightModeEnabled,
        topBarDp: Int = topInsetDp,
        footBarDp: Int = bottomInsetDp,
        place: String? = null
    ) {
        activeSource = source
        nightModeEnabled = nightMode
        topInsetDp = topBarDp
        bottomInsetDp = footBarDp

        val fileName = source.displayName(context)
        val resolved = OmniDocFormat.resolve(context, source)

        topGoneDp = 0
        slideShow = false
        controller.onDocumentLoadStarted(resolved.kind)
        val wv = ensureWebView()
        wv.settings.useWideViewPort = resolved.kind.useWideViewport
        wv.settings.loadWithOverviewMode = resolved.kind.useWideViewport
        wv.setBackgroundColor(if (nightMode) Color.BLACK else Color.parseColor("#F2F4F8"))

        closePort()
        pageReady = false

        val url = Uri.parse("${OmniDocInterceptor.ORIGIN_URL}/viewer/${resolved.kind.viewerHtml}")
            .buildUpon()
            .appendQueryParameter("name", fileName)
            .appendQueryParameter("ext", resolved.effectiveExtension)
            .apply {
                if (nightMode && resolved.kind.supportsNightMode) {
                    appendQueryParameter("night", "1")
                }
                if (topBarDp > 0) appendQueryParameter("top", topBarDp.toString())
                if (footBarDp > 0) appendQueryParameter("foot", footBarDp.toString())
                appendQueryParameter("view", viewSettings.encoded())
                if (preview) appendQueryParameter("thumb", "1")
                if (viewSettings.thumbnails) appendQueryParameter("strip", "1")
                // A large PDF is read as its pages are come to, where it can be read from any place in it
                val length = if (resolved.kind == OmniDocKind.PDF) source.contentLength(context) else 0
                if (length > WHOLE_PDF) appendQueryParameter("ranged", length.toString())
                // A page, or a sheet and how far down it
                if (place != null) appendQueryParameter(if ('.' in place) "at" else "resume", place)
            }
            .build()
            .toString()

        wv.loadUrl(url)
    }

    fun setNightMode(enabled: Boolean) {
        if (nightModeEnabled == enabled) return
        nightModeEnabled = enabled
        webView?.setBackgroundColor(if (enabled) Color.BLACK else Color.parseColor("#F2F4F8"))
        sendCommand(OmniDocProtocol.cmdNightMode(enabled))
    }

    /** How pages and slides are set out, now and for the next document. */
    fun setViewSettings(settings: OmniDocViewSettings, slideShow: Boolean = this.slideShow) {
        val was = viewSettings
        if (settings == was && slideShow == this.slideShow) return
        viewSettings = settings
        this.slideShow = slideShow
        if (settings.thumbnails != was.thumbnails) sendCommand(OmniDocProtocol.cmdThumbnails(settings.thumbnails))
        sendCommand(OmniDocProtocol.cmdView(settings.encoded(slideShow)))
    }

    /**
     * The room, in dp, that bars laid over the document take at its top and foot, and how much of the
     * top one has gone up out of sight. The document keeps clear of them without being laid out again.
     */
    fun setBars(topDp: Int, footDp: Int, topGoneDp: Int = 0) {
        val top = topDp != topInsetDp
        val foot = footDp != bottomInsetDp
        val gone = topGoneDp != this.topGoneDp
        topInsetDp = topDp
        bottomInsetDp = footDp
        this.topGoneDp = topGoneDp
        if (top) sendCommand(OmniDocProtocol.cmdTopBarHeightDp(topDp))
        if (foot) sendCommand(OmniDocProtocol.cmdFootInsetDp(footDp))
        if (gone) sendCommand(OmniDocProtocol.cmdTopBarGoneDp(topGoneDp))
    }

    /** What is seen until a document of [kind] is drawn, or with null no more of it. */
    internal fun showLoading(kind: OmniDocKind?) {
        if (kind == null) { loading.hide(); return }
        loading.topDp = topInsetDp
        loading.footDp = bottomInsetDp
        // An old file is not yet known for what it is, but its name says enough to draw by
        val old = OmniDocFormat.extractExtension(activeSource?.displayName(context).orEmpty())
        loading.show(if (kind == OmniDocKind.LEGACY_OR_ODF_PROSE && old in OLD_SLIDES) OmniDocKind.PRESENTATION_OOXML else kind, nightModeEnabled)
    }

    internal fun uncover() = loading.uncover()

    /* ---- Words selected ---- */

    /** Closes the menu over the selected words, and lets go of them. */
    internal fun endSelection() {
        selecting?.finish()
        selecting = null
    }

    /** The browser's own menu over selected words, with ours before its lines. */
    private inner class SelectionMenu(private val its: ActionMode.Callback) : ActionMode.Callback2() {
        private fun add(menu: Menu) = selectionActions.forEachIndexed { i, (id, title) ->
            if (menu.findItem(id) == null) menu.add(Menu.NONE, id, i, title).setShowAsAction(MenuItem.SHOW_AS_ACTION_ALWAYS)
        }

        override fun onCreateActionMode(mode: ActionMode, menu: Menu): Boolean {
            selecting = mode
            return its.onCreateActionMode(mode, menu).also { if (it) add(menu) }
        }

        override fun onPrepareActionMode(mode: ActionMode, menu: Menu): Boolean {
            val changed = its.onPrepareActionMode(mode, menu)
            add(menu)
            return changed
        }

        override fun onActionItemClicked(mode: ActionMode, item: MenuItem): Boolean {
            if (selectionActions.none { it.first == item.itemId }) return its.onActionItemClicked(mode, item)
            onSelectionAction?.invoke(item.itemId)
            return true
        }

        override fun onDestroyActionMode(mode: ActionMode) {
            selecting = null
            its.onDestroyActionMode(mode)
        }

        override fun onGetContentRect(mode: ActionMode, view: View, rect: Rect) {
            if (its is ActionMode.Callback2) its.onGetContentRect(mode, view, rect) else super.onGetContentRect(mode, view, rect)
        }
    }

    /* ---- A picture of a page ---- */

    private var frame: CompletableDeferred<OmniDocInboundEvent.Frame>? = null

    internal fun framed(at: OmniDocInboundEvent.Frame) {
        frame?.complete(at)
    }

    private suspend fun frameAt(page: Int, down: Int): OmniDocInboundEvent.Frame? {
        val waiting = CompletableDeferred<OmniDocInboundEvent.Frame>()
        frame = waiting
        sendCommand(OmniDocProtocol.cmdFrame(page, down))
        return withTimeoutOrNull(4000) { waiting.await() }
    }

    /**
     * The page or slide [page], or of a sheet what is on screen, as it is drawn there, and no taller than
     * [tallest] in px. A page longer than the screen is drawn a screen at a time. Null where it cannot be had.
     */
    suspend fun pictureOf(page: Int, tallest: Int = 8000): Bitmap? = withContext(Dispatchers.Main) {
        val wv = webView ?: return@withContext null
        if (wv.width == 0 || wv.height == 0) return@withContext null
        val px = wv.width / 10000f
        var made: Bitmap? = null
        // They would be drawn with the page
        wv.isVerticalScrollBarEnabled = false
        wv.isHorizontalScrollBarEnabled = false
        try {
            var at = frameAt(page, 0) ?: return@withContext null
            val wide = (at.width * px).roundToInt().coerceIn(1, wv.width)
            val high = (at.height * px).roundToInt().coerceIn(1, tallest)
            val picture = Bitmap.createBitmap(wide, high, Bitmap.Config.ARGB_8888)
            made = picture
            val canvas = Canvas(picture)
            canvas.drawColor(Color.WHITE)
            var done = 0
            while (done < high) {
                settled(wv)
                val top = at.top * px
                val until = minOf(high, (wv.height - top).toInt())
                if (until <= done) break
                canvas.save()
                canvas.clipRect(0, done, wide, until)
                canvas.translate(-at.left * px - wv.scrollX, top * -1f - wv.scrollY)
                wv.draw(canvas)
                canvas.restore()
                done = until
                if (done < high) at = frameAt(page, (done / px).toInt()) ?: break
            }
            picture
        } catch (_: OutOfMemoryError) {
            made?.recycle()
            null
        } finally {
            frame = null
            wv.isVerticalScrollBarEnabled = true
            wv.isHorizontalScrollBarEnabled = true
            sendCommand(OmniDocProtocol.cmdFrameNoMore())
        }
    }

    /** Waits till what the page has just laid out is what would be drawn. */
    private suspend fun settled(wv: WebView) {
        withTimeoutOrNull(1500) {
            suspendCancellableCoroutine { go ->
                wv.postVisualStateCallback(0, object : WebView.VisualStateCallback() {
                    override fun onComplete(id: Long) { if (go.isActive) go.resume(Unit) }
                })
            }
        }
    }

    internal fun zoomBy(factor: Float) {
        webView?.zoomBy(factor.coerceIn(0.02f, 50f))
    }

    private val doubleTap = GestureDetector(context, object : GestureDetector.SimpleOnGestureListener() {
        override fun onDoubleTap(e: MotionEvent): Boolean {
            // A sheet zooms itself: see xlsx-zoom.js
            if (!doubleTapZoom || slideShow || viewSettings.reading || !controller.isShown.value || controller.resolvedKind.value == OmniDocKind.SPREADSHEET) return false
            val wv = webView ?: return false
            val now = controller.zoomPercent.value.coerceAtLeast(1)
            // A PDF set smaller than the screen brings itself back: see pdf.mjs
            if (controller.resolvedKind.value == OmniDocKind.PDF && now < 100) return false
            val factor = if (now < 140) DOUBLE_TAP_PERCENT / now.toFloat() else 100f / now
            wv.zoomBy(factor)
            // It zooms about the middle of the screen, and the place tapped is to stay under the finger
            wv.scrollBy(((e.x - width / 2f) * (factor - 1)).roundToInt(), ((e.y - height / 2f) * (factor - 1)).roundToInt())
            return true
        }
    })

    override fun dispatchTouchEvent(event: MotionEvent): Boolean {
        doubleTap.onTouchEvent(event)
        return super.dispatchTouchEvent(event)
    }

    fun reloadCurrentDocument() {
        val src = activeSource ?: return
        openSource(src, nightModeEnabled, topInsetDp, bottomInsetDp)
    }

    fun printDocument(activity: Activity, jobName: String = "Document") {
        val wv = webView ?: return
        val printManager = activity.getSystemService(Context.PRINT_SERVICE) as? PrintManager ?: return
        val safeName = jobName.ifBlank { activeSource?.displayName(context) ?: "Document" }
        val source = activeSource
        val adapter = if (source != null && controller.resolvedKind.value == OmniDocKind.PDF) {
            if (controller.isLocked.value) return
            OmniDocPdfPrint(context.applicationContext, source, safeName)
        } else {
            wv.createPrintDocumentAdapter(safeName)
        }
        printManager.print(safeName, adapter, PrintAttributes.Builder().build())
    }

    internal fun sendCommand(command: String) {
        if (pageReady) appPort?.postMessage(WebMessage(command))
    }

    @SuppressLint("SetJavaScriptEnabled")
    private fun ensureWebView(): WebView {
        webView?.let { return it }

        val created = object : WebView(context) {
            override fun startActionMode(callback: ActionMode.Callback?, type: Int): ActionMode? =
                super.startActionMode(if (callback != null && selectionActions.isNotEmpty()) SelectionMenu(callback) else callback, type)
        }.apply {
            layoutParams = LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
            )
            isVerticalScrollBarEnabled = true
            isHorizontalScrollBarEnabled = true

            settings.apply {
                // JS runs strictly inside our CSP-locked virtual origin with network blocked
                javaScriptEnabled = true
                domStorageEnabled = false
                allowFileAccess = false
                allowContentAccess = false
                blockNetworkLoads = true
                cacheMode = WebSettings.LOAD_NO_CACHE
                setSupportZoom(true)
                builtInZoomControls = true
                displayZoomControls = false
                // The phone's own text size would change the letters and not the paper, and break its lines and pages elsewhere
                textZoom = 100
                mediaPlaybackRequiresUserGesture = true
                mixedContentMode = WebSettings.MIXED_CONTENT_NEVER_ALLOW
                if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.O) {
                    safeBrowsingEnabled = false
                }
            }

            webViewClient = object : WebViewClient() {
                override fun shouldInterceptRequest(
                    view: WebView,
                    request: WebResourceRequest
                ): WebResourceResponse? = interceptor.intercept(request)

                override fun shouldOverrideUrlLoading(
                    view: WebView,
                    request: WebResourceRequest
                ): Boolean {
                    val target = request.url ?: return true
                    val isInternal = target.scheme.equals("https", ignoreCase = true) &&
                        target.host.equals(OmniDocInterceptor.VIRTUAL_HOST, ignoreCase = true)
                    if (isInternal) return false

                    val scheme = target.scheme?.lowercase()
                    if (scheme in setOf("http", "https", "mailto", "tel") && request.hasGesture()) {
                        onExternalLinkClicked?.invoke(target)
                    }
                    return true
                }

                override fun onPageFinished(view: WebView, url: String?) {
                    super.onPageFinished(view, url)
                    // The page a reload or a new document has already left
                    if (activeSource == null || url?.startsWith(OmniDocInterceptor.ORIGIN_URL) != true) return
                    bindMessagePort(view)
                    controller.onPageFinished(OmniDocKind.ofPage(Uri.parse(url).path))
                }

                override fun onRenderProcessGone(
                    view: WebView,
                    detail: RenderProcessGoneDetail?
                ): Boolean {
                    // Process-isolated crash shield: destroy only the WebView, keeping host app alive!
                    teardownWebViewInstance()
                    controller.onRendererGone()
                    return true
                }
            }
        }

        // White of its own, which would flash at night before a document is opened in it
        created.setBackgroundColor(Color.TRANSPARENT)
        // Under what is seen while a document is read
        addView(created, 0)
        webView = created
        return created
    }

    private fun bindMessagePort(wv: WebView) {
        closePort()
        try {
            val channel = wv.createWebMessageChannel()
            val local = channel[0]
            val remote = channel[1]
            local.setWebMessageCallback(object : WebMessagePort.WebMessageCallback() {
                override fun onMessage(port: WebMessagePort?, message: WebMessage?) {
                    val data = message?.data ?: return
                    val event = OmniDocProtocol.parseInboundMessage(data)
                    // Not the view's own post, which waits till it is on screen: see OmniDocPreviews
                    mainThread.post { controller.onInboundEvent(event) }
                }
            })
            appPort = local
            wv.postWebMessage(
                WebMessage("vw-search-port", arrayOf(remote)),
                Uri.parse(OmniDocInterceptor.ORIGIN_URL)
            )
            pageReady = true
            // What may have changed since the address was made
            sendCommand(OmniDocProtocol.cmdTopBarHeightDp(topInsetDp))
            sendCommand(OmniDocProtocol.cmdFootInsetDp(bottomInsetDp))
            sendCommand(OmniDocProtocol.cmdTopBarGoneDp(topGoneDp))
            sendCommand(OmniDocProtocol.cmdNightMode(nightModeEnabled))
        } catch (_: Exception) {
            // Ignore on legacy WebView implementations lacking WebMessageChannel
        }
    }

    private fun closePort() {
        try {
            appPort?.close()
        } catch (_: Exception) {
        } finally {
            appPort = null
        }
    }

    private fun teardownWebViewInstance() {
        closePort()
        webView?.let { wv ->
            try {
                removeView(wv)
                wv.stopLoading()
                wv.webViewClient = WebViewClient()
                wv.destroy()
            } catch (_: Exception) {
            }
        }
        webView = null
    }

    fun release() {
        activeSource = null
        teardownWebViewInstance()
    }

    private companion object {
        const val DOUBLE_TAP_PERCENT = 220f

        /** As large as a PDF may be to be read whole, in bytes. */
        const val WHOLE_PDF = 4_000_000L
        val OLD_SLIDES = setOf("ppt", "pps", "pot")
    }
}
