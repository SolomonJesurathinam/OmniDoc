package com.solomonj.omnidoc.view

import android.annotation.SuppressLint
import android.app.AlertDialog
import android.content.Context
import android.content.res.ColorStateList
import android.graphics.Bitmap
import android.graphics.Typeface
import android.graphics.drawable.GradientDrawable
import android.text.Editable
import android.text.InputFilter
import android.text.InputType
import android.text.SpannableString
import android.text.TextUtils
import android.text.TextWatcher
import android.text.style.BackgroundColorSpan
import android.text.style.ForegroundColorSpan
import android.text.style.StyleSpan
import android.util.AttributeSet
import android.view.Gravity
import android.view.View
import android.view.ViewGroup
import android.view.inputmethod.EditorInfo
import android.view.inputmethod.InputMethodManager
import android.widget.BaseAdapter
import android.widget.EditText
import android.widget.FrameLayout
import android.widget.ImageButton
import android.widget.ImageView
import android.widget.LinearLayout
import android.widget.ListView
import android.widget.ScrollView
import android.widget.SeekBar
import android.widget.TextView
import androidx.core.view.ViewCompat
import androidx.core.view.WindowInsetsCompat
import androidx.core.view.isVisible
import androidx.core.view.updateLayoutParams
import androidx.core.view.updatePadding
import com.solomonj.omnidoc.OmniDocConfig
import com.solomonj.omnidoc.OmniDocController
import com.solomonj.omnidoc.OmniDocFeature
import com.solomonj.omnidoc.OmniDocFormat
import com.solomonj.omnidoc.OmniDocKind
import com.solomonj.omnidoc.OmniDocMark
import com.solomonj.omnidoc.OmniDocPalette
import com.solomonj.omnidoc.OmniDocPanel
import com.solomonj.omnidoc.OmniDocScreen
import com.solomonj.omnidoc.OmniDocScreenState
import com.solomonj.omnidoc.OmniDocShare
import com.solomonj.omnidoc.OmniDocSource
import com.solomonj.omnidoc.OmniDocView
import com.solomonj.omnidoc.OmniDocViewSettings
import com.solomonj.omnidoc.R
import kotlinx.coroutines.CoroutineScope
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.SupervisorJob
import kotlinx.coroutines.cancel
import kotlinx.coroutines.flow.Flow
import kotlinx.coroutines.launch
import kotlin.math.roundToInt

/**
 * A document with its bars, menus and search, in plain Android views, for a layout or an activity of the
 * app's own. [OmniDocViewerActivity] is a whole screen of it.
 *
 * Call [open], pass Back to [back], and [close] it with the screen it is on.
 */
@SuppressLint("ViewConstructor")
class OmniDocViewer @JvmOverloads constructor(context: Context, attrs: AttributeSet? = null) : FrameLayout(context, attrs) {

    /** The arrow at the top was tapped. */
    var onClose: (() -> Unit)? = null

    /** A line of the app's own in the menu was tapped: its id. */
    var onMenuItem: ((Int) -> Unit)? = null

    var onNightChanged: ((Boolean) -> Unit)? = null

    /** Whether Back would now close something here, for a screen that has to say so before the gesture. */
    var onBackWanted: ((Boolean) -> Unit)? = null

    /** What the document says, and what can be asked of it, once one is open. */
    val controller: OmniDocController? get() = screen?.controller

    private var screen: OmniDocScreen? = null
    private var scope: CoroutineScope? = null
    private var palette = OmniDocPalette.of(null, false)
    private var insets = intArrayOf(0, 0, 0, 0)
    private var footer: View? = null
    private var openWhenLaid: (() -> Unit)? = null
    private var sheet: BottomSheet? = null
    private var sheetOf: Any? = null
    private var link: AlertDialog? = null
    private var typing = false

    /** The height of the phone's keyboard. */
    private var keyboardHeight = 0

    private val document = OmniDocView(context)

    /* ---- The top bar ---- */

    private val title = text(context, 17f, 0, true).apply { maxLines = 1; ellipsize = TextUtils.TruncateAt.MIDDLE }
    private val subtitle = text(context, 12f, 0).apply { maxLines = 1 }
    private val back = iconButton(context, R.drawable.omnidoc_ic_back, R.string.omnidoc_back) { if (screen?.state?.value?.searchOpen == true) screen?.setSearchOpen(false) else onClose?.invoke() }
    private val search = iconButton(context, R.drawable.omnidoc_ic_search, R.string.omnidoc_search) { screen?.setSearchOpen(true) }
    private val bookmark = iconButton(context, R.drawable.omnidoc_ic_bookmark, R.string.omnidoc_bookmark_add) { screen?.toggleBookmark() }
    private val more = iconButton(context, R.drawable.omnidoc_ic_more, R.string.omnidoc_more) { screen?.show(OmniDocPanel.MENU) }
    private val titles = column(context) { addView(title); addView(subtitle) }
    private val query = EditText(context).apply {
        setHint(R.string.omnidoc_search_hint)
        textSize = 16f
        isSingleLine = true
        imeOptions = EditorInfo.IME_ACTION_SEARCH or EditorInfo.IME_FLAG_NO_EXTRACT_UI
        inputType = InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_NO_SUGGESTIONS
        setPadding(dp(16), 0, dp(12), 0)
    }
    private val count = text(context, 13f, 0).apply { maxLines = 1; setPadding(dp(8), 0, dp(2), 0) }
    private val previous = iconButton(context, R.drawable.omnidoc_ic_up, R.string.omnidoc_previous, 38) { screen?.controller?.findPrevious() }
    private val next = iconButton(context, R.drawable.omnidoc_ic_down, R.string.omnidoc_next, 38) { screen?.controller?.findNext() }
    private val results = iconButton(context, R.drawable.omnidoc_ic_list, R.string.omnidoc_results, 42) { keyboard(false); screen?.showResults() }
    private val endSearch = iconButton(context, R.drawable.omnidoc_ic_close, R.string.omnidoc_close, 38) { screen?.setSearchOpen(false) }
    private val searching = row(context) {
        addView(query, LinearLayout.LayoutParams(0, dp(42), 1f))
        addView(count)
        addView(previous)
        addView(next)
        addView(results)
        addView(endSearch)
    }
    private val topBar = row(context) {
        minimumHeight = dp(56)
        isClickable = true
        addView(back)
        addView(titles, LinearLayout.LayoutParams(0, WRAP, 1f).apply { marginStart = dp(6) })
        addView(searching, LinearLayout.LayoutParams(0, WRAP, 1f))
        addView(bookmark)
        addView(search)
        addView(more)
    }

    /* ---- The foot: the size of the text, notes, the bar, and a place for the app ---- */

    private val sizes = SeekBar(context).apply {
        max = (OmniDocViewSettings.MAX_TEXT - OmniDocViewSettings.MIN_TEXT) / 10
        contentDescription = context.getString(R.string.omnidoc_text_size)
    }
    private val small = text(context, 13f, 0, true).apply { text = "A" }
    private val large = text(context, 21f, 0, true).apply { text = "A" }
    private val sizer = row(context) {
        setPadding(dp(18), dp(6), dp(18), dp(6))
        elevation = dp(4).toFloat()
        isClickable = true
        addView(small)
        addView(sizes, LinearLayout.LayoutParams(0, dp(40), 1f))
        addView(large)
    }
    private val readBack = iconButton(context, R.drawable.omnidoc_ic_previous, R.string.omnidoc_read_back) { screen?.stepReading(false) }
    private val readPlay = iconButton(context, R.drawable.omnidoc_ic_pause, R.string.omnidoc_read_pause, 48) { screen?.toggleReading() }
    private val readOn = iconButton(context, R.drawable.omnidoc_ic_next, R.string.omnidoc_read_on) { screen?.stepReading(true) }
    private val readSpeed = text(context, 14f, 0, true).apply { gravity = Gravity.CENTER; minWidth = dp(58); setOnClickListener { screen?.nextReadingSpeed() } }
    private val readEnd = iconButton(context, R.drawable.omnidoc_ic_close, R.string.omnidoc_close) { screen?.stopReading() }
    private val readBar = row(context) {
        elevation = dp(6).toFloat()
        isClickable = true
        setPadding(dp(8), dp(2), dp(8), dp(2))
        addView(readBack)
        addView(readPlay)
        addView(readOn)
        addView(readSpeed, LinearLayout.LayoutParams(WRAP, dp(48)))
        addView(readEnd)
    }
    private val notesTitle = text(context, 15f, 0, true).apply { setText(R.string.omnidoc_notes) }
    private val notesClose = iconButton(context, R.drawable.omnidoc_ic_close, R.string.omnidoc_close) { screen?.setNotesOpen(false) }
    private val notesText = text(context, 16f, 0).apply { setLineSpacing(0f, 1.25f); setPadding(dp(20), 0, dp(20), dp(16)); setTextIsSelectable(true) }
    private val notesScroll = ScrollView(context).apply { addView(notesText) }
    private val notes = column(context) {
        isClickable = true
        addView(row(context) {
            setPadding(dp(20), dp(4), dp(6), 0)
            addView(notesTitle, LinearLayout.LayoutParams(0, WRAP, 1f))
            addView(notesClose)
        })
        addView(notesScroll, LinearLayout.LayoutParams(FILL, 0, 1f))
    }
    private val counter = text(context, 14f, 0, true).apply {
        gravity = Gravity.CENTER
        minWidth = dp(58)
        maxLines = 1
        setPadding(dp(10), 0, dp(10), 0)
        setOnClickListener { screen?.counterTapped() }
    }
    private val smaller = iconButton(context, R.drawable.omnidoc_ic_minus, R.string.omnidoc_zoom_out, 40) { screen?.zoomOut() }
    private val zoom = text(context, 13f, 0, true).apply {
        gravity = Gravity.CENTER
        minWidth = dp(42)
        setOnClickListener { screen?.let { if (!it.state.value.view.reading) it.controller.resetZoom() } }
    }
    private val larger = iconButton(context, R.drawable.omnidoc_ic_plus, R.string.omnidoc_zoom_in, 40) { screen?.zoomIn() }
    private val view = iconButton(context, R.drawable.omnidoc_ic_view, R.string.omnidoc_view) { screen?.show(OmniDocPanel.VIEW) }
    private val contents = iconButton(context, R.drawable.omnidoc_ic_contents, R.string.omnidoc_contents) { screen?.show(OmniDocPanel.CONTENTS) }
    private val whole = iconButton(context, R.drawable.omnidoc_ic_fullscreen, R.string.omnidoc_full_screen) { screen?.setFullScreen(true) }
    private val bottomBar = row(context) {
        minimumHeight = dp(56)
        isClickable = true
        setPadding(dp(12), 0, dp(6), 0)
        addView(counter, LinearLayout.LayoutParams(WRAP, dp(34)))
        addView(View(context), LinearLayout.LayoutParams(0, 1, 1f))
        addView(smaller)
        addView(zoom)
        addView(larger)
        addView(View(context), LinearLayout.LayoutParams(0, 1, 1f))
        addView(view)
        addView(contents)
        addView(whole)
    }
    private val footerHolder = FrameLayout(context)
    private val foot = column(context) {
        addView(readBar, LinearLayout.LayoutParams(WRAP, WRAP).apply { gravity = Gravity.CENTER_HORIZONTAL; bottomMargin = dp(12) })
        addView(sizer, LinearLayout.LayoutParams(FILL, WRAP).apply { setMargins(dp(24), 0, dp(24), dp(12)) })
        addView(notes, LinearLayout.LayoutParams(FILL, dp(240)))
        addView(bottomBar, LinearLayout.LayoutParams(FILL, WRAP))
        addView(footerHolder, LinearLayout.LayoutParams(FILL, WRAP))
    }

    /* ---- Over the document ---- */

    private val bubble = text(context, 15f, 0, true).apply { setPadding(dp(16), dp(8), dp(16), dp(8)); isVisible = false; elevation = dp(4).toFloat() }
    private val handle = ScrollHandle(context, { screen?.controller?.scrollTo(it); placeBubble() }) { held -> bubble.isVisible = held && bubble.text.isNotEmpty(); placeBubble() }
    private val leave = iconButton(context, R.drawable.omnidoc_ic_fullscreen_exit, R.string.omnidoc_full_screen_exit, 48) { screen?.setFullScreen(false) }
    private val slideAt = text(context, 15f, -1, true).apply { gravity = Gravity.CENTER; minWidth = dp(64) }
    private val slidePrevious = iconButton(context, R.drawable.omnidoc_ic_previous, R.string.omnidoc_previous) { screen?.controller?.previousPage(); screen?.showSlideButtons() }
    private val slideNext = iconButton(context, R.drawable.omnidoc_ic_next, R.string.omnidoc_next) { screen?.controller?.nextPage(); screen?.showSlideButtons() }
    private val slideNotes = iconButton(context, R.drawable.omnidoc_ic_notes, R.string.omnidoc_notes) { screen?.let { it.setNotesOpen(!it.state.value.notesOpen) } }
    private val slideEnd = iconButton(context, R.drawable.omnidoc_ic_close, R.string.omnidoc_close) { screen?.endSlideShow() }
    private val slideButtons = row(context) {
        background = rounded(0xE6101318.toInt(), dp(26).toFloat())
        isClickable = true
        setPadding(dp(8), 0, dp(8), 0)
        addView(slidePrevious)
        addView(slideAt)
        addView(slideNext)
        addView(slideNotes)
        addView(slideEnd)
    }
    private val crashedTitle = text(context, 18f, 0, true).apply { setText(R.string.omnidoc_crashed_title); gravity = Gravity.CENTER }
    private val crashedText = text(context, 14f, 0).apply { setText(R.string.omnidoc_crashed_text); gravity = Gravity.CENTER; setPadding(0, dp(8), 0, dp(20)) }
    private val reload = text(context, 15f, 0, true).apply {
        setText(R.string.omnidoc_reload)
        gravity = Gravity.CENTER
        setPadding(dp(24), dp(12), dp(24), dp(12))
        setOnClickListener { screen?.reload() }
    }
    private val crashed = column(context) {
        gravity = Gravity.CENTER
        isClickable = true
        setPadding(dp(32), 0, dp(32), 0)
        addView(crashedTitle)
        addView(crashedText)
        addView(reload, LinearLayout.LayoutParams(WRAP, WRAP))
    }

    init {
        addView(document, LayoutParams(FILL, FILL))
        addView(crashed, LayoutParams(FILL, FILL))
        addView(handle, LayoutParams(dp(48), FILL, Gravity.END))
        addView(bubble, LayoutParams(WRAP, WRAP, Gravity.END).apply { marginEnd = dp(46) })
        addView(foot, LayoutParams(FILL, WRAP, Gravity.BOTTOM))
        addView(topBar, LayoutParams(FILL, WRAP, Gravity.TOP))
        addView(leave, LayoutParams(dp(48), dp(48), Gravity.BOTTOM or Gravity.END).apply { setMargins(0, 0, dp(18), dp(22)) })
        addView(slideButtons, LayoutParams(WRAP, dp(52), Gravity.BOTTOM or Gravity.CENTER_HORIZONTAL).apply { bottomMargin = dp(22) })
        listOf(crashed, handle, leave, slideButtons, notes, sizer, readBar).forEach { it.isVisible = false }

        ViewCompat.setOnApplyWindowInsetsListener(this) { _, given ->
            val bars = given.getInsets(WindowInsetsCompat.Type.systemBars() or WindowInsetsCompat.Type.displayCutout())
            val keys = given.getInsets(WindowInsetsCompat.Type.ime()).bottom
            insets = intArrayOf(bars.left, bars.top, bars.right, bars.bottom)
            // A password is typed in the page itself, whose card the keyboard would cover
            val above = if (screen?.controller?.isShown?.value == true) 0 else keys
            if ((document.layoutParams as LayoutParams).bottomMargin != above) document.updateLayoutParams<LayoutParams> { bottomMargin = above }
            keyboardHeight = keys
            render()
            sheet?.setKeyboard(keys)
            given
        }
        // The document is told of a bar's height as it is, after its words and buttons have been laid out
        addOnLayoutChangeListener { _, _, _, _, _, _, _, _, _ -> measured() }
        foot.addOnLayoutChangeListener { _, _, _, _, _, _, _, _, _ -> measured() }
        topBar.addOnLayoutChangeListener { _, _, _, _, _, _, _, _, _ -> measured() }

        query.addTextChangedListener(object : TextWatcher {
            override fun beforeTextChanged(s: CharSequence?, start: Int, count: Int, after: Int) = Unit
            override fun onTextChanged(s: CharSequence?, start: Int, before: Int, count: Int) = Unit
            override fun afterTextChanged(s: Editable?) {
                if (!typing) screen?.controller?.search(s.toString())
            }
        })
        query.setOnEditorActionListener { _, _, _ -> screen?.controller?.findNext(); true }
        sizes.setOnSeekBarChangeListener(object : SeekBar.OnSeekBarChangeListener {
            override fun onProgressChanged(bar: SeekBar?, progress: Int, fromUser: Boolean) {
                val screen = screen ?: return
                if (fromUser) screen.setView(screen.state.value.view.copy(textSize = OmniDocViewSettings.MIN_TEXT + progress * 10))
            }
            override fun onStartTrackingTouch(bar: SeekBar?) = Unit
            override fun onStopTrackingTouch(bar: SeekBar?) = Unit
        })
    }

    /** Shows [source], with what [config] says of it. */
    @JvmOverloads
    fun open(source: OmniDocSource, config: OmniDocConfig = OmniDocConfig(), nightMode: Boolean = false) {
        close()
        val screen = OmniDocScreen(context, source, config, nightMode)
        this.screen = screen
        screen.onNightChanged = { onNightChanged?.invoke(it) }
        val scope = CoroutineScope(SupervisorJob() + Dispatchers.Main.immediate)
        this.scope = scope
        fun <T> follow(flow: Flow<T>, then: (T) -> Unit) = scope.launch { flow.collect { then(it) } }
        val said = screen.controller
        follow(screen.state) { render() }
        follow(said.resolvedKind) { render() }
        follow(said.isShown) { render(); requestApplyInsets() }
        follow(said.rendererCrashed) { render() }
        follow(said.cellSelected) { tellBack() }
        follow(said.pagePosition) { showPlace() }
        follow(said.zoomPercent) { showPlace() }
        follow(said.scroll) { showPlace() }
        follow(said.searchState) { showCount() }
        follow(said.notes) { showNotes() }
        follow(said.searchHits) { if (screen.state.value.panel == OmniDocPanel.RESULTS) { sheetOf = null; render() } }
        follow(said.outline) { if (screen.state.value.panel == OmniDocPanel.CONTENTS) { sheetOf = null; render() } }

        // Once the bars have their heights, so that the document starts clear of them
        val go = { screen.open(document, topDp(), footDp()) }
        if (isLaidOut) go() else openWhenLaid = go
    }

    /** Closes whatever is open over the document, and answers whether there was anything. */
    fun back(): Boolean = screen?.back() == true

    /** Writes down where the reader is, for a screen that goes to the back. */
    fun savePlace() {
        screen?.savePlace()
    }

    /** Lets go of the document. */
    fun close() {
        openWhenLaid = null
        scope?.cancel()
        scope = null
        link?.dismiss()
        link = null
        closeSheet()
        screen?.close()
        screen = null
    }

    /** A view of the app's own under the bottom bar, such as a banner, or null to take it away. */
    fun setFooter(view: View?) {
        footer = view
        footerHolder.removeAllViews()
        if (view != null) footerHolder.addView(view)
    }

    /* ---- Heights ---- */

    private fun inDp(px: Int): Int = (px / resources.displayMetrics.density).roundToInt()

    private fun topDp() = inDp(topBar.height)

    /** What is drawn at the foot. */
    private fun footDp(): Int {
        val state = screen?.state?.value ?: return 0
        if (state.slideShow) return if (notes.isVisible) inDp(notes.height) else 0
        var px = footerHolder.height + foot.paddingBottom
        if (notes.isVisible) px += notes.height
        px += floating()
        if (state.barsVisible) px += bottomBar.height
        return if (state.barsVisible || footer != null || notes.isVisible) inDp(px) else 0
    }

    /** The height of what floats over the document above the bar. */
    private fun floating() = listOf(sizer, readBar).sumOf { if (it.isVisible) it.height + dp(12) else 0 }

    private fun measured() {
        openWhenLaid?.let {
            if (width == 0 || topBar.height == 0) return
            openWhenLaid = null
            it()
            return
        }
        screen?.setBarHeights(topDp(), footDp())
        placeHandle()
    }

    private fun placeHandle() {
        val state = screen?.state?.value ?: return
        val top = if (state.barsVisible) topBar.height else insets[1]
        val under = if (state.barsVisible || notes.isVisible) foot.height - floating() else insets[3]
        val at = handle.layoutParams as LayoutParams
        if (at.topMargin == top + dp(12) && at.bottomMargin == under + dp(12)) return
        // Not from inside a layout
        post { handle.updateLayoutParams<LayoutParams> { topMargin = top + dp(12); bottomMargin = under + dp(12) } }
    }

    private fun placeBubble() {
        bubble.translationY = handle.middle - bubble.height / 2f
    }

    /* ---- Drawing the state ---- */

    private fun render() {
        val screen = screen ?: return
        val state = screen.state.value
        val shown = screen.controller.isShown.value
        val gone = screen.controller.rendererCrashed.value
        palette = OmniDocPalette.of(screen.kind, state.night, screen.config.accentColor)
        paint()

        title.text = state.title
        subtitle.setText(when (screen.kind) {
            OmniDocKind.WORD_OOXML -> if (OmniDocFormat.extractExtension(state.title) == "txt") R.string.omnidoc_text else R.string.omnidoc_word
            OmniDocKind.SPREADSHEET -> R.string.omnidoc_sheet
            OmniDocKind.PRESENTATION_OOXML -> R.string.omnidoc_slides
            OmniDocKind.PDF -> R.string.omnidoc_pdf
            OmniDocKind.UNSUPPORTED -> R.string.omnidoc_unsupported
            else -> R.string.omnidoc_document
        })
        crashed.isVisible = gone
        topBar.updatePadding(left = insets[0] + dp(6), top = insets[1], right = insets[2] + dp(2))
        foot.updatePadding(bottom = if (state.slideShow || state.fullScreen && footer == null && !state.notesOpen) 0 else insets[3])
        bottomBar.updatePadding(left = insets[0] + dp(12), right = insets[2] + dp(6))

        titles.isVisible = !state.searchOpen
        searching.isVisible = state.searchOpen
        search.isVisible = !state.searchOpen && shown && screen.has(OmniDocFeature.SEARCH)
        more.isVisible = !state.searchOpen && hasMenu(screen)
        bookmark.isVisible = !state.searchOpen && shown && screen.has(OmniDocFeature.BOOKMARKS)
        results.isVisible = screen.has(OmniDocFeature.SEARCH_RESULTS)
        // The arrow closes the search too, and there is little room beside the words
        endSearch.isVisible = !results.isVisible
        readBar.isVisible = state.reading != null
        state.reading?.let { now ->
            readPlay.setImageResource(if (now.playing) R.drawable.omnidoc_ic_pause else R.drawable.omnidoc_ic_play)
            readPlay.contentDescription = context.getString(if (now.playing) R.string.omnidoc_read_pause else R.string.omnidoc_read_play)
            readSpeed.text = "${now.speed.toString().removeSuffix(".0")}×"
            readSpeed.contentDescription = context.getString(R.string.omnidoc_read_speed) + " " + readSpeed.text
        }
        // Not by its focus, which is lost as soon as the search bar is hidden
        if (state.searchOpen != searchDrawn) keyboardFor(state.searchOpen, screen)

        // Out of sight and not gone, so that the height it takes when it is back stays known
        move(topBar, state.barsVisible, -1)
        bottomBar.isVisible = state.barsVisible && shown && hasBottomBar(screen)
        sizer.isVisible = state.view.reading && screen.isWord && state.barsVisible && shown
        sizes.progress = (state.view.textSize - OmniDocViewSettings.MIN_TEXT) / 10
        counter.isVisible = screen.has(OmniDocFeature.PAGE_COUNTER)
        listOf(smaller, zoom, larger).forEach { it.isVisible = screen.has(OmniDocFeature.ZOOM_BUTTONS) }
        view.isVisible = screen.hasViewPanel
        contents.isVisible = screen.has(OmniDocFeature.CONTENTS)
        whole.isVisible = screen.has(OmniDocFeature.FULL_SCREEN)
        footerHolder.isVisible = footer != null && !state.slideShow
        leave.isVisible = state.fullScreen
        leave.updateLayoutParams<LayoutParams> { bottomMargin = dp(22) + if (footer != null) footerHolder.height else 0 }
        slideButtons.isVisible = state.slideShow && state.slideButtons && !state.notesOpen
        notes.isVisible = state.notesOpen
        notes.updateLayoutParams { height = (this@OmniDocViewer.height * if (state.slideShow) 0.5f else 0.38f).toInt().coerceIn(dp(140), dp(340)) }

        showPlace()
        showNotes()
        showSheet(screen, state)
        showLink(screen, state)
        tellBack()
    }

    private fun move(bar: View, shown: Boolean, way: Int) {
        val to = if (shown) 0f else way * bar.height.toFloat()
        if (shown) bar.visibility = View.VISIBLE
        if (bar.translationY == to) { if (!shown) bar.visibility = View.INVISIBLE; return }
        bar.animate().translationY(to).setDuration(160).withEndAction { if (!shown) bar.visibility = View.INVISIBLE }
    }

    private fun hasBottomBar(screen: OmniDocScreen) = screen.hasViewPanel ||
        listOf(OmniDocFeature.PAGE_COUNTER, OmniDocFeature.ZOOM_BUTTONS, OmniDocFeature.CONTENTS, OmniDocFeature.FULL_SCREEN).any(screen::has)

    private fun hasMenu(screen: OmniDocScreen) = screen.config.menuItems.isNotEmpty() ||
        listOf(OmniDocFeature.SHARE, OmniDocFeature.OPEN_ELSEWHERE, OmniDocFeature.PRINT, OmniDocFeature.NIGHT_MODE, OmniDocFeature.SAVE_PICTURE).any(screen::has) || screen.hasMarks || screen.canReadAloud

    private var painted: OmniDocPalette? = null

    private fun paint() {
        if (painted == palette) return
        painted = palette
        val p = palette
        setBackgroundColor(p.surface)
        listOf(topBar, bottomBar, notes, footerHolder, crashed).forEach { it.setBackgroundColor(p.surface) }
        foot.setBackgroundColor(0)
        topBar.elevation = dp(2).toFloat()
        bottomBar.elevation = dp(2).toFloat()
        listOf(title, notesTitle, notesText, readSpeed, zoom, crashedTitle, query, small, large).forEach { it.setTextColor(p.ink) }
        listOf(subtitle, count, crashedText).forEach { it.setTextColor(p.muted) }
        query.setHintTextColor(p.muted)
        query.background = rounded(p.accentSoft, dp(21).toFloat())
        listOf(back, bookmark, search, more, previous, next, results, endSearch, readBack, readPlay, readOn, readEnd, notesClose, smaller, larger, view, contents, whole).forEach { it.tint(p.ink) }
        listOf<ImageButton>(slidePrevious, slideNext, slideNotes, slideEnd).forEach { it.tint(-1) }
        counter.setTextColor(p.accent)
        counter.background = touchable(p.accent, rounded(p.accentSoft, dp(17).toFloat()))
        sizer.background = rounded(p.surface, dp(26).toFloat())
        readBar.background = rounded(p.surface, dp(26).toFloat())
        val accent = android.content.res.ColorStateList.valueOf(p.accent)
        sizes.progressTintList = accent
        sizes.thumbTintList = accent
        handle.color = p.accent
        handle.ink = p.onAccent
        bubble.background = rounded(p.accent, dp(20).toFloat())
        bubble.setTextColor(p.onAccent)
        reload.background = touchable(p.onAccent, rounded(p.accent, dp(22).toFloat()))
        reload.setTextColor(p.onAccent)
        leave.background = touchable(-1, rounded(0xCC3C424D.toInt(), dp(24).toFloat()))
        leave.imageTintList = android.content.res.ColorStateList.valueOf(-1)
        sheetOf = null
    }

    /** The page, the zoom and the handle, which change as the document moves. */
    private fun showPlace() {
        val screen = screen ?: return
        val state = screen.state.value
        val said = screen.controller
        val at = said.pagePosition.value
        val scroll = said.scroll.value
        val percent = "${(scroll.progress * 100).roundToInt()}%"
        val place = if (state.view.reading && screen.isWord) percent else at?.let { "${it.first} / ${it.second}" }.orEmpty()
        val kept = state.bookmarkAt(at?.first ?: 1, screen.isSheet) != null
        bookmark.setImageResource(if (kept) R.drawable.omnidoc_ic_bookmark_on else R.drawable.omnidoc_ic_bookmark)
        bookmark.contentDescription = context.getString(if (kept) R.string.omnidoc_bookmark_remove else R.string.omnidoc_bookmark_add)
        bookmark.tint(if (kept) palette.accent else palette.ink)
        counter.text = place
        counter.visibility = when {
            !screen.has(OmniDocFeature.PAGE_COUNTER) -> View.GONE
            place.isEmpty() -> View.INVISIBLE
            else -> View.VISIBLE
        }
        zoom.text = "${screen.zoomShown(said.zoomPercent.value)}%"
        slideAt.text = place
        handle.isVisible = screen.has(OmniDocFeature.SCROLL_HANDLE) && said.isShown.value && !state.slideShow && !state.view.onePage && scroll.visible < 0.6f
        handle.progress = scroll.progress
        bubble.text = when {
            state.view.reading && screen.isWord -> percent
            at == null || screen.isSheet -> percent
            else -> context.getString(if (screen.isSlides) R.string.omnidoc_slide_bubble else R.string.omnidoc_page_bubble, at.first)
        }
        if (bubble.isVisible) placeBubble()
        if (state.notesOpen) showNotes()
    }

    private fun showCount() {
        val said = screen?.controller?.searchState?.value ?: return
        count.isVisible = said.query.isNotEmpty()
        count.text = context.getString(R.string.omnidoc_search_count, said.currentMatch, said.totalMatches)
        listOf(previous, next, results).forEach { it.isEnabled = said.totalMatches > 0; it.alpha = if (it.isEnabled) 1f else 0.35f }
    }

    private var notesOf = 0

    private fun showNotes() {
        val screen = screen ?: return
        if (!screen.state.value.notesOpen) return
        val slide = screen.controller.pagePosition.value?.first ?: 1
        val words = screen.controller.notes.value[slide]
        if (notesOf != slide) notesScroll.scrollTo(0, 0)
        notesOf = slide
        val says = if (words == null) "" else words.ifEmpty { context.getString(R.string.omnidoc_notes_none) }
        if (notesText.text.toString() != says) notesText.text = says
    }

    private fun tellBack() {
        val screen = screen ?: return
        onBackWanted?.invoke(screen.wantsBack(screen.state.value, screen.controller.cellSelected.value))
    }

    /** Whether the search was open when last drawn. */
    private var searchDrawn = false

    private fun keyboardFor(search: Boolean, screen: OmniDocScreen) {
        searchDrawn = search
        if (!search) {
            keyboard(false)
            query.clearFocus()
            return
        }
        typing = true
        query.setText(screen.controller.searchState.value.query)
        typing = false
        query.requestFocus()
        query.post { keyboard(true) }
    }

    private fun keyboard(up: Boolean, into: View = query) {
        val keys = context.getSystemService(InputMethodManager::class.java)
        if (up) keys.showSoftInput(into, InputMethodManager.SHOW_IMPLICIT) else keys.hideSoftInputFromWindow(windowToken, 0)
    }

    /* ---- What comes up over the document ---- */

    private fun showSheet(screen: OmniDocScreen, state: OmniDocScreenState) {
        if (state.panel == OmniDocPanel.NONE) { closeSheet(); return }
        val of = listOf(state.panel, state.view, state.sheetFitted, state.night, palette, insets[3], state.marks.takeIf { state.panel == OmniDocPanel.MARKS }, state.mark?.color)
        if (of == sheetOf) return
        val again = sheet != null && (sheetOf as? List<*>)?.firstOrNull().let { it == null || it == state.panel }
        closeSheet()
        sheetOf = of
        if (state.panel == OmniDocPanel.GO_TO_PAGE) { askPage(screen); return }
        val content = when (state.panel) {
            OmniDocPanel.MENU -> menu(screen, state)
            OmniDocPanel.VIEW -> viewPanel(screen, state)
            OmniDocPanel.RESULTS -> resultsPanel(screen)
            OmniDocPanel.MARKS -> marksPanel(screen, state)
            OmniDocPanel.MARK -> markPanel(screen, state.mark ?: return)
            OmniDocPanel.PICTURE -> picturePanel(screen, state.picture ?: return)
            else -> contentsPanel(screen)
        }
        val made = BottomSheet(context, palette, insets[3], content) { screen.show(OmniDocPanel.NONE) }
        addView(made, LayoutParams(FILL, FILL))
        made.elevation = dp(16).toFloat()
        sheet = made
        made.setKeyboard(keyboardHeight)
        if (!again) made.rise()
    }

    private fun closeSheet() {
        keepNote?.let { keep ->
            keepNote = null
            keep()
            keyboard(false)
        }
        sheet?.let { removeView(it) }
        sheet = null
        sheetOf = null
    }

    private fun icon(id: Int) = context.getDrawable(id)

    private fun menu(screen: OmniDocScreen, state: OmniDocScreenState): View = scrolling(column(context) {
        val shown = screen.controller.isShown.value
        fun line(icon: Int, title: Int, on: Boolean? = null, tap: () -> Unit) = addView(MenuLine(context, palette, icon(icon), context.getString(title), on, tap))
        if (screen.has(OmniDocFeature.SHARE)) line(R.drawable.omnidoc_ic_share, R.string.omnidoc_share) { screen.share() }
        if (screen.has(OmniDocFeature.OPEN_ELSEWHERE)) line(R.drawable.omnidoc_ic_open_elsewhere, R.string.omnidoc_open_elsewhere) { screen.openElsewhere() }
        if (shown && screen.canReadAloud) line(R.drawable.omnidoc_ic_speaker, R.string.omnidoc_read_aloud) { screen.readAloud() }
        if (shown && screen.hasMarks) line(R.drawable.omnidoc_ic_bookmark, if (screen.isSheet || !screen.has(OmniDocFeature.HIGHLIGHTS)) R.string.omnidoc_marks_sheet else R.string.omnidoc_marks) { screen.show(OmniDocPanel.MARKS) }
        if (shown && screen.canTakePicture) {
            line(R.drawable.omnidoc_ic_picture, if (screen.isSheet) R.string.omnidoc_picture_sheet else if (screen.isSlides) R.string.omnidoc_picture_slide else R.string.omnidoc_picture_page) { screen.takePicture() }
        }
        if (shown && screen.canPrint) line(R.drawable.omnidoc_ic_print, if (screen.isPdf) R.string.omnidoc_print_pdf else R.string.omnidoc_print) { screen.print() }
        if (screen.has(OmniDocFeature.NIGHT_MODE)) line(R.drawable.omnidoc_ic_night, R.string.omnidoc_night, state.night) { screen.setNight(!state.night) }
        if (screen.config.menuItems.isNotEmpty() && childCount > 0) {
            addView(View(context).apply { setBackgroundColor(palette.line) }, LinearLayout.LayoutParams(FILL, dp(1)).apply { setMargins(dp(20), dp(6), dp(20), dp(6)) })
        }
        screen.config.menuItems.forEach { item ->
            addView(MenuLine(context, palette, if (item.icon != 0) icon(item.icon) else null, item.title) {
                screen.show(OmniDocPanel.NONE)
                onMenuItem?.invoke(item.id)
            })
        }
    })

    private fun heading(words: Int) = text(context, 19f, palette.ink, true).apply { setText(words); setPadding(dp(22), dp(2), dp(22), dp(6)) }

    private fun scrolling(content: View): View = ScrollView(context).apply { addView(content) }

    private fun viewPanel(screen: OmniDocScreen, state: OmniDocScreenState): View = scrolling(column(context) {
        val now = state.view
        val modes = screen.has(OmniDocFeature.VIEW_MODES)
        val slides = screen.isSlides
        addView(heading(R.string.omnidoc_view))
        fun choose(label: Int, first: Int, second: Int, on: Boolean, pick: (Boolean) -> Unit) =
            addView(Choices(context, palette, label, listOf(first, second), if (on) 1 else 0) { pick(it == 1) })
        if (screen.isSheet) {
            choose(R.string.omnidoc_size, R.string.omnidoc_normal_size, R.string.omnidoc_sheet_width, state.sheetFitted) { screen.setSheetFitted(it) }
            return@column
        }
        if (screen.isWord && screen.has(OmniDocFeature.READING_VIEW)) {
            choose(R.string.omnidoc_layout, R.string.omnidoc_print_layout, R.string.omnidoc_fit_text, now.reading) { screen.setView(now.copy(reading = it)) }
        }
        if (modes && !(now.reading && screen.isWord)) {
            choose(if (slides) R.string.omnidoc_slides_label else R.string.omnidoc_pages, R.string.omnidoc_continuous, if (slides) R.string.omnidoc_one_slide else R.string.omnidoc_one_page, now.onePage) {
                screen.setView(now.copy(onePage = it))
            }
            choose(R.string.omnidoc_scroll, R.string.omnidoc_up_down, R.string.omnidoc_sideways, now.sideways) { screen.setView(now.copy(sideways = it)) }
            choose(R.string.omnidoc_fit, R.string.omnidoc_page_width, if (slides) R.string.omnidoc_whole_slide else R.string.omnidoc_whole_page, now.wholePage) { screen.setView(now.copy(wholePage = it)) }
        }
        if (slides || screen.hasThumbnails) {
            addView(View(context), LinearLayout.LayoutParams(FILL, dp(8)))
            fun line(icon: Int, title: Int, on: Boolean?, tap: () -> Unit) = addView(MenuLine(context, palette, icon(icon), context.getString(title), on, tap))
            if (screen.hasThumbnails) line(R.drawable.omnidoc_ic_thumbnails, R.string.omnidoc_thumbnails, now.thumbnails) { screen.setView(now.copy(thumbnails = !now.thumbnails)) }
            if (slides && screen.has(OmniDocFeature.SPEAKER_NOTES)) line(R.drawable.omnidoc_ic_notes, R.string.omnidoc_notes, state.notesOpen) { screen.setNotesOpen(!state.notesOpen) }
            if (slides && screen.has(OmniDocFeature.SLIDE_SHOW)) line(R.drawable.omnidoc_ic_play, R.string.omnidoc_slide_show, null) { screen.startSlideShow() }
        }
    })

    private fun contentsPanel(screen: OmniDocScreen): View = column(context) {
        val entries = screen.controller.outline.value
        val colors = screen.controller.slideColors.value
        val here = screen.controller.pagePosition.value?.first ?: 0
        // The last heading at or before the page on screen
        val current = entries.indexOfLast { it.place in 1..here }.let { last -> if (last < 0) -1 else entries.indexOfFirst { it.place == entries[last].place } }
        addView(heading(when {
            screen.isSlides -> R.string.omnidoc_contents_slides
            screen.isSheet -> R.string.omnidoc_contents_sheets
            else -> R.string.omnidoc_contents
        }))
        if (entries.isEmpty()) {
            addView(text(context, 15f, palette.muted).apply { setText(R.string.omnidoc_contents_none); setPadding(dp(22), dp(12), dp(22), dp(20)) })
            return@column
        }
        val list = ListView(context).apply {
            divider = null
            isVerticalScrollBarEnabled = entries.size > 12
            adapter = object : BaseAdapter() {
                override fun getCount() = entries.size
                override fun getItem(i: Int) = entries[i]
                override fun getItemId(i: Int) = i.toLong()
                override fun getView(i: Int, old: View?, parent: ViewGroup?): View {
                    val entry = entries[i]
                    val on = i == current
                    return row(context) {
                        minimumHeight = dp(if (screen.isSlides) 56 else 48)
                        setPadding(dp(22 + entry.depth.coerceAtMost(6) * 16), dp(6), dp(22), dp(6))
                        background = touchable(palette.ink, if (on) rounded(palette.accentSoft, 0f) else null)
                        if (screen.isSlides) {
                            addView(View(context).apply {
                                background = GradientDrawable().apply { setColor(colors.getOrElse(i) { -1 }); cornerRadius = dp(3).toFloat(); setStroke(dp(1), palette.line) }
                            }, LinearLayout.LayoutParams(dp(52), dp(32)).apply { marginEnd = dp(16) })
                        }
                        addView(text(context, 15f, if (on) palette.accent else palette.ink, on || entry.depth == 0).apply {
                            text = entry.title
                            maxLines = 2
                            ellipsize = TextUtils.TruncateAt.END
                        }, LinearLayout.LayoutParams(0, WRAP, 1f))
                        if (entry.place > 0) addView(text(context, 13f, if (on) palette.accent else palette.muted).apply { text = entry.place.toString(); setPadding(dp(12), 0, 0, 0) })
                        setOnClickListener { if (entry.place > 0) screen.goTo(entry) }
                    }
                }
            }
            if (current > 3) setSelection(current - 3)
        }
        val most = (this@OmniDocViewer.height * 0.62f).toInt()
        val wanted = dp(if (screen.isSlides) 56 else 48) * entries.size
        addView(list, LinearLayout.LayoutParams(FILL, minOf(most, wanted.coerceAtLeast(dp(48)))))
    }

    /** A list as long as its lines, up to most of the screen. */
    private fun lines(count: Int, high: Int, line: (Int) -> View): Pair<ListView, LinearLayout.LayoutParams> = ListView(context).apply {
        divider = null
        isVerticalScrollBarEnabled = count > 10
        adapter = object : BaseAdapter() {
            override fun getCount() = count
            override fun getItem(i: Int) = i
            override fun getItemId(i: Int) = i.toLong()
            override fun getView(i: Int, old: View?, parent: ViewGroup?): View = line(i)
        }
    } to LinearLayout.LayoutParams(FILL, if (dp(high) * count > height * 0.62f) (height * 0.62f).toInt() else WRAP)

    private fun nothing(words: Int) = text(context, 15f, palette.muted).apply { setText(words); setLineSpacing(0f, 1.2f); setPadding(dp(22), dp(10), dp(22), dp(20)) }

    /** The page something is on, or its sheet by name. */
    private fun placeOf(page: Int, label: String) = text(context, 13f, palette.muted).apply {
        text = label.ifEmpty { page.toString() }
        maxLines = 1
        maxWidth = dp(110)
        ellipsize = TextUtils.TruncateAt.END
        setPadding(dp(14), 0, 0, 0)
    }

    private fun resultsPanel(screen: OmniDocScreen): View = column(context) {
        addView(heading(R.string.omnidoc_results))
        val hits = screen.controller.searchHits.value
        val total = screen.controller.searchState.value.totalMatches
        if (hits == null) { addView(View(context), LinearLayout.LayoutParams(FILL, dp(120))); return@column }
        if (hits.isEmpty()) { addView(nothing(R.string.omnidoc_results_none)); return@column }
        if (hits.size < total) addView(text(context, 13f, palette.muted).apply { text = context.getString(R.string.omnidoc_results_first, hits.size, total); setPadding(dp(22), 0, dp(22), dp(6)) })
        val (list, size) = lines(hits.size, 60) { i ->
            val hit = hits[i]
            row(context) {
                minimumHeight = dp(56)
                setPadding(dp(22), dp(8), dp(22), dp(8))
                background = touchable(palette.ink, null)
                addView(text(context, 15f, palette.ink).apply {
                    text = SpannableString(hit.text).apply {
                        setSpan(BackgroundColorSpan(palette.accentSoft), hit.start, hit.end, 0)
                        setSpan(ForegroundColorSpan(palette.accent), hit.start, hit.end, 0)
                        setSpan(StyleSpan(Typeface.BOLD), hit.start, hit.end, 0)
                    }
                    maxLines = 2
                    ellipsize = TextUtils.TruncateAt.END
                }, LinearLayout.LayoutParams(0, WRAP, 1f))
                addView(placeOf(hit.page, hit.label))
                setOnClickListener { screen.goTo(hit) }
            }
        }
        val now = screen.controller.searchState.value.currentMatch - 1
        if (now in 4 until hits.size) list.setSelection(now - 2)
        addView(list, size)
    }

    private fun marksPanel(screen: OmniDocScreen, state: OmniDocScreenState): View = column(context) {
        val plain = screen.isSheet || !screen.has(OmniDocFeature.HIGHLIGHTS)
        addView(heading(if (plain) R.string.omnidoc_marks_sheet else R.string.omnidoc_marks))
        val marks = state.marks
        if (marks.isEmpty()) { addView(nothing(if (plain) R.string.omnidoc_marks_none_sheet else R.string.omnidoc_marks_none)); return@column }
        val (list, size) = lines(marks.size, 64) { i ->
            val mark = marks[i]
            row(context) {
                minimumHeight = dp(58)
                setPadding(dp(22), dp(8), dp(8), dp(8))
                background = touchable(palette.ink, null)
                addView(if (mark.isBookmark) ImageView(context).apply { setImageResource(R.drawable.omnidoc_ic_bookmark_on); imageTintList = ColorStateList.valueOf(palette.accent) }
                    else View(context).apply { background = rounded(OmniDocMark.COLORS[mark.color % 4], dp(4).toFloat()) },
                    if (mark.isBookmark) LinearLayout.LayoutParams(dp(22), dp(22)) else LinearLayout.LayoutParams(dp(18), dp(18)).apply { marginStart = dp(2); marginEnd = dp(2) })
                addView(column(context) {
                    addView(text(context, 15f, palette.ink).apply { text = mark.text.ifEmpty { context.getString(R.string.omnidoc_bookmark) }; maxLines = 2; ellipsize = TextUtils.TruncateAt.END })
                    if (mark.note.isNotEmpty()) addView(text(context, 13f, palette.muted).apply { text = mark.note; maxLines = 2; ellipsize = TextUtils.TruncateAt.END; setPadding(0, dp(2), 0, 0) })
                }, LinearLayout.LayoutParams(0, WRAP, 1f).apply { marginStart = dp(16) })
                addView(placeOf(mark.page, mark.label))
                addView(iconButton(context, R.drawable.omnidoc_ic_edit, R.string.omnidoc_note, 44) { screen.edit(mark) }.apply { isFocusable = false; tint(palette.muted) })
                setOnClickListener { screen.goTo(mark) }
            }
        }
        addView(list, size)
    }

    /** Keeps the note being written, whichever way its sheet is closed. */
    private var keepNote: (() -> Unit)? = null

    private fun markPanel(screen: OmniDocScreen, mark: OmniDocMark): View = scrolling(column(context) {
        addView(heading(if (mark.isBookmark) R.string.omnidoc_bookmark else R.string.omnidoc_highlight))
        if (mark.text.isNotEmpty()) addView(text(context, 15f, palette.muted).apply { text = mark.text; maxLines = 3; ellipsize = TextUtils.TruncateAt.END; setPadding(dp(22), 0, dp(22), dp(10)) })
        val field = EditText(context).apply {
            setText(mark.note)
            setHint(R.string.omnidoc_note_hint)
            setTextColor(palette.ink)
            setHintTextColor(palette.muted)
            textSize = 16f
            minLines = 2
            maxLines = 5
            gravity = Gravity.TOP
            background = rounded(palette.well, dp(14).toFloat())
            setPadding(dp(14), dp(12), dp(14), dp(12))
        }
        if (screen.state.value.writing) field.post { field.requestFocus(); keyboard(true, field) }
        var gone = false
        fun kept() = screen.state.value.marks.firstOrNull { it.id == mark.id }
        keepNote = { if (!gone) kept()?.let { now -> if (field.text.trim().toString() != now.note) screen.changeMark(now, note = field.text.toString()) } }
        if (!mark.isBookmark) addView(row(context) {
            setPadding(dp(16), 0, dp(16), dp(12))
            listOf(R.string.omnidoc_color_1, R.string.omnidoc_color_2, R.string.omnidoc_color_3, R.string.omnidoc_color_4).forEachIndexed { i, name ->
                addView(FrameLayout(context).apply {
                    contentDescription = context.getString(name)
                    isSelected = mark.color == i
                    addView(View(context).apply {
                        background = GradientDrawable().apply { shape = GradientDrawable.OVAL; setColor(OmniDocMark.COLORS[i]); if (mark.color == i) setStroke(dp(3), palette.ink) }
                    }, FrameLayout.LayoutParams(dp(34), dp(34), Gravity.CENTER))
                    setOnClickListener { kept()?.let { screen.changeMark(it, color = i, note = field.text.toString()) } }
                }, LinearLayout.LayoutParams(dp(52), dp(48)))
            }
        })
        addView(field, LinearLayout.LayoutParams(FILL, WRAP).apply { setMargins(dp(20), 0, dp(20), dp(8)) })
        addView(row(context) {
            setPadding(dp(12), 0, dp(12), 0)
            fun button(words: Int, tap: () -> Unit) = text(context, 15f, palette.accent, true).apply {
                setText(words)
                gravity = Gravity.CENTER
                minHeight = dp(48)
                setPadding(dp(14), 0, dp(14), 0)
                background = touchable(palette.ink, null, rounded(-1, dp(24).toFloat()))
                setOnClickListener { tap() }
            }
            addView(button(R.string.omnidoc_remove) { gone = true; screen.removeMark(mark) })
            addView(View(context), LinearLayout.LayoutParams(0, 1, 1f))
            addView(button(R.string.omnidoc_done) { screen.show(OmniDocPanel.NONE) })
        })
    })

    private fun picturePanel(screen: OmniDocScreen, picture: Bitmap): View = column(context) {
        addView(ImageView(context).apply {
            setImageBitmap(picture)
            adjustViewBounds = true
            scaleType = ImageView.ScaleType.FIT_CENTER
            maxHeight = (this@OmniDocViewer.height * 0.5f).toInt()
            background = GradientDrawable().apply { setColor(-1); setStroke(dp(1), palette.line) }
            setPadding(dp(1), dp(1), dp(1), dp(1))
        }, LinearLayout.LayoutParams(WRAP, WRAP).apply { gravity = Gravity.CENTER_HORIZONTAL; setMargins(dp(22), 0, dp(22), dp(12)) })
        if (OmniDocShare.canSavePicture) addView(MenuLine(context, palette, icon(R.drawable.omnidoc_ic_picture), context.getString(R.string.omnidoc_picture_save)) { screen.savePicture() })
        addView(MenuLine(context, palette, icon(R.drawable.omnidoc_ic_share), context.getString(R.string.omnidoc_share)) { screen.sharePicture() })
    }

    private fun dialog() = AlertDialog.Builder(context, if (screen?.state?.value?.night == true) android.R.style.Theme_Material_Dialog_Alert else android.R.style.Theme_Material_Light_Dialog_Alert)

    private fun askPage(screen: OmniDocScreen) {
        val pages = screen.controller.pagePosition.value?.second ?: return screen.show(OmniDocPanel.NONE)
        val field = EditText(context).apply {
            inputType = InputType.TYPE_CLASS_NUMBER
            filters = arrayOf(InputFilter.LengthFilter(6))
            setText(screen.controller.pagePosition.value?.first.toString())
            setTextColor(palette.ink)
            setSelectAllOnFocus(true)
            backgroundTintList = android.content.res.ColorStateList.valueOf(palette.accent)
            imeOptions = EditorInfo.IME_ACTION_GO
        }
        val holder = column(context) {
            setPadding(dp(22), dp(8), dp(22), 0)
            addView(field)
            addView(text(context, 13f, palette.muted).apply { text = context.getString(R.string.omnidoc_page_range, pages); setPadding(dp(4), dp(4), 0, 0) })
        }
        fun go() {
            val page = field.text.toString().toIntOrNull()
            if (page == null) screen.show(OmniDocPanel.NONE) else screen.goTo(page.coerceIn(1, pages))
        }
        val made = dialog().setTitle(if (screen.isSlides) R.string.omnidoc_go_to_slide else R.string.omnidoc_go_to_page).setView(holder)
            .setNegativeButton(R.string.omnidoc_cancel, null)
            .setPositiveButton(R.string.omnidoc_go) { _, _ -> go() }
            .setOnDismissListener { if (screen.state.value.panel == OmniDocPanel.GO_TO_PAGE) screen.show(OmniDocPanel.NONE) }
            .create()
        field.setOnEditorActionListener { _, _, _ -> go(); made.dismiss(); true }
        made.window?.setSoftInputMode(android.view.WindowManager.LayoutParams.SOFT_INPUT_STATE_VISIBLE)
        made.show()
        listOf(AlertDialog.BUTTON_POSITIVE, AlertDialog.BUTTON_NEGATIVE).forEach { made.getButton(it)?.setTextColor(palette.accent) }
        field.requestFocus()
    }

    private fun showLink(screen: OmniDocScreen, state: OmniDocScreenState) {
        val to = state.link
        if (to == null) { link?.dismiss(); link = null; return }
        if (link != null) return
        link = dialog().setTitle(R.string.omnidoc_link_title).setMessage(to.toString())
            .setNegativeButton(R.string.omnidoc_cancel, null)
            .setPositiveButton(R.string.omnidoc_open) { _, _ -> screen.followLink() }
            .setOnDismissListener { link = null; screen.dismissLink() }
            .show().also { made -> listOf(AlertDialog.BUTTON_POSITIVE, AlertDialog.BUTTON_NEGATIVE).forEach { made.getButton(it)?.setTextColor(palette.accent) } }
    }
}
