package com.solomonj.omnidoc.compose

import androidx.activity.compose.BackHandler
import androidx.compose.animation.AnimatedVisibility
import androidx.compose.animation.fadeIn
import androidx.compose.animation.fadeOut
import androidx.compose.animation.slideInVertically
import androidx.compose.animation.slideOutVertically
import androidx.compose.foundation.background
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.BoxScope
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.PaddingValues
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.layout.WindowInsets
import androidx.compose.foundation.layout.asPaddingValues
import androidx.compose.foundation.layout.calculateEndPadding
import androidx.compose.foundation.layout.calculateStartPadding
import androidx.compose.foundation.layout.displayCutout
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.height
import androidx.compose.foundation.layout.heightIn
import androidx.compose.foundation.layout.imePadding
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.size
import androidx.compose.foundation.layout.systemBars
import androidx.compose.foundation.layout.union
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.foundation.text.BasicTextField
import androidx.compose.foundation.text.KeyboardActions
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.foundation.text.selection.SelectionContainer
import androidx.compose.foundation.verticalScroll
import androidx.compose.material3.AlertDialog
import androidx.compose.material3.Button
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.OutlinedTextField
import androidx.compose.material3.Slider
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.material3.darkColorScheme
import androidx.compose.material3.lightColorScheme
import androidx.compose.runtime.Composable
import androidx.compose.runtime.DisposableEffect
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.collectAsState
import androidx.compose.runtime.getValue
import androidx.compose.runtime.key
import androidx.compose.runtime.mutableIntStateOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.rememberUpdatedState
import androidx.compose.runtime.setValue
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.draw.clip
import androidx.compose.ui.draw.shadow
import androidx.compose.ui.focus.FocusRequester
import androidx.compose.ui.focus.focusRequester
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.SolidColor
import androidx.compose.ui.layout.onSizeChanged
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.platform.LocalDensity
import androidx.compose.ui.platform.LocalLayoutDirection
import androidx.compose.ui.platform.LocalSoftwareKeyboardController
import androidx.compose.ui.res.stringResource
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.input.ImeAction
import androidx.compose.ui.text.input.KeyboardType
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import androidx.compose.ui.viewinterop.AndroidView
import com.solomonj.omnidoc.OmniDocConfig
import com.solomonj.omnidoc.OmniDocController
import com.solomonj.omnidoc.OmniDocFeature
import com.solomonj.omnidoc.OmniDocFormat
import com.solomonj.omnidoc.OmniDocKind
import com.solomonj.omnidoc.OmniDocPalette
import com.solomonj.omnidoc.OmniDocPanel
import com.solomonj.omnidoc.OmniDocReading
import com.solomonj.omnidoc.OmniDocScreen
import com.solomonj.omnidoc.OmniDocScreenState
import com.solomonj.omnidoc.OmniDocSource
import com.solomonj.omnidoc.OmniDocView
import com.solomonj.omnidoc.OmniDocViewSettings
import com.solomonj.omnidoc.R
import kotlin.math.roundToInt

/**
 * A document with its bars, menus and search, filling the space it is given. It goes under the system
 * bars, so an activity shows it edge to edge.
 *
 * The activity it is in has to keep itself through a turn of the phone, as a slide show makes one:
 * `android:configChanges="orientation|screenSize|smallestScreenSize|screenLayout"`.
 *
 * @param config what it offers, and the app's own menu lines, whose ids come to [onMenuItem]
 * @param nightMode whether it opens dark. The reader may change that: see [onNightChanged]
 * @param onReady given the controller, for an app that asks more of the document itself
 * @param footer something of the app's own under the bottom bar, such as a banner
 */
@Composable
fun OmniDocViewer(
    source: OmniDocSource,
    onClose: () -> Unit,
    modifier: Modifier = Modifier,
    config: OmniDocConfig = remember { OmniDocConfig() },
    nightMode: Boolean = false,
    onNightChanged: (Boolean) -> Unit = {},
    onMenuItem: (Int) -> Unit = {},
    onReady: (OmniDocController) -> Unit = {},
    footer: (@Composable () -> Unit)? = null
) {
    val context = LocalContext.current
    key(source, config) {
        val tellNight by rememberUpdatedState(onNightChanged)
        val screen = remember { OmniDocScreen(context, source, config, nightMode).also { made -> made.onNightChanged = { tellNight(it) }; onReady(made.controller) } }
        LaunchedEffect(nightMode) { screen.setNight(nightMode) }
        val state by screen.state.collectAsState()
        val kind by screen.controller.resolvedKind.collectAsState()
        val palette = remember(kind, state.night) { OmniDocPalette.of(kind, state.night, config.accentColor) }
        val colors = remember(palette) { schemeOf(palette, state.night) }
        MaterialTheme(colorScheme = colors) {
            Viewer(screen, state, kind, palette, modifier, onClose, onMenuItem, footer)
        }
    }
}

private fun schemeOf(p: OmniDocPalette, night: Boolean) = (if (night) darkColorScheme() else lightColorScheme()).copy(
    primary = Color(p.accent), onPrimary = Color(p.onAccent),
    primaryContainer = Color(p.accentSoft), onPrimaryContainer = Color(p.accent),
    secondaryContainer = Color(p.accentSoft), onSecondaryContainer = Color(p.accent),
    surface = Color(p.surface), onSurface = Color(p.ink), onSurfaceVariant = Color(p.muted),
    surfaceContainerHigh = Color(p.surface), surfaceContainerHighest = Color(p.well),
    outline = Color(p.muted), outlineVariant = Color(p.line)
)

@Composable
private fun Viewer(
    screen: OmniDocScreen,
    state: OmniDocScreenState,
    kind: OmniDocKind?,
    palette: OmniDocPalette,
    modifier: Modifier,
    onClose: () -> Unit,
    onMenuItem: (Int) -> Unit,
    footer: (@Composable () -> Unit)?
) {
    val said = screen.controller
    val shown by said.isShown.collectAsState()
    val crashed by said.rendererCrashed.collectAsState()
    val cell by said.cellSelected.collectAsState()
    val density = LocalDensity.current
    val turn = LocalLayoutDirection.current
    val system = WindowInsets.systemBars.union(WindowInsets.displayCutout).asPaddingValues()
    val sides = PaddingValues(start = system.calculateStartPadding(turn), end = system.calculateEndPadding(turn))
    val showBar = state.barsVisible && shown && hasBottomBar(screen)

    // The heights as they are laid out, in dp, which the document is told so that it starts clear of the bars
    var topDp by remember { mutableIntStateOf(0) }
    var footDp by remember { mutableIntStateOf(0) }
    var allDp by remember { mutableIntStateOf(0) }
    var opened by remember { mutableStateOf(false) }

    BackHandler(enabled = screen.wantsBack(state, cell)) { screen.back() }
    DisposableEffect(Unit) { onDispose { screen.close() } }
    val sizing = state.view.reading && screen.isWord && state.barsVisible && shown
    val reading = state.reading
    val roomDp = footDp + (if (sizing) TEXT_SIZE_DP + 12 else 0) + if (reading != null) TEXT_SIZE_DP + 12 else 0
    LaunchedEffect(topDp, roomDp) { if (opened) screen.setBarHeights(topDp, roomDp) }

    Box(modifier.fillMaxSize().background(Color(palette.surface)).onSizeChanged { allDp = with(density) { it.height.toDp().value.roundToInt() } }) {
        // A password is typed in the page itself, whose card the keyboard would cover
        AndroidView(
            factory = { OmniDocView(it) },
            modifier = if (shown) Modifier.fillMaxSize() else Modifier.fillMaxSize().imePadding(),
            update = { view ->
                if (!opened && topDp > 0) {
                    opened = true
                    view.post { screen.open(view, topDp, footDp) }
                }
            }
        )
        if (crashed) Crashed(screen)

        Handle(
            screen, state, shown,
            top = if (state.barsVisible) topDp else system.calculateTopPadding().value.roundToInt(),
            foot = if (state.barsVisible || state.notesOpen) footDp else system.calculateBottomPadding().value.roundToInt()
        )

        if (sizing) {
            TextSize(screen, state, Modifier.align(Alignment.BottomCenter).padding(bottom = footDp.dp + 12.dp, start = 24.dp, end = 24.dp))
        }

        if (reading != null) {
            ReadBar(screen, reading, Modifier.align(Alignment.BottomCenter).padding(bottom = (if (footDp > 0) footDp.dp else system.calculateBottomPadding()) + (if (sizing) TEXT_SIZE_DP + 24 else 12).dp))
        }

        // What is under the bars, in the order it is drawn from the foot up
        Column(
            Modifier.align(Alignment.BottomCenter).fillMaxWidth()
                .onSizeChanged { footDp = with(density) { it.height.toDp().value.roundToInt() } }
        ) {
            if (state.notesOpen) {
                val high = (allDp * if (state.slideShow) 0.5f else 0.38f).coerceIn(140f, 340f)
                Notes(screen, Modifier.fillMaxWidth().height(high.dp).background(Color(palette.surface)).padding(sides))
            }
            if (showBar) BottomBar(screen, state, Modifier.shadow(2.dp).background(Color(palette.surface)).touchesStop().padding(sides))
            if (footer != null && !state.slideShow) Box(Modifier.fillMaxWidth().background(Color(palette.surface))) { footer() }
            if (showBar || footer != null && !state.slideShow || state.notesOpen) {
                Spacer(Modifier.fillMaxWidth().height(system.calculateBottomPadding()).background(Color(palette.surface)))
            }
        }

        AnimatedVisibility(state.barsVisible, enter = slideInVertically { -it }, exit = slideOutVertically { -it }) {
            TopBar(
                screen, state, kind, shown, onClose,
                Modifier.onSizeChanged { topDp = with(density) { it.height.toDp().value.roundToInt() } }
                    .shadow(2.dp).background(Color(palette.surface)).touchesStop()
                    .padding(top = system.calculateTopPadding()).padding(sides)
            )
        }

        if (state.fullScreen) {
            Box(
                Modifier.align(Alignment.BottomEnd).padding(end = 18.dp, bottom = 22.dp + if (footer != null) footDp.dp else 0.dp)
                    .clip(RoundedCornerShape(24.dp)).background(Color(0xCC3C424D))
            ) { IconButton(R.drawable.omnidoc_ic_fullscreen_exit, R.string.omnidoc_full_screen_exit, tint = Color.White) { screen.setFullScreen(false) } }
        }
        AnimatedVisibility(
            state.slideShow && state.slideButtons && !state.notesOpen,
            Modifier.align(Alignment.BottomCenter).padding(bottom = 22.dp), enter = fadeIn(), exit = fadeOut()
        ) { SlideButtons(screen, state) }

        when (state.panel) {
            OmniDocPanel.NONE -> Unit
            OmniDocPanel.GO_TO_PAGE -> GoToPage(screen)
            else -> Sheet({ screen.show(OmniDocPanel.NONE) }, system.calculateBottomPadding()) {
                when (state.panel) {
                    OmniDocPanel.MENU -> Menu(screen, state, shown, onMenuItem)
                    OmniDocPanel.VIEW -> ViewPanel(screen, state)
                    OmniDocPanel.RESULTS -> Results(screen, (allDp * 0.62f).dp)
                    OmniDocPanel.MARKS -> Marks(screen, state, (allDp * 0.62f).dp)
                    OmniDocPanel.MARK -> state.mark?.let { MarkPanel(screen, it) }
                    OmniDocPanel.PICTURE -> state.picture?.let { Picture(screen, it, (allDp * 0.5f).dp) }
                    else -> Contents(screen, (allDp * 0.62f).dp)
                }
            }
        }
        state.link?.let { link ->
            AlertDialog(
                onDismissRequest = screen::dismissLink,
                title = { Text(stringResource(R.string.omnidoc_link_title)) },
                text = { Text(link.toString()) },
                confirmButton = { TextButton(screen::followLink) { Text(stringResource(R.string.omnidoc_open)) } },
                dismissButton = { TextButton(screen::dismissLink) { Text(stringResource(R.string.omnidoc_cancel)) } }
            )
        }
    }
}

private fun hasBottomBar(screen: OmniDocScreen) = screen.hasViewPanel ||
    listOf(OmniDocFeature.PAGE_COUNTER, OmniDocFeature.ZOOM_BUTTONS, OmniDocFeature.CONTENTS, OmniDocFeature.FULL_SCREEN).any(screen::has)

private fun hasMenu(screen: OmniDocScreen) = screen.config.menuItems.isNotEmpty() ||
    listOf(OmniDocFeature.SHARE, OmniDocFeature.OPEN_ELSEWHERE, OmniDocFeature.PRINT, OmniDocFeature.NIGHT_MODE, OmniDocFeature.SAVE_PICTURE).any(screen::has) || screen.hasMarks || screen.canReadAloud

/* ---- Bars ---- */

@Composable
private fun TopBar(screen: OmniDocScreen, state: OmniDocScreenState, kind: OmniDocKind?, shown: Boolean, onClose: () -> Unit, modifier: Modifier) {
    Row(modifier.fillMaxWidth().heightIn(min = 56.dp).padding(start = 6.dp, end = 2.dp), verticalAlignment = Alignment.CenterVertically) {
        IconButton(R.drawable.omnidoc_ic_back, R.string.omnidoc_back) { if (state.searchOpen) screen.setSearchOpen(false) else onClose() }
        if (state.searchOpen) {
            SearchBar(screen, Modifier.weight(1f))
        } else {
            Column(Modifier.weight(1f).padding(start = 6.dp)) {
                Text(state.title, fontSize = 17.sp, fontWeight = FontWeight.Medium, maxLines = 1, overflow = TextOverflow.Ellipsis, color = MaterialTheme.colorScheme.onSurface)
                Text(
                    stringResource(when (kind) {
                        OmniDocKind.WORD_OOXML -> if (OmniDocFormat.extractExtension(state.title) == "txt") R.string.omnidoc_text else R.string.omnidoc_word
                        OmniDocKind.SPREADSHEET -> R.string.omnidoc_sheet
                        OmniDocKind.PRESENTATION_OOXML -> R.string.omnidoc_slides
                        OmniDocKind.PDF -> R.string.omnidoc_pdf
                        OmniDocKind.UNSUPPORTED -> R.string.omnidoc_unsupported
                        else -> R.string.omnidoc_document
                    }), fontSize = 12.sp, lineHeight = 15.sp, color = MaterialTheme.colorScheme.onSurfaceVariant
                )
            }
            if (shown && screen.has(OmniDocFeature.BOOKMARKS)) {
                val at by screen.controller.pagePosition.collectAsState()
                val kept = state.bookmarkAt(at?.first ?: 1, screen.isSheet) != null
                IconButton(
                    if (kept) R.drawable.omnidoc_ic_bookmark_on else R.drawable.omnidoc_ic_bookmark, if (kept) R.string.omnidoc_bookmark_remove else R.string.omnidoc_bookmark_add,
                    tint = if (kept) MaterialTheme.colorScheme.primary else MaterialTheme.colorScheme.onSurface
                ) { screen.toggleBookmark() }
            }
            if (shown && screen.has(OmniDocFeature.SEARCH)) IconButton(R.drawable.omnidoc_ic_search, R.string.omnidoc_search) { screen.setSearchOpen(true) }
            if (hasMenu(screen)) IconButton(R.drawable.omnidoc_ic_more, R.string.omnidoc_more) { screen.show(OmniDocPanel.MENU) }
        }
    }
}

@Composable
private fun SearchBar(screen: OmniDocScreen, modifier: Modifier) {
    val found by screen.controller.searchState.collectAsState()
    var words by remember { mutableStateOf(found.query) }
    val focus = remember { FocusRequester() }
    LaunchedEffect(Unit) { focus.requestFocus() }
    Row(modifier, verticalAlignment = Alignment.CenterVertically) {
        BasicTextField(
            value = words,
            onValueChange = { words = it; screen.controller.search(it) },
            singleLine = true,
            textStyle = TextStyle(fontSize = 16.sp, color = MaterialTheme.colorScheme.onSurface),
            cursorBrush = SolidColor(MaterialTheme.colorScheme.primary),
            keyboardOptions = KeyboardOptions(imeAction = ImeAction.Search, autoCorrectEnabled = false),
            keyboardActions = KeyboardActions { screen.controller.findNext() },
            modifier = Modifier.weight(1f).height(42.dp).background(MaterialTheme.colorScheme.primaryContainer, RoundedCornerShape(21.dp)).focusRequester(focus),
            decorationBox = { field ->
                Box(Modifier.padding(start = 16.dp, end = 12.dp), contentAlignment = Alignment.CenterStart) {
                    if (words.isEmpty()) Text(stringResource(R.string.omnidoc_search_hint), fontSize = 16.sp, maxLines = 1, color = MaterialTheme.colorScheme.onSurfaceVariant)
                    field()
                }
            }
        )
        if (words.isNotEmpty()) {
            Text(
                stringResource(R.string.omnidoc_search_count, found.currentMatch, found.totalMatches), fontSize = 13.sp, maxLines = 1,
                color = MaterialTheme.colorScheme.onSurfaceVariant, modifier = Modifier.padding(start = 8.dp, end = 2.dp)
            )
        }
        IconButton(R.drawable.omnidoc_ic_up, R.string.omnidoc_previous, 38, found.totalMatches > 0) { screen.controller.findPrevious() }
        IconButton(R.drawable.omnidoc_ic_down, R.string.omnidoc_next, 38, found.totalMatches > 0) { screen.controller.findNext() }
        // The arrow closes the search too, and there is little room beside the words
        val keys = LocalSoftwareKeyboardController.current
        if (screen.has(OmniDocFeature.SEARCH_RESULTS)) IconButton(R.drawable.omnidoc_ic_list, R.string.omnidoc_results, 42, found.totalMatches > 0) { keys?.hide(); screen.showResults() }
        else IconButton(R.drawable.omnidoc_ic_close, R.string.omnidoc_close, 38) { screen.setSearchOpen(false) }
    }
}

/** What drives reading aloud: a sentence back, stop and go, a sentence on, how fast, and the end of it. */
@Composable
private fun ReadBar(screen: OmniDocScreen, now: OmniDocReading, modifier: Modifier) {
    val speed = stringResource(R.string.omnidoc_read_speed)
    Row(
        modifier.height(TEXT_SIZE_DP.dp).shadow(6.dp, RoundedCornerShape(26.dp)).background(MaterialTheme.colorScheme.surface).touchesStop().padding(horizontal = 8.dp),
        verticalAlignment = Alignment.CenterVertically
    ) {
        IconButton(R.drawable.omnidoc_ic_previous, R.string.omnidoc_read_back) { screen.stepReading(false) }
        IconButton(if (now.playing) R.drawable.omnidoc_ic_pause else R.drawable.omnidoc_ic_play, if (now.playing) R.string.omnidoc_read_pause else R.string.omnidoc_read_play, 48) { screen.toggleReading() }
        IconButton(R.drawable.omnidoc_ic_next, R.string.omnidoc_read_on) { screen.stepReading(true) }
        val says = "${now.speed.toString().removeSuffix(".0")}×"
        Box(Modifier.height(48.dp).widthIn(min = 58.dp).clip(RoundedCornerShape(24.dp)).clickable { screen.nextReadingSpeed() }.says("$speed $says"), contentAlignment = Alignment.Center) {
            Text(says, fontSize = 14.sp, fontWeight = FontWeight.Medium, color = MaterialTheme.colorScheme.onSurface)
        }
        IconButton(R.drawable.omnidoc_ic_close, R.string.omnidoc_close) { screen.stopReading() }
    }
}

/** Where the reader is: "3 / 12", or how far down where there are no pages. */
@Composable
private fun placeIn(screen: OmniDocScreen, state: OmniDocScreenState): String {
    val at by screen.controller.pagePosition.collectAsState()
    val scroll by screen.controller.scroll.collectAsState()
    return if (state.view.reading && screen.isWord) "${(scroll.progress * 100).roundToInt()}%" else at?.let { "${it.first} / ${it.second}" }.orEmpty()
}

@Composable
private fun BottomBar(screen: OmniDocScreen, state: OmniDocScreenState, modifier: Modifier) {
    val percent by screen.controller.zoomPercent.collectAsState()
    val place = placeIn(screen, state)
    Row(modifier.fillMaxWidth().height(56.dp).padding(start = 12.dp, end = 6.dp), verticalAlignment = Alignment.CenterVertically) {
        if (screen.has(OmniDocFeature.PAGE_COUNTER) && place.isNotEmpty()) {
            Box(
                Modifier.height(34.dp).widthIn(min = 58.dp).clip(RoundedCornerShape(17.dp)).background(MaterialTheme.colorScheme.primaryContainer)
                    .clickable { screen.counterTapped() }.padding(horizontal = 10.dp),
                contentAlignment = Alignment.Center
            ) { Text(place, fontSize = 14.sp, fontWeight = FontWeight.Medium, maxLines = 1, color = MaterialTheme.colorScheme.primary) }
        }
        Spacer(Modifier.weight(1f))
        if (screen.has(OmniDocFeature.ZOOM_BUTTONS)) {
            IconButton(R.drawable.omnidoc_ic_minus, R.string.omnidoc_zoom_out, 40) { screen.zoomOut() }
            Text(
                "${screen.zoomShown(percent)}%", fontSize = 13.sp, fontWeight = FontWeight.Medium, textAlign = TextAlign.Center, color = MaterialTheme.colorScheme.onSurface,
                modifier = Modifier.widthIn(min = 42.dp).clickable(enabled = !state.view.reading) { screen.controller.resetZoom() }
            )
            IconButton(R.drawable.omnidoc_ic_plus, R.string.omnidoc_zoom_in, 40) { screen.zoomIn() }
        }
        Spacer(Modifier.weight(1f))
        if (screen.hasViewPanel) IconButton(R.drawable.omnidoc_ic_view, R.string.omnidoc_view) { screen.show(OmniDocPanel.VIEW) }
        if (screen.has(OmniDocFeature.CONTENTS)) IconButton(R.drawable.omnidoc_ic_contents, R.string.omnidoc_contents) { screen.show(OmniDocPanel.CONTENTS) }
        if (screen.has(OmniDocFeature.FULL_SCREEN)) IconButton(R.drawable.omnidoc_ic_fullscreen, R.string.omnidoc_full_screen) { screen.setFullScreen(true) }
    }
}

/** The height of the bar that sets the size of the text, which lies over the foot of the document. */
private const val TEXT_SIZE_DP = 52

@Composable
private fun TextSize(screen: OmniDocScreen, state: OmniDocScreenState, modifier: Modifier) {
    val label = stringResource(R.string.omnidoc_text_size)
    Row(
        modifier.widthIn(max = 480.dp).fillMaxWidth().height(TEXT_SIZE_DP.dp).shadow(4.dp, RoundedCornerShape(26.dp)).background(MaterialTheme.colorScheme.surface).touchesStop()
            .padding(horizontal = 18.dp),
        verticalAlignment = Alignment.CenterVertically
    ) {
        Text("A", fontSize = 13.sp, fontWeight = FontWeight.Medium, color = MaterialTheme.colorScheme.onSurface)
        Slider(
            value = state.view.textSize.toFloat(),
            onValueChange = { size -> (size / 10).roundToInt().times(10).let { if (it != screen.state.value.view.textSize) screen.setView(screen.state.value.view.copy(textSize = it)) } },
            valueRange = OmniDocViewSettings.MIN_TEXT.toFloat()..OmniDocViewSettings.MAX_TEXT.toFloat(),
            modifier = Modifier.weight(1f).padding(horizontal = 14.dp).says(label)
        )
        Text("A", fontSize = 21.sp, fontWeight = FontWeight.Medium, color = MaterialTheme.colorScheme.onSurface)
    }
}

@Composable
private fun Notes(screen: OmniDocScreen, modifier: Modifier) {
    val at by screen.controller.pagePosition.collectAsState()
    val notes by screen.controller.notes.collectAsState()
    val slide = at?.first ?: 1
    Column(modifier.touchesStop()) {
        Row(Modifier.fillMaxWidth().padding(start = 20.dp, end = 6.dp, top = 4.dp), verticalAlignment = Alignment.CenterVertically) {
            Text(stringResource(R.string.omnidoc_notes), fontSize = 15.sp, fontWeight = FontWeight.Medium, color = MaterialTheme.colorScheme.onSurface, modifier = Modifier.weight(1f))
            IconButton(R.drawable.omnidoc_ic_close, R.string.omnidoc_close) { screen.setNotesOpen(false) }
        }
        key(slide) {
            SelectionContainer(Modifier.weight(1f).verticalScroll(rememberScrollState())) {
                val words = notes[slide]
                Text(
                    if (words == null) "" else words.ifEmpty { stringResource(R.string.omnidoc_notes_none) },
                    fontSize = 16.sp, lineHeight = 24.sp, color = MaterialTheme.colorScheme.onSurface,
                    modifier = Modifier.fillMaxWidth().padding(start = 20.dp, end = 20.dp, bottom = 16.dp)
                )
            }
        }
    }
}

/* ---- Over the document ---- */

@Composable
private fun BoxScope.Handle(screen: OmniDocScreen, state: OmniDocScreenState, shown: Boolean, top: Int, foot: Int) {
    val scroll by screen.controller.scroll.collectAsState()
    val at by screen.controller.pagePosition.collectAsState()
    if (!screen.has(OmniDocFeature.SCROLL_HANDLE) || !shown || state.slideShow || state.view.onePage || scroll.visible >= 0.6f) return
    val percent = "${(scroll.progress * 100).roundToInt()}%"
    val place = at
    val words = when {
        state.view.reading && screen.isWord || place == null || screen.isSheet -> percent
        else -> stringResource(if (screen.isSlides) R.string.omnidoc_slide_bubble else R.string.omnidoc_page_bubble, place.first)
    }
    ScrollHandle(scroll.progress, words, Modifier.align(Alignment.TopEnd).padding(top = top.dp + 12.dp, bottom = foot.dp + 12.dp)) { screen.controller.scrollTo(it) }
}

@Composable
private fun SlideButtons(screen: OmniDocScreen, state: OmniDocScreenState) {
    val white = Color.White
    Row(Modifier.clip(RoundedCornerShape(26.dp)).background(Color(0xE6101318)).height(52.dp).padding(horizontal = 8.dp), verticalAlignment = Alignment.CenterVertically) {
        IconButton(R.drawable.omnidoc_ic_previous, R.string.omnidoc_previous, tint = white) { screen.controller.previousPage(); screen.showSlideButtons() }
        Text(placeIn(screen, state), fontSize = 15.sp, fontWeight = FontWeight.Medium, color = white, textAlign = TextAlign.Center, modifier = Modifier.widthIn(min = 64.dp))
        IconButton(R.drawable.omnidoc_ic_next, R.string.omnidoc_next, tint = white) { screen.controller.nextPage(); screen.showSlideButtons() }
        if (screen.has(OmniDocFeature.SPEAKER_NOTES)) IconButton(R.drawable.omnidoc_ic_notes, R.string.omnidoc_notes, tint = white) { screen.setNotesOpen(true) }
        IconButton(R.drawable.omnidoc_ic_close, R.string.omnidoc_close, tint = white) { screen.endSlideShow() }
    }
}

@Composable
private fun Crashed(screen: OmniDocScreen) {
    Column(
        Modifier.fillMaxSize().background(MaterialTheme.colorScheme.surface).padding(horizontal = 32.dp),
        horizontalAlignment = Alignment.CenterHorizontally, verticalArrangement = androidx.compose.foundation.layout.Arrangement.Center
    ) {
        Text(stringResource(R.string.omnidoc_crashed_title), fontSize = 18.sp, fontWeight = FontWeight.Medium, textAlign = TextAlign.Center, color = MaterialTheme.colorScheme.onSurface)
        Text(stringResource(R.string.omnidoc_crashed_text), fontSize = 14.sp, textAlign = TextAlign.Center, color = MaterialTheme.colorScheme.onSurfaceVariant, modifier = Modifier.padding(top = 8.dp, bottom = 20.dp))
        Button(screen::reload) { Text(stringResource(R.string.omnidoc_reload)) }
    }
}

@Composable
private fun GoToPage(screen: OmniDocScreen) {
    val at = screen.controller.pagePosition.collectAsState().value ?: return
    var number by remember { mutableStateOf("") }
    val focus = remember { FocusRequester() }
    fun go() {
        val page = number.toIntOrNull()
        if (page == null) screen.show(OmniDocPanel.NONE) else screen.goTo(page.coerceIn(1, at.second))
    }
    AlertDialog(
        onDismissRequest = { screen.show(OmniDocPanel.NONE) },
        title = { Text(stringResource(if (screen.isSlides) R.string.omnidoc_go_to_slide else R.string.omnidoc_go_to_page)) },
        text = {
            OutlinedTextField(
                number, { number = it.filter(Char::isDigit).take(6) }, singleLine = true, placeholder = { Text(at.first.toString()) },
                supportingText = { Text(stringResource(R.string.omnidoc_page_range, at.second)) },
                keyboardOptions = KeyboardOptions(keyboardType = KeyboardType.Number, imeAction = ImeAction.Go),
                keyboardActions = KeyboardActions { go() },
                modifier = Modifier.focusRequester(focus)
            )
            LaunchedEffect(Unit) { focus.requestFocus() }
        },
        confirmButton = { TextButton({ go() }) { Text(stringResource(R.string.omnidoc_go)) } },
        dismissButton = { TextButton({ screen.show(OmniDocPanel.NONE) }) { Text(stringResource(R.string.omnidoc_cancel)) } }
    )
}
