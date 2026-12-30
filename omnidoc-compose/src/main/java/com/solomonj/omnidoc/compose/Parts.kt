package com.solomonj.omnidoc.compose

import android.graphics.Bitmap
import androidx.annotation.DrawableRes
import androidx.annotation.StringRes
import androidx.compose.animation.core.Animatable
import androidx.compose.animation.core.tween
import androidx.compose.foundation.Image
import androidx.compose.foundation.background
import androidx.compose.foundation.border
import androidx.compose.foundation.clickable
import androidx.compose.foundation.gestures.Orientation
import androidx.compose.foundation.gestures.detectDragGestures
import androidx.compose.foundation.gestures.detectTapGestures
import androidx.compose.foundation.gestures.draggable
import androidx.compose.foundation.gestures.rememberDraggableState
import androidx.compose.foundation.interaction.MutableInteractionSource
import androidx.compose.foundation.layout.Box
import androidx.compose.foundation.layout.BoxWithConstraints
import androidx.compose.foundation.layout.Column
import androidx.compose.foundation.layout.ColumnScope
import androidx.compose.foundation.layout.Row
import androidx.compose.foundation.layout.Spacer
import androidx.compose.foundation.layout.aspectRatio
import androidx.compose.foundation.layout.imePadding
import androidx.compose.foundation.layout.fillMaxHeight
import androidx.compose.foundation.layout.fillMaxSize
import androidx.compose.foundation.layout.fillMaxWidth
import androidx.compose.foundation.layout.height
import androidx.compose.foundation.layout.heightIn
import androidx.compose.foundation.layout.offset
import androidx.compose.foundation.layout.padding
import androidx.compose.foundation.layout.size
import androidx.compose.foundation.layout.widthIn
import androidx.compose.foundation.layout.width
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.itemsIndexed
import androidx.compose.foundation.lazy.rememberLazyListState
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.shape.CircleShape
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.foundation.text.BasicTextField
import androidx.compose.foundation.verticalScroll
import androidx.compose.material3.HorizontalDivider
import androidx.compose.material3.Icon
import androidx.compose.material3.MaterialTheme
import androidx.compose.material3.Switch
import androidx.compose.material3.Text
import androidx.compose.material3.TextButton
import androidx.compose.runtime.Composable
import androidx.compose.runtime.DisposableEffect
import androidx.compose.runtime.LaunchedEffect
import androidx.compose.runtime.collectAsState
import androidx.compose.runtime.getValue
import androidx.compose.runtime.mutableFloatStateOf
import androidx.compose.runtime.mutableStateOf
import androidx.compose.runtime.remember
import androidx.compose.runtime.rememberUpdatedState
import androidx.compose.runtime.setValue
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.draw.alpha
import androidx.compose.ui.draw.clip
import androidx.compose.ui.draw.shadow
import androidx.compose.ui.focus.FocusRequester
import androidx.compose.ui.focus.focusRequester
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.SolidColor
import androidx.compose.ui.graphics.asImageBitmap
import androidx.compose.ui.input.pointer.pointerInput
import androidx.compose.ui.layout.ContentScale
import androidx.compose.ui.platform.LocalDensity
import androidx.compose.ui.res.painterResource
import androidx.compose.ui.res.stringResource
import androidx.compose.ui.semantics.contentDescription
import androidx.compose.ui.semantics.semantics
import androidx.compose.ui.text.SpanStyle
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.buildAnnotatedString
import androidx.compose.ui.text.font.FontWeight
import androidx.compose.ui.text.style.TextAlign
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.Dp
import androidx.compose.ui.unit.IntOffset
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import com.solomonj.omnidoc.OmniDocFeature
import com.solomonj.omnidoc.OmniDocMark
import com.solomonj.omnidoc.OmniDocPanel
import com.solomonj.omnidoc.OmniDocScreen
import com.solomonj.omnidoc.OmniDocScreenState
import com.solomonj.omnidoc.OmniDocShare
import com.solomonj.omnidoc.R
import kotlinx.coroutines.launch
import kotlin.math.roundToInt

/** A touch between a bar's buttons is not for the document under it. */
internal fun Modifier.touchesStop(): Modifier = pointerInput(Unit) { detectTapGestures { } }

internal fun Modifier.says(words: String): Modifier = semantics { contentDescription = words }

@Composable
internal fun IconButton(@DrawableRes icon: Int, @StringRes says: Int, width: Int = 44, enabled: Boolean = true, tint: Color = MaterialTheme.colorScheme.onSurface, tap: () -> Unit) {
    Box(
        Modifier.size(width.dp, 48.dp).clip(RoundedCornerShape(24.dp)).clickable(enabled = enabled, onClick = tap).alpha(if (enabled) 1f else 0.35f),
        contentAlignment = Alignment.Center
    ) { Icon(painterResource(icon), stringResource(says), Modifier.size(24.dp), tint) }
}

/** The handle at the side of a long document, which is dragged to go through it fast. */
@Composable
internal fun ScrollHandle(progress: Float, words: String, modifier: Modifier, drag: (Float) -> Unit) {
    val size = 52.dp
    var held by remember { mutableStateOf(false) }
    var at by remember { mutableFloatStateOf(0f) }
    val now by rememberUpdatedState(progress)
    BoxWithConstraints(modifier.fillMaxHeight()) {
        val travel = with(LocalDensity.current) { (maxHeight - size).toPx().coerceAtLeast(1f) }
        val to by rememberUpdatedState(travel)
        val y = ((if (held) at else progress) * travel).roundToInt()
        if (held) {
            Text(
                words, fontSize = 15.sp, fontWeight = FontWeight.Medium, color = MaterialTheme.colorScheme.onPrimary,
                modifier = Modifier.align(Alignment.TopEnd).offset { IntOffset(-46.dp.roundToPx(), y + 7.dp.roundToPx()) }
                    .shadow(4.dp, RoundedCornerShape(20.dp)).background(MaterialTheme.colorScheme.primary).padding(horizontal = 16.dp, vertical = 8.dp)
            )
        }
        Box(
            Modifier.align(Alignment.TopEnd).offset { IntOffset(0, y) }.size(48.dp, size)
                .pointerInput(Unit) {
                    detectDragGestures(
                        onDragStart = { at = now; held = true },
                        onDragEnd = { held = false },
                        onDragCancel = { held = false }
                    ) { change, by ->
                        change.consume()
                        at = (at + by.y / to).coerceIn(0f, 1f)
                        drag(at)
                    }
                },
            contentAlignment = Alignment.CenterEnd
        ) {
            Box(
                Modifier.size(32.dp, size).background(MaterialTheme.colorScheme.primary, RoundedCornerShape(topStart = 14.dp, bottomStart = 14.dp)),
                contentAlignment = Alignment.Center
            ) { Icon(painterResource(R.drawable.omnidoc_ic_handle), null, Modifier.size(18.dp), MaterialTheme.colorScheme.onPrimary) }
        }
    }
}

/** A sheet that comes up from the foot of the screen, and goes by a tap beside it or a drag down. */
@Composable
internal fun Sheet(close: () -> Unit, foot: Dp, content: @Composable ColumnScope.() -> Unit) {
    val down = remember { Animatable(500f) }
    LaunchedEffect(Unit) { down.animateTo(0f, tween(200)) }
    val scope = androidx.compose.runtime.rememberCoroutineScope()
    val far = with(LocalDensity.current) { 60.dp.toPx() }
    Box(Modifier.fillMaxSize().background(Color(0x73000000)).clickable(remember { MutableInteractionSource() }, null, onClick = close), contentAlignment = Alignment.BottomCenter) {
        Column(
            Modifier.padding(top = 48.dp).widthIn(max = 560.dp).fillMaxWidth().offset { IntOffset(0, down.value.roundToInt()) }
                .clip(RoundedCornerShape(topStart = 24.dp, topEnd = 24.dp)).background(MaterialTheme.colorScheme.surface).touchesStop().padding(bottom = foot + 10.dp)
        ) {
            Box(
                Modifier.fillMaxWidth().height(28.dp).draggable(
                    rememberDraggableState { by -> scope.launch { down.snapTo((down.value + by).coerceAtLeast(0f)) } }, Orientation.Vertical,
                    onDragStopped = { if (down.value > far) close() else down.animateTo(0f) }
                ), contentAlignment = Alignment.Center
            ) { Spacer(Modifier.size(36.dp, 4.dp).background(MaterialTheme.colorScheme.outlineVariant, RoundedCornerShape(2.dp))) }
            content()
        }
    }
}

@Composable
private fun Heading(@StringRes words: Int) {
    Text(stringResource(words), fontSize = 19.sp, fontWeight = FontWeight.Medium, color = MaterialTheme.colorScheme.onSurface, modifier = Modifier.padding(start = 22.dp, end = 22.dp, top = 2.dp, bottom = 6.dp))
}

/** A line of a menu: an icon, its words, and a switch where it is something on or off. */
@Composable
private fun Line(@DrawableRes icon: Int, title: String, on: Boolean? = null, tap: () -> Unit) {
    Row(Modifier.fillMaxWidth().heightIn(min = 52.dp).clickable(onClick = tap).padding(start = 22.dp, end = 20.dp), verticalAlignment = Alignment.CenterVertically) {
        Box(Modifier.size(24.dp)) { if (icon != 0) Icon(painterResource(icon), null, tint = MaterialTheme.colorScheme.onSurfaceVariant) }
        Text(title, fontSize = 16.sp, color = MaterialTheme.colorScheme.onSurface, modifier = Modifier.weight(1f).padding(start = 20.dp))
        if (on != null) Switch(on, null)
    }
}

@Composable
private fun Choices(@StringRes label: Int, options: List<Int>, chosen: Int, pick: (Int) -> Unit) {
    Column(Modifier.padding(start = 20.dp, end = 20.dp, top = 8.dp, bottom = 4.dp)) {
        Text(stringResource(label), fontSize = 13.sp, color = MaterialTheme.colorScheme.onSurfaceVariant, modifier = Modifier.padding(start = 2.dp, bottom = 6.dp))
        Row(Modifier.fillMaxWidth().background(MaterialTheme.colorScheme.surfaceContainerHighest, RoundedCornerShape(14.dp)).padding(3.dp)) {
            options.forEachIndexed { i, option ->
                val on = i == chosen
                Box(
                    Modifier.weight(1f).height(42.dp).then(if (on) Modifier.shadow(1.dp, RoundedCornerShape(11.dp)).background(MaterialTheme.colorScheme.surface) else Modifier.clip(RoundedCornerShape(11.dp)))
                        .clickable { if (!on) pick(i) },
                    contentAlignment = Alignment.Center
                ) {
                    Text(
                        stringResource(option), fontSize = 14.sp, fontWeight = FontWeight.Medium, maxLines = 1, overflow = TextOverflow.Ellipsis, textAlign = TextAlign.Center,
                        color = if (on) MaterialTheme.colorScheme.primary else MaterialTheme.colorScheme.onSurfaceVariant
                    )
                }
            }
        }
    }
}

@Composable
internal fun Menu(screen: OmniDocScreen, state: OmniDocScreenState, shown: Boolean, onMenuItem: (Int) -> Unit) {
    Column(Modifier.verticalScroll(rememberScrollState())) {
        if (screen.has(OmniDocFeature.SHARE)) Line(R.drawable.omnidoc_ic_share, stringResource(R.string.omnidoc_share)) { screen.share() }
        if (screen.has(OmniDocFeature.OPEN_ELSEWHERE)) Line(R.drawable.omnidoc_ic_open_elsewhere, stringResource(R.string.omnidoc_open_elsewhere)) { screen.openElsewhere() }
        if (shown && screen.canReadAloud) Line(R.drawable.omnidoc_ic_speaker, stringResource(R.string.omnidoc_read_aloud)) { screen.readAloud() }
        if (shown && screen.hasMarks) {
            Line(R.drawable.omnidoc_ic_bookmark, stringResource(if (onlyBookmarks(screen)) R.string.omnidoc_marks_sheet else R.string.omnidoc_marks)) { screen.show(OmniDocPanel.MARKS) }
        }
        if (shown && screen.canTakePicture) {
            Line(R.drawable.omnidoc_ic_picture, stringResource(if (screen.isSheet) R.string.omnidoc_picture_sheet else if (screen.isSlides) R.string.omnidoc_picture_slide else R.string.omnidoc_picture_page)) { screen.takePicture() }
        }
        if (shown && screen.canPrint) Line(R.drawable.omnidoc_ic_print, stringResource(if (screen.isPdf) R.string.omnidoc_print_pdf else R.string.omnidoc_print)) { screen.print() }
        if (screen.has(OmniDocFeature.NIGHT_MODE)) Line(R.drawable.omnidoc_ic_night, stringResource(R.string.omnidoc_night), state.night) { screen.setNight(!state.night) }
        if (screen.config.menuItems.isNotEmpty()) HorizontalDivider(Modifier.padding(horizontal = 20.dp, vertical = 6.dp))
        screen.config.menuItems.forEach { item ->
            Line(item.icon, item.title) {
                screen.show(OmniDocPanel.NONE)
                onMenuItem(item.id)
            }
        }
    }
}

@Composable
internal fun ViewPanel(screen: OmniDocScreen, state: OmniDocScreenState) {
    val now = state.view
    val slides = screen.isSlides
    Column(Modifier.verticalScroll(rememberScrollState())) {
        Heading(R.string.omnidoc_view)
        @Composable
        fun choose(label: Int, first: Int, second: Int, on: Boolean, pick: (Boolean) -> Unit) = Choices(label, listOf(first, second), if (on) 1 else 0) { pick(it == 1) }
        if (screen.isSheet) {
            choose(R.string.omnidoc_size, R.string.omnidoc_normal_size, R.string.omnidoc_sheet_width, state.sheetFitted) { screen.setSheetFitted(it) }
        } else {
            if (screen.isWord && screen.has(OmniDocFeature.READING_VIEW)) {
                choose(R.string.omnidoc_layout, R.string.omnidoc_print_layout, R.string.omnidoc_fit_text, now.reading) { screen.setView(now.copy(reading = it)) }
            }
            if (screen.has(OmniDocFeature.VIEW_MODES) && !(now.reading && screen.isWord)) {
                choose(if (slides) R.string.omnidoc_slides_label else R.string.omnidoc_pages, R.string.omnidoc_continuous, if (slides) R.string.omnidoc_one_slide else R.string.omnidoc_one_page, now.onePage) {
                    screen.setView(now.copy(onePage = it))
                }
                choose(R.string.omnidoc_scroll, R.string.omnidoc_up_down, R.string.omnidoc_sideways, now.sideways) { screen.setView(now.copy(sideways = it)) }
                choose(R.string.omnidoc_fit, R.string.omnidoc_page_width, if (slides) R.string.omnidoc_whole_slide else R.string.omnidoc_whole_page, now.wholePage) { screen.setView(now.copy(wholePage = it)) }
            }
        }
        if (slides || screen.hasThumbnails) {
            Spacer(Modifier.height(8.dp))
            if (screen.hasThumbnails) Line(R.drawable.omnidoc_ic_thumbnails, stringResource(R.string.omnidoc_thumbnails), now.thumbnails) { screen.setView(now.copy(thumbnails = !now.thumbnails)) }
            if (slides && screen.has(OmniDocFeature.SPEAKER_NOTES)) Line(R.drawable.omnidoc_ic_notes, stringResource(R.string.omnidoc_notes), state.notesOpen) { screen.setNotesOpen(!state.notesOpen) }
            if (slides && screen.has(OmniDocFeature.SLIDE_SHOW)) Line(R.drawable.omnidoc_ic_play, stringResource(R.string.omnidoc_slide_show)) { screen.startSlideShow() }
        }
    }
}

private fun onlyBookmarks(screen: OmniDocScreen) = screen.isSheet || !screen.has(OmniDocFeature.HIGHLIGHTS)

@Composable
private fun Nothing(@StringRes words: Int) = Text(
    stringResource(words), fontSize = 15.sp, lineHeight = 21.sp, color = MaterialTheme.colorScheme.onSurfaceVariant,
    modifier = Modifier.padding(start = 22.dp, end = 22.dp, top = 10.dp, bottom = 20.dp)
)

/** The page something is on, or its sheet by name. */
@Composable
private fun Place(page: Int, label: String) = Text(
    label.ifEmpty { page.toString() }, fontSize = 13.sp, maxLines = 1, overflow = TextOverflow.Ellipsis, color = MaterialTheme.colorScheme.onSurfaceVariant,
    modifier = Modifier.padding(start = 14.dp).widthIn(max = 96.dp)
)

@Composable
internal fun Results(screen: OmniDocScreen, most: Dp) {
    val said by screen.controller.searchHits.collectAsState()
    val found by screen.controller.searchState.collectAsState()
    Heading(R.string.omnidoc_results)
    val hits = said
    when {
        hits == null -> Spacer(Modifier.height(120.dp))
        hits.isEmpty() -> Nothing(R.string.omnidoc_results_none)
        else -> {
            if (hits.size < found.totalMatches) {
                Text(stringResource(R.string.omnidoc_results_first, hits.size, found.totalMatches), fontSize = 13.sp, color = MaterialTheme.colorScheme.onSurfaceVariant, modifier = Modifier.padding(start = 22.dp, bottom = 6.dp))
            }
            val marked = SpanStyle(color = MaterialTheme.colorScheme.primary, background = MaterialTheme.colorScheme.primaryContainer, fontWeight = FontWeight.Bold)
            LazyColumn(Modifier.heightIn(max = most), rememberLazyListState((found.currentMatch - 3).coerceIn(0, hits.size - 1))) {
                itemsIndexed(hits) { _, hit ->
                    Row(Modifier.fillMaxWidth().heightIn(min = 56.dp).clickable { screen.goTo(hit) }.padding(horizontal = 22.dp, vertical = 8.dp), verticalAlignment = Alignment.CenterVertically) {
                        Text(
                            buildAnnotatedString {
                                append(hit.text)
                                addStyle(marked, hit.start, hit.end)
                            }, fontSize = 15.sp, maxLines = 2, overflow = TextOverflow.Ellipsis, color = MaterialTheme.colorScheme.onSurface, modifier = Modifier.weight(1f)
                        )
                        Place(hit.page, hit.label)
                    }
                }
            }
        }
    }
}

@Composable
internal fun Marks(screen: OmniDocScreen, state: OmniDocScreenState, most: Dp) {
    val plain = onlyBookmarks(screen)
    Heading(if (plain) R.string.omnidoc_marks_sheet else R.string.omnidoc_marks)
    if (state.marks.isEmpty()) { Nothing(if (plain) R.string.omnidoc_marks_none_sheet else R.string.omnidoc_marks_none); return }
    LazyColumn(Modifier.heightIn(max = most)) {
        itemsIndexed(state.marks) { _, mark ->
            Row(Modifier.fillMaxWidth().heightIn(min = 58.dp).clickable { screen.goTo(mark) }.padding(start = 22.dp, end = 8.dp, top = 8.dp, bottom = 8.dp), verticalAlignment = Alignment.CenterVertically) {
                Box(Modifier.size(22.dp), contentAlignment = Alignment.Center) {
                    if (mark.isBookmark) Icon(painterResource(R.drawable.omnidoc_ic_bookmark_on), null, tint = MaterialTheme.colorScheme.primary)
                    else Spacer(Modifier.size(18.dp).background(Color(OmniDocMark.COLORS[mark.color % 4]), RoundedCornerShape(4.dp)))
                }
                Column(Modifier.weight(1f).padding(start = 16.dp)) {
                    Text(mark.text.ifEmpty { stringResource(R.string.omnidoc_bookmark) }, fontSize = 15.sp, maxLines = 2, overflow = TextOverflow.Ellipsis, color = MaterialTheme.colorScheme.onSurface)
                    if (mark.note.isNotEmpty()) Text(mark.note, fontSize = 13.sp, maxLines = 2, overflow = TextOverflow.Ellipsis, color = MaterialTheme.colorScheme.onSurfaceVariant, modifier = Modifier.padding(top = 2.dp))
                }
                Place(mark.page, mark.label)
                IconButton(R.drawable.omnidoc_ic_edit, R.string.omnidoc_note, tint = MaterialTheme.colorScheme.onSurfaceVariant) { screen.edit(mark) }
            }
        }
    }
}

@Composable
internal fun MarkPanel(screen: OmniDocScreen, mark: OmniDocMark) {
    var note by remember(mark.id) { mutableStateOf(mark.note) }
    val now by rememberUpdatedState(note)
    fun kept() = screen.state.value.marks.firstOrNull { it.id == mark.id }
    // Kept whichever way the sheet is closed, unless the mark is taken away
    DisposableEffect(mark.id) { onDispose { kept()?.let { if (now.trim() != it.note) screen.changeMark(it, note = now) } } }
    val focus = remember { FocusRequester() }
    LaunchedEffect(mark.id) { if (screen.state.value.writing) focus.requestFocus() }
    Column(Modifier.verticalScroll(rememberScrollState()).imePadding()) {
        Heading(if (mark.isBookmark) R.string.omnidoc_bookmark else R.string.omnidoc_highlight)
        if (mark.text.isNotEmpty()) {
            Text(mark.text, fontSize = 15.sp, maxLines = 3, overflow = TextOverflow.Ellipsis, color = MaterialTheme.colorScheme.onSurfaceVariant, modifier = Modifier.padding(start = 22.dp, end = 22.dp, bottom = 10.dp))
        }
        if (!mark.isBookmark) Row(Modifier.padding(start = 16.dp, end = 16.dp, bottom = 12.dp)) {
            listOf(R.string.omnidoc_color_1, R.string.omnidoc_color_2, R.string.omnidoc_color_3, R.string.omnidoc_color_4).forEachIndexed { i, name ->
                val ink = MaterialTheme.colorScheme.onSurface
                Box(Modifier.size(52.dp, 48.dp).clip(RoundedCornerShape(24.dp)).clickable { kept()?.let { screen.changeMark(it, color = i, note = note) } }.says(stringResource(name)), contentAlignment = Alignment.Center) {
                    Spacer(Modifier.size(34.dp).background(Color(OmniDocMark.COLORS[i]), CircleShape).then(if (mark.color == i) Modifier.border(3.dp, ink, CircleShape) else Modifier))
                }
            }
        }
        BasicTextField(
            note, { note = it }, minLines = 2, maxLines = 5,
            textStyle = TextStyle(fontSize = 16.sp, color = MaterialTheme.colorScheme.onSurface), cursorBrush = SolidColor(MaterialTheme.colorScheme.primary),
            modifier = Modifier.fillMaxWidth().padding(start = 20.dp, end = 20.dp, bottom = 8.dp).focusRequester(focus).background(MaterialTheme.colorScheme.surfaceContainerHighest, RoundedCornerShape(14.dp)),
            decorationBox = { field ->
                Box(Modifier.padding(horizontal = 14.dp, vertical = 12.dp)) {
                    if (note.isEmpty()) Text(stringResource(R.string.omnidoc_note_hint), fontSize = 16.sp, color = MaterialTheme.colorScheme.onSurfaceVariant)
                    field()
                }
            }
        )
        Row(Modifier.fillMaxWidth().padding(horizontal = 12.dp)) {
            TextButton({ screen.removeMark(mark) }) { Text(stringResource(R.string.omnidoc_remove)) }
            Spacer(Modifier.weight(1f))
            TextButton({ screen.show(OmniDocPanel.NONE) }) { Text(stringResource(R.string.omnidoc_done)) }
        }
    }
}

@Composable
internal fun ColumnScope.Picture(screen: OmniDocScreen, picture: Bitmap, most: Dp) {
    Image(
        remember(picture) { picture.asImageBitmap() }, null, contentScale = ContentScale.Fit,
        modifier = Modifier.align(Alignment.CenterHorizontally).padding(start = 22.dp, end = 22.dp, bottom = 12.dp).heightIn(max = most)
            .aspectRatio(picture.width / picture.height.toFloat(), matchHeightConstraintsFirst = picture.height > picture.width).border(1.dp, MaterialTheme.colorScheme.outlineVariant)
    )
    if (OmniDocShare.canSavePicture) Line(R.drawable.omnidoc_ic_picture, stringResource(R.string.omnidoc_picture_save)) { screen.savePicture() }
    Line(R.drawable.omnidoc_ic_share, stringResource(R.string.omnidoc_share)) { screen.sharePicture() }
}

@Composable
internal fun Contents(screen: OmniDocScreen, most: Dp) {
    val entries by screen.controller.outline.collectAsState()
    val colors by screen.controller.slideColors.collectAsState()
    val here = screen.controller.pagePosition.collectAsState().value?.first ?: 0
    // The last heading at or before the page on screen
    val last = entries.indexOfLast { it.place in 1..here }
    val current = if (last < 0) -1 else entries.indexOfFirst { it.place == entries[last].place }
    Heading(when {
        screen.isSlides -> R.string.omnidoc_contents_slides
        screen.isSheet -> R.string.omnidoc_contents_sheets
        else -> R.string.omnidoc_contents
    })
    if (entries.isEmpty()) {
        Text(stringResource(R.string.omnidoc_contents_none), fontSize = 15.sp, color = MaterialTheme.colorScheme.onSurfaceVariant, modifier = Modifier.padding(start = 22.dp, end = 22.dp, top = 12.dp, bottom = 20.dp))
        return
    }
    LazyColumn(Modifier.heightIn(max = most), rememberLazyListState((current - 3).coerceAtLeast(0))) {
        itemsIndexed(entries) { i, entry ->
            val on = i == current
            Row(
                Modifier.fillMaxWidth().heightIn(min = if (screen.isSlides) 56.dp else 48.dp)
                    .background(if (on) MaterialTheme.colorScheme.primaryContainer else Color.Transparent)
                    .clickable(enabled = entry.place > 0) { screen.goTo(entry) }
                    .padding(start = (22 + entry.depth.coerceAtMost(6) * 16).dp, end = 22.dp, top = 6.dp, bottom = 6.dp),
                verticalAlignment = Alignment.CenterVertically
            ) {
                if (screen.isSlides) {
                    Spacer(
                        Modifier.size(52.dp, 32.dp).background(Color(colors.getOrElse(i) { -1 }), RoundedCornerShape(3.dp))
                            .border(1.dp, MaterialTheme.colorScheme.outlineVariant, RoundedCornerShape(3.dp))
                    )
                    Spacer(Modifier.width(16.dp))
                }
                Text(
                    entry.title, fontSize = 15.sp, maxLines = 2, overflow = TextOverflow.Ellipsis, modifier = Modifier.weight(1f),
                    fontWeight = if (on || entry.depth == 0) FontWeight.Medium else FontWeight.Normal,
                    color = if (on) MaterialTheme.colorScheme.primary else MaterialTheme.colorScheme.onSurface
                )
                if (entry.place > 0) Text(entry.place.toString(), fontSize = 13.sp, color = if (on) MaterialTheme.colorScheme.primary else MaterialTheme.colorScheme.onSurfaceVariant, modifier = Modifier.padding(start = 12.dp))
            }
        }
    }
}
