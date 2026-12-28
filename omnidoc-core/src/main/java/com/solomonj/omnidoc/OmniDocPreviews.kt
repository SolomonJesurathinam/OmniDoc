package com.solomonj.omnidoc

import android.content.Context
import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.view.View
import kotlinx.coroutines.CoroutineScope
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.Job
import kotlinx.coroutines.SupervisorJob
import kotlinx.coroutines.delay
import kotlinx.coroutines.flow.combine
import kotlinx.coroutines.flow.first
import kotlinx.coroutines.launch
import kotlinx.coroutines.sync.Mutex
import kotlinx.coroutines.sync.withLock
import kotlinx.coroutines.withContext
import kotlinx.coroutines.withTimeoutOrNull
import java.io.File
import kotlin.math.roundToInt

/**
 * Small pictures of documents' first pages, for an app's list of files. Each is drawn once, one at a
 * time and off the screen, and kept in the cache till the file changes.
 */
object OmniDocPreviews {
    fun interface Callback {
        /** On the main thread: the picture, or null where there is none, as for a file with a password. */
        fun onPreview(picture: Bitmap?)
    }

    private const val FOLDER = "omnidoc_previews"
    private const val KEPT = 400

    /** The longest a document may take. One that does is left without. */
    private const val PATIENCE = 25_000L

    /** How long the hidden viewer is kept for the next file of a list. */
    private const val IDLE = 8_000L

    private val scope = CoroutineScope(SupervisorJob() + Dispatchers.Main)
    private val one = Mutex()
    private var viewer: OmniDocView? = null
    private var closing: Job? = null

    /** The first page of [source], [widthPx] wide, or null. */
    suspend fun of(context: Context, source: OmniDocSource, widthPx: Int = 320): Bitmap? {
        val app = context.applicationContext
        val file = withContext(Dispatchers.IO) { fileFor(app, source, widthPx) }
        kept(file)?.let { return if (it.width > 1) it else null }
        return one.withLock {
            // Asked for twice, it was made while this one waited
            kept(file)?.let { return@withLock if (it.width > 1) it else null }
            val made = withContext(Dispatchers.Main) { draw(app, source, widthPx) }
            withContext(Dispatchers.IO) { keep(file, made) }
            made
        }
    }

    /** As [of], for Java. Cancel the job when the row it is for has gone from the list. */
    @JvmStatic
    @JvmOverloads
    fun load(context: Context, source: OmniDocSource, widthPx: Int = 320, callback: Callback): Job =
        scope.launch { callback.onPreview(of(context, source, widthPx)) }

    /** Throws away every picture kept. */
    @JvmStatic
    fun clear(context: Context) {
        File(context.cacheDir, FOLDER).deleteRecursively()
    }

    private fun fileFor(app: Context, source: OmniDocSource, widthPx: Int): File {
        val changed = (source as? OmniDocSource.FromFile)?.file?.lastModified() ?: 0
        return File(File(app.cacheDir, FOLDER), OmniDocPlaces.key("${source.displayName(app)}|$changed|$widthPx", source.contentLength(app)) + ".png")
    }

    private suspend fun kept(file: File): Bitmap? = withContext(Dispatchers.IO) {
        if (!file.exists()) return@withContext null
        file.setLastModified(System.currentTimeMillis())
        BitmapFactory.decodeFile(file.path)
    }

    /** A dot stands for a file that has no picture, so that it is not tried again each time. */
    private fun keep(file: File, picture: Bitmap?) {
        runCatching {
            val folder = file.parentFile!!.apply { mkdirs() }
            file.outputStream().use { (picture ?: Bitmap.createBitmap(1, 1, Bitmap.Config.ARGB_8888)).compress(Bitmap.CompressFormat.PNG, 100, it) }
            val all = folder.listFiles().orEmpty()
            if (all.size > KEPT) all.sortedBy { it.lastModified() }.take(all.size - KEPT + 40).forEach { it.delete() }
        }
    }

    private suspend fun draw(app: Context, source: OmniDocSource, widthPx: Int): Bitmap? {
        closing?.cancel()
        try {
            return runCatching {
                val view = viewer ?: OmniDocView(app).also { viewer = it }
                val density = app.resources.displayMetrics.density
                val wide = (360 * density).roundToInt()
                val high = (wide * 1.45f).roundToInt()
                view.measure(View.MeasureSpec.makeMeasureSpec(wide, View.MeasureSpec.EXACTLY), View.MeasureSpec.makeMeasureSpec(high, View.MeasureSpec.EXACTLY))
                view.layout(0, 0, wide, high)
                withTimeoutOrNull(PATIENCE) {
                    view.openPreview(source)
                    val said = view.controller
                    val drawn = combine(said.isLoading, said.isShown, said.hasError, said.rendererCrashed) { loading, shown, error, crashed ->
                        if (shown) true else if (error || crashed || !loading) false else null
                    }.first { it != null }
                    if (drawn != true) return@withTimeoutOrNull null
                    // Its pictures come a moment after its words
                    delay(120)
                    view.pictureOf(1, high)?.let { full ->
                        Bitmap.createScaledBitmap(full, widthPx, (full.height * widthPx / full.width.toFloat()).roundToInt().coerceAtLeast(1), true)
                            .also { if (it !== full) full.recycle() }
                    }
                }
            }.getOrNull()
        } finally {
            closing = scope.launch {
                delay(IDLE)
                one.withLock { viewer?.release(); viewer = null }
            }
        }
    }
}
