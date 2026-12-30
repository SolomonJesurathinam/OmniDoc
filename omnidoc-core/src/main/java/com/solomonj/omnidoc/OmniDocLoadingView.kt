package com.solomonj.omnidoc

import android.animation.ValueAnimator
import android.annotation.SuppressLint
import android.content.Context
import android.graphics.Canvas
import android.graphics.LinearGradient
import android.graphics.Matrix
import android.graphics.Paint
import android.graphics.Shader
import android.os.SystemClock
import android.view.View
import androidx.core.graphics.ColorUtils

/**
 * What is seen while a document is being read: the outline of a page, of slides or of a sheet, with a
 * light passing over it and a thin line running under the top bar.
 *
 * It is drawn by the app and not by the page, whose one thread is busy reading the document and would
 * leave it standing still. A document that comes quickly is on screen before there is more to see than
 * its ground.
 */
@SuppressLint("ViewConstructor")
internal class OmniDocLoadingView(context: Context) : View(context) {
    /** The heights in dp of the bars laid over the document. */
    var topDp = 0
    var footDp = 0

    private val density = resources.displayMetrics.density
    private val paint = Paint(Paint.ANTI_ALIAS_FLAG)
    private val shine = Paint(Paint.ANTI_ALIAS_FLAG)
    private val slide = Matrix()
    private var kind = OmniDocKind.WORD_OOXML
    private var night = false
    private var since = 0L

    /** Whether the first pages are on screen already, and only the line is still to be seen. */
    private var lineOnly = false

    init {
        visibility = GONE
        contentDescription = context.getString(R.string.omnidoc_opening)
        accessibilityLiveRegion = ACCESSIBILITY_LIVE_REGION_POLITE
    }

    fun show(kind: OmniDocKind, night: Boolean) {
        this.kind = kind
        this.night = night
        lineOnly = false
        makeShine()
        if (visibility == VISIBLE && since > 0) {
            invalidate()
            return
        }
        animate().cancel()
        alpha = 1f
        since = SystemClock.uptimeMillis()
        visibility = VISIBLE
        invalidate()
    }

    /** Uncovers the first pages of a long document, and leaves the line running till all of it is there. */
    fun uncover() {
        if (since == 0L) return
        lineOnly = true
        invalidate()
    }

    fun hide() {
        if (since == 0L) return
        since = 0
        animate().alpha(0f).setDuration(180).withEndAction { visibility = GONE }
    }

    override fun onSizeChanged(w: Int, h: Int, oldw: Int, oldh: Int) = makeShine()

    private fun makeShine() {
        if (width == 0) return
        val light = if (night) 0x22FFFFFF else 0x8CFFFFFF.toInt()
        shine.shader = LinearGradient(0f, 0f, width * 0.6f, width * 0.15f, intArrayOf(0, light, 0), null, Shader.TileMode.CLAMP)
    }

    private fun dp(n: Float) = n * density

    private val slides get() = kind == OmniDocKind.PRESENTATION_OOXML

    override fun onDraw(canvas: Canvas) {
        if (lineOnly) {
            canvas.save()
            canvas.translate(0f, dp(topDp.toFloat()))
            drawLine(canvas, SystemClock.uptimeMillis() - since)
            canvas.restore()
            if (since != 0L && ValueAnimator.areAnimatorsEnabled()) postInvalidateOnAnimation()
            return
        }
        val sheet = kind == OmniDocKind.SPREADSHEET
        val paper = when {
            slides -> 0xFF453F38.toInt()
            night -> 0xFF14171C.toInt()
            else -> -1
        }
        canvas.drawColor(when {
            slides -> 0xFF343029.toInt()
            kind == OmniDocKind.PDF && !night -> 0xFF48443D.toInt()
            sheet -> if (night) 0xFF17130A.toInt() else -1
            else -> if (night) 0xFF000000.toInt() else 0xFFECE8DF.toInt()
        })
        val gone = if (since == 0L) FADE_FROM + FADE else SystemClock.uptimeMillis() - since
        val seen = ((gone - FADE_FROM) / FADE.toFloat()).coerceIn(0f, 1f)
        if (seen > 0f) {
            val layer = canvas.saveLayerAlpha(0f, 0f, width.toFloat(), height.toFloat(), (seen * 255).toInt())
            canvas.save()
            canvas.clipRect(0f, dp(topDp.toFloat()), width.toFloat(), height - dp(footDp.toFloat()))
            canvas.translate(0f, dp(topDp.toFloat()))
            val ink = if (slides || night) 0x24FFFFFF else 0xFFE6E8EC.toInt()
            when {
                sheet -> drawSheet(canvas, ink)
                slides -> drawSlides(canvas, paper, ink)
                else -> drawPage(canvas, paper, ink)
            }
            if (ValueAnimator.areAnimatorsEnabled()) {
                val across = (gone % SHINE) / SHINE.toFloat()
                slide.setTranslate(width * (across * 2.2f - 0.8f), 0f)
                shine.shader?.setLocalMatrix(slide)
                canvas.drawRect(0f, 0f, width.toFloat(), height.toFloat(), shine)
            }
            drawLine(canvas, gone)
            canvas.restore()
            canvas.restoreToCount(layer)
        }
        if (since != 0L && ValueAnimator.areAnimatorsEnabled()) postInvalidateOnAnimation()
        else if (since != 0L && seen < 1f) postInvalidateDelayed(FADE_FROM + FADE)
    }

    private fun bar(canvas: Canvas, color: Int, left: Float, top: Float, wide: Float, high: Float, round: Float = high / 2) {
        paint.color = color
        canvas.drawRoundRect(left, top, left + wide, top + high, round, round, paint)
    }

    private val accent get() = OmniDocPalette.of(kind, night).accent

    private fun drawPage(canvas: Canvas, paper: Int, ink: Int) {
        val edge = dp(1.5f)
        val wide = minOf(width - 2 * edge, height * 0.9f)
        val left = (width - wide) / 2
        val tall = wide * 1.414f
        repeat(2) { page ->
            val top = dp(6f) + page * (tall + dp(8f))
            bar(canvas, paper, left, top, wide, tall, dp(2f))
            val from = left + wide * 0.12f
            val room = wide * 0.76f
            var y = top + wide * 0.13f
            bar(canvas, ColorUtils.setAlphaComponent(accent, if (night) 0x55 else 0x33), from, y, room * 0.62f, dp(14f))
            y += dp(34f)
            LINES.forEach { part ->
                if (part > 0f) bar(canvas, ink, from, y, room * part, dp(8f))
                y += dp(if (part > 0f) 18f else 12f)
            }
        }
    }

    private fun drawSlides(canvas: Canvas, paper: Int, ink: Int) {
        val edge = dp(1.5f)
        val wide = width - 2 * edge
        val tall = wide * 0.5625f
        var top = dp(4f)
        while (top < height) {
            bar(canvas, paper, edge, top, wide, tall, dp(3f))
            bar(canvas, ColorUtils.setAlphaComponent(accent, 0x77), edge + wide * 0.08f, top + tall * 0.14f, wide * 0.5f, dp(14f))
            listOf(0.72f, 0.6f, 0.66f).forEachIndexed { i, part -> bar(canvas, ink, edge + wide * 0.08f, top + tall * (0.4f + i * 0.15f), wide * part, dp(8f)) }
            top += tall + dp(6f)
        }
    }

    private fun drawSheet(canvas: Canvas, ink: Int) {
        val row = dp(28f)
        val column = dp(96f)
        val head = dp(36f)
        val line = if (night) 0xFF3A3427.toInt() else 0xFFE3E5E8.toInt()
        paint.color = if (night) 0xFF221F19.toInt() else 0xFFF5F4F0.toInt()
        canvas.drawRect(0f, 0f, width.toFloat(), row, paint)
        canvas.drawRect(0f, 0f, head, height.toFloat(), paint)
        paint.color = line
        var x = head
        while (x < width) { canvas.drawRect(x, 0f, x + 1, height.toFloat(), paint); x += column }
        var y = row
        while (y < height) { canvas.drawRect(0f, y, width.toFloat(), y + 1, paint); y += row }
        for (r in 0 until ROWS) {
            var c = 0
            while (head + c * column < width) {
                val part = LINES[(r * 5 + c * 3) % LINES.size].let { if (it > 0f) it * 0.75f else 0.4f }
                val color = if (r == 0) ColorUtils.setAlphaComponent(accent, if (night) 0x66 else 0x44) else ink
                bar(canvas, color, head + c * column + dp(8f), row * (r + 1) + dp(10f), (column - dp(16f)) * part, dp(8f))
                c++
            }
        }
    }

    /** The thin line under the top bar: a piece of the accent colour that runs across, longest in the middle. */
    private fun drawLine(canvas: Canvas, gone: Long) {
        val part = if (ValueAnimator.areAnimatorsEnabled()) (gone % LINE) / LINE.toFloat() else 0.5f
        val eased = part * part * (3 - 2 * part)
        val long = width * (0.15f + 0.35f * (1 - kotlin.math.abs(part * 2 - 1)))
        paint.color = accent
        canvas.drawRect((width + long) * eased - long, 0f, (width + long) * eased, dp(3f), paint)
    }

    private companion object {
        const val FADE_FROM = 120L
        const val FADE = 220L
        const val SHINE = 1500L
        const val LINE = 1300L
        const val ROWS = 12

        /** How much of the line each line of words takes, and nought between two paragraphs. */
        val LINES = floatArrayOf(1f, 0.94f, 0.98f, 0.55f, 0f, 1f, 0.9f, 0.97f, 0.93f, 0.4f, 0f, 0.96f, 1f, 0.7f)
    }
}
