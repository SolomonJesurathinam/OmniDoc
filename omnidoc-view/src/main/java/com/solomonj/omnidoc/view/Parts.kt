package com.solomonj.omnidoc.view

import android.annotation.SuppressLint
import android.content.Context
import android.content.res.ColorStateList
import android.graphics.Canvas
import android.graphics.Paint
import android.graphics.Typeface
import android.graphics.drawable.Drawable
import android.graphics.drawable.GradientDrawable
import android.graphics.drawable.RippleDrawable
import android.text.TextUtils
import android.view.Gravity
import android.view.MotionEvent
import android.view.View
import android.view.ViewGroup
import android.widget.FrameLayout
import android.widget.ImageButton
import android.widget.ImageView
import android.widget.LinearLayout
import android.widget.Switch
import android.widget.TextView
import androidx.annotation.DrawableRes
import androidx.annotation.StringRes
import com.solomonj.omnidoc.OmniDocPalette
import com.solomonj.omnidoc.R
import kotlin.math.roundToInt

/* The pieces the viewer is made of, in the colours of an OmniDocPalette. */

internal const val WRAP = ViewGroup.LayoutParams.WRAP_CONTENT
internal const val FILL = ViewGroup.LayoutParams.MATCH_PARENT

internal fun Context.dp(n: Number): Int = (n.toFloat() * resources.displayMetrics.density).roundToInt()
internal fun View.dp(n: Number): Int = context.dp(n)

internal fun rounded(color: Int, radius: Float): GradientDrawable = GradientDrawable().apply {
    setColor(color)
    cornerRadius = radius
}

/** [shape] that shows a touch in [ink]. */
internal fun touchable(ink: Int, shape: Drawable?, mask: Drawable? = null): RippleDrawable =
    RippleDrawable(ColorStateList.valueOf(ink and 0xFFFFFF or (0x26 shl 24)), shape, mask ?: if (shape == null) rounded(-1, 0f) else null)

internal fun row(context: Context, build: LinearLayout.() -> Unit = {}): LinearLayout = LinearLayout(context).apply {
    orientation = LinearLayout.HORIZONTAL
    gravity = Gravity.CENTER_VERTICAL
    build()
}

internal fun column(context: Context, build: LinearLayout.() -> Unit = {}): LinearLayout = LinearLayout(context).apply {
    orientation = LinearLayout.VERTICAL
    build()
}

internal fun text(context: Context, size: Float, color: Int, bold: Boolean = false): TextView = TextView(context).apply {
    textSize = size
    setTextColor(color)
    if (bold) typeface = Typeface.create("sans-serif-medium", Typeface.NORMAL)
}

internal fun iconButton(context: Context, @DrawableRes icon: Int, @StringRes says: Int, size: Int = 44, tap: () -> Unit): ImageButton = ImageButton(context).apply {
    setImageResource(icon)
    contentDescription = context.getString(says)
    tooltipText = contentDescription
    scaleType = ImageView.ScaleType.CENTER
    layoutParams = LinearLayout.LayoutParams(dp(size), dp(48))
    setOnClickListener { tap() }
}

internal fun ImageButton.tint(color: Int) {
    imageTintList = ColorStateList.valueOf(color)
    background = RippleDrawable(ColorStateList.valueOf(color and 0xFFFFFF or (0x26 shl 24)), null, rounded(-1, dp(24).toFloat()))
}

/** A few choices side by side, of which one is taken. */
@SuppressLint("ViewConstructor")
internal class Choices(context: Context, palette: OmniDocPalette, @StringRes label: Int, options: List<Int>, chosen: Int, pick: (Int) -> Unit) : LinearLayout(context) {
    init {
        orientation = VERTICAL
        setPadding(dp(20), dp(8), dp(20), dp(4))
        addView(text(context, 13f, palette.muted).apply { setText(label); setPadding(dp(2), 0, 0, dp(6)) })
        addView(row(context) {
            background = rounded(palette.well, dp(14).toFloat())
            setPadding(dp(3), dp(3), dp(3), dp(3))
            options.forEachIndexed { i, option ->
                addView(text(context, 14f, if (i == chosen) palette.accent else palette.muted, true).apply {
                    setText(option)
                    gravity = Gravity.CENTER
                    maxLines = 1
                    ellipsize = TextUtils.TruncateAt.END
                    isSelected = i == chosen
                    background = touchable(palette.ink, if (i == chosen) rounded(palette.surface, dp(11).toFloat()) else null, rounded(-1, dp(11).toFloat()))
                    if (i == chosen) elevation = dp(1).toFloat()
                    setOnClickListener { if (i != chosen) pick(i) }
                }, LayoutParams(0, dp(42), 1f))
            }
        }, LayoutParams(FILL, WRAP))
    }
}

/** A line of a menu: an icon, its words, and a switch where it is something on or off. */
@SuppressLint("ViewConstructor", "UseSwitchCompatOrMaterialCode")
internal class MenuLine(context: Context, palette: OmniDocPalette, icon: Drawable?, title: CharSequence, on: Boolean? = null, tap: () -> Unit) : LinearLayout(context) {
    init {
        orientation = HORIZONTAL
        gravity = Gravity.CENTER_VERTICAL
        minimumHeight = dp(52)
        setPadding(dp(22), 0, dp(20), 0)
        background = touchable(palette.ink, null)
        isClickable = true
        setOnClickListener { tap() }
        addView(ImageView(context).apply {
            setImageDrawable(icon)
            imageTintList = ColorStateList.valueOf(palette.muted)
        }, LayoutParams(dp(24), dp(24)))
        addView(text(context, 16f, palette.ink).apply { text = title }, LayoutParams(0, WRAP, 1f).apply { marginStart = dp(20) })
        if (on != null) {
            addView(Switch(context).apply {
                isChecked = on
                isClickable = false
                isFocusable = false
                showText = false
                importantForAccessibility = IMPORTANT_FOR_ACCESSIBILITY_NO
                val states = arrayOf(intArrayOf(android.R.attr.state_checked), intArrayOf())
                thumbTintList = ColorStateList(states, intArrayOf(palette.accent, 0xFFF4F5F7.toInt()))
                trackTintList = ColorStateList(states, intArrayOf(palette.accent and 0xFFFFFF or (0x80 shl 24), palette.muted))
            })
            contentDescription = title
            stateDescriptionOf(on)
        }
    }

    private fun stateDescriptionOf(on: Boolean) {
        if (android.os.Build.VERSION.SDK_INT >= 30) stateDescription = if (on) "✓" else "–"
    }
}

/** A sheet that comes up from the foot of the screen, and goes by a tap beside it or a drag down. */
@SuppressLint("ViewConstructor", "ClickableViewAccessibility")
internal class BottomSheet(context: Context, palette: OmniDocPalette, private val footInset: Int, content: View, private val close: () -> Unit) : FrameLayout(context) {
    private val panel = column(context) {
        background = GradientDrawable().apply {
            setColor(palette.surface)
            val r = dp(24).toFloat()
            cornerRadii = floatArrayOf(r, r, r, r, 0f, 0f, 0f, 0f)
        }
        clipToOutline = true
        elevation = dp(12).toFloat()
        isClickable = true
        setPadding(0, 0, 0, footInset + dp(10))
    }
    private var from = 0f

    /** Clear of the keyboard, for a note to be written. */
    fun setKeyboard(high: Int) = panel.setPadding(0, 0, 0, maxOf(footInset, high) + dp(10))

    init {
        setBackgroundColor(0x73000000)
        isClickable = true
        setOnClickListener { close() }
        val grip = FrameLayout(context).apply {
            addView(View(context).apply { background = rounded(palette.line, dp(2).toFloat()) }, LayoutParams(dp(36), dp(4), Gravity.CENTER))
        }
        panel.addView(grip, LinearLayout.LayoutParams(FILL, dp(28)))
        panel.addView(content, LinearLayout.LayoutParams(FILL, WRAP))
        addView(panel, LayoutParams(FILL, WRAP, Gravity.BOTTOM or Gravity.CENTER_HORIZONTAL))
        grip.setOnTouchListener { _, e ->
            when (e.actionMasked) {
                MotionEvent.ACTION_DOWN -> from = e.rawY
                MotionEvent.ACTION_MOVE -> panel.translationY = maxOf(0f, e.rawY - from)
                MotionEvent.ACTION_UP, MotionEvent.ACTION_CANCEL -> if (panel.translationY > dp(60)) close() else panel.animate().translationY(0f)
            }
            true
        }
    }

    override fun onMeasure(widthMeasureSpec: Int, heightMeasureSpec: Int) {
        // On its side or a tablet, no wider than is easy to use, and never the whole height
        val wide = MeasureSpec.getSize(widthMeasureSpec)
        panel.layoutParams.width = minOf(wide, dp(560))
        (panel.layoutParams as LayoutParams).topMargin = dp(48)
        super.onMeasure(widthMeasureSpec, heightMeasureSpec)
    }

    fun rise() {
        alpha = 0f
        animate().alpha(1f).setDuration(140)
        panel.translationY = dp(220).toFloat()
        panel.animate().translationY(0f).setDuration(200).setInterpolator(android.view.animation.DecelerateInterpolator())
    }
}

/** The handle at the side of a long document, which is dragged to go through it fast. */
@SuppressLint("ViewConstructor")
internal class ScrollHandle(context: Context, private val drag: (Float) -> Unit, private val held: (Boolean) -> Unit) : View(context) {
    /** How far down the document is, from 0 to 1. */
    var progress = 0f
        set(value) {
            if (dragging) return
            field = value
            invalidate()
        }
    var color = 0
        set(value) { field = value; invalidate() }
    var ink = -1
        set(value) { field = value; arrows.setTint(value); invalidate() }

    /** The middle of the handle, for the words beside it. */
    val middle: Float get() = top + travel * progress + size / 2f

    private val paint = Paint(Paint.ANTI_ALIAS_FLAG)
    private val arrows = context.getDrawable(R.drawable.omnidoc_ic_handle)!!.mutate()
    private val size = dp(52)
    private val travel: Int get() = maxOf(1, height - size)
    private var dragging = false
    private var grip = 0f

    override fun onDraw(canvas: Canvas) {
        val y = travel * progress
        val r = dp(14).toFloat()
        paint.color = color
        canvas.drawRoundRect(dp(16).toFloat(), y, width + r, y + size, r, r, paint)
        val left = dp(16) + (width - dp(16) - dp(18)) / 2
        val at = (y + (size - dp(18)) / 2).toInt()
        arrows.setBounds(left, at, left + dp(18), at + dp(18))
        arrows.draw(canvas)
    }

    @SuppressLint("ClickableViewAccessibility")
    override fun onTouchEvent(event: MotionEvent): Boolean {
        val y = travel * progress
        when (event.actionMasked) {
            MotionEvent.ACTION_DOWN -> {
                // Beside the handle the touch is the document's
                if (event.y < y - dp(8) || event.y > y + size + dp(8)) return false
                parent.requestDisallowInterceptTouchEvent(true)
                grip = event.y - y
                held(true)
                dragging = true
            }
            MotionEvent.ACTION_MOVE -> {
                val to = ((event.y - grip) / travel).coerceIn(0f, 1f)
                dragging = false
                progress = to
                dragging = true
                drag(to)
            }
            MotionEvent.ACTION_UP, MotionEvent.ACTION_CANCEL -> {
                dragging = false
                held(false)
            }
        }
        return true
    }
}
