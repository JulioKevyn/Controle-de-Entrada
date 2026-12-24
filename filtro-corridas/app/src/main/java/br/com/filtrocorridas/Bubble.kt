package br.com.filtrocorridas

import android.accessibilityservice.AccessibilityService
import android.annotation.SuppressLint
import android.graphics.Color
import android.graphics.PixelFormat
import android.graphics.drawable.GradientDrawable
import android.view.Gravity
import android.view.MotionEvent
import android.view.View
import android.view.ViewConfiguration
import android.view.WindowManager
import android.widget.ImageView
import kotlin.math.abs

/** Bolinha flutuante: toque abre o painel, arrastar move (gruda na borda), cor mostra a última decisão. */
@SuppressLint("ClickableViewAccessibility", "SetTextI18n")
class Bubble(private val service: AccessibilityService, private val store: Store, private val onTap: () -> Unit) {
    private val wm = service.getSystemService(WindowManager::class.java)
    private val density = service.resources.displayMetrics.density
    private val size = (52 * density).toInt()
    private val bg = GradientDrawable().apply { shape = GradientDrawable.OVAL; setStroke((2 * density).toInt(), Color.WHITE) }
    private val view = ImageView(service).apply {
        setImageResource(R.drawable.ic_filter)
        val p = (13 * density).toInt()
        setPadding(p, p, p, p)
        contentDescription = "Abrir painel do Filtro de Corridas"
        background = bg
    }
    private val params = WindowManager.LayoutParams(
        size, size, WindowManager.LayoutParams.TYPE_ACCESSIBILITY_OVERLAY,
        WindowManager.LayoutParams.FLAG_NOT_FOCUSABLE or WindowManager.LayoutParams.FLAG_LAYOUT_NO_LIMITS,
        PixelFormat.TRANSLUCENT,
    ).apply { gravity = Gravity.TOP or Gravity.START }
    private var added = false
    @Volatile private var box: Box? = null

    init {
        home()
        if (store.prefs.contains(Store.BUBBLE_Y)) {
            params.x = store.prefs.getInt(Store.BUBBLE_X, 0)
            params.y = store.prefs.getInt(Store.BUBBLE_Y, 0)
        }
        val slop = ViewConfiguration.get(service).scaledTouchSlop
        var dx = 0f
        var dy = 0f
        var moved = false
        view.setOnTouchListener { _, e ->
            when (e.action) {
                MotionEvent.ACTION_DOWN -> { dx = e.rawX - params.x; dy = e.rawY - params.y; moved = false }
                MotionEvent.ACTION_MOVE -> {
                    val nx = (e.rawX - dx).toInt()
                    val ny = (e.rawY - dy).toInt()
                    if (moved || abs(nx - params.x) > slop || abs(ny - params.y) > slop) {
                        moved = true
                        params.x = nx
                        params.y = ny
                        wm.updateViewLayout(view, params)
                        locate()
                    }
                }
                MotionEvent.ACTION_UP -> if (moved) snap() else view.post(onTap)
            }
            true
        }
        view.addOnLayoutChangeListener { _: View, _, _, _, _, _, _, _, _ -> locate() }
    }

    private fun snap() {
        val m = service.resources.displayMetrics
        val gap = (6 * density).toInt()
        params.x = if (params.x + size / 2 < m.widthPixels / 2) gap else m.widthPixels - size - gap
        params.y = params.y.coerceIn(gap, m.heightPixels - size - gap)
        place()
    }

    private fun place() {
        if (added) wm.updateViewLayout(view, params)
        store.prefs.edit().putInt(Store.BUBBLE_X, params.x).putInt(Store.BUBBLE_Y, params.y).apply()
    }

    private fun home() {
        params.x = (8 * density).toInt()
        params.y = (90 * density).toInt()
    }

    private fun locate() {
        val p = IntArray(2)
        view.getLocationOnScreen(p)
        box = Box(p[0], p[1], p[0] + size, p[1] + size)
    }

    fun bounds() = box

    fun show(on: Boolean) = view.post0 {
        if (!added) { wm.addView(view, params); added = true }
        view.imageAlpha = if (on) 255 else 150
        bg.setColor(if (on) BLUE else GRAY)
    }

    /** Dentro do próprio app a bolinha só taparia a tela. */
    fun visible(v: Boolean) { view.visibility = if (v) View.VISIBLE else View.GONE }

    fun verdict(a: Action?) = view.post0 {
        bg.setColor(when (a) { Action.ACCEPT -> GREEN; Action.DECLINE -> RED; Action.NONE -> AMBER; null -> BLUE })
    }

    fun resetPosition() = view.post0 { home(); place() }

    fun hide() { if (added) { wm.removeView(view); added = false } }

    private fun View.post0(f: () -> Unit) { service.mainExecutor.execute(f) }

    private companion object {
        val BLUE = Color.parseColor("#276EF1")
        val GREEN = Color.parseColor("#1E8E3E")
        val RED = Color.parseColor("#D93025")
        val AMBER = Color.parseColor("#B26A00")
        val GRAY = Color.parseColor("#5F6368")
    }
}
