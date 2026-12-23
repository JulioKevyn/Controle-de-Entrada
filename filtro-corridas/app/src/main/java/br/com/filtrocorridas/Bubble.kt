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
import android.widget.TextView
import kotlin.math.abs

/** Botão flutuante: toque liga/desliga, arrastar move, cor mostra a última decisão. */
@SuppressLint("ClickableViewAccessibility", "SetTextI18n")
class Bubble(private val service: AccessibilityService, private val onTap: () -> Unit) {
    private val wm = service.getSystemService(WindowManager::class.java)
    private val density = service.resources.displayMetrics.density
    private val size = (44 * density).toInt()
    private val bg = GradientDrawable().apply { shape = GradientDrawable.OVAL }
    private val view = TextView(service).apply {
        gravity = Gravity.CENTER
        setTextColor(Color.WHITE)
        textSize = 13f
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
                MotionEvent.ACTION_UP -> if (!moved) onTap()
            }
            true
        }
        view.addOnLayoutChangeListener { _: View, _, _, _, _, _, _, _, _ -> locate() }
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
        view.text = if (on) "ON" else "OFF"
        bg.setColor(if (on) BLUE else GRAY)
    }

    fun verdict(a: Action?) = view.post0 {
        bg.setColor(when (a) { Action.ACCEPT -> GREEN; Action.DECLINE -> RED; Action.NONE -> AMBER; null -> BLUE })
    }

    fun resetPosition() = view.post0 { home(); if (added) wm.updateViewLayout(view, params) }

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
