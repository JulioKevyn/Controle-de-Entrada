package br.com.filtrocorridas

import android.accessibilityservice.AccessibilityService
import android.annotation.SuppressLint
import android.content.Intent
import android.graphics.PixelFormat
import android.os.Handler
import android.os.Looper
import android.view.ContextThemeWrapper
import android.view.Gravity
import android.view.MotionEvent
import android.view.View
import android.view.WindowManager
import com.google.android.material.button.MaterialButton

/** Painel aberto pela bolinha, por cima de qualquer aplicativo. Enquanto está aberto, nada é tocado. */
@SuppressLint("ClickableViewAccessibility")
class Panel(private val service: AccessibilityService, private val store: Store, private val onClose: () -> Unit) {
    private val wm = service.getSystemService(WindowManager::class.java)
    private val main = Handler(Looper.getMainLooper())
    private val autoClose = Runnable { close() }
    private var view: View? = null

    @Volatile var isOpen = false
        private set

    fun toggle() = if (view == null) open() else close()

    private fun open() {
        val ctx = ContextThemeWrapper(service, R.style.AppTheme)
        val ui = Ui(ctx, store)
        val col = ui.column(20)
        with(ui) {
            col.put(text(ctx.getString(R.string.app_name), 20f, bold = true))
            col.put(text("Pausado enquanto este painel está aberto", 13f, R.color.muted), 2)
            col.put(switch("Filtro ligado", Store.ON), 8)
            col.put(modes(), 4)
            col.put(switch("Voltar para casa", Store.GO_HOME))
            col.put(text("Hoje", 13f, R.color.muted), 8)
            col.put(text(store.summary(), 14f), 2)
            val last = store.text(Store.LOG).substringBefore("\n\n")
            if (last.isNotEmpty()) {
                col.put(text("Última corrida", 13f, R.color.muted), 12)
                col.put(text(last.substringBefore('\n'), 14f, entryColor(last), true), 2)
                col.put(text(last.split('\n').getOrElse(1) { "" }, 13f), 2)
            }
            col.put(MaterialButton(ctx).apply {
                text = "Abrir regras e histórico"
                setOnClickListener {
                    close()
                    ctx.startActivity(Intent(service, MainActivity::class.java).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK))
                }
            }, 16)
        }
        val root = ui.card(col)
        root.setOnTouchListener { _, e -> if (e.action == MotionEvent.ACTION_OUTSIDE) close(); false }
        val width = minOf(service.resources.displayMetrics.widthPixels - ui.dp(32), ui.dp(380))
        wm.addView(root, WindowManager.LayoutParams(
            width, WindowManager.LayoutParams.WRAP_CONTENT, WindowManager.LayoutParams.TYPE_ACCESSIBILITY_OVERLAY,
            WindowManager.LayoutParams.FLAG_NOT_FOCUSABLE or WindowManager.LayoutParams.FLAG_NOT_TOUCH_MODAL or
                WindowManager.LayoutParams.FLAG_WATCH_OUTSIDE_TOUCH, PixelFormat.TRANSLUCENT,
        ).apply { gravity = Gravity.CENTER; title = "Filtro de Corridas" })
        view = root
        isOpen = true
        // Não deixa o filtro parado se o painel for esquecido aberto.
        main.postDelayed(autoClose, 20_000)
    }

    fun close() {
        main.removeCallbacks(autoClose)
        view?.let { wm.removeView(it) }
        view = null
        if (isOpen) { isOpen = false; onClose() }
    }
}
