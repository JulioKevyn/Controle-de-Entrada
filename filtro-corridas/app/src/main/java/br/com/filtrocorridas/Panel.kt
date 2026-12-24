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
    private val ctx = ContextThemeWrapper(service, R.style.AppTheme)
    private val ui = Ui(ctx, store)

    // Montado uma vez, antes do primeiro toque, para abrir na hora.
    private val on = ui.switch("Filtro ligado", Store.ON)
    private val home = ui.switch("Voltar para casa", Store.GO_HOME)
    private val mode = ui.modes()
    private val today = ui.text("", 15f)
    private val lastTitle = ui.text("", 15f, bold = true)
    private val lastInfo = ui.text("", 14f)
    private val status = ui.text("", 15f, R.color.accent, true)
    private val root = build()

    @Volatile var isOpen = false
        private set

    fun toggle() = if (isOpen) close() else open()

    private fun build(): View {
        val col = ui.column(20)
        with(ui) {
            col.put(text("Filtro de Corridas", 20f, bold = true))
            col.put(text("Pausado enquanto este painel está aberto", 13f, R.color.muted), 2)
            col.put(status, 6)
            col.put(on, 8)
            col.put(mode, 4)
            col.put(home)
            col.put(text("Hoje", 13f, R.color.muted), 8)
            col.put(today, 2)
            col.put(text("Última corrida", 13f, R.color.muted), 12)
            col.put(lastTitle, 2)
            col.put(lastInfo, 2)
            col.put(MaterialButton(ctx).apply {
                text = "Abrir regras e histórico"
                setOnClickListener {
                    close()
                    service.startActivity(Intent(service, MainActivity::class.java).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK))
                }
            }, 16)
        }
        return ui.card(col).apply {
            setOnTouchListener { _, e -> if (e.action == MotionEvent.ACTION_OUTSIDE) close(); false }
        }
    }

    private fun open() {
        on.isChecked = store.flag(Store.ON)
        home.isChecked = store.flag(Store.GO_HOME)
        ui.showMode(mode)
        status.text = OfferService.status
        today.text = store.summary()
        val last = store.text(Store.LOG).substringBefore("\n\n")
        lastTitle.text = last.substringBefore('\n').ifEmpty { "Nenhuma ainda" }
        lastTitle.setTextColor(ctx.getColor(if (last.isEmpty()) R.color.muted else ui.entryColor(last)))
        lastInfo.text = last.split('\n').getOrElse(1) { "" }
        val width = minOf(service.resources.displayMetrics.widthPixels - ui.dp(32), ui.dp(380))
        wm.addView(root, WindowManager.LayoutParams(
            width, WindowManager.LayoutParams.WRAP_CONTENT, WindowManager.LayoutParams.TYPE_ACCESSIBILITY_OVERLAY,
            WindowManager.LayoutParams.FLAG_NOT_FOCUSABLE or WindowManager.LayoutParams.FLAG_NOT_TOUCH_MODAL or
                WindowManager.LayoutParams.FLAG_WATCH_OUTSIDE_TOUCH, PixelFormat.TRANSLUCENT,
        ).apply { gravity = Gravity.CENTER; title = "Filtro de Corridas" })
        isOpen = true
        // Não deixa o filtro parado se o painel for esquecido aberto.
        main.postDelayed(autoClose, 20_000)
    }

    fun close() {
        main.removeCallbacks(autoClose)
        if (!isOpen) return
        wm.removeView(root)
        isOpen = false
        onClose()
    }
}
