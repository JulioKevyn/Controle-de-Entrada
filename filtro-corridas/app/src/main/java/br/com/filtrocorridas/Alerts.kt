package br.com.filtrocorridas

import android.accessibilityservice.AccessibilityService
import android.graphics.Color
import android.graphics.PixelFormat
import android.graphics.Typeface
import android.graphics.drawable.GradientDrawable
import android.media.AudioAttributes
import android.os.VibrationEffect
import android.os.Vibrator
import android.speech.tts.TextToSpeech
import android.text.SpannableStringBuilder
import android.text.Spanned
import android.text.style.RelativeSizeSpan
import android.view.Gravity
import android.view.WindowManager
import android.widget.TextView
import java.util.Locale

/** Faixa com os números da oferta no topo da tela, vibração e aviso por voz. */
class Alerts(private val service: AccessibilityService) {
    private val wm = service.getSystemService(WindowManager::class.java)
    private val density = service.resources.displayMetrics.density
    private val bg = GradientDrawable().apply { cornerRadius = 22 * density }
    private val strip = TextView(service).apply {
        setTextColor(Color.WHITE)
        textSize = 15f
        gravity = Gravity.CENTER
        maxLines = 5
        typeface = Typeface.create("sans-serif-medium", Typeface.NORMAL)
        background = bg
        val h = (18 * density).toInt()
        val v = (10 * density).toInt()
        setPadding(h, v, h, v)
    }
    private var added = false
    @Volatile private var box: Box? = null
    @Volatile private var ready = false
    private var tts: TextToSpeech? = null

    init {
        tts = TextToSpeech(service) { status ->
            if (status == TextToSpeech.SUCCESS) {
                tts?.setLanguage(Locale.forLanguageTag("pt-BR"))
                tts?.setAudioAttributes(AudioAttributes.Builder()
                    .setUsage(AudioAttributes.USAGE_ASSISTANCE_NAVIGATION_GUIDANCE)
                    .setContentType(AudioAttributes.CONTENT_TYPE_SPEECH).build())
                ready = true
            }
        }
        strip.addOnLayoutChangeListener { v, _, _, _, _, _, _, _, _ ->
            val p = IntArray(2)
            v.getLocationOnScreen(p)
            box = Box(p[0], p[1], p[0] + v.width, p[1] + v.height)
        }
    }

    fun bounds() = box

    fun show(o: Offer, v: Verdict, costPerKm: Double?) = service.mainExecutor.execute {
        val f = Decider::fmt
        val title = when (v.action) { Action.ACCEPT -> "ACEITE"; Action.DECLINE -> "RECUSE"; Action.NONE -> "CONFIRA" }
        val perKm = o.perKm?.let { "R$ ${f(it)} por km" }
        val rest = listOfNotNull(o.perHour?.let { "R$ ${f(it)}/hora" }, costPerKm?.let { "lucro R$ ${f(o.profit(it))}" })
        val good = v.action == Action.ACCEPT
        val second = if (good) perKm ?: "" else v.reason.split(", ").take(2).joinToString("\n").replaceFirstChar { it.uppercase() }
        val third = (if (good) rest else listOfNotNull(perKm) + rest.take(1)).joinToString("  ")
        strip.text = SpannableStringBuilder()
            .append(title, RelativeSizeSpan(2.4f), Spanned.SPAN_EXCLUSIVE_EXCLUSIVE).append("\n")
            .append(second, RelativeSizeSpan(1.4f), Spanned.SPAN_EXCLUSIVE_EXCLUSIVE).append("\n$third")
        bg.setColor(Color.parseColor(when (v.action) { Action.ACCEPT -> "#137A3A"; Action.DECLINE -> "#C5221F"; Action.NONE -> "#9A5B00" }))
        attach()
    }

    fun warn(why: String) = service.mainExecutor.execute {
        strip.text = SpannableStringBuilder()
            .append("CONFIRA", RelativeSizeSpan(2.4f), Spanned.SPAN_EXCLUSIVE_EXCLUSIVE).append("\n")
            .append(why.replaceFirstChar { it.uppercase() }, RelativeSizeSpan(1.4f), Spanned.SPAN_EXCLUSIVE_EXCLUSIVE)
        bg.setColor(Color.parseColor("#9A5B00"))
        attach()
    }

    private fun attach() {
        if (!added) {
            wm.addView(strip, WindowManager.LayoutParams(
                WindowManager.LayoutParams.WRAP_CONTENT, WindowManager.LayoutParams.WRAP_CONTENT,
                WindowManager.LayoutParams.TYPE_ACCESSIBILITY_OVERLAY,
                WindowManager.LayoutParams.FLAG_NOT_FOCUSABLE or WindowManager.LayoutParams.FLAG_NOT_TOUCHABLE,
                PixelFormat.TRANSLUCENT,
            ).apply { gravity = Gravity.TOP or Gravity.CENTER_HORIZONTAL; y = (12 * density).toInt() })
            added = true
        }
    }

    fun hide() = service.mainExecutor.execute { remove() }

    private fun remove() {
        if (added) wm.removeView(strip)
        added = false
        box = null
    }

    fun announce(o: Offer, a: Action, speak: Boolean) {
        service.getSystemService(Vibrator::class.java)
            .vibrate(VibrationEffect.createOneShot(if (a == Action.ACCEPT) 250 else 80, VibrationEffect.DEFAULT_AMPLITUDE))
        if (!speak || !ready) return
        val f = Decider::fmt
        val text = listOfNotNull(
            if (a == Action.ACCEPT) "Corrida boa" else "Confira a corrida", "${f(o.price)} reais",
            o.perKm?.let { "${f(it)} por quilômetro" }, Decider.district(o.destination)?.let { "destino $it" },
        ).joinToString(", ")
        tts?.speak(text, TextToSpeech.QUEUE_FLUSH, null, "oferta")
    }

    fun close() {
        remove()
        tts?.shutdown()
    }
}
