package br.com.filtrocorridas

import android.content.Context
import android.graphics.Typeface
import android.view.View
import android.view.ViewGroup.LayoutParams.MATCH_PARENT
import android.view.ViewGroup.LayoutParams.WRAP_CONTENT
import android.widget.LinearLayout
import android.widget.TextView
import com.google.android.material.button.MaterialButton
import com.google.android.material.button.MaterialButtonToggleGroup
import com.google.android.material.card.MaterialCardView
import com.google.android.material.materialswitch.MaterialSwitch

/** Peças visuais usadas tanto na tela do app quanto no painel flutuante. */
class Ui(private val ctx: Context, private val store: Store) {
    fun dp(v: Int) = (v * ctx.resources.displayMetrics.density).toInt()

    fun column(pad: Int = 0) = LinearLayout(ctx).apply {
        orientation = LinearLayout.VERTICAL
        setPadding(dp(pad), dp(pad), dp(pad), dp(pad))
    }

    fun <T : View> LinearLayout.put(v: T, top: Int = 0): T {
        addView(v, LinearLayout.LayoutParams(MATCH_PARENT, WRAP_CONTENT).apply { topMargin = dp(top) })
        return v
    }

    fun text(t: CharSequence, size: Float, color: Int = R.color.ink, bold: Boolean = false) = TextView(ctx).apply {
        text = t
        textSize = size
        setTextColor(ctx.getColor(color))
        if (bold) typeface = Typeface.create("sans-serif-medium", Typeface.NORMAL)
    }

    fun card(content: View) = MaterialCardView(ctx).apply {
        radius = dp(20).toFloat()
        cardElevation = 0f
        strokeWidth = dp(1)
        strokeColor = ctx.getColor(R.color.line)
        setCardBackgroundColor(ctx.getColor(R.color.card))
        addView(content)
    }

    fun switch(t: String, key: String) = MaterialSwitch(ctx).apply {
        text = t
        textSize = 16f
        setTextColor(ctx.getColor(R.color.ink))
        minHeight = dp(52)
        isSaveEnabled = false
        isChecked = store.flag(key)
        setOnCheckedChangeListener { _, v -> if (store.flag(key) != v) store.prefs.edit().putBoolean(key, v).apply() }
    }

    /** Escolha entre só mostrar a cor e tocar sozinho. */
    fun modes() = MaterialButtonToggleGroup(ctx).apply {
        isSingleSelection = true
        isSelectionRequired = true
        for ((t, i) in listOf("Só mostrar" to R.id.mode_show, "Automático" to R.id.mode_auto))
            addView(MaterialButton(ctx, null, com.google.android.material.R.attr.materialButtonOutlinedStyle).apply {
                id = i
                text = t
            }, LinearLayout.LayoutParams(0, WRAP_CONTENT, 1f))
        showMode(this)
        addOnButtonCheckedListener { _, id, checked ->
            if (checked && store.flag(Store.AUTO) != (id == R.id.mode_auto))
                store.prefs.edit().putBoolean(Store.AUTO, id == R.id.mode_auto).apply()
        }
    }

    fun showMode(g: MaterialButtonToggleGroup) = g.check(if (store.flag(Store.AUTO)) R.id.mode_auto else R.id.mode_show)

    fun entryColor(entry: String) = when {
        "ACEITAR" in entry.substringBefore('\n') -> R.color.ok
        "RECUSAR" in entry.substringBefore('\n') -> R.color.bad
        else -> R.color.warn
    }
}
