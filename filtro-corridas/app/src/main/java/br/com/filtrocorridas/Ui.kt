package br.com.filtrocorridas

import android.content.Context
import android.content.res.ColorStateList
import android.graphics.Typeface
import android.text.InputType
import android.view.Gravity
import android.view.View
import android.view.ViewGroup.LayoutParams.MATCH_PARENT
import android.view.ViewGroup.LayoutParams.WRAP_CONTENT
import android.view.WindowManager
import android.widget.EditText
import android.widget.LinearLayout
import android.widget.TextView
import com.google.android.material.button.MaterialButton
import com.google.android.material.button.MaterialButtonToggleGroup
import com.google.android.material.card.MaterialCardView
import com.google.android.material.chip.Chip
import com.google.android.material.chip.ChipGroup
import com.google.android.material.dialog.MaterialAlertDialogBuilder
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

    /** Linha com botões de menos e mais; tocar no valor permite digitar. */
    fun stepper(t: String, key: String, step: Double, start: Double, prefix: String = "", suffix: String = ""): View {
        val row = LinearLayout(ctx).apply { gravity = Gravity.CENTER_VERTICAL; minimumHeight = dp(56) }
        row.addView(text(t, 16f), LinearLayout.LayoutParams(0, WRAP_CONTENT, 1f))
        val value = text("", 17f, R.color.accent, true).apply {
            gravity = Gravity.CENTER
            minHeight = dp(48)
        }
        fun current() = store.text(key).trim().replace(',', '.').toDoubleOrNull()
        fun render() { value.text = current()?.let { prefix + Decider.fmt(it) + suffix } ?: "Não usar" }
        fun save(v: Double?) {
            val r = v?.let { Math.round(it * 100) / 100.0 }?.takeIf { it > 0 }
            store.prefs.edit().putString(key, r?.let(Decider::fmt) ?: "").apply()
            render()
        }
        fun button(symbol: String, about: String, f: () -> Unit) = MaterialButton(ctx, null, com.google.android.material.R.attr.materialButtonOutlinedStyle).apply {
            text = symbol
            textSize = 20f
            contentDescription = "$about $t"
            minWidth = 0
            minimumWidth = 0
            setPadding(0, 0, 0, 0)
            setOnClickListener { f() }
        }
        row.addView(button("−", "Diminuir") { save(current()?.minus(step)) }, LinearLayout.LayoutParams(dp(48), dp(52)))
        row.addView(value, LinearLayout.LayoutParams(dp(98), WRAP_CONTENT))
        row.addView(button("+", "Aumentar") { save(current()?.plus(step) ?: start) }, LinearLayout.LayoutParams(dp(48), dp(52)))
        value.setOnClickListener {
            ask(t, InputType.TYPE_CLASS_PHONE, store.text(key)) { save(it.trim().replace(',', '.').toDoubleOrNull()) }
        }
        render()
        return row
    }

    fun ask(title: String, type: Int, initial: String, done: (String) -> Unit) {
        val input = EditText(ctx).apply { inputType = type; setText(initial); setSelection(initial.length) }
        val box = column(20).apply { put(input) }
        MaterialAlertDialogBuilder(ctx).setTitle(title).setView(box)
            .setPositiveButton("Salvar") { _, _ -> done(input.text.toString()) }
            .setNegativeButton("Cancelar", null).show().window
            ?.setSoftInputMode(WindowManager.LayoutParams.SOFT_INPUT_STATE_VISIBLE)
        input.requestFocus()
    }

    /** Bairros que já apareceram viram botões de marcar. Segurar apaga o bairro. */
    fun areas(group: ChipGroup, key: String, color: Int) {
        group.removeAllViews()
        val marked = store.areas(key)
        val all = marked + store.areas(Store.SEEN).filter { s -> marked.none { normalize(it) == normalize(s) } }
        for (a in all) group.addView(Chip(ctx).apply {
            text = a
            textSize = 15f
            isCheckable = true
            isChecked = a in marked
            checkedIcon = null
            val on = intArrayOf(android.R.attr.state_checked)
            chipBackgroundColor = ColorStateList(arrayOf(on, intArrayOf()), intArrayOf(ctx.getColor(color), ctx.getColor(R.color.card)))
            setTextColor(ColorStateList(arrayOf(on, intArrayOf()), intArrayOf(ctx.getColor(R.color.card), ctx.getColor(R.color.ink))))
            setOnClickListener { store.mark(key, a, isChecked) }
            setOnLongClickListener { store.forget(a); true }
        })
        group.addView(Chip(ctx).apply {
            text = "+ Adicionar"
            textSize = 15f
            setOnClickListener {
                ask("Nome do bairro", InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_CAP_WORDS, "") {
                    if (it.isNotBlank()) { store.mark(key, it.trim(), true); store.remember(listOf(it.trim())) }
                }
            }
        })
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
