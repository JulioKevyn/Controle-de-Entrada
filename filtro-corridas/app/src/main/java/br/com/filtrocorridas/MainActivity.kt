package br.com.filtrocorridas

import android.app.Activity
import android.content.ComponentName
import android.content.Intent
import android.content.SharedPreferences
import android.net.Uri
import android.os.Bundle
import android.provider.Settings
import android.text.InputType
import android.view.View
import android.view.WindowInsets
import android.widget.LinearLayout
import android.widget.ScrollView
import android.widget.TextView
import androidx.core.widget.doAfterTextChanged
import com.google.android.material.button.MaterialButton
import com.google.android.material.button.MaterialButtonToggleGroup
import com.google.android.material.dialog.MaterialAlertDialogBuilder
import com.google.android.material.materialswitch.MaterialSwitch
import com.google.android.material.textfield.TextInputEditText
import com.google.android.material.textfield.TextInputLayout

class MainActivity : Activity(), SharedPreferences.OnSharedPreferenceChangeListener {
    private lateinit var store: Store
    private lateinit var ui: Ui
    private lateinit var setup: View
    private lateinit var mode: MaterialButtonToggleGroup
    private lateinit var today: TextView
    private lateinit var blocked: TextInputLayout
    private lateinit var history: LinearLayout
    private val switches = HashMap<String, MaterialSwitch>()

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        store = Store(this)
        ui = Ui(this, store)
        val page = ui.column(16)
        with(ui) {
            page.put(text(getString(R.string.app_name), 28f, bold = true), 8)
            page.put(text("Toque na bolinha para abrir o painel por cima de qualquer app.", 14f, R.color.muted), 4)

            setup = page.put(section("Ative o serviço") {
                put(text("1. Libere as configurações restritas em ⋮ (Android 13 ou mais novo).\n2. Ative \"Filtro de Corridas\" na acessibilidade.", 14f, R.color.muted), 4)
                put(tonal("Informações do app") {
                    startActivity(Intent(Settings.ACTION_APPLICATION_DETAILS_SETTINGS, Uri.parse("package:$packageName")))
                }, 12)
                put(MaterialButton(this@MainActivity).apply {
                    text = "Abrir acessibilidade"
                    setOnClickListener { startActivity(Intent(Settings.ACTION_ACCESSIBILITY_SETTINGS)) }
                }, 4)
            }, 16)

            page.put(section("Controle") {
                for ((t, k) in listOf("Filtro ligado" to Store.ON, "Voltar para casa" to Store.GO_HOME,
                    "Falar as corridas boas em voz alta" to Store.SPEAK)) switches[k] = put(switch(t, k))
                mode = put(modes(), 8)
                put(text("Só mostrar: verde para aceitar, vermelho para recusar, e você toca.\nAutomático: o app toca em Aceitar ou no X.", 14f, R.color.muted), 4)
            }, 16)

            page.put(section("Hoje") { today = put(text("", 15f), 4) }, 16)

            page.put(section("Combustível") {
                put(text("Usado para calcular o lucro de cada corrida.", 14f, R.color.muted), 2)
                put(pair(number("Preço do litro", Store.FUEL_PRICE, "R$ "), number("Km por litro", Store.KM_PER_LITER)), 12)
            }, 16)

            page.put(section("Regras") {
                put(text("Valores mínimos para aceitar. Campo vazio não é usado.", 14f, R.color.muted), 2)
                put(pair(number("Valor mínimo", Store.MIN_PRICE, "R$ "), number("R$ por km", Store.MIN_PER_KM)), 12)
                put(pair(number("R$ por hora", Store.MIN_PER_HOUR), number("Lucro mínimo", Store.MIN_PROFIT, "R$ ")), 8)
                put(pair(number("Nota mínima", Store.MIN_RATING), number("Viagens mín.", Store.MIN_TRIPS)), 8)
                put(number("Busca máxima", Store.MAX_PICKUP, suffix = "km"), 8)
            }, 16)

            page.put(section("Bairros") {
                put(text("Um por linha.", 14f, R.color.muted), 2)
                blocked = put(area("Bloqueados (embarque ou destino)", Store.BLOCKED), 12)
                put(area("Só aceitar destino nestes", Store.ALLOWED), 8)
                put(area("Para voltar para casa", Store.HOME), 8)
            }, 16)

            page.put(section("Histórico") {
                put(text("Toque em uma corrida para bloquear o bairro.", 14f, R.color.muted), 2)
                history = put(column(), 4)
                put(tonal("Limpar histórico") { store.prefs.edit().remove(Store.LOG).apply() }, 12)
            }, 16)
        }
        setContentView(ScrollView(this).apply {
            isFillViewport = true
            addView(page)
            setOnApplyWindowInsetsListener { v, i ->
                val b = i.getInsets(WindowInsets.Type.systemBars() or WindowInsets.Type.ime())
                v.setPadding(0, b.top, 0, b.bottom)
                WindowInsets.CONSUMED
            }
        })
    }

    override fun onResume() {
        super.onResume()
        store.prefs.registerOnSharedPreferenceChangeListener(this)
        refresh()
    }

    override fun onPause() {
        store.prefs.unregisterOnSharedPreferenceChangeListener(this)
        super.onPause()
    }

    override fun onSharedPreferenceChanged(p: SharedPreferences?, key: String?) {
        if (key == Store.LOG || key == Store.STATS || key == Store.AUTO || key in switches) runOnUiThread { refresh() }
    }

    private fun refresh() {
        val me = ComponentName(this, OfferService::class.java)
        val active = (Settings.Secure.getString(contentResolver, Settings.Secure.ENABLED_ACCESSIBILITY_SERVICES) ?: "")
            .split(':').any { ComponentName.unflattenFromString(it) == me }
        setup.visibility = if (active) View.GONE else View.VISIBLE
        for ((k, s) in switches) s.isChecked = store.flag(k)
        ui.showMode(mode)
        today.text = store.summary()
        history.removeAllViews()
        val entries = store.text(Store.LOG).split("\n\n").filter { it.isNotEmpty() }
        with(ui) {
            if (entries.isEmpty()) history.put(text("Nenhuma oferta lida ainda.", 14f, R.color.muted))
            for (e in entries.take(30)) {
                val item = history.put(column(), 12)
                item.put(text(e.substringBefore('\n'), 14f, entryColor(e), true))
                item.put(text(e.substringAfter('\n', ""), 13f, R.color.muted), 2)
                item.setOnClickListener { askBlock(e) }
            }
        }
    }

    private fun askBlock(entry: String) {
        val areas = entry.split('\n').filter { it.startsWith("De: ") || it.startsWith("Para: ") }
            .flatMap { Decider.areas(it.substringAfter(": ")) }.distinct().toTypedArray()
        if (areas.isEmpty()) return
        MaterialAlertDialogBuilder(this).setTitle("Bloquear qual bairro?")
            .setItems(areas) { _, i ->
                store.block(areas[i])
                blocked.editText?.setText(store.text(Store.BLOCKED))
            }
            .setNegativeButton("Cancelar", null).show()
    }

    private fun section(title: String, build: LinearLayout.() -> Unit): View {
        val col = ui.column(16)
        with(ui) { col.put(text(title, 18f, bold = true)) }
        col.build()
        return ui.card(col)
    }

    private fun tonal(t: String, f: () -> Unit) =
        MaterialButton(this, null, com.google.android.material.R.attr.materialButtonOutlinedStyle).apply {
            text = t
            setOnClickListener { f() }
        }

    private fun pair(a: View, b: View) = LinearLayout(this).apply {
        addView(a, LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f).apply { marginEnd = ui.dp(6) })
        addView(b, LinearLayout.LayoutParams(0, LinearLayout.LayoutParams.WRAP_CONTENT, 1f).apply { marginStart = ui.dp(6) })
    }

    private fun field(t: String, key: String, type: Int, prefix: String? = null, suffix: String? = null): TextInputLayout {
        val box = TextInputLayout(this, null, com.google.android.material.R.attr.textInputOutlinedStyle).apply {
            hint = t
            prefixText = prefix
            suffixText = suffix
        }
        box.addView(TextInputEditText(box.context).apply {
            isSaveEnabled = false
            inputType = type
            setText(store.text(key))
            doAfterTextChanged { store.prefs.edit().putString(key, it.toString()).apply() }
        })
        return box
    }

    private fun number(t: String, key: String, prefix: String? = null, suffix: String? = null) =
        field(t, key, InputType.TYPE_CLASS_PHONE, prefix, suffix)

    private fun area(t: String, key: String) = field(t, key,
        InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_MULTI_LINE or InputType.TYPE_TEXT_FLAG_CAP_WORDS)
}
