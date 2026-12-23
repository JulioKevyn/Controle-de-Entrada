package br.com.filtrocorridas

import android.app.Activity
import android.content.ComponentName
import android.content.Intent
import android.content.SharedPreferences
import android.net.Uri
import android.os.Bundle
import android.provider.Settings
import android.text.Editable
import android.text.InputType
import android.text.TextWatcher
import android.view.View
import android.view.WindowInsets
import android.widget.Button
import android.widget.EditText
import android.widget.LinearLayout
import android.widget.ScrollView
import android.widget.Switch
import android.widget.TextView

@Suppress("DEPRECATION")
class MainActivity : Activity(), SharedPreferences.OnSharedPreferenceChangeListener {
    private lateinit var store: Store
    private lateinit var col: LinearLayout
    private lateinit var status: TextView
    private lateinit var log: TextView
    private lateinit var onSwitch: Switch

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        store = Store(this)
        val pad = dp(16)
        col = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL; setPadding(pad, pad, pad, pad) }
        val scroll = ScrollView(this).apply {
            addView(col)
            setOnApplyWindowInsetsListener { v, i ->
                val b = i.getInsets(WindowInsets.Type.systemBars() or WindowInsets.Type.ime())
                v.setPadding(0, b.top, 0, b.bottom)
                WindowInsets.CONSUMED
            }
        }

        status = label("")
        button("Abrir configurações de acessibilidade") { startActivity(Intent(Settings.ACTION_ACCESSIBILITY_SETTINGS)) }
        button("Informações do app (permitir config. restritas)") {
            startActivity(Intent(Settings.ACTION_APPLICATION_DETAILS_SETTINGS, Uri.parse("package:$packageName")))
        }

        onSwitch = switch("Filtro ligado", Store.ON)
        switch("Recusar sozinho (toca no X)", Store.AUTO_DECLINE)
        switch("Aceitar sozinho (toca em Aceitar)", Store.AUTO_ACCEPT)

        label("Regras (campo vazio = não usar)", true)
        number("Valor mínimo (R$)", Store.MIN_PRICE)
        number("Valor mínimo por km (R$/km)", Store.MIN_PER_KM)
        number("Nota mínima do passageiro", Store.MIN_RATING)
        number("Mínimo de viagens do passageiro", Store.MIN_TRIPS)
        number("Distância máxima até o passageiro (km)", Store.MAX_PICKUP)
        area("Bairros bloqueados, embarque ou destino (um por linha)", Store.BLOCKED)
        area("Só aceitar destino nestes bairros (um por linha)", Store.ALLOWED)

        label("Histórico", true)
        button("Limpar histórico") { store.prefs.edit().remove(Store.LOG).apply() }
        log = label("").apply { setTextIsSelectable(true) }
        setContentView(scroll)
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
        if (key == Store.LOG || key == Store.ON) runOnUiThread { refresh() }
    }

    private fun refresh() {
        val me = ComponentName(this, OfferService::class.java)
        val active = (Settings.Secure.getString(contentResolver, Settings.Secure.ENABLED_ACCESSIBILITY_SERVICES) ?: "")
            .split(':').any { ComponentName.unflattenFromString(it) == me }
        status.text = if (active) "Serviço de acessibilidade: ativo" else "Serviço de acessibilidade: DESATIVADO"
        onSwitch.isChecked = store.flag(Store.ON)
        log.text = store.text(Store.LOG).ifEmpty { "Nenhuma oferta lida ainda." }
    }

    private fun dp(v: Int) = (v * resources.displayMetrics.density).toInt()

    private fun <T : View> add(v: T, top: Int = 8): T {
        col.addView(v, LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, LinearLayout.LayoutParams.WRAP_CONTENT)
            .apply { topMargin = dp(top) })
        return v
    }

    private fun label(t: String, title: Boolean = false) =
        add(TextView(this).apply { text = t; textSize = if (title) 18f else 14f }, if (title) 24 else 8)

    private fun button(t: String, f: () -> Unit) = add(Button(this).apply { text = t; isAllCaps = false; setOnClickListener { f() } })

    private fun switch(t: String, key: String) = add(Switch(this).apply {
        text = t
        textSize = 16f
        minHeight = dp(48)
        isChecked = store.flag(key)
        setOnCheckedChangeListener { _, v -> store.prefs.edit().putBoolean(key, v).apply() }
    })

    private fun field(t: String, key: String, type: Int) {
        val l = label(t)
        val e = EditText(this).apply {
            id = View.generateViewId()
            isSaveEnabled = false
            inputType = type
            setText(store.text(key))
            addTextChangedListener(object : TextWatcher {
                override fun afterTextChanged(s: Editable) = store.prefs.edit().putString(key, s.toString()).apply()
                override fun beforeTextChanged(s: CharSequence?, a: Int, b: Int, c: Int) {}
                override fun onTextChanged(s: CharSequence?, a: Int, b: Int, c: Int) {}
            })
        }
        l.labelFor = e.id
        add(e, 0)
    }

    private fun number(t: String, key: String) = field(t, key, InputType.TYPE_CLASS_PHONE)

    private fun area(t: String, key: String) = field(t, key,
        InputType.TYPE_CLASS_TEXT or InputType.TYPE_TEXT_FLAG_MULTI_LINE or InputType.TYPE_TEXT_FLAG_CAP_WORDS)
}
