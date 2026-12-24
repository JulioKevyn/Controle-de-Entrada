package br.com.filtrocorridas

import android.app.Activity
import android.content.ComponentName
import android.content.Intent
import android.content.SharedPreferences
import android.net.Uri
import android.os.Bundle
import android.provider.Settings
import android.view.View
import android.view.WindowInsets
import android.widget.LinearLayout
import android.widget.ScrollView
import android.widget.TextView
import com.google.android.material.button.MaterialButton
import com.google.android.material.button.MaterialButtonToggleGroup
import com.google.android.material.chip.ChipGroup
import com.google.android.material.dialog.MaterialAlertDialogBuilder
import com.google.android.material.materialswitch.MaterialSwitch

class MainActivity : Activity(), SharedPreferences.OnSharedPreferenceChangeListener {
    private lateinit var store: Store
    private lateinit var ui: Ui
    private lateinit var setup: View
    private lateinit var mode: MaterialButtonToggleGroup
    private lateinit var today: TextView
    private val chips = LinkedHashMap<String, Pair<ChipGroup, Int>>()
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

            page.put(tonal("Como usar") { startActivity(Intent(this@MainActivity, GuideActivity::class.java)) }, 8)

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

            page.put(section("Só aceitar corrida a partir de") {
                put(text("Use − e +, ou toque no número para digitar.", 14f, R.color.muted), 2)
                put(stepper("Valor", Store.MIN_PRICE, 1.0, 10.0, "R$ "), 8)
                put(stepper("Valor por km", Store.MIN_PER_KM, 0.1, 1.5, "R$ "))
                put(stepper("Valor por hora", Store.MIN_PER_HOUR, 5.0, 30.0, "R$ "))
                put(stepper("Lucro", Store.MIN_PROFIT, 1.0, 5.0, "R$ "))
                put(stepper("Nota", Store.MIN_RATING, 0.05, 4.8))
                put(stepper("Viagens do passageiro", Store.MIN_TRIPS, 50.0, 100.0))
                put(stepper("Busca até no máximo", Store.MAX_PICKUP, 0.5, 3.0, suffix = " km"))
            }, 16)

            page.put(section("Bairros") {
                put(text("Os bairros das corridas aparecem aqui sozinhos. É só marcar. Segure para apagar.", 14f, R.color.muted), 2)
                for ((t, k, c) in listOf(Triple("Não quero ir (embarque ou destino)", Store.BLOCKED, R.color.bad),
                    Triple("Só quero destino nestes", Store.ALLOWED, R.color.ok), Triple("Caminho de casa", Store.HOME, R.color.accent))) {
                    put(text(t, 15f, bold = true), 14)
                    chips[k] = put(ChipGroup(this@MainActivity), 2) to c
                }
            }, 16)

            page.put(section("Combustível") {
                put(text("Preencha para ver o lucro de cada corrida.", 14f, R.color.muted), 2)
                put(stepper("Preço do litro", Store.FUEL_PRICE, 0.1, 6.0, "R$ "), 8)
                put(stepper("Km por litro", Store.KM_PER_LITER, 1.0, 10.0))
            }, 16)

            page.put(section("Histórico") {
                put(text("Toque em uma corrida para bloquear o bairro.", 14f, R.color.muted), 2)
                history = put(column(), 4)
                put(tonal("Limpar histórico") { store.prefs.edit().remove(Store.LOG).apply() }, 12)
            }, 16)
        }
        if (!store.flag(Store.GUIDE_DONE)) startActivity(Intent(this, GuideActivity::class.java))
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
        OfferService.ownScreen(true)
        store.prefs.registerOnSharedPreferenceChangeListener(this)
        refresh()
        refreshAreas()
    }

    override fun onPause() {
        OfferService.ownScreen(false)
        store.prefs.unregisterOnSharedPreferenceChangeListener(this)
        super.onPause()
    }

    override fun onSharedPreferenceChanged(p: SharedPreferences?, key: String?) {
        if (key == Store.SEEN || key in chips) runOnUiThread { refreshAreas() }
        if (key == Store.LOG || key == Store.STATS || key == Store.AUTO || key in switches) runOnUiThread { refresh() }
    }

    private fun refreshAreas() { for ((k, v) in chips) ui.areas(v.first, k, v.second) }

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
            .setItems(areas) { _, i -> store.mark(Store.BLOCKED, areas[i], true) }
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
}
