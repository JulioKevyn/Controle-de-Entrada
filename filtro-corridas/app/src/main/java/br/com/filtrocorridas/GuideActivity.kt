package br.com.filtrocorridas

import android.app.Activity
import android.content.ComponentName
import android.content.Intent
import android.content.res.ColorStateList
import android.net.Uri
import android.os.Bundle
import android.provider.Settings
import android.view.Gravity
import android.view.View
import android.view.WindowInsets
import android.widget.LinearLayout
import android.widget.ScrollView
import android.widget.TextView
import com.google.android.material.button.MaterialButton
import com.google.android.material.chip.Chip
import com.google.android.material.slider.Slider

/** Manual em passos curtos. O passo das regras é um simulador: mexer muda a cor na hora. */
class GuideActivity : Activity() {
    private lateinit var store: Store
    private lateinit var ui: Ui
    private lateinit var body: LinearLayout
    private lateinit var step: TextView
    private lateinit var back: MaterialButton
    private lateinit var next: MaterialButton
    private var page = 0

    private val pages: List<Pair<String, LinearLayout.() -> Unit>> = listOf(
        "O que as cores dizem" to { colors() },
        "Teste você mesmo" to { simulator() },
        "Bairros: só marcar" to { areas() },
        "A bolinha" to { bubble() },
        "Ative o serviço" to { activate() },
    )

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        store = Store(this)
        ui = Ui(this, store)
        page = savedInstanceState?.getInt("page") ?: 0
        step = ui.text("", 14f, R.color.muted)
        body = ui.column()
        back = MaterialButton(this, null, com.google.android.material.R.attr.materialButtonOutlinedStyle).apply {
            setOnClickListener { if (page == 0) finishGuide() else show(page - 1) }
        }
        next = MaterialButton(this).apply { setOnClickListener { if (page == pages.lastIndex) finishGuide() else show(page + 1) } }
        val scroll = ScrollView(this).apply { addView(body) }
        val bar = LinearLayout(this).apply {
            addView(back, LinearLayout.LayoutParams(0, ui.dp(56), 1f).apply { marginEnd = ui.dp(6) })
            addView(next, LinearLayout.LayoutParams(0, ui.dp(56), 1f).apply { marginStart = ui.dp(6) })
        }
        val root = ui.column(20)
        with(ui) { root.put(step) }
        root.addView(scroll, LinearLayout.LayoutParams(LinearLayout.LayoutParams.MATCH_PARENT, 0, 1f))
        with(ui) { root.put(bar, 12) }
        root.setOnApplyWindowInsetsListener { v, i ->
            val b = i.getInsets(WindowInsets.Type.systemBars())
            v.setPadding(ui.dp(20), b.top + ui.dp(20), ui.dp(20), b.bottom + ui.dp(12))
            WindowInsets.CONSUMED
        }
        setContentView(root)
        show(page)
    }

    override fun onSaveInstanceState(out: Bundle) {
        super.onSaveInstanceState(out)
        out.putInt("page", page)
    }

    override fun onResume() {
        super.onResume()
        OfferService.ownScreen(true)
        if (page == pages.lastIndex) show(page)
    }

    override fun onPause() {
        OfferService.ownScreen(false)
        super.onPause()
    }

    private fun finishGuide() {
        store.prefs.edit().putBoolean(Store.GUIDE_DONE, true).apply()
        finish()
    }

    private fun show(p: Int) {
        page = p
        step.text = "Passo ${p + 1} de ${pages.size}"
        back.text = if (p == 0) "Pular" else "Voltar"
        next.text = if (p == pages.lastIndex) "Concluir" else "Avançar"
        body.removeAllViews()
        with(ui) { body.put(text(pages[p].first, 26f, bold = true), 4) }
        pages[p].second(body)
    }

    private fun LinearLayout.say(t: String, top: Int = 8) = with(ui) { put(text(t, 17f), top) }

    private fun banner(t: String, color: Int) = ui.text(t, 24f, R.color.card, true).apply {
        gravity = Gravity.CENTER
        setPadding(ui.dp(16), ui.dp(16), ui.dp(16), ui.dp(16))
        background = android.graphics.drawable.GradientDrawable().apply { cornerRadius = ui.dp(20).toFloat(); setColor(getColor(color)) }
    }

    private fun LinearLayout.colors() = with(ui) {
        say("Quando chega uma corrida, aparece uma faixa no topo da tela.")
        put(banner("ACEITE", R.color.ok), 16)
        say("Passou em tudo que você escolheu.")
        put(banner("RECUSE", R.color.bad), 16)
        say("Não passou. O motivo aparece embaixo.")
        put(banner("CONFIRA", R.color.warn), 16)
        say("O app não conseguiu ler algum dado. Decida você.")
    }

    private fun LinearLayout.simulator() = with(ui) {
        say("Corrida de exemplo: R$ 12,06, nota 4,91, 492 viagens, destino Bairro Exemplo.")
        val result = put(banner("", R.color.ok), 16)
        val offer = Offer(12.06, 3.35, 0.9, 2.7, 4.91, 492, "Rua A, Centro, Cidade", "Rua B, Bairro Exemplo, Cidade", 6, 11)
        var price = 10f
        var trips = 100f
        var blocked = false
        fun render() {
            val v = Decider.decide(offer, Rules(minPrice = price.toDouble(), minTrips = trips.toInt(),
                blocked = if (blocked) listOf("Bairro Exemplo") else emptyList()))
            val good = v.action == Action.ACCEPT
            result.text = if (good) "ACEITE" else "RECUSE\n" + v.reason.split(", ").joinToString("\n")
            result.textSize = if (good) 24f else 18f
            (result.background as android.graphics.drawable.GradientDrawable).setColor(getColor(if (good) R.color.ok else R.color.bad))
        }
        fun slider(label: (Int) -> String, max: Float, step: Float, start: Float, f: (Float) -> Unit) {
            val l = say(label(start.toInt()), 20)
            put(Slider(this@GuideActivity).apply {
                trackInactiveTintList = ColorStateList.valueOf(getColor(R.color.line))
                valueFrom = 0f
                valueTo = max
                stepSize = step
                value = start
                addOnChangeListener { _, v, _ -> l.text = label(v.toInt()); f(v); render() }
            })
        }
        slider({ "Valor a partir de R$ $it" }, 30f, 1f, price) { price = it }
        slider({ "Passageiro com $it viagens ou mais" }, 1000f, 50f, trips) { trips = it }
        put(Chip(this@GuideActivity).apply {
            text = "Não quero ir para Bairro Exemplo"
            textSize = 16f
            isCheckable = true
            setOnCheckedChangeListener { _, v -> blocked = v; render() }
        }, 12)
        put(text("Aqui é só treino, nada é salvo.", 14f, R.color.muted), 12)
        render()
    }

    private fun LinearLayout.areas() {
        say("Os bairros das corridas que aparecem ficam guardados no app.")
        say("Você só marca os que não quer. Não precisa digitar.", 12)
        say("Também dá para tocar numa corrida do histórico e bloquear o bairro dela.", 12)
        say("O app só recusa os bairros que você marcar. Ele não sabe sozinho quais são perigosos.", 12)
    }

    private fun LinearLayout.bubble() {
        say("A bolinha azul fica por cima de qualquer app, junto com a do Uber.")
        say("Toque: abre o painel rápido.", 16)
        say("Arraste: muda de lugar.", 8)
        say("No painel você escolhe o modo:", 16)
        say("Só mostrar: aparece verde ou vermelho e você toca.", 8)
        say("Automático: o app toca em Aceitar ou no X por você.", 8)
        say("Comece no Só mostrar até confiar nas cores.", 16)
    }

    private fun LinearLayout.activate() = with(ui) {
        val me = ComponentName(this@GuideActivity, OfferService::class.java)
        val active = (Settings.Secure.getString(contentResolver, Settings.Secure.ENABLED_ACCESSIBILITY_SERVICES) ?: "")
            .split(':').any { ComponentName.unflattenFromString(it) == me }
        if (active) {
            put(banner("Tudo pronto", R.color.ok), 16)
            say("Ligue o filtro no app ou na bolinha e abra o Uber.", 16)
            return@with
        }
        say("O app precisa dessa permissão para ler a corrida e tocar nos botões.")
        say("1. No Android 13 ou mais novo, abra as informações do app, toque em ⋮ e em \"Permitir configurações restritas\".", 16)
        put(button("Informações do app", Intent(Settings.ACTION_APPLICATION_DETAILS_SETTINGS, Uri.parse("package:$packageName"))), 8)
        say("2. Na acessibilidade, ative \"Filtro de Corridas\".", 16)
        put(button("Abrir acessibilidade", Intent(Settings.ACTION_ACCESSIBILITY_SETTINGS)), 8)
        say("3. Deixe o \"Atalho\" desligado nessa mesma tela. Ele cria um segundo ícone que desliga o app quando tocado.", 16)
        say("Volte aqui: esta tela avisa quando estiver pronto.", 16)
    }

    private fun button(t: String, i: Intent): View = MaterialButton(this).apply { text = t; setOnClickListener { startActivity(i) } }
}
