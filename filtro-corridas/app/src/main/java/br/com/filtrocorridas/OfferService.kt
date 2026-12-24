package br.com.filtrocorridas

import android.accessibilityservice.AccessibilityService
import android.accessibilityservice.GestureDescription
import android.content.SharedPreferences
import android.graphics.Bitmap
import android.graphics.Path
import android.graphics.Rect
import android.os.Build
import android.os.Handler
import android.os.HandlerThread
import android.os.Looper
import android.os.PowerManager
import android.os.SystemClock
import android.util.Log
import android.view.Display
import android.view.accessibility.AccessibilityEvent
import android.view.accessibility.AccessibilityNodeInfo
import android.view.accessibility.AccessibilityWindowInfo
import com.google.android.gms.tasks.Tasks
import com.google.mlkit.vision.common.InputImage
import com.google.mlkit.vision.text.TextRecognition
import com.google.mlkit.vision.text.TextRecognizer
import com.google.mlkit.vision.text.latin.TextRecognizerOptions
import java.util.concurrent.CountDownLatch
import java.util.concurrent.TimeUnit

/**
 * Lê o cartão pela árvore de acessibilidade (rápido). Se o Uber não expuser os textos,
 * lê por captura de tela + OCR. Antes de cada toque a oferta é conferida de novo.
 */
class OfferService : AccessibilityService(), SharedPreferences.OnSharedPreferenceChangeListener {
    private lateinit var store: Store
    private lateinit var bubble: Bubble
    private lateinit var panel: Panel
    private lateinit var alerts: Alerts
    private lateinit var thread: HandlerThread
    private lateinit var engine: Handler
    private lateinit var ocr: TextRecognizer
    private val main = Handler(Looper.getMainLooper())

    @Volatile private var rules = Rules()
    @Volatile private var on = false
    @Volatile private var autoMode = false

    // Estado usado somente na thread "engine".
    private var scanStart = 0L
    private var uberVisible = false
    private var lastShot = 0L
    @Volatile private var tooSoon = false
    @Volatile private var lastUberEvent = 0L
    private var lastSample: IntArray? = null
    private var lastSeen: Offer? = null
    private var misses = 0
    private var failures = 0
    private var shownUnread = false
    private var acted: Offer? = null
    private var actedAt = 0L
    private var attempts = 0

    private val scan = Runnable {
        // Throwable: uma falha ao carregar o OCR nativo também precisa aparecer no painel.
        try { process() } catch (e: Throwable) {
            Log.e(TAG, "falha ao ler a tela", e)
            status = "Erro ao ler: ${e.javaClass.simpleName} ${e.message ?: ""}".take(160)
        }
        engine.removeCallbacks(poll)
        engine.postDelayed(poll, if (uberVisible) POLL_MS else IDLE_MS)
    }
    private val poll = Runnable { requestScan() }

    override fun onServiceConnected() {
        store = Store(this)
        thread = HandlerThread("engine", Thread.MAX_PRIORITY).apply { start() }
        engine = Handler(thread.looper)
        ocr = TextRecognition.getClient(TextRecognizerOptions.DEFAULT_OPTIONS)
        alerts = Alerts(this)
        panel = Panel(this, store) { engine.post { lastSample = null }; requestScan() }
        bubble = Bubble(this, store) { panel.toggle() }
        store.prefs.registerOnSharedPreferenceChangeListener(this)
        reload()
        bubble.show(on)
        running = this
        bubble.visible(!ownScreen)
        // Carrega o modelo de OCR já na ativação, para a primeira oferta não pagar esse custo.
        engine.post {
            runCatching {
                val blank = Bitmap.createBitmap(64, 64, Bitmap.Config.ARGB_8888)
                Tasks.await(ocr.process(InputImage.fromBitmap(blank, 0)), 5, TimeUnit.SECONDS)
            }
        }
        requestScan()
    }

    override fun onSharedPreferenceChanged(p: SharedPreferences?, key: String?) {
        if (key in Store.PASSIVE) return
        reload()
        bubble.show(on)
        engine.post { lastSeen = null; lastSample = null }
        requestScan()
    }

    private fun reload() {
        rules = store.rules()
        on = store.flag(Store.ON)
        autoMode = store.flag(Store.AUTO)
    }

    override fun onAccessibilityEvent(event: AccessibilityEvent) {
        if (!on) return
        if (isUber(event.packageName)) lastUberEvent = SystemClock.uptimeMillis()
        if (isUber(event.packageName) || event.eventType == AccessibilityEvent.TYPE_WINDOWS_CHANGED) requestScan()
    }

    private fun requestScan() {
        if (!on || engine.hasCallbacks(scan)) return
        engine.post(scan)
    }

    override fun onInterrupt() {}

    override fun onDestroy() {
        running = null
        if (::store.isInitialized) {
            store.prefs.unregisterOnSharedPreferenceChangeListener(this)
            alerts.close()
            panel.close()
            bubble.hide()
            thread.quitSafely()
            ocr.close()
        }
        super.onDestroy()
    }

    // ---------------------------------------------------------------- fluxo

    private fun process() {
        scanStart = SystemClock.uptimeMillis()
        if (!on || panel.isOpen || !getSystemService(PowerManager::class.java).isInteractive) return
        val open = windows.map { it.type to windowRoot(it) }
        val roots = open.mapNotNull { it.second }.filter { isUber(it.packageName) }
        // Alguns aparelhos não entregam o conteúdo da janela; vale então o aviso recente do próprio Uber.
        val hidden = open.any { it.first == AccessibilityWindowInfo.TYPE_APPLICATION && it.second == null }
        uberVisible = roots.isNotEmpty() || hidden && SystemClock.uptimeMillis() - lastUberEvent < 60_000
        if (!uberVisible) {
            val seen = open.firstOrNull { it.first == AccessibilityWindowInfo.TYPE_APPLICATION }?.second?.packageName
            status = "Uber não está na tela" + (seen?.let { " (vejo $it)" } ?: "")
            return gone()
        }
        for (root in roots) {
            // Se a leitura direta falhar, a captura de tela ainda resolve.
            val tree = try { Tree(root) } catch (e: Exception) { Log.w(TAG, "leitura direta falhou", e); continue }
            val card = Parser.parse(tree.lines, resources.displayMetrics.widthPixels) ?: continue
            val x = tree.closeButton(card)
            val ok = tree.acceptButton(card)
            if (x == null || ok == null) continue
            handle(card.offer, "leitura direta") { action -> tapNode(tree, card, if (action == Action.ACCEPT) ok else x) }
            return
        }
        processScreenshot()
    }

    /** [tap] confere a oferta de novo e só então toca; devolve false se algo mudou. */
    private fun handle(offer: Offer, source: String, tap: (Action) -> Boolean) {
        misses = 0
        failures = 0
        status = "Lendo as corridas"
        val readMs = SystemClock.uptimeMillis() - scanStart
        val v = Decider.decide(offer, rules)
        val auto = autoMode && v.action != Action.NONE
        if (offer != lastSeen) {
            lastSeen = offer
            bubble.verdict(v.action)
            alerts.show(offer, v, rules.costPerKm)
            if (v.action != Action.DECLINE) alerts.announce(offer, v.action, store.flag(Store.SPEAK))
            store.count { it.copy(seen = it.seen + 1) }
            store.remember(listOfNotNull(Decider.district(offer.destination), Decider.district(offer.origin)))
            if (!auto) store.log(describe(if (v.action == Action.NONE) "SEM AÇÃO" else "SÓ AVISO: " + label(v.action), offer, v.reason, source))
        }
        if (!auto) return
        val now = SystemClock.uptimeMillis()
        if (offer != acted) attempts = 0
        else if (attempts >= MAX_ATTEMPTS || now - actedAt < RETRY_MS) return
        if (!on || !autoMode || panel.isOpen || !tap(v.action)) return
        acted = offer
        actedAt = SystemClock.uptimeMillis()
        attempts++
        if (attempts == 1) store.count {
            if (v.action == Action.DECLINE) it.copy(declined = it.declined + 1)
            else it.copy(accepted = it.accepted + 1, value = it.value + offer.price, km = it.km + offer.km)
        }
        val timing = "$source, leu em $readMs ms, tocou em ${actedAt - scanStart} ms"
        store.log(describe(label(v.action) + if (attempts > 1) " (tentativa $attempts)" else "", offer, v.reason, timing))
    }

    /** Sem cartão na tela. Duas leituras seguidas, para um quadro ruim não zerar o estado. */
    private fun gone() {
        failures = 0
        if (lastSeen == null && !shownUnread || ++misses < 2) return
        shownUnread = false
        lastSeen = null
        acted = null
        attempts = 0
        bubble.verdict(null)
        alerts.hide()
    }

    /** Há uma oferta na tela que não deu para ler. Avisa e guarda o texto, em vez de falhar calado. */
    private fun unread(why: String, lines: List<Line>) {
        lastSample = null
        // A primeira falha costuma ser o cartão ainda subindo.
        if (++failures != 2) return
        status = "Corrida na tela, mas $why"
        lastSeen = null
        shownUnread = true
        bubble.verdict(Action.NONE)
        alerts.warn(why)
        store.log("NÃO LI A CORRIDA - $why\n" + lines.sortedBy { it.box.t }.joinToString(" / ") { it.text })
    }

    private fun label(a: Action) = if (a == Action.ACCEPT) "ACEITAR" else "RECUSAR"

    private fun describe(what: String, o: Offer, reason: String, source: String): String {
        val f = Decider::fmt
        return "$what - $reason\nR$ ${f(o.price)} | R$ ${o.perKm?.let(f) ?: "?"}/km | R$ ${o.perHour?.let(f) ?: "?"}/h" +
            (rules.costPerKm?.let { " | lucro R$ ${f(o.profit(it))}" } ?: "") + " | busca ${f(o.pickupKm)} km | viagem ${f(o.tripKm)} km | " +
            "nota ${o.rating?.let(f) ?: "?"} (${o.trips ?: "?"})\nDe: ${o.origin}\nPara: ${o.destination}\n[$source]"
    }

    // ---------------------------------------------------------------- leitura direta

    private fun isUber(p: CharSequence?) = p == UBER

    private fun windowRoot(w: AccessibilityWindowInfo): AccessibilityNodeInfo? =
        if (Build.VERSION.SDK_INT >= 33) w.getRoot(AccessibilityNodeInfo.FLAG_PREFETCH_DESCENDANTS_HYBRID) else w.root

    private fun AccessibilityNodeInfo.box() = Rect().also { getBoundsInScreen(it) }.let { Box(it.left, it.top, it.right, it.bottom) }

    private inner class Tree(root: AccessibilityNodeInfo) {
        val nodes = ArrayList<AccessibilityNodeInfo>()
        val lines = ArrayList<Line>()

        init { walk(root, 0) }

        private fun walk(n: AccessibilityNodeInfo, depth: Int) {
            if (depth > 60 || nodes.size > 1500 || !n.isVisibleToUser) return
            val id = nodes.size
            nodes += n
            text(n)?.let { t ->
                val parts = t.split('\n')
                val b = n.box()
                val h = b.h / parts.size
                parts.forEachIndexed { i, p -> lines += Line(p, Box(b.l, b.t + i * h, b.r, b.t + (i + 1) * h), id) }
            }
            for (i in 0 until n.childCount) n.getChild(i)?.let { walk(it, depth + 1) }
        }

        fun text(n: AccessibilityNodeInfo): String? =
            (n.text ?: n.contentDescription.takeIf { n.childCount == 0 })?.toString()?.takeIf { it.isNotBlank() }

        /** O X: botão quadrado, sem texto, à direita e na altura do topo do cartão. Ambíguo = null. */
        fun closeButton(c: Card): AccessibilityNodeInfo? {
            val w = resources.displayMetrics.widthPixels
            val near = nodes.filter {
                val b = it.box()
                it.isClickable && b.w in w / 30..w / 5 && b.h in w / 30..w / 5 && b.cx > w * 7 / 10 &&
                    b.cy > c.priceBox.t - w / 4 && b.cy < c.priceBox.b + w / 20
            }
            val named = near.filter { CLOSE.containsMatchIn(it.contentDescription ?: "") }
            return named.singleOrNull() ?: near.singleOrNull()
        }

        fun acceptButton(c: Card): AccessibilityNodeInfo? {
            val hit = lines.filter { it.box.t >= c.lastBox.b && Parser.ACCEPT.containsMatchIn(it.text) }.map { it.id }.distinct().singleOrNull()
            var n: AccessibilityNodeInfo? = nodes.getOrNull(hit ?: return null)
            var up = 0
            while (n != null && !n.isClickable && up++ < 4) n = n.parent
            // Um pai clicável que cubra o preço é o cartão inteiro, não o botão.
            return n?.takeIf { it.isClickable && it.box().t > c.tripBox.b }
        }
    }

    private fun tapNode(tree: Tree, card: Card, target: AccessibilityNodeInfo): Boolean {
        val before = target.box()
        if (!target.refresh() || !target.isVisibleToUser || target.box() != before) return false
        // O preço (primeiro da lista) é conferido por último, colado no toque.
        for (id in card.used.map { it.id }.distinct().reversed()) {
            val n = tree.nodes[id]
            val text = tree.text(n)
            val box = n.box()
            if (!n.refresh() || !n.isVisibleToUser || tree.text(n) != text || n.box() != box) return false
        }
        // O clique vai para o próprio botão conferido, não para uma coordenada.
        if (attempts == 0 && target.performAction(AccessibilityNodeInfo.ACTION_CLICK)) return true
        return tapAt(before.cx, before.cy)
    }

    // ---------------------------------------------------------------- captura + OCR

    private class Shot(val bitmap: Bitmap, val frame: Frame, val scale: Float)

    private fun processScreenshot() {
        val shot = capture() ?: return
        // Toda oferta tem o botão azul: sem ele, nem gasta OCR (é o que mais pesa na bateria).
        if (Vision.findBlue(shot.frame, Box(0, 0, 0, shot.frame.h / 3), shot.frame.w / 16) == null) {
            lastSample = null
            status = "Lendo o Uber, esperando corrida"
            return gone()
        }
        // Tela parada: não gasta OCR de novo.
        val sample = IntArray(4096) { shot.frame.px[(it.toLong() * shot.frame.px.size / 4096).toInt()] }
        if (lastSample?.contentEquals(sample) == true && acted == null) return

        val result = Tasks.await(ocr.process(InputImage.fromBitmap(shot.bitmap, 0)), OCR_TIMEOUT_S, TimeUnit.SECONDS)
        lastSample = sample
        val lines = result.textBlocks.flatMap { it.lines }.mapNotNull { l ->
            val b = l.boundingBox ?: return@mapNotNull null
            val own = alerts.bounds()
            // A faixa de informações do próprio app não pode ser lida como parte da oferta.
            if (own != null && b.exactCenterX() * shot.scale in own.l.toFloat()..own.r.toFloat() &&
                b.exactCenterY() * shot.scale in own.t.toFloat()..own.b.toFloat()) return@mapNotNull null
            Line(l.text, Box(b.left, b.top, b.right, b.bottom))
        }
        val f = shot.frame
        val card = Parser.parse(lines, f.w)
        if (card == null) {
            // Há um botão Aceitar mas o cartão não fecha: a bolinha pode estar cobrindo um texto.
            if (lines.any { Parser.ACCEPT.containsMatchIn(it.text) }) {
                uncover(f.w / 20, f.h / 3, f.w, f.h, shot.scale)
                unread(Parser.explain(lines), lines)
                return
            }
            return gone()
        }
        // Texto coberto pela bolinha seria lido pela metade; ela sai da frente e a tela é lida de novo.
        if (uncover(card.priceBox.l, card.priceBox.t - f.w * 3 / 10, f.w - card.priceBox.l, card.lastBox.b + f.w / 4, shot.scale)) {
            lastSample = null
            return
        }
        val x = Vision.findX(f, card.priceBox)
        val blue = Vision.findBlue(f, card.lastBox, card.priceBox.l)
        // Sem os dois botões não é um cartão inteiro (pode estar no meio da animação).
        if (x == null || blue == null) {
            lastSample = null
            unread(if (x == null) "não achei o X" else "não achei o botão Aceitar", lines)
            return
        }
        handle(card.offer, "captura de tela") { action ->
            val target = if (action == Action.ACCEPT) blue else x
            val again = capture() ?: return@handle false
            val same = card.used.all { Vision.same(f, again.frame, it.box) } && Vision.same(f, again.frame, x) &&
                Vision.isBlue(again.frame, blue)
            lastSample = null
            same && tapAt((target.cx * shot.scale).toInt(), (target.cy * shot.scale).toInt())
        }
    }

    private fun capture(): Shot? {
        repeat(3) {
            tooSoon = false
            captureOnce()?.let { return it }
            if (!tooSoon) return null
            SystemClock.sleep(100)
        }
        return null
    }

    private fun captureOnce(): Shot? {
        val wait = lastShot + SHOT_MS - SystemClock.uptimeMillis()
        if (wait > 0) SystemClock.sleep(wait)
        lastShot = SystemClock.uptimeMillis()
        val done = CountDownLatch(1)
        var hw: Bitmap? = null
        takeScreenshot(Display.DEFAULT_DISPLAY, { it.run() }, object : TakeScreenshotCallback {
            override fun onSuccess(s: ScreenshotResult) {
                try {
                    hw = Bitmap.wrapHardwareBuffer(s.hardwareBuffer, s.colorSpace)?.copy(Bitmap.Config.ARGB_8888, false)
                    s.hardwareBuffer.close()
                } finally { done.countDown() }
            }

            override fun onFailure(code: Int) {
                Log.w(TAG, "captura falhou: $code")
                status = "O Android não deixou ler a tela (código $code)"
                tooSoon = code == ERROR_TAKE_SCREENSHOT_INTERVAL_TIME_SHORT
                done.countDown()
            }
        })
        if (!done.await(3000, TimeUnit.MILLISECONDS)) return null
        val full = hw ?: return null
        val scale = maxOf(1f, full.width / 1080f)
        val b = if (scale > 1f) Bitmap.createScaledBitmap(full, 1080, (full.height / scale).toInt(), true) else full
        b.setHasAlpha(false) // evita a conversão de alfa em getPixels
        val px = IntArray(b.width * b.height)
        b.getPixels(px, 0, b.width, 0, 0, b.width, b.height)
        return Shot(b, Frame(px, b.width, b.height), scale)
    }

    private fun uncover(l: Int, t: Int, r: Int, b: Int, scale: Float): Boolean {
        val k = bubble.bounds() ?: return false
        if (k.r <= l * scale || k.l >= r * scale || k.b <= t * scale || k.t >= b * scale) return false
        bubble.resetPosition()
        return true
    }

    private fun tapAt(x: Int, y: Int): Boolean {
        val b = bubble.bounds()
        if (b != null && x in b.l..b.r && y in b.t..b.b) {
            bubble.resetPosition()
            return false
        }
        val path = Path().apply { moveTo(x.toFloat(), y.toFloat()) }
        val gesture = GestureDescription.Builder().addStroke(GestureDescription.StrokeDescription(path, 0, 40)).build()
        return dispatchGesture(gesture, null, main)
    }

    companion object {
        private var running: OfferService? = null
        private var ownScreen = false

        /** O que o app está vendo agora, mostrado no painel. */
        @Volatile var status = "Iniciando"
            private set

        /** Chamado na thread principal pelas telas do app. */
        fun ownScreen(open: Boolean) {
            ownScreen = open
            running?.bubble?.visible(!open)
        }

        private const val TAG = "FiltroCorridas"
        const val UBER = "com.ubercab.driver"
        /** Intervalo mínimo que o Android exige entre capturas: 1 s no Android 11, 333 ms depois. */
        private val SHOT_MS = if (Build.VERSION.SDK_INT <= 30) 1005L else 340L
        private const val OCR_TIMEOUT_S = 90L
        /** Sem o Uber na tela os eventos do sistema acordam o app; a consulta periódica é só reserva. */
        private const val IDLE_MS = 2000L
        private const val POLL_MS = 350L
        private const val RETRY_MS = 900L
        private const val MAX_ATTEMPTS = 2
        private val CLOSE = Regex("fechar|recusar|dispensar|rejeitar|close|dismiss|decline|reject", RegexOption.IGNORE_CASE)
    }
}
