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
    private lateinit var thread: HandlerThread
    private lateinit var engine: Handler
    private lateinit var ocr: TextRecognizer
    private val main = Handler(Looper.getMainLooper())

    @Volatile private var rules = Rules()
    @Volatile private var on = false
    @Volatile private var autoAccept = false
    @Volatile private var autoDecline = false

    // Estado usado somente na thread "engine".
    private var treeWorks = false
    private var scanStart = 0L
    private var lastShot = 0L
    @Volatile private var tooSoon = false
    private var lastSample: IntArray? = null
    private var lastSeen: Offer? = null
    private var misses = 0
    private var acted: Offer? = null
    private var actedAt = 0L
    private var attempts = 0

    private val scan = Runnable {
        try { process() } catch (e: Exception) { Log.e(TAG, "falha ao ler a tela", e) }
        engine.removeCallbacks(poll)
        engine.postDelayed(poll, POLL_MS)
    }
    private val poll = Runnable { requestScan() }

    override fun onServiceConnected() {
        store = Store(this)
        thread = HandlerThread("engine", Thread.MAX_PRIORITY).apply { start() }
        engine = Handler(thread.looper)
        ocr = TextRecognition.getClient(TextRecognizerOptions.DEFAULT_OPTIONS)
        bubble = Bubble(this) { store.prefs.edit().putBoolean(Store.ON, !on).apply() }
        store.prefs.registerOnSharedPreferenceChangeListener(this)
        reload()
        bubble.show(on)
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
        if (key == Store.LOG) return
        reload()
        bubble.show(on)
        engine.post { lastSeen = null; lastSample = null }
        requestScan()
    }

    private fun reload() {
        rules = store.rules()
        on = store.flag(Store.ON)
        autoAccept = store.flag(Store.AUTO_ACCEPT)
        autoDecline = store.flag(Store.AUTO_DECLINE)
    }

    override fun onAccessibilityEvent(event: AccessibilityEvent) {
        if (!on) return
        if (event.packageName == UBER || event.eventType == AccessibilityEvent.TYPE_WINDOWS_CHANGED) requestScan()
    }

    private fun requestScan() {
        if (!on || engine.hasCallbacks(scan)) return
        engine.post(scan)
    }

    override fun onInterrupt() {}

    override fun onDestroy() {
        if (::store.isInitialized) {
            store.prefs.unregisterOnSharedPreferenceChangeListener(this)
            bubble.hide()
            thread.quitSafely()
            ocr.close()
        }
        super.onDestroy()
    }

    // ---------------------------------------------------------------- fluxo

    private fun process() {
        scanStart = SystemClock.uptimeMillis()
        if (!on || !getSystemService(PowerManager::class.java).isInteractive) return
        val roots = uberRoots()
        if (roots.isEmpty()) return gone()
        var partial = false
        for (root in roots) {
            val tree = Tree(root)
            val card = Parser.parse(tree.lines, resources.displayMetrics.widthPixels) ?: continue
            val x = tree.closeButton(card)
            val ok = tree.acceptButton(card)
            if (x == null || ok == null) {
                partial = true
                continue
            }
            treeWorks = true
            handle(card.offer, "leitura direta") { action -> tapNode(tree, card, if (action == Action.ACCEPT) ok else x) }
            return
        }
        if (treeWorks && !partial) gone() else processScreenshot()
    }

    /** [tap] confere a oferta de novo e só então toca; devolve false se algo mudou. */
    private fun handle(offer: Offer, source: String, tap: (Action) -> Boolean) {
        misses = 0
        val readMs = SystemClock.uptimeMillis() - scanStart
        val v = Decider.decide(offer, rules)
        val auto = v.action == Action.ACCEPT && autoAccept || v.action == Action.DECLINE && autoDecline
        if (offer != lastSeen) {
            lastSeen = offer
            bubble.verdict(v.action)
            if (!auto) store.log(describe(if (v.action == Action.NONE) "SEM AÇÃO" else "SÓ AVISO: " + label(v.action), offer, v.reason, source))
        }
        if (!auto) return
        val now = SystemClock.uptimeMillis()
        if (offer != acted) attempts = 0
        else if (attempts >= MAX_ATTEMPTS || now - actedAt < RETRY_MS) return
        if (!on || !tap(v.action)) return
        acted = offer
        actedAt = SystemClock.uptimeMillis()
        attempts++
        val timing = "$source, leu em $readMs ms, tocou em ${actedAt - scanStart} ms"
        store.log(describe(label(v.action) + if (attempts > 1) " (tentativa $attempts)" else "", offer, v.reason, timing))
    }

    /** Sem cartão na tela. Duas leituras seguidas, para um quadro ruim não zerar o estado. */
    private fun gone() {
        if (lastSeen == null || ++misses < 2) return
        lastSeen = null
        acted = null
        attempts = 0
        bubble.verdict(null)
    }

    private fun label(a: Action) = if (a == Action.ACCEPT) "ACEITAR" else "RECUSAR"

    private fun describe(what: String, o: Offer, reason: String, source: String): String {
        val f = Decider::fmt
        return "$what - $reason\nR$ ${f(o.price)} | R$ ${o.perKm?.let(f) ?: "?"}/km | busca ${f(o.pickupKm)} km | viagem ${f(o.tripKm)} km | " +
            "nota ${o.rating?.let(f) ?: "?"} (${o.trips ?: "?"})\nDe: ${o.origin}\nPara: ${o.destination}\n[$source]"
    }

    // ---------------------------------------------------------------- leitura direta

    private fun uberRoots(): List<AccessibilityNodeInfo> = windows.mapNotNull { w ->
        val root = if (Build.VERSION.SDK_INT >= 33) w.getRoot(AccessibilityNodeInfo.FLAG_PREFETCH_DESCENDANTS_HYBRID) else w.root
        root?.takeIf { it.packageName == UBER }
    }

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
        // Tela parada: não gasta OCR de novo.
        val sample = IntArray(4096) { shot.frame.px[(it.toLong() * shot.frame.px.size / 4096).toInt()] }
        if (lastSample?.contentEquals(sample) == true && acted == null) return

        val hide = bubble.bounds()?.let { b ->
            Box((b.l / shot.scale).toInt(), (b.t / shot.scale).toInt(), (b.r / shot.scale).toInt(), (b.b / shot.scale).toInt())
        }
        val result = Tasks.await(ocr.process(InputImage.fromBitmap(shot.bitmap, 0)), OCR_TIMEOUT_S, TimeUnit.SECONDS)
        lastSample = sample
        val lines = result.textBlocks.flatMap { it.lines }.mapNotNull { l ->
            val b = l.boundingBox ?: return@mapNotNull null
            if (hide != null && b.left < hide.r && b.right > hide.l && b.top < hide.b && b.bottom > hide.t) null
            else Line(l.text, Box(b.left, b.top, b.right, b.bottom))
        }
        val f = shot.frame
        val card = Parser.parse(lines, f.w) ?: return gone()
        val x = Vision.findX(f, card.priceBox)
        val blue = Vision.findBlue(f, card.lastBox, card.priceBox.l)
        // Sem os dois botões não é um cartão inteiro (pode estar no meio da animação).
        if (x == null || blue == null) {
            lastSample = null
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
        private const val TAG = "FiltroCorridas"
        const val UBER = "com.ubercab.driver"
        /** Intervalo mínimo que o Android exige entre capturas: 1 s no Android 11, 333 ms depois. */
        private val SHOT_MS = if (Build.VERSION.SDK_INT <= 30) 1005L else 340L
        private const val OCR_TIMEOUT_S = 15L
        private const val POLL_MS = 350L
        private const val RETRY_MS = 900L
        private const val MAX_ATTEMPTS = 2
        private val CLOSE = Regex("fechar|recusar|dispensar|rejeitar|close|dismiss|decline|reject", RegexOption.IGNORE_CASE)
    }
}
