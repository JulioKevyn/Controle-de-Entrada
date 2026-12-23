package br.com.filtrocorridas

import kotlin.math.abs
import kotlin.math.max
import kotlin.math.min

/** Imagem ARGB crua, sem dependência do Android para poder ser testada na JVM. */
class Frame(val px: IntArray, val w: Int, val h: Int) {
    fun luma(x: Int, y: Int): Int {
        val p = px[y * w + x]
        return ((p shr 16 and 255) * 77 + (p shr 8 and 255) * 150 + (p and 255) * 29) shr 8
    }

    fun blue(x: Int, y: Int): Boolean {
        val p = px[y * w + x]
        val r = p shr 16 and 255
        val g = p shr 8 and 255
        val b = p and 255
        return b > 170 && b - r > 90 && b - g > 40
    }

    fun clip(b: Box) = Box(b.l.coerceIn(0, w), b.t.coerceIn(0, h), b.r.coerceIn(0, w), b.b.coerceIn(0, h))
}

object Vision {
    /** Procura o X no canto superior direito do cartão. Devolve null se não houver exatamente um. */
    fun findX(f: Frame, price: Box): Box? {
        val area = f.clip(Box(f.w * 6 / 10, price.t - f.w * 3 / 10, f.w - price.l + f.w / 20, price.b + f.w / 20))
        if (area.w < 20 || area.h < 20) return null
        // O fundo é medido na faixa do preço, que já é o interior do cartão.
        val card = f.luma(min(f.w - 1, price.r + f.w / 60), price.cy)
        val found = ArrayList<Box>()
        val dark = card > 127
        val mask = BooleanArray(area.w * area.h) {
            val l = f.luma(area.l + it % area.w, area.t + it / area.w)
            if (dark) l < card - 90 else l > card + 90
        }
        val seen = BooleanArray(mask.size)
        val stack = IntArray(mask.size)
        for (s in mask.indices) {
            if (!mask[s] || seen[s]) continue
            var n = 0
            stack[n++] = s
            seen[s] = true
            var l = area.w; var t = area.h; var r = 0; var b = 0; var count = 0
            while (n > 0) {
                val i = stack[--n]
                val x = i % area.w
                val y = i / area.w
                count++
                l = min(l, x); r = max(r, x); t = min(t, y); b = max(b, y)
                for (dy in -1..1) for (dx in -1..1) {
                    val nx = x + dx
                    val ny = y + dy
                    if (nx < 0 || ny < 0 || nx >= area.w || ny >= area.h) continue
                    val j = ny * area.w + nx
                    if (mask[j] && !seen[j]) { seen[j] = true; stack[n++] = j }
                }
            }
            val bw = r - l + 1
            val bh = b - t + 1
            if (bw < f.w * 15 / 1000 || bw > f.w * 8 / 100 || abs(bw - bh) > max(bw, bh) / 6) continue
            if (count > bw * bh * 45 / 100) continue
            if (isX(mask, area.w, l, t, bw, bh)) found += Box(area.l + l, area.t + t, area.l + r + 1, area.t + b + 1)
        }
        return found.singleOrNull()
    }

    private fun isX(m: BooleanArray, w: Int, l: Int, t: Int, bw: Int, bh: Int): Boolean {
        val rad = max(1, bw / 14)
        fun near(fx: Double, fy: Double): Boolean {
            val cx = l + (fx * (bw - 1)).toInt()
            val cy = t + (fy * (bh - 1)).toInt()
            for (y in max(t, cy - rad)..min(t + bh - 1, cy + rad)) for (x in max(l, cx - rad)..min(l + bw - 1, cx + rad))
                if (m[y * w + x]) return true
            return false
        }
        for (i in 1..9) {
            val k = i / 10.0
            if (!near(k, k) || !near(k, 1 - k)) return false
        }
        return !near(.5, .08) && !near(.5, .92) && !near(.08, .5) && !near(.92, .5) && !near(.5, .2) && !near(.5, .8)
    }

    /** Faixa azul do botão, abaixo do destino. */
    fun findBlue(f: Frame, below: Box, cardLeft: Int): Box? {
        val l = cardLeft.coerceIn(0, f.w - 1)
        val r = f.w - l
        if (r - l < 20) return null
        fun rowBlue(y: Int): Boolean {
            var n = 0
            var c = 0
            var x = l
            while (x < r) { if (f.blue(x, y)) n++; c++; x += 4 }
            return n * 100 >= c * 50
        }
        var y = below.b
        while (y < f.h) {
            if (rowBlue(y)) {
                val top = y
                while (y < f.h && rowBlue(y)) y++
                if (y - top >= f.w * 5 / 100) return Box(l, top, r, y)
            }
            y++
        }
        return null
    }

    fun isBlue(f: Frame, b: Box): Boolean {
        var n = 0
        var c = 0
        for (y in b.t until b.b step 3) for (x in b.l until b.r step 3) { c++; if (f.blue(x, y)) n++ }
        return c > 0 && n * 100 >= c * 60
    }

    /** Compara o trecho em células pequenas, para que um único dígito diferente já acuse mudança. */
    fun same(a: Frame, b: Frame, box: Box): Boolean {
        if (a.w != b.w || a.h != b.h) return false
        val k = a.clip(box)
        val cell = max(6, k.h / 2)
        for (cy in k.t until k.b step cell) for (cx in k.l until k.r step cell) {
            var diff = 0
            var n = 0
            for (y in cy until min(k.b, cy + cell)) for (x in cx until min(k.r, cx + cell)) {
                n++
                if (abs(a.luma(x, y) - b.luma(x, y)) > 48) diff++
            }
            if (diff * 100 > n * 4) return false
        }
        return true
    }
}
