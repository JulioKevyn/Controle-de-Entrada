package br.com.filtrocorridas

import java.text.Normalizer

data class Box(val l: Int, val t: Int, val r: Int, val b: Int) {
    val w get() = r - l
    val h get() = b - t
    val cx get() = (l + r) / 2
    val cy get() = (t + b) / 2
}

/** Um texto lido da tela. [id] aponta para o nó de acessibilidade de origem (ou -1 no OCR). */
data class Line(val text: String, val box: Box, val id: Int = -1)

/** O que identifica uma oferta: se algo aqui mudar, é outra corrida. */
data class Offer(
    val price: Double,
    val shownPerKm: Double?,
    val pickupKm: Double,
    val tripKm: Double,
    val rating: Double?,
    val trips: Int?,
    val origin: String,
    val destination: String,
    val pickupMin: Int? = null,
    val tripMin: Int? = null,
) {
    val km get() = pickupKm + tripKm
    val perHour: Double? get() {
        val min = (pickupMin ?: return null) + (tripMin ?: return null)
        return if (min > 0) price * 60 / min else null
    }

    fun profit(costPerKm: Double) = price - km * costPerKm

    val perKm get() = shownPerKm ?: (price / km).takeIf { it.isFinite() }
}

/** Oferta mais as posições usadas para conferir e tocar. */
class Card(val offer: Offer, val priceBox: Box, val tripBox: Box, val lastBox: Box, val used: List<Line>)

fun normalize(s: String): String =
    Normalizer.normalize(s, Normalizer.Form.NFD).replace(Regex("\\p{M}+"), "")
        .lowercase().replace(Regex("\\s+"), " ").trim()

object Parser {
    private const val CUR = "R\\s?[\$S5]\\s*"
    private const val MONEY = "(\\d{1,3}(?:[.\\s]\\d{3})*[.,]\\s?\\d{2}|\\d+[.,]\\s?\\d{2})(?!\\d)"
    private val PER_KM = Regex("$CUR$MONEY\\s*/\\s*km", RegexOption.IGNORE_CASE)
    private val BONUS = Regex("\\+\\s*$CUR$MONEY.*")
    private val PRICE = Regex("$CUR$MONEY")
    // O OCR troca "11 min" por "1l min" e some com o "•"; o tempo não é usado, só a distância.
    private val DIST = Regex(
        "(?:min(?:utos?|s)?|\\d\\s*h(?:oras?|rs?)?)\\b[^\\d]{0,6}(\\d+(?:[.,]\\d+)?)\\s*(km|m)\\b", RegexOption.IGNORE_CASE)
    private val TIME = Regex("(?:([\\dlIO|]+)\\s*h(?:oras?|rs?)?\\b\\W*(?:e\\s*)?)?(?<![\\dlIO|])([\\dlIO|]+)\\s*min", RegexOption.IGNORE_CASE)
    private val HAS_TIME = Regex("[\\dlIoO|]\\s*(?:min|h\\b|hr|hora)", RegexOption.IGNORE_CASE)
    private val RATING = Regex("^\\D{0,4}([1-5][.,]\\d{1,2})(?!\\d|\\s*(?:km|min))\\s*(?:[(\\[]?\\s*(\\d[\\d.]*)\\s*\\+?\\s*[)\\]])?")
    val ACCEPT = Regex("^\\W*(aceitar|selecionar|confirmar|accept|select|confirm)\\b", RegexOption.IGNORE_CASE)

    private fun money(s: String): Double {
        val c = s.replace(" ", "")
        val cut = c.length - 3
        return (c.substring(0, cut).replace(".", "") + "." + c.substring(cut + 1)).toDouble()
    }

    private fun km(m: MatchResult): Double {
        val v = m.groupValues[1].replace(',', '.').toDouble()
        return if (m.groupValues[2].equals("m", true)) v / 1000 else v
    }

    private fun digits(s: String) = s.map { if (it in "lLiI|") '1' else if (it in "Oo") '0' else it }
        .joinToString("").toIntOrNull()

    private fun minutes(s: String): Int? = TIME.find(s)?.let { m ->
        val h = if (m.groupValues[1].isEmpty()) 0 else digits(m.groupValues[1]) ?: return null
        digits(m.groupValues[2])?.let { h * 60 + it }
    }

    private fun dist(s: String): Double? = if (HAS_TIME.containsMatchIn(s)) DIST.find(s)?.let(::km) else null

    /** Preço principal da linha: ignora "/km" e bônus "+R$ ... incluído". */
    private fun price(s: String): Double? =
        PRICE.find(s.replace(PER_KM, "").replace(BONUS, ""))?.let { money(it.groupValues[1]) }

    private class Row(val parts: List<Line>) {
        val text = parts.joinToString(" ") { it.text }
        val box = Box(parts.minOf { it.box.l }, parts.minOf { it.box.t }, parts.maxOf { it.box.r }, parts.maxOf { it.box.b })
    }

    private fun rows(lines: List<Line>): List<Row> {
        val out = ArrayList<MutableList<Line>>()
        for (l in lines.sortedBy { it.box.cy }) {
            val last = out.lastOrNull()?.first()
            if (last != null && l.box.cy - last.box.cy < minOf(l.box.h, last.box.h) / 2) out.last().add(l)
            else out.add(mutableListOf(l))
        }
        return out.map { r -> Row(r.sortedBy { it.box.l }) }
    }

    /** Devolve null se a tela não tiver exatamente um cartão de oferta completo. */
    fun parse(raw: List<Line>, screenW: Int): Card? {
        val lines = raw.map { it.copy(text = it.text.replace(Regex("[\\u00A0\\u202F]"), " ").trim()) }
            .filter { it.text.isNotEmpty() && it.box.w > 0 && it.box.h > 0 }
        val dists = lines.filter { HAS_TIME.containsMatchIn(it.text) }
        if (dists.isEmpty()) return null
        val firstDist = dists.minOf { it.box.t }
        // O preço do cartão é o último valor "limpo" acima da primeira distância.
        val priceLine = lines.filter { it.box.b <= firstDist && price(it.text) != null }.maxByOrNull { it.box.t } ?: return null
        // Folga à esquerda: o OCR às vezes come o "R" do preço ou gruda o ícone na distância.
        val left = priceLine.box.l - screenW * 8 / 100
        val right = screenW - priceLine.box.l
        val rows = rows(lines.filter { it.box.l in left until right && it.box.cy >= priceLine.box.t })

        val dIdx = rows.indices.filter { dist(rows[it].text) != null }
        if (dIdx.size != 2) return null
        val (p, t) = dIdx
        val head = rows.subList(0, p)
        val price = head.firstNotNullOfOrNull { price(it.text) } ?: return null
        val perKm = head.firstNotNullOfOrNull { PER_KM.find(it.text) }?.let { money(it.groupValues[1]) }
        val end = (t + 1 until rows.size).firstOrNull { ACCEPT.containsMatchIn(rows[it].text) } ?: rows.size
        val ratingRow = (0 until t).firstOrNull { it != p && !PRICE.containsMatchIn(rows[it].text) && RATING.containsMatchIn(rows[it].text) }
        val rm = ratingRow?.let { RATING.find(rows[it].text) }

        // O endereço é o bloco colado na distância; texto distante (mapa, rodapé) não entra.
        // Ele é recuado em relação ao preço, o que separa as letras do mapa ao lado do cartão.
        fun address(from: Int, to: Int): List<Row> {
            val out = ArrayList<Row>()
            for (i in from until to) {
                if (i == ratingRow) continue
                val prev = rows[i - 1].box
                if (rows[i].box.t - prev.b > prev.h * 2) break
                val parts = rows[i].parts.filter { it.box.l >= priceLine.box.l - screenW / 50 && it.text.any(Char::isLetter) }
                if (parts.isNotEmpty()) out += Row(parts)
            }
            return out
        }
        val o = address(p + 1, t)
        val d = address(t + 1, end)
        val offer = Offer(
            price, perKm, dist(rows[p].text)!!, dist(rows[t].text)!!,
            rm?.groupValues?.get(1)?.replace(',', '.')?.toDouble(),
            rm?.groupValues?.get(2)?.replace(".", "")?.toIntOrNull(),
            o.joinToString(" ") { it.text }, d.joinToString(" ") { it.text },
            minutes(rows[p].text), minutes(rows[t].text),
        )
        val used = (listOf(priceLine) + (rows.subList(p, t + 1) + d).flatMap { it.parts }).distinct()
        return Card(offer, priceLine.box, rows[t].box, (d.lastOrNull() ?: rows[t]).box, used)
    }
}
