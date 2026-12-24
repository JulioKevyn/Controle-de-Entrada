package br.com.filtrocorridas

data class Rules(
    val minPrice: Double? = null,
    val minPerKm: Double? = null,
    val minRating: Double? = null,
    val minTrips: Int? = null,
    val maxPickupKm: Double? = null,
    val blocked: List<String> = emptyList(),
    val allowed: List<String> = emptyList(),
    val minPerHour: Double? = null,
    val minProfit: Double? = null,
    /** Combustível por km rodado; não é regra, só entra na conta do lucro. */
    val costPerKm: Double? = null,
) {
    val isEmpty get() = copy(costPerKm = null) == Rules()
}

enum class Action { ACCEPT, DECLINE, NONE }

data class Verdict(val action: Action, val reason: String)

object Decider {
    private val STREET = Regex(
        "^(r|rua|av|avenida|al|alameda|tv|trav|travessa|estr|est|estrada|rod|rodovia|pc|praca|lgo|largo|vl|viela|viaduto)\\b[. ]")

    /** Trechos do endereço que não são nome de rua, para "Rua Santo Amaro" não contar como o bairro. */
    private fun places(address: String) = normalize(address)
        .split(Regex(",|\\s[-–]|[-–]\\s")).map { it.trim() }.filter { it.isNotEmpty() && !STREET.containsMatchIn(it) }

    /** Bairro e cidade como estão escritos no cartão, sem rua e número. */
    fun areas(address: String) = address.split(Regex(",|\\s[-–]|[-–]\\s")).map { it.trim() }
        .filter { p -> p.count(Char::isLetter) > 2 && !STREET.containsMatchIn(normalize(p)) }.distinct()

    /** O bairro costuma vir logo antes da cidade. Só a cidade não serve: marcá-la bloquearia tudo. */
    fun district(address: String) = areas(address).let { it.getOrNull(it.size - 2) }

    fun matches(address: String, name: String): Boolean {
        val n = normalize(name)
        if (n.isEmpty()) return false
        val re = Regex("(?<![a-z0-9])" + Regex.escape(n) + "(?![a-z0-9])")
        return places(address).any { re.containsMatchIn(it) }
    }

    /** Como [matches], mas tolera uma letra lida errado em nomes longos. Usado só para bloquear. */
    fun nearlyMatches(address: String, name: String): Boolean {
        if (matches(address, name)) return true
        val n = normalize(name)
        if (n.length < 7) return false
        val size = n.split(' ').size
        return places(address).any { place ->
            val words = place.split(' ')
            (maxOf(1, size - 1)..size + 1).any { k -> words.windowed(k).any { oneEdit(it.joinToString(" "), n) } }
        }
    }

    private fun oneEdit(a: String, b: String): Boolean {
        if (kotlin.math.abs(a.length - b.length) > 1) return false
        val p = a.commonPrefixWith(b).length
        val i = if (a.length >= b.length) p + 1 else p
        val j = if (b.length >= a.length) p + 1 else p
        return a.drop(i) == b.drop(j)
    }

    private fun unreadable(address: String) = address.isBlank() || address.trimEnd().let { it.endsWith("…") || it.endsWith("...") }

    fun decide(o: Offer, r: Rules): Verdict {
        if (r.isEmpty) return Verdict(Action.NONE, "nenhuma regra definida")
        val bad = ArrayList<String>()
        val missing = ArrayList<String>()
        fun min(v: Double?, limit: Double?, low: String, unread: String) {
            if (limit == null) return
            if (v == null) missing += unread else if (v < limit) bad += low + fmt(limit)
        }
        min(o.price, r.minPrice, "valor menor que R$ ", "o valor")
        min(o.perKm, r.minPerKm, "km menor que R$ ", "o valor por km")
        min(o.perHour, r.minPerHour, "hora menor que R$ ", "o tempo")
        min(r.costPerKm?.let { o.profit(it) }, r.minProfit, "lucro menor que R$ ", "o custo do combustível")
        min(o.rating, r.minRating, "nota menor que ", "a nota")
        min(o.trips?.toDouble(), r.minTrips?.toDouble(), "viagens do passageiro abaixo de ", "o número de viagens")
        if (r.maxPickupKm != null && o.pickupKm > r.maxPickupKm) bad += "busca longe: ${fmt(o.pickupKm)} km"

        for ((where, a) in listOf("embarque" to o.origin, "destino" to o.destination))
            r.blocked.firstOrNull { nearlyMatches(a, it) }?.let { bad += "bairro bloqueado no $where: $it" }
        if (r.blocked.isNotEmpty() && (unreadable(o.origin) || unreadable(o.destination))) missing += "o endereço"
        if (r.allowed.isNotEmpty() && r.allowed.none { matches(o.destination, it) }) {
            if (unreadable(o.destination)) missing += "o destino" else bad += "destino fora da lista"
        }
        return when {
            bad.isNotEmpty() -> Verdict(Action.DECLINE, bad.joinToString(", "))
            missing.isNotEmpty() -> Verdict(Action.NONE, "não consegui ler " + missing.distinct().joinToString(", "))
            else -> Verdict(Action.ACCEPT, "passou em todas as regras")
        }
    }

    fun fmt(v: Double) = if (v % 1.0 == 0.0) v.toInt().toString() else String.format(java.util.Locale.forLanguageTag("pt-BR"), "%.2f", v)
}
