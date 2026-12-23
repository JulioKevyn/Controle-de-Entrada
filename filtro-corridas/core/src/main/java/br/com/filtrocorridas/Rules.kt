package br.com.filtrocorridas

data class Rules(
    val minPrice: Double? = null,
    val minPerKm: Double? = null,
    val minRating: Double? = null,
    val minTrips: Int? = null,
    val maxPickupKm: Double? = null,
    val blocked: List<String> = emptyList(),
    val allowed: List<String> = emptyList(),
) {
    val isEmpty get() = this == Rules()
}

enum class Action { ACCEPT, DECLINE, NONE }

data class Verdict(val action: Action, val reason: String)

object Decider {
    private val STREET = Regex(
        "^(r|rua|av|avenida|al|alameda|tv|trav|travessa|estr|est|estrada|rod|rodovia|pc|praca|lgo|largo|vl|viela|viaduto)\\b[. ]")

    /** Trechos do endereço que não são nome de rua, para "Rua Santo Amaro" não contar como o bairro. */
    private fun places(address: String) = normalize(address)
        .split(Regex(",|\\s[-–]|[-–]\\s")).map { it.trim() }.filter { it.isNotEmpty() && !STREET.containsMatchIn(it) }

    fun matches(address: String, name: String): Boolean {
        val n = normalize(name)
        if (n.isEmpty()) return false
        val re = Regex("(?<![a-z0-9])" + Regex.escape(n) + "(?![a-z0-9])")
        return places(address).any { re.containsMatchIn(it) }
    }

    private fun unreadable(address: String) = address.isBlank() || address.trimEnd().let { it.endsWith("…") || it.endsWith("...") }

    fun decide(o: Offer, r: Rules): Verdict {
        if (r.isEmpty) return Verdict(Action.NONE, "nenhuma regra definida")
        val bad = ArrayList<String>()
        val missing = ArrayList<String>()
        fun min(name: String, v: Double?, limit: Double?) {
            if (limit == null) return
            if (v == null) missing += name else if (v < limit) bad += "$name ${fmt(v)} < ${fmt(limit)}"
        }
        min("valor", o.price, r.minPrice)
        min("R$/km", o.perKm, r.minPerKm)
        min("nota", o.rating, r.minRating)
        min("viagens", o.trips?.toDouble(), r.minTrips?.toDouble())
        if (r.maxPickupKm != null && o.pickupKm > r.maxPickupKm) bad += "busca ${fmt(o.pickupKm)} km"

        for ((where, a) in listOf("embarque" to o.origin, "destino" to o.destination))
            r.blocked.firstOrNull { matches(a, it) }?.let { bad += "$where: $it" }
        if (r.blocked.isNotEmpty() && (unreadable(o.origin) || unreadable(o.destination))) missing += "endereço"
        if (r.allowed.isNotEmpty() && r.allowed.none { matches(o.destination, it) }) {
            if (unreadable(o.destination)) missing += "destino" else bad += "destino fora da lista"
        }
        return when {
            bad.isNotEmpty() -> Verdict(Action.DECLINE, bad.joinToString(", "))
            missing.isNotEmpty() -> Verdict(Action.NONE, "não li: " + missing.distinct().joinToString(", "))
            else -> Verdict(Action.ACCEPT, "passou em todas as regras")
        }
    }

    fun fmt(v: Double) = if (v % 1.0 == 0.0) v.toInt().toString() else String.format(java.util.Locale.forLanguageTag("pt-BR"), "%.2f", v)
}
