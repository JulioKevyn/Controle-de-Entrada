package br.com.filtrocorridas

import android.content.Context
import android.content.SharedPreferences
import java.text.SimpleDateFormat
import java.util.Date
import java.util.Locale

class Store(ctx: Context) {
    val prefs: SharedPreferences = ctx.getSharedPreferences("filtro", Context.MODE_PRIVATE)

    fun text(key: String) = prefs.getString(key, "") ?: ""
    fun flag(key: String, default: Boolean = false) = prefs.getBoolean(key, default)

    private fun num(key: String) = text(key).trim().replace(',', '.').toDoubleOrNull()
    private fun list(key: String) = text(key).split('\n', ',', ';').map { it.trim() }.filter { it.isNotEmpty() }

    fun rules() = Rules(
        num(MIN_PRICE), num(MIN_PER_KM), num(MIN_RATING), num(MIN_TRIPS)?.toInt(), num(MAX_PICKUP), list(BLOCKED),
        if (flag(GO_HOME)) list(HOME).ifEmpty { list(ALLOWED) } else list(ALLOWED), num(MIN_PER_HOUR), num(MIN_PROFIT), costPerKm())

    fun costPerKm(): Double? {
        val fuel = num(FUEL_PRICE) ?: return null
        val perLiter = num(KM_PER_LITER)?.takeIf { it > 0 } ?: return null
        return fuel / perLiter
    }

    fun areas(key: String) = list(key)

    fun mark(key: String, area: String, on: Boolean) {
        val rest = list(key).filter { normalize(it) != normalize(area) }
        prefs.edit().putString(key, (if (on) rest + area else rest).joinToString("\n")).apply()
    }

    /** Guarda os bairros que já apareceram, para o motorista só marcar em vez de digitar. */
    @Synchronized
    fun remember(areas: List<String>) {
        val old = list(SEEN)
        val new = areas.distinct().filter { a -> old.none { Decider.nearlyMatches(a, it) } }
        if (new.isNotEmpty()) prefs.edit().putString(SEEN, (new + old).take(40).joinToString("\n")).apply()
    }

    fun forget(area: String) {
        for (k in listOf(SEEN, BLOCKED, ALLOWED, HOME)) if (list(k).any { it == area })
            prefs.edit().putString(k, list(k).filter { it != area }.joinToString("\n")).apply()
    }

    /** Números do dia. Só conta como aceita ou recusada o que o próprio app tocou. */
    data class Day(val seen: Int = 0, val declined: Int = 0, val accepted: Int = 0, val value: Double = 0.0, val km: Double = 0.0)

    private fun today() = SimpleDateFormat("yyyyMMdd", Locale.US).format(Date())

    fun day(): Day {
        val p = text(STATS).split('|')
        if (p.size != 6 || p[0] != today()) return Day()
        return Day(p[1].toInt(), p[2].toInt(), p[3].toInt(), p[4].toDouble(), p[5].toDouble())
    }

    @Synchronized
    fun count(change: (Day) -> Day) {
        val d = change(day())
        prefs.edit().putString(STATS, "${today()}|${d.seen}|${d.declined}|${d.accepted}|${d.value}|${d.km}").apply()
    }

    fun summary(): String {
        val d = day()
        val f = Decider::fmt
        val profit = costPerKm()?.let { ", lucro estimado R$ ${f(d.value - d.km * it)}" } ?: ""
        return "${d.seen} vistas, ${d.declined} recusadas, ${d.accepted} aceitas\nAceitas somam R$ ${f(d.value)}$profit"
    }

    @Synchronized
    fun log(entry: String) {
        val time = SimpleDateFormat("dd/MM HH:mm:ss", Locale.US).format(Date())
        val old = text(LOG).split("\n\n").filter { it.isNotEmpty() }.take(99)
        prefs.edit().putString(LOG, (listOf("$time  $entry") + old).joinToString("\n\n")).apply()
    }

    companion object {
        const val ON = "on"
        /** false = só mostra verde ou vermelho; true = aceita e recusa sozinho. */
        const val AUTO = "auto"
        const val MIN_PRICE = "min_price"
        const val MIN_PER_KM = "min_per_km"
        const val MIN_RATING = "min_rating"
        const val MIN_TRIPS = "min_trips"
        const val MAX_PICKUP = "max_pickup"
        const val BLOCKED = "blocked"
        const val ALLOWED = "allowed"
        const val MIN_PER_HOUR = "min_per_hour"
        const val MIN_PROFIT = "min_profit"
        const val FUEL_PRICE = "fuel_price"
        const val KM_PER_LITER = "km_per_liter"
        const val HOME = "home"
        const val GO_HOME = "go_home"
        const val SPEAK = "speak"
        const val SEEN = "seen_areas"
        const val GUIDE_DONE = "guide_done"
        const val STATS = "stats"
        const val LOG = "log"
        const val BUBBLE_X = "bubble_x"
        const val BUBBLE_Y = "bubble_y"

        /** Chaves que não mudam o comportamento do filtro. */
        val PASSIVE = setOf(LOG, STATS, SEEN, GUIDE_DONE, BUBBLE_X, BUBBLE_Y)
    }
}
