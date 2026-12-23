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
        num(MIN_PRICE), num(MIN_PER_KM), num(MIN_RATING), num(MIN_TRIPS)?.toInt(), num(MAX_PICKUP), list(BLOCKED), list(ALLOWED))

    @Synchronized
    fun log(entry: String) {
        val time = SimpleDateFormat("dd/MM HH:mm:ss", Locale.US).format(Date())
        val old = text(LOG).split("\n\n").filter { it.isNotEmpty() }.take(99)
        prefs.edit().putString(LOG, (listOf("$time  $entry") + old).joinToString("\n\n")).apply()
    }

    companion object {
        const val ON = "on"
        const val AUTO_ACCEPT = "auto_accept"
        const val AUTO_DECLINE = "auto_decline"
        const val MIN_PRICE = "min_price"
        const val MIN_PER_KM = "min_per_km"
        const val MIN_RATING = "min_rating"
        const val MIN_TRIPS = "min_trips"
        const val MAX_PICKUP = "max_pickup"
        const val BLOCKED = "blocked"
        const val ALLOWED = "allowed"
        const val LOG = "log"
    }
}
