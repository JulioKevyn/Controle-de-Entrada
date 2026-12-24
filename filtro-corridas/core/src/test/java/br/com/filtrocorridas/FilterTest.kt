package br.com.filtrocorridas

import java.awt.BasicStroke
import java.awt.Color
import java.awt.Font
import java.awt.RenderingHints
import java.awt.image.BufferedImage
import java.io.File
import javax.imageio.ImageIO
import org.junit.Assert.*
import org.junit.Assume.assumeTrue
import org.junit.Test

class FilterTest {
    private fun l(t: String, x: Int, y: Int, r: Int, b: Int) = Line(t, Box(x, y, r, b))

    private val screen = listOf(
        l("18:29", 42, 36, 100, 60), l("3,40", 477, 32, 505, 48), l("Hospital", 162, 142, 273, 168),
        l("UberX", 128, 638, 222, 666), l("Exclusivo", 270, 638, 410, 666),
        l("R$ 12,06", 64, 706, 400, 780), l("Est. de R$3,35/km", 64, 808, 353, 840), l("+R$ 4,50 incluído", 128, 870, 383, 900),
        l("NA", 0, 840, 34, 862), l("6 min • 0.9 km", 136, 978, 382, 1010),
        l("Av. Jurema, Parque Jurema,", 136, 1030, 555, 1060), l("Guarulhos", 136, 1070, 294, 1098),
        l("★ 4,91 (492)", 155, 1128, 343, 1160), l("J", 8, 1216, 24, 1240),
        l("11 minutos • 2.7 km", 136, 1218, 481, 1250),
        l("r. santo amaro", 136, 1272, 536, 1300), l("filho, 247, Jardim Presidente", 136, 1310, 593, 1340),
        l("Dutra, Guarulhos", 136, 1350, 396, 1380), l("MA", 688, 1270, 720, 1290),
        l("Aceitar", 299, 1464, 422, 1496), l("McDonald's", 16, 1580, 175, 1600))
    private val offer = Parser.parse(screen, 720)!!.offer

    @Test fun readsCard() = assertEquals(
        Offer(12.06, 3.35, 0.9, 2.7, 4.91, 492, "Av. Jurema, Parque Jurema, Guarulhos",
            "r. santo amaro filho, 247, Jardim Presidente Dutra, Guarulhos", 6, 11), offer)

    /** Cartão Priority: valor sem centavos e segunda linha de bônus. */
    private val priority = listOf(
        l("Priority", 128, 554, 239, 586), l("R$ 16", 64, 622, 280, 696), l("Est. de R$3,20/km", 64, 726, 356, 758),
        l("+R$ 6,25 incluído", 128, 788, 380, 818), l("R$ 1,70 incluída para retirada", 128, 894, 637, 928),
        l("6 min • 1.1 km", 136, 978, 376, 1010), l("Rua Manga & Avenida Presidente", 136, 1030, 631, 1060),
        l("Juscelino Kubitschek de Oliveira,", 136, 1070, 629, 1100), l("Guarulhos, Guarulhos", 136, 1110, 467, 1140),
        l("★ 4,85 (679)", 155, 1168, 349, 1200), l("10 minutos • 3.9 km", 136, 1258, 483, 1290),
        l("Rua Itaquara, 21, Presidente", 136, 1310, 553, 1340), l("Dutra, Guarulhos", 136, 1350, 395, 1380), l("Aceitar", 299, 1464, 422, 1496))

    @Test fun wholePrice() {
        fun at(p: String, perKm: String = "Est. de R$3,20/km") = Parser.parse(priority.map {
            when (it.text) { "R$ 16" -> it.copy(text = p); "Est. de R$3,20/km" -> it.copy(text = perKm); else -> it } }, 720)?.offer
        assertEquals(Offer(16.0, 3.2, 1.1, 3.9, 4.85, 679, "Rua Manga & Avenida Presidente Juscelino Kubitschek de Oliveira, Guarulhos, Guarulhos",
            "Rua Itaquara, 21, Presidente Dutra, Guarulhos", 6, 10), at("R$ 16"))
        assertEquals("Presidente Dutra", Decider.district(at("R$ 16")!!.destination))
        assertNull(Decider.district(at("R$ 16")!!.origin))
        for (bad in listOf("R$ 1600", "R$ 16 00", "R$ 160")) assertNull(bad, at(bad))
        assertNull("vírgula perdida sem R$/km na tela", at("R$ 160", "x"))
        assertEquals("não li o valor", Parser.explain(priority.filter { it.text != "R$ 16" }))
    }

    /** Formas em que o OCR já devolveu, ou pode devolver, a linha de tempo e distância. */
    @Test fun distanceLineVariants() {
        for (t in listOf("10 minutos3.9 km", "10 minutos • 3.9 km", "e 10 min•3.9 km", "1O minutos 3,9 km", "lO min.3.9km", "10 minutos - 3. 9 krn",
            "10 minutos (3.9 km)", "Viagem de 10 min (3,9 km)")) {
            val o = Parser.parse(priority.map { if (it.text.startsWith("10 min")) it.copy(text = t) else it }, 720)?.offer
            assertEquals(t, listOf(1.1, 3.9, 10), listOf(o?.pickupKm, o?.tripKm, o?.tripMin))
        }
        val o = Parser.parse(priority.map { if (it.text.startsWith("6 min")) it.copy(text = "e 6min•l.1 km") else it }, 720)!!.offer
        assertEquals(1.1, o.pickupKm, 0.001)
    }

    @Test fun hourProfitAndDistrict() {
        assertEquals(42.56, offer.perHour!!, 0.01)
        assertEquals(10.26, offer.profit(0.5), 0.001)
        assertEquals("Jardim Presidente Dutra", Decider.district(offer.destination))
        assertEquals("Parque Jurema", Decider.district(offer.origin))
        fun d(r: Rules) = Decider.decide(offer, r).action
        assertEquals(Action.ACCEPT, d(Rules(minPerHour = 40.0, minProfit = 10.0, costPerKm = 0.5)))
        assertEquals(Action.DECLINE, d(Rules(minPerHour = 45.0)))
        assertEquals(Action.DECLINE, d(Rules(minProfit = 11.0, costPerKm = 0.5)))
        assertEquals("lucro sem custo cadastrado", Action.NONE, d(Rules(minProfit = 5.0)))
        assertEquals("custo sozinho não é regra", Action.NONE, d(Rules(costPerKm = 0.5)))
    }

    @Test fun perKmIsComputedWhenNotShown() {
        val o = Parser.parse(screen.filter { "/km" !in it.text }, 720)!!.offer
        assertNull(o.shownPerKm)
        assertEquals(3.35, o.perKm!!, 0.001)
    }

    @Test fun missingRating() {
        val o = Parser.parse(screen.filter { "4,91" !in it.text }, 720)!!.offer
        assertNull(o.rating)
        assertEquals(Action.NONE, Decider.decide(o, Rules(minRating = 4.8)).action)
        assertEquals(Action.DECLINE, Decider.decide(o, Rules(minRating = 4.8, minPrice = 20.0)).action)
    }

    @Test fun otherFormats() {
        fun with(vararg s: Pair<String, String>) = Parser.parse(screen.filter { "/km" !in it.text }.map { ln -> s.firstOrNull { it.first in ln.text }?.let { ln.copy(text = it.second) } ?: ln }, 720)?.offer
        val o = with("6 min" to "5 minutos (1,8 km) de distância", "11 min" to "Viagem de 1 h 12 min (60,2 km)", "12,06" to "R$\u00A01.112,50", "4,91" to "5,00 (1.234)")!!
        assertEquals(listOf(1112.5, 1.8, 60.2, 5.0, 1234), listOf(o.price, o.pickupKm, o.tripKm, o.rating, o.trips))
        assertEquals(listOf(5, 72), listOf(o.pickupMin, o.tripMin))
        assertEquals(0.4, with("6 min" to "1 min • 400 m")!!.pickupKm, 0.0001)
        assertNull("centavos ilegíveis não podem virar outro valor", with("12,06" to "R$ 1206"))
    }

    /** Trocas e posições observadas no OCR de uma captura real. */
    @Test fun toleratesOcrMistakes() {
        val o = Parser.parse(screen.map {
            when (it.text) {
                "R$ 12,06" -> l("R$ 12,06", 93, 700, 397, 787)
                "+R$ 4,50 incluído" -> l("9 +R$ 4,50 incluído", 83, 870, 382, 901)
                "6 min • 0.9 km" -> l("e6 min •0.9 km", 73, 975, 381, 1011)
                "Av. Jurema, Parque Jurema," -> l("Av. Jurenma, Parque Jurenma,", 136, 1032, 553, 1062)
                "11 minutos • 2.7 km" -> l(". 1l minutos 2.7 km", 72, 1217, 479, 1252)
                "J" -> l("J", 8, 1352, 24, 1381)
                else -> it
            }
        }, 720)!!.offer
        assertEquals(offer.copy(origin = "Av. Jurenma, Parque Jurenma, Guarulhos"), o)
        assertEquals(Action.DECLINE, Decider.decide(o, Rules(blocked = listOf("Parque Jurema"))).action)
        assertFalse(Decider.nearlyMatches("Rua A, Vila Rosaria", "Vila Rosa"))
        assertFalse(Decider.nearlyMatches("Rua A, Centro", "Lentro"))
    }

    @Test fun incompleteOrDoubleCardIsIgnored() {
        assertNull(Parser.parse(screen.filter { "11 min" !in it.text }, 720))
        assertNull(Parser.parse(screen + l("4 min • 1.0 km", 136, 1400, 382, 1430), 720))
        assertNull(Parser.parse(listOf(l("R$ 153,20", 300, 60, 420, 90), l("Hospital", 1, 200, 90, 220)), 720))
    }

    @Test fun rules() {
        fun d(r: Rules) = Decider.decide(offer, r).action
        assertEquals(Action.NONE, d(Rules()))
        assertEquals(Action.ACCEPT, d(Rules(12.0, 3.0, 4.85, 100, 2.0, listOf("Pimentas"))))
        assertEquals(Action.DECLINE, d(Rules(minPrice = 12.07)))
        assertEquals(Action.DECLINE, d(Rules(minPerKm = 3.5)))
        assertEquals(Action.DECLINE, d(Rules(minRating = 4.95)))
        assertEquals(Action.DECLINE, d(Rules(minTrips = 493)))
        assertEquals("o próprio número passa", Action.ACCEPT, d(Rules(minTrips = 492)))
        assertEquals(Action.DECLINE, d(Rules(maxPickupKm = 0.5)))
        assertEquals(Action.DECLINE, d(Rules(blocked = listOf("jardim presidente dutra"))))
        assertEquals(Action.DECLINE, d(Rules(blocked = listOf("PARQUE JUREMA"))))
        assertEquals("nome de rua não é bairro", Action.ACCEPT, d(Rules(blocked = listOf("Santo Amaro"))))
        assertEquals(Action.ACCEPT, d(Rules(allowed = listOf("Jardim Presidente Dutra"))))
        assertEquals("embarque não vale como destino", Action.DECLINE, d(Rules(allowed = listOf("Parque Jurema"))))
        assertEquals(Action.NONE, Decider.decide(offer.copy(destination = "Rua A, Jard..."), Rules(blocked = listOf("Pimentas"))).action)
        assertTrue(Decider.matches("Rua B, São João", "sao joao"))
    }

    private fun draw(price: String = "R$ 12,06", dark: Boolean = false, x: Boolean = true): Frame {
        val i = BufferedImage(720, 1600, BufferedImage.TYPE_INT_ARGB)
        val g = i.createGraphics()
        g.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON)
        g.color = Color(225, 230, 240); g.fillRect(0, 0, 720, 1600)
        g.color = if (dark) Color(20, 20, 20) else Color.WHITE; g.fillRoundRect(34, 590, 652, 976, 40, 40)
        g.color = if (dark) Color(45, 45, 45) else Color(245, 245, 245); g.fillRoundRect(560, 620, 96, 96, 20, 20)
        g.color = if (dark) Color.WHITE else Color.BLACK
        g.font = Font("SansSerif", Font.BOLD, 72); g.drawString(price, 64, 775)
        g.stroke = BasicStroke(3f)
        if (x) { g.drawLine(595, 654, 621, 680); g.drawLine(621, 654, 595, 680) }
        g.color = Color(39, 110, 241); g.fillRect(64, 1424, 190, 112)
        g.color = Color(82, 139, 244); g.fillRect(254, 1424, 402, 112)
        return frame(i)
    }

    private fun frame(i: BufferedImage) = Frame(i.getRGB(0, 0, i.width, i.height, null, 0, i.width), i.width, i.height)
    private val priceBox = Box(64, 706, 400, 780)

    @Test fun findsButtons() {
        for (dark in listOf(false, true)) {
            val f = draw(dark = dark)
            val x = Vision.findX(f, priceBox)!!
            assertTrue("$x", x.cx in 605..611 && x.cy in 664..670)
            assertEquals(Box(64, 1424, 656, 1536), Vision.findBlue(f, Box(136, 1350, 396, 1380), 64))
        }
        assertNull(Vision.findX(draw(x = false), priceBox))
    }

    @Test fun oneDigitChangeIsDetected() {
        assertTrue(Vision.same(draw(), draw(), priceBox))
        for (p in listOf("R$ 12,08", "R$ 13,06", "R$ 12,86")) assertFalse(p, Vision.same(draw(), draw(p), priceBox))
    }

    @Test fun realPriorityScreenshot() {
        val path = System.getenv("PRINT_UBER2")
        assumeTrue(path != null)
        val f = frame(ImageIO.read(File(path!!)))
        val x = Vision.findX(f, Box(64, 622, 280, 696))
        println("X2=$x gate=${Vision.findBlue(f, Box(0, 0, 0, f.h / 3), f.w / 16)}")
        assertTrue("$x", x!!.cx in 603..613 && x.cy in 580..590)
        assertNotNull(Vision.findBlue(f, Box(0, 0, 0, f.h / 3), f.w / 16))
    }

    /** Rode com PRINT_UBER=/caminho/print.jpg para conferir contra uma captura real de 720 px. */
    @Test fun realScreenshot() {
        val path = System.getenv("PRINT_UBER")
        assumeTrue(path != null)
        val f = frame(ImageIO.read(File(path!!)))
        val x = Vision.findX(f, priceBox)
        val b = Vision.findBlue(f, Box(136, 1350, 396, 1380), 64)
        println("X=$x azul=$b")
        assertTrue("$x", x!!.cx in 603..613 && x.cy in 662..672)
        assertTrue("$b", b!!.t in 1420..1428 && b.b in 1532..1540)
    }
}
