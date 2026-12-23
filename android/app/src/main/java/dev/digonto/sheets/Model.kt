package dev.digonto.sheets

import java.util.Locale
import kotlin.math.abs
import kotlin.math.floor

/** how a cell looks */
data class Style(val bold: Boolean = false, val italic: Boolean = false, val align: String = "", val fmt: String = "General",
                 val fill: String = "", val color: String = "")

class Cell(var input: String = "", var style: Style = Style()) {
    var value: Any? = null          // Double, String, Boolean, Err, null
    val isFormula get() = input.startsWith("=") && input.length > 1
}

class Sheet(var name: String) {
    val cells = HashMap<Long, Cell>()
    val colWidth = HashMap<Int, Float>()    // in "characters" (Excel width)
    var frozenRows = 0

    companion object { fun key(r: Int, c: Int) = (r.toLong() shl 20) or c.toLong(); fun row(k: Long) = (k shr 20).toInt(); fun col(k: Long) = (k and 0xFFFFF).toInt() }

    fun get(r: Int, c: Int) = cells[key(r, c)]
    fun cell(r: Int, c: Int) = cells.getOrPut(key(r, c)) { Cell() }
    val maxRow get() = cells.keys.maxOfOrNull { row(it) } ?: -1
    val maxCol get() = cells.keys.maxOfOrNull { col(it) } ?: -1
    fun width(c: Int) = colWidth[c] ?: 10f

    fun insertRows(at: Int, n: Int) = move({ r, c -> if (r >= at) (r + n) to c else r to c }) { s -> Formula.adjust(s, at, n, true) }
    fun deleteRows(at: Int, n: Int) { cells.keys.filter { row(it) in at until at + n }.forEach { cells.remove(it) }; move({ r, c -> if (r >= at + n) (r - n) to c else r to c }) { s -> Formula.adjust(s, at, -n, true) } }
    fun insertCols(at: Int, n: Int) = move({ r, c -> if (c >= at) r to (c + n) else r to c }) { s -> Formula.adjust(s, at, n, false) }
    fun deleteCols(at: Int, n: Int) { cells.keys.filter { col(it) in at until at + n }.forEach { cells.remove(it) }; move({ r, c -> if (c >= at + n) r to (c - n) else r to c }) { s -> Formula.adjust(s, at, -n, false) } }

    private fun move(map: (Int, Int) -> Pair<Int, Int>, fix: (String) -> String) {
        val old = HashMap(cells); cells.clear()
        for ((k, cell) in old) {
            val (r, c) = map(row(k), col(k))
            if (cell.isFormula) cell.input = fix(cell.input)
            cells[key(r, c)] = cell
        }
    }
}

class Book {
    val sheets = ArrayList<Sheet>()
    fun sheet(name: String?) = sheets.firstOrNull { it.name.equals(name, true) }

    /** work out every formula again (cycles become #REF!) */
    fun recalc() {
        val done = HashSet<Pair<Sheet, Long>>(); val busy = HashSet<Pair<Sheet, Long>>()
        fun calc(sh: Sheet, k: Long): Any? {
            val cell = sh.cells[k] ?: return null
            if (!cell.isFormula) return cell.value
            val id = sh to k
            if (id in done) return cell.value
            if (id in busy) return Err("#REF!")
            busy.add(id)
            cell.value = Formula.eval(cell.input, object : Formula.Source {
                override fun value(sheet: String?, r: Int, c: Int): Any? { val s = sheet(sheet) ?: sh; return calc(s, Sheet.key(r, c)) }
                override fun hasSheet(name: String) = sheet(name) != null
            }, sh.name)
            busy.remove(id); done.add(id)
            return cell.value
        }
        for (sh in sheets) {
            for ((_, cell) in sh.cells) if (!cell.isFormula) cell.value = parseInput(cell.input)
        }
        for (sh in sheets) for (k in sh.cells.keys.toList()) calc(sh, k)
    }

    /** what typing turns into: a number, TRUE/FALSE, a date, or text */
    fun parseInput(s: String): Any? {
        if (s.isEmpty()) return null
        if (s.startsWith("'")) return s.drop(1)
        val t = s.trim()
        if (t.equals("TRUE", true)) return true
        if (t.equals("FALSE", true)) return false
        val n = Formula.num(t)
        return if (n is Double && !t.contains(' ')) n else s
    }
}

/** number formats: the common Excel codes (unit-tested) */
object NumFmt {
    val CHOICES = linkedMapOf("General" to "General", "Number (1,234.56)" to "#,##0.00", "Whole number" to "0", "Percent" to "0%",
        "Percent 0.00%" to "0.00%", "Euro" to "#,##0.00 €", "Dollar" to "$#,##0.00", "Date (31.12.2026)" to "dd.mm.yyyy",
        "Date (2026-12-31)" to "yyyy-mm-dd", "Time (13:45)" to "hh:mm", "Text" to "@")

    fun isDate(f: String) = Regex("[dy]", RegexOption.IGNORE_CASE).containsMatchIn(f.replace(Regex("\"[^\"]*\""), "")) ||
        (f.contains("h", true) && f.contains("m", true) && !f.contains("0"))

    fun format(v: Double, fmt: String): String {
        val f = fmt.split(';').let { parts -> if (v < 0 && parts.size > 1) parts[1] else parts[0] }
        if (f.isEmpty() || f.equals("General", true) || f == "@") return Formula.fmtNum(v)
        if (isDate(f)) return date(v, f)
        val pct = f.contains('%')
        var x = if (pct) v * 100 else v
        if (v < 0 && fmt.contains(';')) x = abs(x)
        val core = Regex("[#0,.]+").find(f)?.value ?: return f
        val decimals = core.substringAfter('.', "").count { it == '0' || it == '#' }
        val group = core.contains(',')
        val sym = java.text.DecimalFormatSymbols(Locale.ROOT)
        val pattern = (if (group) "#,##0" else "0") + (if (decimals > 0) "." + "0".repeat(decimals) else "")
        val df = java.text.DecimalFormat(pattern, sym).apply { roundingMode = java.math.RoundingMode.HALF_UP }
        val body = df.format(x)
        return f.replaceFirst(core, body).replace("\"", "").replace("\\", "")
    }

    private fun date(v: Double, f: String): String {
        val d = Formula.date(v)
        val secs = Math.round((v - floor(v)) * 86400).toInt()
        val h = secs / 3600; val mi = secs / 60 % 60; val s = secs % 60
        var out = f.replace(Regex("\\[|]"), "")
        val months = arrayOf("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
        out = out.replace(Regex("yyyy|YYYY"), "%04d".format(d.year)).replace(Regex("yy|YY"), "%02d".format(d.year % 100))
        out = out.replace(Regex("(?i)hh"), "%02d".format(h)).replace(Regex("(?i)ss"), "%02d".format(s))
        out = out.replace(Regex("(?<=:)mm|mm(?=:)"), "%02d".format(mi))
        out = out.replace("mmm", months[d.monthValue - 1]).replace(Regex("(?i)mm"), "%02d".format(d.monthValue)).replace(Regex("(?i)(?<![a-z])m(?![a-z])"), d.monthValue.toString())
        out = out.replace(Regex("(?i)dd"), "%02d".format(d.dayOfMonth)).replace(Regex("(?i)(?<![a-z])d(?![a-z])"), d.dayOfMonth.toString())
        return out.replace("\"", "")
    }

    /** what a cell shows */
    fun show(cell: Cell): String = when (val v = cell.value) {
        null -> ""
        is Double -> format(v, cell.style.fmt)
        is Boolean -> if (v) "TRUE" else "FALSE"
        else -> v.toString()
    }
}
