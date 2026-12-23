package dev.digonto.sheets

import java.time.LocalDate
import java.time.LocalDateTime
import java.time.temporal.ChronoUnit
import kotlin.math.abs
import kotlin.math.floor
import kotlin.math.pow
import kotlin.math.sqrt

/** a spreadsheet error value (#DIV/0!, #VALUE!, ...) */
data class Err(val code: String) { override fun toString() = code }

/** a block of values from a range (rows x cols) */
class Area(val rows: Int, val cols: Int, val v: List<Any?>) { operator fun get(r: Int, c: Int) = v[r * cols + c] }

/**
 * Formulas like the desktop app (sheetkit/formula.py): numbers, text, TRUE/FALSE, A1 refs, ranges, Sheet!A1, + - * / ^ & % and
 * comparisons, and the functions people use most. Values: Double, String, Boolean, Err, null (empty). Plain Kotlin: unit-tested.
 */
object Formula {
    fun colName(c: Int): String { var n = c + 1; val sb = StringBuilder(); while (n > 0) { val m = (n - 1) % 26; sb.insert(0, 'A' + m); n = (n - 1) / 26 }; return sb.toString() }
    fun colIndex(s: String): Int = s.uppercase().fold(0) { a, ch -> a * 26 + (ch - 'A' + 1) } - 1
    fun cellName(r: Int, c: Int) = colName(c) + (r + 1)
    fun parseCell(s: String): Pair<Int, Int>? {
        val m = Regex("^\\$?([A-Za-z]{1,3})\\$?(\\d+)$").find(s.trim()) ?: return null
        return (m.groupValues[2].toInt() - 1) to colIndex(m.groupValues[1])
    }

    /** where formulas read values from */
    interface Source {
        fun value(sheet: String?, r: Int, c: Int): Any?
        fun hasSheet(name: String): Boolean = true
    }

    // ---------------------------------------------------------------- tokens and parser
    private sealed class T
    private data class Num(val v: Double) : T()
    private data class Str(val v: String) : T()
    private data class Id(val v: String) : T()          // names, refs, functions, TRUE/FALSE
    private data class Op(val v: String) : T()

    private fun lex(s: String): List<T> {
        val out = ArrayList<T>(); var i = 0
        while (i < s.length) {
            val c = s[i]
            when {
                c.isWhitespace() -> i++
                c.isDigit() || (c == '.' && i + 1 < s.length && s[i + 1].isDigit()) -> {
                    val m = Regex("^\\d*\\.?\\d+(?:[eE][+-]?\\d+)?|^\\d+\\.").find(s.substring(i))!!
                    out.add(Num(m.value.toDouble())); i += m.value.length
                }
                c == '"' -> {
                    val sb = StringBuilder(); i++
                    while (i < s.length) { if (s[i] == '"') { if (i + 1 < s.length && s[i + 1] == '"') { sb.append('"'); i += 2; continue }; break }; sb.append(s[i]); i++ }
                    i++; out.add(Str(sb.toString()))
                }
                c == '\'' -> {   // 'Sheet name'!A1
                    val e = s.indexOf('\'', i + 1).let { if (it < 0) s.length else it }
                    val name = s.substring(i + 1, e); i = e + 1
                    val m = Regex("^!\\$?[A-Za-z]{1,3}\\$?\\d+(?::\\$?[A-Za-z]{1,3}\\$?\\d+)?").find(s.substring(i))
                    if (m != null) { out.add(Id("'$name'" + m.value)); i += m.value.length } else out.add(Id(name))
                }
                c.isLetter() || c == '_' || c == '$' -> {
                    val m = Regex("^[A-Za-z_\\$][A-Za-z0-9_.\\$]*(?:![A-Za-z_\\$][A-Za-z0-9_\\$]*)?(?::\\$?[A-Za-z]{1,3}\\$?\\d+)?").find(s.substring(i))!!
                    out.add(Id(m.value)); i += m.value.length
                }
                else -> {
                    val two = if (i + 1 < s.length) s.substring(i, i + 2) else ""
                    if (two in setOf("<=", ">=", "<>")) { out.add(Op(two)); i += 2 } else { out.add(Op(c.toString())); i++ }
                }
            }
        }
        return out
    }

    sealed class Node
    class NVal(val v: Any?) : Node()
    class NRef(val sheet: String?, val r1: Int, val c1: Int, val r2: Int, val c2: Int, val range: Boolean) : Node()
    class NBin(val op: String, val a: Node, val b: Node) : Node()
    class NUn(val op: String, val a: Node) : Node()
    class NCall(val name: String, val args: List<Node>) : Node()

    private class P(val t: List<T>) {
        var i = 0
        fun peek() = t.getOrNull(i)
        fun next() = t[i++]
        fun isOp(s: String) = (peek() as? Op)?.v == s
        fun expect(s: String) { if (!isOp(s)) throw IllegalArgumentException("expected $s"); i++ }

        fun expr(): Node = cmp()
        private fun cmp(): Node { var a = concat(); while (peek() is Op && (peek() as Op).v in setOf("=", "<>", "<", ">", "<=", ">=")) { val o = (next() as Op).v; a = NBin(o, a, concat()) }; return a }
        private fun concat(): Node { var a = add(); while (isOp("&")) { next(); a = NBin("&", a, add()) }; return a }
        private fun add(): Node { var a = mul(); while (isOp("+") || isOp("-")) { val o = (next() as Op).v; a = NBin(o, a, mul()) }; return a }
        private fun mul(): Node { var a = pow(); while (isOp("*") || isOp("/")) { val o = (next() as Op).v; a = NBin(o, a, pow()) }; return a }
        private fun pow(): Node { var a = unary(); while (isOp("^")) { next(); a = NBin("^", a, unary()) }; return a }
        private fun unary(): Node {
            if (isOp("-")) { next(); return NUn("-", unary()) }
            if (isOp("+")) { next(); return unary() }
            var a = atom()
            while (isOp("%")) { next(); a = NBin("/", a, NVal(100.0)) }
            return a
        }
        private fun atom(): Node {
            val tk = next()
            return when (tk) {
                is Num -> NVal(tk.v)
                is Str -> NVal(tk.v)
                is Op -> if (tk.v == "(") { val e = expr(); expect(")"); e } else throw IllegalArgumentException("unexpected ${tk.v}")
                is Id -> {
                    val up = tk.v.uppercase()
                    if (isOp("(")) {
                        next(); val args = ArrayList<Node>()
                        if (!isOp(")")) { while (true) { args.add(if (isOp(",") || isOp(";") || isOp(")")) NVal(null) else expr()); if (isOp(",") || isOp(";")) next() else break } }
                        expect(")")
                        NCall(up, args)
                    } else if (up == "TRUE") NVal(true) else if (up == "FALSE") NVal(false)
                    else ref(tk.v) ?: NVal(Err("#NAME?"))
                }
            }
        }
        private fun ref(s: String): Node? {
            var sheet: String? = null; var rest = s
            if ('!' in s) { sheet = s.substringBeforeLast('!').trim('\''); rest = s.substringAfterLast('!') }
            val parts = rest.split(':')
            val a = parseCell(parts[0]) ?: return null
            val b = if (parts.size > 1) parseCell(parts[1]) ?: return null else a
            return NRef(sheet, minOf(a.first, b.first), minOf(a.second, b.second), maxOf(a.first, b.first), maxOf(a.second, b.second), parts.size > 1)
        }
    }

    fun parse(src: String): Node {
        val p = P(lex(src.removePrefix("=")))
        val n = p.expr()
        if (p.peek() != null) throw IllegalArgumentException("unexpected text")
        return n
    }

    // ---------------------------------------------------------------- evaluation
    fun eval(src: String, ctx: Source, home: String? = null): Any? = try {
        val v = ev(parse(src), ctx, home)
        when (v) { is Area -> v[0, 0] ?: 0.0; null -> 0.0; else -> v }
    } catch (e: StackOverflowError) { Err("#REF!") } catch (e: IllegalArgumentException) { Err("#ERROR!") }

    private fun ev(n: Node, ctx: Source, home: String?): Any? = when (n) {
        is NVal -> n.v
        is NRef -> {
            val sh = n.sheet ?: home
            if (n.sheet != null && !ctx.hasSheet(n.sheet)) Err("#REF!")
            else if (!n.range) ctx.value(sh, n.r1, n.c1)
            else { val rows = n.r2 - n.r1 + 1; val cols = n.c2 - n.c1 + 1
                   Area(rows, cols, (0 until rows * cols).map { ctx.value(sh, n.r1 + it / cols, n.c1 + it % cols) }) }
        }
        is NUn -> { val v = scalar(ev(n.a, ctx, home)); if (v is Err) v else num(v).let { if (it is Err) it else -(it as Double) } }
        is NBin -> bin(n.op, scalar(ev(n.a, ctx, home)), scalar(ev(n.b, ctx, home)))
        is NCall -> call(n.name, n.args, ctx, home)
    }

    private fun scalar(v: Any?): Any? = if (v is Area) (if (v.rows == 1 && v.cols == 1) v[0, 0] else Err("#VALUE!")) else v

    fun num(v: Any?): Any = when (v) {
        null -> 0.0
        is Double -> v
        is Boolean -> if (v) 1.0 else 0.0
        is Err -> v
        is String -> v.trim().let { s ->
            if (s.isEmpty()) 0.0
            else s.removeSuffix("%").replace(",", "").toDoubleOrNull()?.let { if (s.endsWith("%")) it / 100 else it }
                ?: dateSerial(s) ?: Err("#VALUE!")
        }
        else -> Err("#VALUE!")
    }

    fun text(v: Any?): String = when (v) {
        null -> ""
        is Double -> fmtNum(v)
        is Boolean -> if (v) "TRUE" else "FALSE"
        else -> v.toString()
    }

    fun fmtNum(d: Double): String {
        if (d.isNaN() || d.isInfinite()) return "#NUM!"
        if (d == floor(d) && abs(d) < 1e15) return d.toLong().toString()
        val s = "%.10g".format(java.util.Locale.ROOT, d).let { if ('e' in it) it else it.trimEnd('0').trimEnd('.') }
        return s
    }

    private fun bool(v: Any?): Any = when (v) {
        null -> false; is Boolean -> v; is Double -> v != 0.0; is Err -> v
        is String -> when (v.uppercase()) { "TRUE" -> true; "FALSE" -> false; else -> Err("#VALUE!") }
        else -> Err("#VALUE!")
    }

    private fun compare(a: Any?, b: Any?): Int {
        val x = a ?: (if (b is String) "" else if (b is Boolean) false else 0.0)
        val y = b ?: (if (a is String) "" else if (a is Boolean) false else 0.0)
        fun rank(v: Any) = when (v) { is Double -> 0; is String -> 1; is Boolean -> 2; else -> 3 }
        if (rank(x) != rank(y)) return rank(x).compareTo(rank(y))
        return when (x) { is Double -> x.compareTo(y as Double); is String -> x.lowercase().compareTo((y as String).lowercase()); is Boolean -> x.compareTo(y as Boolean); else -> 0 }
    }

    private fun bin(op: String, a: Any?, b: Any?): Any? {
        if (a is Err) return a; if (b is Err) return b
        if (op == "&") return text(a) + text(b)
        if (op in setOf("=", "<>", "<", ">", "<=", ">=")) {
            val c = compare(a, b)
            return when (op) { "=" -> c == 0; "<>" -> c != 0; "<" -> c < 0; ">" -> c > 0; "<=" -> c <= 0; else -> c >= 0 }
        }
        val x = num(a); val y = num(b)
        if (x is Err) return x; if (y is Err) return y
        x as Double; y as Double
        return when (op) {
            "+" -> x + y; "-" -> x - y; "*" -> x * y
            "/" -> if (y == 0.0) Err("#DIV/0!") else x / y
            "^" -> x.pow(y).let { if (it.isNaN()) Err("#NUM!") else it }
            else -> Err("#ERROR!")
        }
    }

    /** every value in the arguments (ranges opened up) */
    private fun flat(args: List<Any?>): List<Any?> = args.flatMap { if (it is Area) it.v else listOf(it) }

    /** numbers for SUM/AVERAGE...: in ranges only real numbers count, typed arguments are converted */
    private fun nums(args: List<Any?>): Any {
        val out = ArrayList<Double>()
        for (a in args) {
            if (a is Area) { for (v in a.v) { if (v is Err) return v; if (v is Double) out.add(v) } }
            else { val n = num(a); if (n is Err) return n; out.add(n as Double) }
        }
        return out
    }

    private fun crit(c: Any?): (Any?) -> Boolean {
        if (c !is String) return { v -> compare(v, c) == 0 }
        val m = Regex("^(<=|>=|<>|<|>|=)?(.*)$").find(c)!!
        val op = m.groupValues[1]; val rhsText = m.groupValues[2]
        val rhs: Any? = rhsText.toDoubleOrNull() ?: rhsText
        if (rhs is String && (op == "" || op == "=" || op == "<>") && ('*' in rhs || '?' in rhs)) {
            val rx = Regex("^" + Regex.escape(rhs).replace("\\*", "\\E.*\\Q").replace("?", "\\E.\\Q") + "$", RegexOption.IGNORE_CASE)
            return { v -> rx.matches(text(v)) == (op != "<>") }
        }
        return { v ->
            if (rhs is Double && v !is Double && op != "<>") false
            else { val k = compare(v, rhs); when (op) { "<" -> k < 0; ">" -> k > 0; "<=" -> k <= 0; ">=" -> k >= 0; "<>" -> k != 0; else -> k == 0 } }
        }
    }

    private val EPOCH = LocalDate.of(1899, 12, 30)
    fun serial(d: LocalDate) = ChronoUnit.DAYS.between(EPOCH, d).toDouble()
    fun date(serial: Double): LocalDate = EPOCH.plusDays(floor(serial).toLong())
    private fun dateSerial(s: String): Double? {
        Regex("^(\\d{4})-(\\d{1,2})-(\\d{1,2})$").find(s)?.let { val (y, m, d) = it.destructured; return runCatching { serial(LocalDate.of(y.toInt(), m.toInt(), d.toInt())) }.getOrNull() }
        Regex("^(\\d{1,2})[./](\\d{1,2})[./](\\d{4})$").find(s)?.let { val (d, m, y) = it.destructured; return runCatching { serial(LocalDate.of(y.toInt(), m.toInt(), d.toInt())) }.getOrNull() }
        return null
    }

    private fun roundTo(x: Double, d: Int, mode: Int): Double {
        val f = 10.0.pow(d)
        val v = x * f
        val r = when (mode) { 0 -> (if (v >= 0) floor(v + 0.5 + 1e-9) else -floor(-v + 0.5 + 1e-9)); 1 -> (if (v >= 0) kotlin.math.ceil(v - 1e-9) else -kotlin.math.ceil(-v - 1e-9)); else -> (if (v >= 0) floor(v + 1e-9) else -floor(-v + 1e-9)) }
        return r / f
    }

    private fun call(name: String, argNodes: List<Node>, ctx: Source, home: String?): Any? {
        // the lazy ones first
        when (name) {
            "IF" -> {
                val c = bool(scalar(ev(argNodes.getOrNull(0) ?: return Err("#N/A"), ctx, home)))
                if (c is Err) return c
                return if (c == true) argNodes.getOrNull(1)?.let { ev(it, ctx, home) } ?: true else argNodes.getOrNull(2)?.let { ev(it, ctx, home) } ?: false
            }
            "IFERROR" -> { val v = scalar(ev(argNodes[0], ctx, home)); return if (v is Err) argNodes.getOrNull(1)?.let { ev(it, ctx, home) } ?: 0.0 else v }
            "IFNA" -> { val v = scalar(ev(argNodes[0], ctx, home)); return if (v == Err("#N/A")) argNodes.getOrNull(1)?.let { ev(it, ctx, home) } ?: 0.0 else v }
        }
        val a = argNodes.map { ev(it, ctx, home) }
        fun s(i: Int) = scalar(a.getOrNull(i))
        fun n(i: Int): Any = num(s(i))
        fun d(i: Int, def: Double = 0.0): Double = if (i >= a.size || a[i] == null && argNodes[i] is NVal) def else (n(i) as? Double ?: throw ErrBox(n(i) as Err))
        fun t(i: Int) = text(s(i)).also { if (s(i) is Err) throw ErrBox(s(i) as Err) }
        return try { when (name) {
            "SUM" -> (nums(a) as? List<*>)?.sumOf { it as Double } ?: nums(a)
            "PRODUCT" -> (nums(a) as? List<*>)?.fold(1.0) { x, y -> x * (y as Double) } ?: nums(a)
            "AVERAGE" -> (nums(a) as? List<*>)?.let { if (it.isEmpty()) Err("#DIV/0!") else it.sumOf { x -> x as Double } / it.size } ?: nums(a)
            "MIN" -> (nums(a) as? List<*>)?.let { if (it.isEmpty()) 0.0 else it.minOf { x -> x as Double } } ?: nums(a)
            "MAX" -> (nums(a) as? List<*>)?.let { if (it.isEmpty()) 0.0 else it.maxOf { x -> x as Double } } ?: nums(a)
            "MEDIAN" -> (nums(a) as? List<*>)?.map { it as Double }?.sorted()?.let { if (it.isEmpty()) Err("#NUM!") else if (it.size % 2 == 1) it[it.size / 2] else (it[it.size / 2 - 1] + it[it.size / 2]) / 2 } ?: nums(a)
            "COUNT" -> flat(a).count { it is Double }.toDouble()
            "COUNTA" -> flat(a).count { it != null && it != "" }.toDouble()
            "COUNTBLANK" -> flat(a).count { it == null || it == "" }.toDouble()
            "ABS" -> abs(d(0)); "INT" -> floor(d(0)); "SQRT" -> d(0).let { if (it < 0) Err("#NUM!") else sqrt(it) }
            "MOD" -> d(1).let { y -> if (y == 0.0) Err("#DIV/0!") else d(0) - y * floor(d(0) / y) }
            "POWER" -> d(0).pow(d(1))
            "ROUND" -> roundTo(d(0), d(1).toInt(), 0); "ROUNDUP" -> roundTo(d(0), d(1).toInt(), 1); "ROUNDDOWN", "TRUNC" -> roundTo(d(0), d(1).toInt(), 2)
            "PI" -> Math.PI
            "AND" -> flat(a).filter { it != null }.map { bool(it) }.let { l -> l.firstOrNull { it is Err } ?: l.all { it == true } }
            "OR" -> flat(a).filter { it != null }.map { bool(it) }.let { l -> l.firstOrNull { it is Err } ?: l.any { it == true } }
            "NOT" -> bool(s(0)).let { if (it is Err) it else !(it as Boolean) }
            "TRUE" -> true; "FALSE" -> false
            "CONCAT", "CONCATENATE" -> flat(a).joinToString("") { if (it is Err) throw ErrBox(it); text(it) }
            "TEXTJOIN" -> { val sep = t(0); val skip = bool(s(1)) == true; flat(a.drop(2)).filter { !skip || (it != null && it != "") }.joinToString(sep) { text(it) } }
            "LEN" -> t(0).length.toDouble()
            "LEFT" -> t(0).take(d(1, 1.0).toInt()); "RIGHT" -> t(0).takeLast(d(1, 1.0).toInt())
            "MID" -> t(0).drop(d(1).toInt() - 1).take(d(2).toInt())
            "UPPER" -> t(0).uppercase(); "LOWER" -> t(0).lowercase()
            "PROPER" -> t(0).lowercase().split(" ").joinToString(" ") { it.replaceFirstChar { c -> c.uppercase() } }
            "TRIM" -> t(0).trim().replace(Regex(" +"), " ")
            "SUBSTITUTE" -> t(0).replace(t(1), t(2))
            "REPT" -> t(0).repeat(d(1).toInt().coerceAtLeast(0))
            "FIND" -> t(1).indexOf(t(0), d(2, 1.0).toInt() - 1).let { if (it < 0) Err("#VALUE!") else (it + 1).toDouble() }
            "SEARCH" -> t(1).lowercase().indexOf(t(0).lowercase(), d(2, 1.0).toInt() - 1).let { if (it < 0) Err("#VALUE!") else (it + 1).toDouble() }
            "VALUE" -> num(t(0))
            "TEXT" -> NumFmt.format(n(0) as? Double ?: return n(0), t(1))
            "TODAY" -> serial(LocalDate.now())
            "NOW" -> LocalDateTime.now().let { serial(it.toLocalDate()) + it.toLocalTime().toSecondOfDay() / 86400.0 }
            "DATE" -> serial(LocalDate.of(d(0).toInt(), 1, 1).plusMonths(d(1).toLong() - 1).plusDays(d(2).toLong() - 1))
            "YEAR" -> date(d(0)).year.toDouble(); "MONTH" -> date(d(0)).monthValue.toDouble(); "DAY" -> date(d(0)).dayOfMonth.toDouble()
            "WEEKDAY" -> (date(d(0)).dayOfWeek.value % 7 + 1).toDouble()
            "DAYS" -> d(0) - d(1)
            "EDATE" -> serial(date(d(0)).plusMonths(d(1).toLong()))
            "SUMIF", "COUNTIF", "AVERAGEIF" -> {
                val range = a[0] as? Area ?: Area(1, 1, listOf(a[0])); val p = crit(s(1))
                val sum = (a.getOrNull(2) as? Area) ?: range
                val hits = range.v.indices.filter { p(range.v[it]) }
                when (name) {
                    "COUNTIF" -> hits.size.toDouble()
                    "SUMIF" -> hits.sumOf { (sum.v.getOrNull(it) as? Double) ?: 0.0 }
                    else -> hits.mapNotNull { sum.v.getOrNull(it) as? Double }.let { if (it.isEmpty()) Err("#DIV/0!") else it.average() }
                }
            }
            "SUMIFS", "COUNTIFS" -> {
                val off = if (name == "SUMIFS") 1 else 0
                val first = a[off] as? Area ?: return Err("#VALUE!")
                val ok = BooleanArray(first.v.size) { true }
                var i = off
                while (i + 1 < a.size) { val r = a[i] as? Area ?: return Err("#VALUE!"); val p = crit(s(i + 1)); for (k in ok.indices) if (!p(r.v.getOrNull(k))) ok[k] = false; i += 2 }
                if (name == "COUNTIFS") ok.count { it }.toDouble() else { val sr = a[0] as Area; ok.indices.filter { ok[it] }.sumOf { (sr.v.getOrNull(it) as? Double) ?: 0.0 } }
            }
            "VLOOKUP", "HLOOKUP" -> {
                val key = s(0); val tab = a[1] as? Area ?: return Err("#N/A"); val idx = d(2).toInt() - 1
                val approx = a.size < 4 || bool(s(3)) == true
                val v = name == "VLOOKUP"
                val count = if (v) tab.rows else tab.cols
                if (idx < 0 || idx >= (if (v) tab.cols else tab.rows)) return Err("#REF!")
                fun keyAt(i: Int) = if (v) tab[i, 0] else tab[0, i]
                fun valAt(i: Int) = if (v) tab[i, idx] else tab[idx, i]
                if (!approx) { (0 until count).firstOrNull { crit(key)(keyAt(it)) }?.let { valAt(it) } ?: Err("#N/A") }
                else { var best = -1; for (i in 0 until count) { val k = keyAt(i) ?: continue; if (compare(k, key) <= 0) best = i else break }; if (best < 0) Err("#N/A") else valAt(best) }
            }
            "INDEX" -> { val tab = a[0] as? Area ?: return s(0); val r = d(1, 1.0).toInt(); val c = d(2, 1.0).toInt()
                if (tab.rows == 1 && a.size == 2) tab.v.getOrNull(r - 1) ?: Err("#REF!") else if (r in 1..tab.rows && c in 1..tab.cols) tab[r - 1, c - 1] else Err("#REF!") }
            "MATCH" -> { val key = s(0); val tab = a[1] as? Area ?: return Err("#N/A"); val type = d(2, 1.0).toInt()
                when (type) {
                    0 -> tab.v.indexOfFirst { crit(key)(it) }.let { if (it < 0) Err("#N/A") else (it + 1).toDouble() }
                    else -> { var best = -1; for ((i, v) in tab.v.withIndex()) { if (v == null) continue; val k = compare(v, key); if (if (type > 0) k <= 0 else k >= 0) best = i else break }; if (best < 0) Err("#N/A") else (best + 1).toDouble() }
                } }
            "CHOOSE" -> d(0).toInt().let { i -> a.getOrNull(i) ?: Err("#VALUE!") }
            "ISBLANK" -> s(0) == null; "ISNUMBER" -> s(0) is Double; "ISTEXT" -> s(0) is String; "ISERROR" -> s(0) is Err
            "NA" -> Err("#N/A")
            "ROWS" -> ((a[0] as? Area)?.rows ?: 1).toDouble(); "COLUMNS" -> ((a[0] as? Area)?.cols ?: 1).toDouble()
            "PMT" -> { val r = d(0); val nper = d(1); val pv = d(2); if (r == 0.0) -pv / nper else -(pv * r * (1 + r).pow(nper)) / ((1 + r).pow(nper) - 1) }
            else -> Err("#NAME?")
        } } catch (e: ErrBox) { e.err }
    }

    private class ErrBox(val err: Err) : Exception()

    /** the cells a formula reads (for the recalculation order) */
    fun refs(src: String): List<NRef> {
        val out = ArrayList<NRef>()
        fun walk(n: Node) { when (n) { is NRef -> out.add(n); is NBin -> { walk(n.a); walk(n.b) }; is NUn -> walk(n.a); is NCall -> n.args.forEach { walk(it) }; else -> {} } }
        runCatching { walk(parse(src)) }
        return out
    }

    /** move the relative references of a formula by dr rows / dc columns (copy, fill down) */
    fun shift(src: String, dr: Int, dc: Int): String =
        Regex("(?<![A-Za-z0-9_\"'])(\\\$?)([A-Za-z]{1,3})(\\\$?)(\\d+)(?![A-Za-z0-9_(])").replace(src) { m ->
            val (ac, col, ar, row) = m.destructured
            val c = if (ac.isEmpty()) colIndex(col) + dc else colIndex(col)
            val r = if (ar.isEmpty()) row.toInt() - 1 + dr else row.toInt() - 1
            if (c < 0 || r < 0) "#REF!" else ac + colName(c) + ar + (r + 1)
        }

    /** rows (or columns) were inserted (n > 0) or deleted (n < 0) at index `at`: move every reference behind it */
    fun adjust(src: String, at: Int, n: Int, rows: Boolean): String =
        Regex("(?<![A-Za-z0-9_\"'])(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+)(?![A-Za-z0-9_(])").replace(src) { m ->
            val (ac, col, ar, row) = m.destructured
            var c = colIndex(col); var r = row.toInt() - 1
            val pos = if (rows) r else c
            if (n < 0 && pos >= at && pos < at - n) return@replace "#REF!"
            if (pos >= at) { if (rows) r += n else c += n }
            ac + colName(c) + ar + (r + 1)
        }
}
