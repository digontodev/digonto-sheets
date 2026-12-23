package dev.digonto.sheets

import org.junit.Assert.assertEquals
import org.junit.Assert.assertTrue
import org.junit.Test

class SheetsTest {
    private fun book(vararg cells: Pair<String, String>): Book {
        val b = Book(); val s = Sheet("Sheet1"); b.sheets.add(s)
        for ((ref, v) in cells) { val (r, c) = Formula.parseCell(ref)!!; s.cell(r, c).input = v }
        b.recalc(); return b
    }
    private fun Book.v(ref: String): Any? { val (r, c) = Formula.parseCell(ref)!!; return sheets[0].get(r, c)?.value }

    @Test fun arithmetic() {
        val b = book("A1" to "2", "A2" to "3", "A3" to "=A1*A2+1", "A4" to "=(A1+A2)^2", "A5" to "=10%", "A6" to "=1/0", "A7" to "=\"a\"&A1")
        assertEquals(7.0, b.v("A3")); assertEquals(25.0, b.v("A4")); assertEquals(0.1, b.v("A5")); assertEquals(Err("#DIV/0!"), b.v("A6")); assertEquals("a2", b.v("A7"))
    }

    @Test fun functions() {
        val b = book("A1" to "1", "A2" to "2", "A3" to "3", "A4" to "hello",
            "B1" to "=SUM(A1:A4)", "B2" to "=AVERAGE(A1:A3)", "B3" to "=IF(A1>0,\"yes\",\"no\")", "B4" to "=COUNTIF(A1:A3,\">1\")",
            "B5" to "=SUMIF(A1:A3,\"<3\")", "B6" to "=ROUND(2.345,2)", "B7" to "=UPPER(A4)", "B8" to "=IFERROR(1/0,\"x\")", "B9" to "=MAX(A1:A3)-MIN(A1:A3)")
        assertEquals(6.0, b.v("B1")); assertEquals(2.0, b.v("B2")); assertEquals("yes", b.v("B3")); assertEquals(2.0, b.v("B4"))
        assertEquals(3.0, b.v("B5")); assertEquals(2.35, b.v("B6") as Double, 1e-9); assertEquals("HELLO", b.v("B7")); assertEquals("x", b.v("B8")); assertEquals(2.0, b.v("B9"))
    }

    @Test fun lookups() {
        val b = book("A1" to "apple", "B1" to "1.5", "A2" to "pear", "B2" to "2", "C1" to "=VLOOKUP(\"pear\",A1:B2,2,FALSE)", "C2" to "=INDEX(B1:B2,MATCH(\"apple\",A1:A2,0))")
        assertEquals(2.0, b.v("C1")); assertEquals(1.5, b.v("C2"))
    }

    @Test fun chainAndCycle() {
        val b = book("A1" to "=A2+1", "A2" to "=A3+1", "A3" to "5", "B1" to "=B2", "B2" to "=B1")
        assertEquals(7.0, b.v("A1")); assertEquals(Err("#REF!"), b.v("B1"))
    }

    @Test fun shiftAndAdjust() {
        assertEquals("=A2+\$B\$1+C\$2", Formula.shift("=A1+\$B\$1+C\$2", 1, 0))
        assertEquals("=SUM(B1:B3)", Formula.shift("=SUM(A1:A3)", 0, 1))
        assertEquals("=A1+A4", Formula.adjust("=A1+A3", 1, 1, true))
        assertEquals("=A1+#REF!", Formula.adjust("=A1+A3", 2, -1, true))
    }

    @Test fun formats() {
        assertEquals("1,234.50", NumFmt.format(1234.5, "#,##0.00"))
        assertEquals("12%", NumFmt.format(0.123, "0%"))
        assertEquals("1,234.50 €", NumFmt.format(1234.5, "#,##0.00 €"))
        assertEquals("31.12.2026", NumFmt.format(Formula.serial(java.time.LocalDate.of(2026, 12, 31)), "dd.mm.yyyy"))
        assertEquals("0.5", Formula.fmtNum(0.5))
    }

    @Test fun xlsxRoundTrip() {
        val b = book("A1" to "Name", "B1" to "Price", "A2" to "Tea", "B2" to "2.5", "B3" to "=SUM(B2:B2)*2")
        b.sheets[0].cell(0, 0).style = Style(bold = true, align = "center", fill = "FFB05A")
        b.sheets[0].cell(1, 1).style = Style(fmt = "#,##0.00 €")
        val back = Xlsx.read(Xlsx.write(b))
        val s = back.sheets[0]
        assertEquals("Name", s.get(0, 0)!!.value); assertTrue(s.get(0, 0)!!.style.bold); assertEquals("center", s.get(0, 0)!!.style.align); assertEquals("FFB05A", s.get(0, 0)!!.style.fill)
        assertEquals("#,##0.00 €", s.get(1, 1)!!.style.fmt)
        assertEquals("=SUM(B2:B2)*2", s.get(2, 1)!!.input); assertEquals(5.0, s.get(2, 1)!!.value)
    }

    @Test fun csv() {
        val b = Xlsx.readCsv("a;b\n1;\"x;y\"\n")
        assertEquals("x;y", b.sheets[0].get(1, 1)!!.value); assertEquals(1.0, b.sheets[0].get(1, 0)!!.value)
        assertEquals("a,b\r\n1,x;y\r\n", Xlsx.writeCsv(b.sheets[0]))
    }
}
