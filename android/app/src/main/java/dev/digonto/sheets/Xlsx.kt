package dev.digonto.sheets

import org.w3c.dom.Element
import java.io.ByteArrayInputStream
import java.io.ByteArrayOutputStream
import java.util.zip.ZipEntry
import java.util.zip.ZipInputStream
import java.util.zip.ZipOutputStream
import javax.xml.parsers.DocumentBuilderFactory

/** XLSX (read + write, with formulas, bold/italic, alignment, fills and number formats), ODS (read) and CSV. Unit-tested. */
object Xlsx {
    private fun unzip(b: ByteArray): Map<String, ByteArray> {
        val out = HashMap<String, ByteArray>()
        ZipInputStream(ByteArrayInputStream(b)).use { z -> var e = z.nextEntry; while (e != null) { if (!e.isDirectory) out[e.name] = z.readBytes(); e = z.nextEntry } }
        return out
    }
    private fun xml(b: ByteArray) = DocumentBuilderFactory.newInstance().apply { isNamespaceAware = true }.newDocumentBuilder().parse(ByteArrayInputStream(b)).documentElement
    private fun Element.kids(l: String): List<Element> { val o = ArrayList<Element>(); val n = childNodes; for (i in 0 until n.length) { val c = n.item(i); if (c is Element && c.localName == l) o.add(c) }; return o }
    private fun Element.kid(l: String) = kids(l).firstOrNull()
    private fun Element.all(l: String): List<Element> { val n = getElementsByTagNameNS("*", l); return (0 until n.length).map { n.item(it) as Element } }
    fun esc(s: String) = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\"", "&quot;")

    private val BUILTIN = mapOf(0 to "General", 1 to "0", 2 to "0.00", 3 to "#,##0", 4 to "#,##0.00", 9 to "0%", 10 to "0.00%", 14 to "dd.mm.yyyy",
        15 to "d-mmm-yy", 16 to "d-mmm", 17 to "mmm-yy", 18 to "h:mm AM/PM", 20 to "hh:mm", 21 to "hh:mm:ss", 22 to "dd.mm.yyyy hh:mm", 49 to "@")

    fun read(bytes: ByteArray): Book {
        val f = unzip(bytes)
        val wb = xml(f["xl/workbook.xml"] ?: throw IllegalArgumentException("This is not an Excel workbook (.xlsx)."))
        val rels = HashMap<String, String>()
        f["xl/_rels/workbook.xml.rels"]?.let { xml(it).kids("Relationship").forEach { r -> rels[r.getAttribute("Id")] = r.getAttribute("Target") } }
        val shared = f["xl/sharedStrings.xml"]?.let { b -> xml(b).kids("si").map { si -> si.all("t").joinToString("") { it.textContent } } } ?: emptyList()
        val styles = f["xl/styles.xml"]?.let { styles(xml(it)) } ?: emptyList()
        val book = Book()
        for (s in wb.all("sheet")) {
            val name = s.getAttribute("name")
            val rid = s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id").ifEmpty { s.getAttribute("r:id") }
            val target = rels[rid] ?: continue
            val path = if (target.startsWith("/")) target.drop(1) else "xl/" + target.removePrefix("./")
            val data = f[path] ?: continue
            val sh = Sheet(name)
            val root = xml(data)
            root.all("col").forEach { c -> val w = c.getAttribute("width").toFloatOrNull() ?: return@forEach
                for (i in (c.getAttribute("min").toIntOrNull() ?: 1)..(c.getAttribute("max").toIntOrNull() ?: 1).coerceAtMost(200)) sh.colWidth[i - 1] = w }
            root.all("pane").firstOrNull()?.let { p -> if (p.getAttribute("state").startsWith("frozen")) sh.frozenRows = p.getAttribute("ySplit").toDoubleOrNull()?.toInt() ?: 0 }
            for (c in root.all("c")) {
                val (r, col) = Formula.parseCell(c.getAttribute("r")) ?: continue
                val t = c.getAttribute("t")
                val v = c.kid("v")?.textContent
                val fEl = c.kid("f")
                val cell = Cell()
                c.getAttribute("s").toIntOrNull()?.let { cell.style = styles.getOrNull(it) ?: Style() }
                val value: Any? = when (t) {
                    "s" -> v?.toIntOrNull()?.let { shared.getOrNull(it) }
                    "inlineStr" -> c.all("t").joinToString("") { it.textContent }
                    "str" -> v
                    "b" -> v == "1"
                    "e" -> Err(v ?: "#VALUE!")
                    else -> v?.toDoubleOrNull()
                }
                if (fEl != null && fEl.textContent.isNotBlank()) cell.input = "=" + fEl.textContent
                else cell.input = when (value) {
                    null -> ""
                    is Double -> if (NumFmt.isDate(cell.style.fmt)) NumFmt.format(value, if (cell.style.fmt.contains("h")) "yyyy-mm-dd hh:mm" else "yyyy-mm-dd") else Formula.fmtNum(value)
                    is Boolean -> if (value) "TRUE" else "FALSE"
                    is String -> if (value.startsWith("=") || Formula.num(value) is Double) "'$value" else value
                    else -> value.toString()
                }
                cell.value = value
                if (cell.input.isNotEmpty() || cell.style != Style()) sh.cells[Sheet.key(r, col)] = cell
            }
            book.sheets.add(sh)
        }
        if (book.sheets.isEmpty()) book.sheets.add(Sheet("Sheet1"))
        book.recalc()
        return book
    }

    private fun styles(root: Element): List<Style> {
        val fmts = HashMap(BUILTIN)
        root.kid("numFmts")?.kids("numFmt")?.forEach { fmts[it.getAttribute("numFmtId").toInt()] = it.getAttribute("formatCode") }
        val fonts = root.kid("fonts")?.kids("font")?.map { Triple(it.kid("b") != null && it.kid("b")!!.getAttribute("val") != "0", it.kid("i") != null && it.kid("i")!!.getAttribute("val") != "0", it.kid("color")?.getAttribute("rgb")?.takeLast(6) ?: "") } ?: emptyList()
        val fills = root.kid("fills")?.kids("fill")?.map { it.kid("patternFill")?.takeIf { p -> p.getAttribute("patternType") == "solid" }?.kid("fgColor")?.getAttribute("rgb")?.takeLast(6) ?: "" } ?: emptyList()
        return root.kid("cellXfs")?.kids("xf")?.map { x ->
            val font = fonts.getOrNull(x.getAttribute("fontId").toIntOrNull() ?: 0)
            val align = x.kid("alignment")?.getAttribute("horizontal") ?: ""
            Style(font?.first ?: false, font?.second ?: false, if (align in setOf("left", "center", "right")) align else "",
                fmts[x.getAttribute("numFmtId").toIntOrNull() ?: 0] ?: "General", fills.getOrNull(x.getAttribute("fillId").toIntOrNull() ?: 0) ?: "",
                font?.third?.takeIf { it != "000000" } ?: "")
        } ?: emptyList()
    }

    fun write(book: Book): ByteArray {
        val styleList = ArrayList<Style>().apply { add(Style()) }
        fun sid(s: Style): Int { val i = styleList.indexOf(s); if (i >= 0) return i; styleList.add(s); return styleList.size - 1 }
        val sheetsXml = book.sheets.map { sh ->
            val sb = StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">")
            if (sh.frozenRows > 0) sb.append("<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"${sh.frozenRows}\" topLeftCell=\"A${sh.frozenRows + 1}\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView></sheetViews>")
            if (sh.colWidth.isNotEmpty()) { sb.append("<cols>"); sh.colWidth.toSortedMap().forEach { (c, w) -> sb.append("<col min=\"${c + 1}\" max=\"${c + 1}\" width=\"$w\" customWidth=\"1\"/>") }; sb.append("</cols>") }
            sb.append("<sheetData>")
            sh.cells.entries.groupBy { Sheet.row(it.key) }.toSortedMap().forEach { (r, list) ->
                sb.append("<row r=\"${r + 1}\">")
                for ((k, cell) in list.sortedBy { Sheet.col(it.key) }) {
                    val ref = Formula.cellName(r, Sheet.col(k))
                    val s = sid(cell.style).let { if (it == 0) "" else " s=\"$it\"" }
                    val v = cell.value
                    if (cell.isFormula) {
                        val f = "<f>${esc(cell.input.drop(1))}</f>"
                        when (v) {
                            is Double -> sb.append("<c r=\"$ref\"$s>$f<v>${Formula.fmtNum(v)}</v></c>")
                            is Boolean -> sb.append("<c r=\"$ref\"$s t=\"b\">$f<v>${if (v) 1 else 0}</v></c>")
                            is Err -> sb.append("<c r=\"$ref\"$s t=\"e\">$f<v>${esc(v.code)}</v></c>")
                            null -> sb.append("<c r=\"$ref\"$s>$f</c>")
                            else -> sb.append("<c r=\"$ref\"$s t=\"str\">$f<v>${esc(v.toString())}</v></c>")
                        }
                    } else when (v) {
                        null -> if (s.isNotEmpty()) sb.append("<c r=\"$ref\"$s/>")
                        is Double -> sb.append("<c r=\"$ref\"$s><v>${if (v == Math.floor(v) && kotlin.math.abs(v) < 1e15) v.toLong().toString() else v.toString()}</v></c>")
                        is Boolean -> sb.append("<c r=\"$ref\"$s t=\"b\"><v>${if (v) 1 else 0}</v></c>")
                        else -> sb.append("<c r=\"$ref\"$s t=\"inlineStr\"><is><t xml:space=\"preserve\">${esc(v.toString())}</t></is></c>")
                    }
                }
                sb.append("</row>")
            }
            sb.append("</sheetData><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>")
            sb.toString()
        }
        // styles.xml
        val customFmts = LinkedHashMap<String, Int>()
        val fmtIds = styleList.map { st -> BUILTIN.entries.firstOrNull { it.value == st.fmt }?.key ?: customFmts.getOrPut(st.fmt) { 164 + customFmts.size } }
        val fonts = ArrayList<Triple<Boolean, Boolean, String>>().apply { add(Triple(false, false, "")) }
        val fills = ArrayList<String>().apply { add("none"); add("gray125") }
        val xfs = styleList.mapIndexed { i, st ->
            val ft = Triple(st.bold, st.italic, st.color).let { t -> fonts.indexOf(t).takeIf { it >= 0 } ?: run { fonts.add(t); fonts.size - 1 } }
            val fl = if (st.fill.isEmpty()) 0 else fills.indexOf(st.fill).takeIf { it >= 0 } ?: run { fills.add(st.fill); fills.size - 1 }
            "<xf numFmtId=\"${fmtIds[i]}\" fontId=\"$ft\" fillId=\"$fl\" borderId=\"0\" xfId=\"0\"" +
                (if (fmtIds[i] != 0) " applyNumberFormat=\"1\"" else "") + (if (ft != 0) " applyFont=\"1\"" else "") + (if (fl != 0) " applyFill=\"1\"" else "") +
                (if (st.align.isNotEmpty()) " applyAlignment=\"1\"><alignment horizontal=\"${st.align}\"/></xf>" else "/>")
        }
        val stylesXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
            (if (customFmts.isEmpty()) "" else "<numFmts count=\"${customFmts.size}\">" + customFmts.entries.joinToString("") { "<numFmt numFmtId=\"${it.value}\" formatCode=\"${esc(it.key)}\"/>" } + "</numFmts>") +
            "<fonts count=\"${fonts.size}\">" + fonts.joinToString("") { (b, i, c) -> "<font>" + (if (b) "<b/>" else "") + (if (i) "<i/>" else "") + "<sz val=\"11\"/>" + (if (c.isNotEmpty()) "<color rgb=\"FF$c\"/>" else "") + "<name val=\"Calibri\"/></font>" } + "</fonts>" +
            "<fills count=\"${fills.size}\">" + fills.joinToString("") { if (it == "none" || it == "gray125") "<fill><patternFill patternType=\"$it\"/></fill>" else "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF$it\"/><bgColor indexed=\"64\"/></patternFill></fill>" } + "</fills>" +
            "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
            "<cellXfs count=\"${xfs.size}\">" + xfs.joinToString("") + "</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"
        val workbook = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>" +
            book.sheets.mapIndexed { i, s -> "<sheet name=\"${esc(s.name)}\" sheetId=\"${i + 1}\" r:id=\"rId${i + 1}\"/>" }.joinToString("") + "</sheets><calcPr fullCalcOnLoad=\"1\"/></workbook>"
        val wbRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            book.sheets.indices.joinToString("") { "<Relationship Id=\"rId${it + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet${it + 1}.xml\"/>" } +
            "<Relationship Id=\"rIdS\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>"
        val types = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
            "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
            "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
            "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
            book.sheets.indices.joinToString("") { "<Override PartName=\"/xl/worksheets/sheet${it + 1}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" } + "</Types>"
        val rootRels = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"
        val out = ByteArrayOutputStream()
        ZipOutputStream(out).use { z ->
            fun put(n: String, s: String) { z.putNextEntry(ZipEntry(n)); z.write(s.toByteArray()); z.closeEntry() }
            put("[Content_Types].xml", types); put("_rels/.rels", rootRels); put("xl/workbook.xml", workbook); put("xl/_rels/workbook.xml.rels", wbRels)
            put("xl/styles.xml", stylesXml); sheetsXml.forEachIndexed { i, s -> put("xl/worksheets/sheet${i + 1}.xml", s) }
        }
        return out.toByteArray()
    }

    // ---------------------------------------------------------------- ODS (read)
    fun readOds(bytes: ByteArray): Book {
        val f = unzip(bytes)
        val root = xml(f["content.xml"] ?: throw IllegalArgumentException("This is not an OpenDocument spreadsheet (.ods)."))
        val book = Book()
        for (t in root.all("table")) {
            val sh = Sheet(t.getAttribute("table:name").ifEmpty { "Sheet${book.sheets.size + 1}" })
            var r = 0
            for (row in t.all("table-row")) {
                val rr = (row.getAttribute("table:number-rows-repeated").toIntOrNull() ?: 1).coerceAtMost(1000)
                repeat(rr) {
                    var c = 0
                    for (cell in row.kids("table-cell") + row.kids("covered-table-cell")) {
                        val rep = (cell.getAttribute("table:number-columns-repeated").toIntOrNull() ?: 1).coerceAtMost(200)
                        val type = cell.getAttribute("office:value-type")
                        val formula = cell.getAttribute("table:formula").removePrefix("of:").takeIf { it.isNotEmpty() }
                            ?.replace(Regex("\\[\\.([A-Z]+\\d+)(?::\\.([A-Z]+\\d+))?]")) { m -> m.groupValues[1] + (m.groupValues[2].takeIf { it.isNotEmpty() }?.let { ":$it" } ?: "") }?.replace(';', ',')
                        val text = cell.all("p").joinToString("\n") { it.textContent }
                        val input = when {
                            formula != null -> formula.let { if (it.startsWith("=")) it else "=$it" }
                            type == "float" || type == "percentage" || type == "currency" -> cell.getAttribute("office:value")
                            type == "date" -> cell.getAttribute("office:date-value").take(10)
                            type == "boolean" -> cell.getAttribute("office:boolean-value").uppercase()
                            else -> text
                        }
                        if (input.isNotEmpty()) repeat(rep) { i -> sh.cells[Sheet.key(r, c + i)] = Cell(input, if (type == "percentage") Style(fmt = "0.00%") else Style()) }
                        c += rep
                    }
                    r++
                }
            }
            book.sheets.add(sh)
        }
        if (book.sheets.isEmpty()) book.sheets.add(Sheet("Sheet1"))
        book.recalc()
        return book
    }

    // ---------------------------------------------------------------- CSV
    fun readCsv(text: String): Book {
        val firstLine = text.lineSequence().firstOrNull() ?: ""
        val sep = listOf(';', ',', '\t').maxByOrNull { s -> firstLine.count { it == s } } ?: ','
        val sh = Sheet("Sheet1"); var r = 0; var c = 0; val field = StringBuilder(); var quoted = false; var i = 0
        fun end() { if (field.isNotEmpty()) sh.cells[Sheet.key(r, c)] = Cell(field.toString().let { if (it.startsWith("=")) "'$it" else it }); field.clear(); c++ }
        while (i < text.length) {
            val ch = text[i]
            if (quoted) { if (ch == '"') { if (i + 1 < text.length && text[i + 1] == '"') { field.append('"'); i++ } else quoted = false } else field.append(ch) }
            else when (ch) {
                '"' -> quoted = true
                sep -> end()
                '\n' -> { end(); r++; c = 0 }
                '\r' -> {}
                else -> field.append(ch)
            }
            i++
        }
        if (field.isNotEmpty() || c > 0) end()
        return Book().apply { sheets.add(sh); recalc() }
    }

    fun writeCsv(sh: Sheet): String {
        val sb = StringBuilder()
        for (r in 0..sh.maxRow) {
            sb.append((0..sh.maxCol).joinToString(",") { c ->
                val v = sh.get(r, c)?.let { NumFmt.show(it) } ?: ""
                if (v.any { it == ',' || it == '"' || it == '\n' }) "\"" + v.replace("\"", "\"\"") + "\"" else v
            }).append("\r\n")
        }
        return sb.toString()
    }
}
