package dev.digonto.sheets

import android.content.ClipData
import android.content.ClipboardManager
import android.content.Intent
import android.graphics.Color
import android.graphics.drawable.GradientDrawable
import android.net.Uri
import android.os.Bundle
import android.provider.OpenableColumns
import android.view.Gravity
import android.view.KeyEvent
import android.view.inputmethod.EditorInfo
import android.view.inputmethod.InputMethodManager
import android.widget.EditText
import android.widget.FrameLayout
import android.widget.HorizontalScrollView
import android.widget.LinearLayout
import android.widget.TextView
import android.widget.Toast
import androidx.activity.OnBackPressedCallback
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AlertDialog
import androidx.appcompat.app.AppCompatActivity
import androidx.core.content.FileProvider
import androidx.lifecycle.lifecycleScope
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.launch
import kotlinx.coroutines.withContext
import java.io.File

/** one workbook: formula bar, grid, tools and sheet tabs */
class BookActivity : AppCompatActivity() {

    private var book = Book().apply { sheets.add(Sheet("Sheet1")) }
    private var sheetIx = 0
    private val sheet get() = book.sheets[sheetIx]
    private lateinit var grid: GridView
    private lateinit var ref: TextView
    private lateinit var input: EditText
    private lateinit var tabs: LinearLayout
    private lateinit var title: TextView
    private var uri: Uri? = null
    private var name = "Untitled.xlsx"
    private var dirty = false
    private val undo = ArrayDeque<ByteArray>()
    private var afterSave: (() -> Unit)? = null

    private val saveAs = registerForActivityResult(ActivityResultContracts.CreateDocument("*/*")) { u ->
        if (u == null) { afterSave = null; return@registerForActivityResult }
        runCatching { contentResolver.takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION) }
        uri = u; name = nameOf(u).let { if (Files.canWrite(it)) it else "$it.xlsx" }
        save()
    }

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        val root = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL; setBackgroundColor(Dg.PAPER) }
        val bar = header(tr("Untitled"), null) { leave() }
        title = ((bar.getChildAt(1) as LinearLayout).getChildAt(0) as TextView)
        headerAction(bar, tr("Save")) { save() }
        headerAction(bar, "⋯") { more() }
        root.addView(bar)

        // formula bar
        val fb = LinearLayout(this).apply { orientation = LinearLayout.HORIZONTAL; gravity = Gravity.CENTER_VERTICAL; setPadding(dp(8), dp(6), dp(8), dp(6)); setBackgroundColor(Dg.CARD) }
        ref = TextView(this).apply { textSize = 14f; setTextColor(Dg.WINE); setTypeface(typeface, android.graphics.Typeface.BOLD); minWidth = dp(54); gravity = Gravity.CENTER }
        fb.addView(ref)
        input = EditText(this).apply {
            textSize = 15f; setTextColor(Dg.INK); hint = tr("Type a value or =formula"); setHintTextColor(Dg.SOFT); isSingleLine = true
            imeOptions = EditorInfo.IME_ACTION_DONE; inputType = android.text.InputType.TYPE_CLASS_TEXT or android.text.InputType.TYPE_TEXT_FLAG_NO_SUGGESTIONS
            background = GradientDrawable().apply { cornerRadius = dpf(10f); setColor(Dg.PAPER) }
            setPadding(dp(10), dp(8), dp(10), dp(8))
            setOnEditorActionListener { _, a, e -> if (a == EditorInfo.IME_ACTION_DONE || e?.keyCode == KeyEvent.KEYCODE_ENTER) { commit(down = true); true } else false }
        }
        fb.addView(input, LinearLayout.LayoutParams(0, WRAP, 1f))
        fb.addView(TextView(this).apply { text = "✓"; textSize = 20f; setTextColor(Dg.WINE); setPadding(dp(12), 0, dp(6), 0); setOnClickListener { commit(down = false) } })
        root.addView(fb)

        grid = GridView(this).apply {
            onSelect = { showCell() }
            onEdit = { input.requestFocus(); input.setSelection(input.text.length); (getSystemService(INPUT_METHOD_SERVICE) as InputMethodManager).showSoftInput(input, 0) }
        }
        root.addView(grid, LinearLayout.LayoutParams(MATCH, 0, 1f))
        root.addView(tools())
        tabs = LinearLayout(this).apply { orientation = LinearLayout.HORIZONTAL; setPadding(dp(6), dp(4), dp(6), dp(4)) }
        root.addView(HorizontalScrollView(this).apply { addView(tabs); setBackgroundColor(0xFFECE6F3.toInt()) })
        setContentView(root)
        onBackPressedDispatcher.addCallback(this, object : OnBackPressedCallback(true) { override fun handleOnBackPressed() = leave() })

        val u = intent.data
        if (u != null) {
            uri = u; name = nameOf(u); title.text = name
            lifecycleScope.launch {
                val r = withContext(Dispatchers.IO) { runCatching { Files.read(this@BookActivity, u, name) } }
                r.onSuccess { book = it; sheetIx = 0; Files.remember(this@BookActivity, u, name); showSheet() }
                 .onFailure { AlertDialog.Builder(this@BookActivity).setTitle(tr("Cannot open")).setMessage(it.message).setPositiveButton(tr("OK")) { _, _ -> finish() }.show() }
            }
        } else { title.text = tr("New spreadsheet"); showSheet() }
    }

    private fun nameOf(u: Uri): String = runCatching {
        contentResolver.query(u, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { if (it.moveToFirst()) it.getString(0) else null }
    }.getOrNull() ?: "Spreadsheet.xlsx"

    private fun showSheet() {
        grid.sheet = sheet; grid.select(0, 0); drawTabs(); grid.invalidate()
    }

    private fun showCell() {
        val (lo, hi) = grid.selection.let { it.first to it.second }
        ref.text = if (lo == hi) Formula.cellName(lo.first, lo.second) else Formula.cellName(lo.first, lo.second) + ":" + Formula.cellName(hi.first, hi.second)
        input.setText(sheet.get(grid.selR, grid.selC)?.input ?: "")
    }

    private fun snapshot() { undo.addLast(Xlsx.write(book)); if (undo.size > 30) undo.removeFirst() }

    private fun changed() {
        book.recalc(); grid.invalidate()
        if (!dirty) { dirty = true; title.text = "• $name" }
    }

    private fun commit(down: Boolean) {
        val t = input.text.toString()
        val old = sheet.get(grid.selR, grid.selC)?.input ?: ""
        if (t != old) {
            snapshot()
            val c = sheet.cell(grid.selR, grid.selC)
            c.input = t
            if (t.isEmpty() && c.style == Style()) sheet.cells.remove(Sheet.key(grid.selR, grid.selC))
            changed()
        }
        if (down) grid.select(grid.selR + 1, grid.selC) else showCell()
    }

    private fun eachSelected(f: (Int, Int) -> Unit) {
        val (lo, hi) = grid.selection.let { it.first to it.second }
        val rmax = minOf(hi.first, maxOf(sheet.maxRow, lo.first)); val cmax = minOf(hi.second, maxOf(sheet.maxCol, lo.second))
        for (r in lo.first..rmax) for (c in lo.second..cmax) f(r, c)
    }

    private fun restyle(f: (Style) -> Style) { snapshot(); eachSelected { r, c -> sheet.cell(r, c).let { it.style = f(it.style) } }; changed() }

    private fun tools(): HorizontalScrollView {
        val row = LinearLayout(this).apply { orientation = LinearLayout.HORIZONTAL; setPadding(dp(4), dp(2), dp(4), dp(2)) }
        fun b(label: String, go: () -> Unit) = TextView(this).apply {
            text = label; textSize = 15f; gravity = Gravity.CENTER; setTextColor(Color.WHITE); setPadding(dp(13), dp(11), dp(13), dp(11)); setOnClickListener { go() }
        }.also { row.addView(it) }
        b("↶") { undo.removeLastOrNull()?.let { val keep = sheetIx; book = Xlsx.read(it); sheetIx = keep.coerceAtMost(book.sheets.size - 1); grid.sheet = sheet; changed(); drawTabs(); showCell() } }
        b("Σ") { autoSum() }
        b("B") { val on = !(sheet.get(grid.selR, grid.selC)?.style?.bold ?: false); restyle { it.copy(bold = on) } }.apply { setTypeface(typeface, android.graphics.Typeface.BOLD) }
        b("I") { val on = !(sheet.get(grid.selR, grid.selC)?.style?.italic ?: false); restyle { it.copy(italic = on) } }.apply { setTypeface(typeface, android.graphics.Typeface.ITALIC) }
        b("⇤") { restyle { it.copy(align = "left") } }
        b("≡") { restyle { it.copy(align = "center") } }
        b("⇥") { restyle { it.copy(align = "right") } }
        b("123") { formats() }
        b("🎨") { fills() }
        b("Fill ↓") { fillDown() }
        b("Copy") { copy() }
        b("Paste") { paste() }
        b("Rows/Cols") { rowsCols() }
        b("Sort") { sort() }
        b("Clear") { snapshot(); eachSelected { r, c -> sheet.cells.remove(Sheet.key(r, c)) }; changed(); showCell() }
        return HorizontalScrollView(this).apply {
            isHorizontalScrollBarEnabled = false
            background = GradientDrawable(GradientDrawable.Orientation.TL_BR, intArrayOf(Dg.NIGHT, Dg.PLUM, Dg.WINE_FIXED))
            addView(row)
        }
    }

    private fun autoSum() {
        val (lo, hi) = grid.selection.let { it.first to it.second }
        snapshot()
        if (lo == hi) {
            // sum the numbers above the active cell
            var top = grid.selR - 1
            while (top >= 0 && sheet.get(top, grid.selC)?.value is Double) top--
            if (top + 1 > grid.selR - 1) { Toast.makeText(this, tr("No numbers above to add up"), Toast.LENGTH_SHORT).show(); return }
            sheet.cell(grid.selR, grid.selC).input = "=SUM(${Formula.cellName(top + 1, grid.selC)}:${Formula.cellName(grid.selR - 1, grid.selC)})"
        } else {
            for (c in lo.second..hi.second) sheet.cell(hi.first + 1, c).input = "=SUM(${Formula.cellName(lo.first, c)}:${Formula.cellName(hi.first, c)})"
        }
        changed(); showCell()
    }

    private fun formats() {
        val names = NumFmt.CHOICES.keys.toTypedArray()
        AlertDialog.Builder(this).setTitle(tr("Number format")).setItems(names) { _, w -> restyle { it.copy(fmt = NumFmt.CHOICES[names[w]]!!) } }.show()
    }

    private fun fills() {
        val names = arrayOf("No colour", "Amber", "Rose", "Green", "Blue", "Lilac", "Grey", "Text: red", "Text: blue", "Text: black")
        val hex = arrayOf("", "FFD9A0", "FFC2CF", "C8EBD9", "CFE0FA", "E3D5F5", "E6E6E6")
        AlertDialog.Builder(this).setTitle(tr("Colour")).setItems(names) { _, w ->
            when {
                w < hex.size -> restyle { it.copy(fill = hex[w]) }
                w == 7 -> restyle { it.copy(color = "C0392B") }
                w == 8 -> restyle { it.copy(color = "1F6FD1") }
                else -> restyle { it.copy(color = "") }
            }
        }.show()
    }

    private fun fillDown() {
        val (lo, hi) = grid.selection.let { it.first to it.second }
        if (hi.first == lo.first) { Toast.makeText(this, tr("Select the cells to fill first (drag the corner dot down)"), Toast.LENGTH_LONG).show(); return }
        snapshot()
        for (c in lo.second..hi.second) {
            val src = sheet.get(lo.first, c) ?: continue
            for (r in lo.first + 1..hi.first) {
                val dst = sheet.cell(r, c)
                dst.input = if (src.isFormula) Formula.shift(src.input, r - lo.first, 0) else src.input
                dst.style = src.style
            }
        }
        changed()
    }

    private var clip: List<List<Cell?>>? = null
    private var clipAt = 0 to 0

    private fun copy() {
        val (lo, hi) = grid.selection.let { it.first to it.second }
        val rmax = maxOf(lo.first, minOf(hi.first, sheet.maxRow)); val cmax = maxOf(lo.second, minOf(hi.second, sheet.maxCol))
        clip = (lo.first..rmax).map { r -> (lo.second..cmax).map { c -> sheet.get(r, c)?.let { Cell(it.input, it.style) } } }
        clipAt = lo
        val shown = (lo.first..rmax).joinToString("\n") { r -> (lo.second..cmax).joinToString("\t") { c -> sheet.get(r, c)?.let { NumFmt.show(it) } ?: "" } }
        (getSystemService(CLIPBOARD_SERVICE) as ClipboardManager).setPrimaryClip(ClipData.newPlainText("cells", shown))
        Toast.makeText(this, tr("Copied"), Toast.LENGTH_SHORT).show()
    }

    private fun paste() {
        snapshot()
        val c0 = clip
        if (c0 != null) {
            val dr = grid.selR - clipAt.first; val dc = grid.selC - clipAt.second
            c0.forEachIndexed { i, row -> row.forEachIndexed { j, cell ->
                val k = Sheet.key(grid.selR + i, grid.selC + j)
                if (cell == null) sheet.cells.remove(k)
                else sheet.cells[k] = Cell(if (cell.isFormula) Formula.shift(cell.input, dr, dc) else cell.input, cell.style)
            } }
        } else {
            val sysText = (getSystemService(CLIPBOARD_SERVICE) as ClipboardManager).primaryClip?.getItemAt(0)?.coerceToText(this)?.toString() ?: return
            sysText.trimEnd('\n').split('\n').forEachIndexed { i, line -> line.split('\t').forEachIndexed { j, v -> sheet.cell(grid.selR + i, grid.selC + j).input = v.trimEnd('\r') } }
        }
        changed(); showCell()
    }

    private fun rowsCols() {
        val items = arrayOf("Insert row above", "Insert row below", "Delete row(s)", "Insert column left", "Insert column right", "Delete column(s)",
            "Freeze the top row(s) down to here", "Unfreeze", "Column wider", "Column narrower")
        AlertDialog.Builder(this).setItems(items) { _, w ->
            val (lo, hi) = grid.selection.let { it.first to it.second }
            snapshot()
            when (w) {
                0 -> sheet.insertRows(lo.first, 1); 1 -> sheet.insertRows(hi.first + 1, 1); 2 -> sheet.deleteRows(lo.first, hi.first - lo.first + 1)
                3 -> sheet.insertCols(lo.second, 1); 4 -> sheet.insertCols(hi.second + 1, 1); 5 -> sheet.deleteCols(lo.second, hi.second - lo.second + 1)
                6 -> sheet.frozenRows = grid.selR + 1; 7 -> sheet.frozenRows = 0
                8 -> for (c in lo.second..hi.second) sheet.colWidth[c] = sheet.width(c) + 4
                9 -> for (c in lo.second..hi.second) sheet.colWidth[c] = (sheet.width(c) - 3).coerceAtLeast(3f)
            }
            changed(); showCell()
        }.show()
    }

    private fun sort() {
        val (lo, hi) = grid.selection.let { it.first to it.second }
        if (lo.first == hi.first) { Toast.makeText(this, tr("Select the rows to sort first"), Toast.LENGTH_LONG).show(); return }
        AlertDialog.Builder(this).setTitle("Sort by column ${Formula.colName(grid.selC)}").setItems(arrayOf("A → Z / 1 → 9", "Z → A / 9 → 1")) { _, w ->
            snapshot()
            val rmax = minOf(hi.first, sheet.maxRow)
            val cmin = 0; val cmax = sheet.maxCol
            val rows = (lo.first..rmax).map { r -> (cmin..cmax).map { c -> sheet.get(r, c) } }
            fun key(row: List<Cell?>): Any? = row.getOrNull(grid.selC - cmin)?.value
            val sorted = rows.sortedWith { a, b ->
                val x = key(a); val y = key(b)
                val k = when { x == null && y == null -> 0; x == null -> 1; y == null -> -1; x is Double && y is Double -> x.compareTo(y); x is Double -> -1; y is Double -> 1; else -> x.toString().lowercase().compareTo(y.toString().lowercase()) }
                if (w == 1 && x != null && y != null) -k else k
            }
            sorted.forEachIndexed { i, row -> row.forEachIndexed { j, cell -> val k = Sheet.key(lo.first + i, cmin + j); if (cell == null) sheet.cells.remove(k) else sheet.cells[k] = cell } }
            changed()
        }.show()
    }

    private fun drawTabs() {
        tabs.removeAllViews()
        book.sheets.forEachIndexed { i, s ->
            tabs.addView(TextView(this).apply {
                text = s.name; textSize = 14f; setPadding(dp(14), dp(8), dp(14), dp(8))
                setTextColor(if (i == sheetIx) Dg.DEEP else Dg.INK)
                background = if (i == sheetIx) GradientDrawable(GradientDrawable.Orientation.LEFT_RIGHT, intArrayOf(Dg.ROSE, Dg.AMBER)).apply { cornerRadius = dpf(14f) } else null
                setOnClickListener { commitIfEditing(); sheetIx = i; showSheet() }
                setOnLongClickListener { sheetMenu(i); true }
            }, LinearLayout.LayoutParams(WRAP, WRAP).apply { marginEnd = dp(4) })
        }
        tabs.addView(TextView(this).apply { text = "+"; textSize = 18f; setTextColor(Dg.WINE); setPadding(dp(14), dp(4), dp(14), dp(4))
            setOnClickListener { snapshot(); var n = book.sheets.size + 1; while (book.sheet("Sheet$n") != null) n++; book.sheets.add(Sheet("Sheet$n")); sheetIx = book.sheets.size - 1; changed(); showSheet() } })
    }

    private fun commitIfEditing() { if (input.hasFocus()) commit(false) }

    private fun sheetMenu(i: Int) {
        AlertDialog.Builder(this).setTitle(book.sheets[i].name).setItems(arrayOf(tr("Rename"), tr("Delete"))) { _, w ->
            if (w == 0) {
                val f = field(tr("Name"), book.sheets[i].name)
                AlertDialog.Builder(this).setTitle(tr("Rename sheet")).setView(FrameLayout(this).apply { setPadding(dp(20), 0, dp(20), 0); addView(f) })
                    .setPositiveButton(tr("OK")) { _, _ -> val n = f.text.toString().trim(); if (n.isNotEmpty() && book.sheet(n) == null) { snapshot(); book.sheets[i].name = n; changed(); drawTabs() } }
                    .setNegativeButton(tr("Cancel"), null).show()
            } else if (book.sheets.size > 1) {
                AlertDialog.Builder(this).setMessage("Delete the sheet ${book.sheets[i].name}?").setPositiveButton(tr("Delete")) { _, _ ->
                    snapshot(); book.sheets.removeAt(i); sheetIx = sheetIx.coerceAtMost(book.sheets.size - 1); changed(); showSheet()
                }.setNegativeButton(tr("Cancel"), null).show()
            }
        }.show()
    }

    private fun save() {
        commitIfEditing()
        val u = uri
        if (u == null || !Files.canWrite(name)) { askSaveAs(); return }
        lifecycleScope.launch {
            val r = withContext(Dispatchers.IO) { runCatching { Files.write(this@BookActivity, u, name, book, sheetIx) } }
            r.onSuccess {
                dirty = false; title.text = name; Files.remember(this@BookActivity, u, name)
                Toast.makeText(this@BookActivity, if (Files.ext(name) == "csv") "Saved (CSV keeps only this sheet's values)" else "Saved", Toast.LENGTH_SHORT).show()
                afterSave?.invoke(); afterSave = null
            }.onFailure { Toast.makeText(this@BookActivity, tr("Could not save here - choose where to save"), Toast.LENGTH_LONG).show(); askSaveAs() }
        }
    }

    private fun askSaveAs() {
        AlertDialog.Builder(this).setTitle(tr("Save as")).setItems(arrayOf("Excel workbook (.xlsx)", "CSV (this sheet, values only)")) { _, w ->
            saveAs.launch(name.substringBeforeLast('.').ifEmpty { "Spreadsheet" } + if (w == 0) ".xlsx" else ".csv")
        }.setOnCancelListener { afterSave = null }.show()
    }

    private fun more() {
        AlertDialog.Builder(this).setItems(arrayOf(tr("Save as…"), tr("Share"))) { _, w -> if (w == 0) askSaveAs() else share() }.show()
    }

    private fun share() {
        commitIfEditing()
        lifecycleScope.launch {
            val n = if (Files.canWrite(name)) name else name.substringBeforeLast('.') + ".xlsx"
            val f = withContext(Dispatchers.IO) {
                val dir = File(cacheDir, "share").apply { mkdirs(); listFiles()?.forEach { it.delete() } }
                File(dir, n).apply { writeBytes(Files.bytes(book, n, sheetIx)) }
            }
            val u = FileProvider.getUriForFile(this@BookActivity, "dev.digonto.sheets.files", f)
            startActivity(Intent.createChooser(Intent(Intent.ACTION_SEND).setType(if (n.endsWith(".csv")) "text/csv" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                .putExtra(Intent.EXTRA_STREAM, u).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION), "Share spreadsheet"))
        }
    }

    private fun leave() {
        commitIfEditing()
        if (!dirty) { finish(); return }
        AlertDialog.Builder(this).setTitle(tr("Save changes?"))
            .setPositiveButton(tr("Save")) { _, _ -> afterSave = { finish() }; save() }
            .setNegativeButton(tr("Don't save")) { _, _ -> finish() }
            .setNeutralButton(tr("Cancel"), null).show()
    }
}
