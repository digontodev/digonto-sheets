package dev.digonto.sheets

import android.content.Context
import android.net.Uri
import org.json.JSONArray
import org.json.JSONObject

/** open / save a workbook in the format its name says, plus the recent list */
object Files {
    fun ext(name: String) = name.substringAfterLast('.', "").lowercase()
    fun canWrite(name: String) = ext(name) in setOf("xlsx", "csv")

    fun read(ctx: Context, uri: Uri, name: String): Book {
        val b = ctx.contentResolver.openInputStream(uri)?.use { it.readBytes() } ?: throw IllegalStateException("Cannot open the file.")
        return when (ext(name)) {
            "xlsx", "xlsm" -> Xlsx.read(b)
            "ods" -> Xlsx.readOds(b)
            "csv", "tsv", "txt" -> Xlsx.readCsv(String(b))
            "xls" -> throw IllegalArgumentException("Old Excel .xls files are not supported - save it as .xlsx on the computer.")
            else -> runCatching { Xlsx.read(b) }.getOrElse { Xlsx.readCsv(String(b)) }
        }
    }

    fun bytes(book: Book, name: String, sheet: Int): ByteArray = if (ext(name) == "csv") Xlsx.writeCsv(book.sheets[sheet]).toByteArray() else Xlsx.write(book)

    fun write(ctx: Context, uri: Uri, name: String, book: Book, sheet: Int) {
        val data = bytes(book, name, sheet)
        ctx.contentResolver.openOutputStream(uri, "wt")?.use { it.write(data) } ?: throw IllegalStateException("Cannot write the file.")
    }

    private fun prefs(ctx: Context) = ctx.getSharedPreferences("recent", Context.MODE_PRIVATE)
    fun recent(ctx: Context): List<Pair<Uri, String>> {
        val a = JSONArray(prefs(ctx).getString("list", "[]"))
        return (0 until a.length()).map { a.getJSONObject(it) }.map { Uri.parse(it.getString("uri")) to it.getString("name") }
    }
    private fun store(ctx: Context, l: List<Pair<Uri, String>>) {
        val a = JSONArray(); l.take(20).forEach { a.put(JSONObject().put("uri", it.first.toString()).put("name", it.second)) }
        prefs(ctx).edit().putString("list", a.toString()).apply()
    }
    fun remember(ctx: Context, uri: Uri, name: String) = store(ctx, listOf(uri to name) + recent(ctx).filter { it.first != uri })
    fun forget(ctx: Context, uri: Uri) = store(ctx, recent(ctx).filter { it.first != uri })
}
