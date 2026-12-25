package dev.digonto.sheets

import android.content.Intent
import android.graphics.Color
import android.graphics.Typeface
import android.graphics.drawable.GradientDrawable
import android.net.Uri
import android.os.Bundle
import android.widget.LinearLayout
import android.widget.ScrollView
import android.widget.TextView
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity

/** start: new document, open one, or pick from the recent ones */
class MainActivity : AppCompatActivity() {

    private lateinit var body: LinearLayout

    private val open = registerForActivityResult(ActivityResultContracts.OpenDocument()) { uri -> uri?.let { edit(it, true) } }

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        val root = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL; setBackgroundColor(Dg.PAPER) }
        root.addView(header(tr("Digonto Sheets"), "Spreadsheets - XLSX, ODS, CSV", null))
        val scroll = ScrollView(this)
        body = LinearLayout(this).apply { orientation = LinearLayout.VERTICAL; setPadding(dp(16), dp(16), dp(16), dp(24)) }
        scroll.addView(body)
        root.addView(scroll, LinearLayout.LayoutParams(MATCH, 0, 1f))
        setContentView(root)
        if (savedInstanceState == null) Splash.show(this, tr("Digonto Sheets"))
        if (intent?.action == Intent.ACTION_VIEW || intent?.action == Intent.ACTION_EDIT) intent.data?.let { edit(it, false) }
    }

    override fun onResume() { super.onResume(); draw() }

    private fun draw() {
        body.removeAllViews()
        body.addView(mainButton(tr("New spreadsheet")) { startActivity(Intent(this, BookActivity::class.java)) }.lp(MATCH, WRAP))
        body.addView(plainButton(tr("Open…")) {
            open.launch(arrayOf("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "application/vnd.oasis.opendocument.spreadsheet", "text/csv", "text/comma-separated-values", "text/*", "application/octet-stream"))
        }.lp(MATCH, WRAP).also { (it.layoutParams as LinearLayout.LayoutParams).topMargin = dp(8) })
        val recent = Files.recent(this)
        if (recent.isNotEmpty()) {
            body.addView(TextView(this).apply { text = tr("Recent"); textSize = 15f; setTextColor(Dg.INK); setTypeface(typeface, Typeface.BOLD); setPadding(dp(2), dp(22), 0, dp(8)) })
            for ((uri, name) in recent) {
                body.addView(TextView(this).apply {
                    text = name; textSize = 15f; setTextColor(Dg.INK); maxLines = 1; ellipsize = android.text.TextUtils.TruncateAt.MIDDLE
                    setPadding(dp(16), dp(14), dp(16), dp(14))
                    background = GradientDrawable().apply { cornerRadius = dpf(14f); setColor(Dg.CARD); setStroke(dp(1), Dg.LINE) }
                    setOnClickListener { edit(uri, false) }
                    setOnLongClickListener { Files.forget(this@MainActivity, uri); draw(); true }
                }, LinearLayout.LayoutParams(MATCH, WRAP).apply { bottomMargin = dp(8) })
            }
            body.addView(TextView(this).apply { text = tr("Hold a spreadsheet to take it off the list."); textSize = 12f; setTextColor(Dg.SOFT) })
        }
    }

    private fun edit(uri: Uri, keep: Boolean) {
        if (keep) runCatching { contentResolver.takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION) }
            .onFailure { runCatching { contentResolver.takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION) } }
        startActivity(Intent(this, BookActivity::class.java).setData(uri).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION))
    }
}
