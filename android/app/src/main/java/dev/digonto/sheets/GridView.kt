package dev.digonto.sheets

import android.content.Context
import android.graphics.Canvas
import android.graphics.Color
import android.graphics.Paint
import android.graphics.Typeface
import android.view.GestureDetector
import android.view.MotionEvent
import android.view.ScaleGestureDetector
import android.view.View
import android.widget.OverScroller

/** the spreadsheet grid: pan, fling, pinch to zoom, tap to pick a cell, double-tap to edit, drag the corner dot to select more */
class GridView(ctx: Context) : View(ctx) {
    var sheet: Sheet = Sheet("Sheet1")
    var selR = 0; var selC = 0          // the active cell
    var endR = 0; var endC = 0          // the other corner of the selection
    var onSelect: (() -> Unit)? = null
    var onEdit: (() -> Unit)? = null

    private var zoom = 1f
    private var sx = 0f; private var sy = 0f
    private val scroller = OverScroller(ctx)
    private val text = Paint(Paint.ANTI_ALIAS_FLAG)
    private val line = Paint().apply { color = 0xFFE3DCEC.toInt(); strokeWidth = 1f }
    private val head = Paint().apply { color = 0xFFF1ECF7.toInt() }
    private val fill = Paint()
    private val sel = Paint(Paint.ANTI_ALIAS_FLAG).apply { color = Dg.WINE; style = Paint.Style.STROKE; strokeWidth = ctx.dpf(2f) }
    private val selFill = Paint().apply { color = 0x228A2150 }
    private var dragging = false

    private val rowH get() = context.dpf(30f) * zoom
    private val headW get() = context.dpf(44f) * zoom
    private val headH get() = context.dpf(26f) * zoom
    private fun colW(c: Int) = sheet.width(c) * context.dpf(8.2f) * zoom
    private fun colX(c: Int): Float { var x = 0f; for (i in 0 until c) x += colW(i); return x }
    private fun colAt(x: Float): Int { var acc = 0f; var c = 0; while (c < 16000) { val w = colW(c); if (x < acc + w) return c; acc += w; c++ }; return c }
    private val frozenH get() = sheet.frozenRows * rowH

    val selection get() = Triple(minOf(selR, endR) to minOf(selC, endC), maxOf(selR, endR) to maxOf(selC, endC), Unit)

    fun select(r: Int, c: Int, extend: Boolean = false) {
        if (!extend) { selR = r.coerceAtLeast(0); selC = c.coerceAtLeast(0) }
        endR = r.coerceAtLeast(0); endC = c.coerceAtLeast(0)
        reveal(endR, endC); invalidate(); onSelect?.invoke()
    }

    private fun reveal(r: Int, c: Int) {
        val x = colX(c); val y = r * rowH
        val vw = width - headW; val vh = height - headH - frozenH
        if (x < sx) sx = x else if (x + colW(c) > sx + vw) sx = x + colW(c) - vw
        if (r >= sheet.frozenRows) { val yy = y - frozenH; if (yy < sy) sy = yy else if (yy + rowH > sy + vh) sy = yy + rowH - vh }
        sx = sx.coerceAtLeast(0f); sy = sy.coerceAtLeast(0f)
    }

    private fun cellAt(x: Float, y: Float): Pair<Int, Int> {
        val c = colAt(x - headW + sx)
        val yy = y - headH
        val r = if (yy < frozenH) (yy / rowH).toInt() else ((yy - frozenH + sy) / rowH).toInt() + sheet.frozenRows
        return r.coerceAtLeast(0) to c
    }

    private val gestures = GestureDetector(ctx, object : GestureDetector.SimpleOnGestureListener() {
        override fun onDown(e: MotionEvent): Boolean { scroller.forceFinished(true); return true }
        override fun onSingleTapUp(e: MotionEvent): Boolean {
            if (e.y < headH && e.x > headW) { val c = cellAt(e.x, headH + 1).second; selR = 0; selC = c; endR = maxOf(sheet.maxRow, 0); endC = c; invalidate(); onSelect?.invoke(); return true }
            if (e.x < headW && e.y > headH) { val r = cellAt(headW + 1, e.y).first; selR = r; selC = 0; endR = r; endC = maxOf(sheet.maxCol, 0); invalidate(); onSelect?.invoke(); return true }
            val (r, c) = cellAt(e.x, e.y); select(r, c); return true
        }
        override fun onDoubleTap(e: MotionEvent): Boolean { val (r, c) = cellAt(e.x, e.y); select(r, c); onEdit?.invoke(); return true }
        override fun onScroll(e1: MotionEvent?, e2: MotionEvent, dx: Float, dy: Float): Boolean {
            sx = (sx + dx).coerceAtLeast(0f); sy = (sy + dy).coerceAtLeast(0f); invalidate(); return true
        }
        override fun onFling(e1: MotionEvent?, e2: MotionEvent, vx: Float, vy: Float): Boolean {
            scroller.fling(sx.toInt(), sy.toInt(), -vx.toInt(), -vy.toInt(), 0, 2_000_000, 0, 20_000_000); postInvalidateOnAnimation(); return true
        }
    })

    private val scaler = ScaleGestureDetector(ctx, object : ScaleGestureDetector.SimpleOnScaleGestureListener() {
        override fun onScale(d: ScaleGestureDetector): Boolean { zoom = (zoom * d.scaleFactor).coerceIn(0.5f, 2.5f); invalidate(); return true }
    })

    override fun onTouchEvent(e: MotionEvent): Boolean {
        // drag the little square at the corner of the selection to select more cells
        if (e.actionMasked == MotionEvent.ACTION_DOWN) {
            val hx = headW - sx + colX(maxOf(selC, endC) + 1); val hy = headH + rowY(maxOf(selR, endR) + 1)
            dragging = Math.hypot((e.x - hx).toDouble(), (e.y - hy).toDouble()) < context.dpf(24f)
        }
        if (dragging) {
            if (e.actionMasked == MotionEvent.ACTION_MOVE) { val (r, c) = cellAt(e.x, e.y); if (r != endR || c != endC) { endR = r; endC = c; invalidate() } }
            if (e.actionMasked == MotionEvent.ACTION_UP || e.actionMasked == MotionEvent.ACTION_CANCEL) { dragging = false; onSelect?.invoke() }
            return true
        }
        scaler.onTouchEvent(e)
        if (!scaler.isInProgress) gestures.onTouchEvent(e)
        return true
    }

    override fun computeScroll() {
        if (scroller.computeScrollOffset()) { sx = scroller.currX.toFloat(); sy = scroller.currY.toFloat(); postInvalidateOnAnimation() }
    }

    private fun rowY(r: Int): Float = if (r < sheet.frozenRows) r * rowH else frozenH + (r - sheet.frozenRows) * rowH - sy

    override fun onDraw(cv: Canvas) {
        cv.drawColor(Color.WHITE)
        val ts = context.dpf(13.5f) * zoom
        text.textSize = ts
        val c0 = colAt(sx); var c1 = c0; run { var x = colX(c0) - sx; while (x < width - headW && c1 < 16000) { x += colW(c1); c1++ } }
        val bodyRows = ((height - headH - frozenH) / rowH).toInt() + 2
        val r0 = sheet.frozenRows + (sy / rowH).toInt()
        val rows = (0 until sheet.frozenRows) + (r0 until r0 + bodyRows)
        val (lo, hi) = selection.let { it.first to it.second }
        // cells
        cv.save(); cv.clipRect(headW, headH, width.toFloat(), height.toFloat())
        for (r in rows) {
            val y = headH + rowY(r)
            if (r >= sheet.frozenRows) { cv.save(); cv.clipRect(headW, headH + frozenH, width.toFloat(), height.toFloat()) }
            var x = headW + colX(c0) - sx
            for (c in c0 until c1) {
                val w = colW(c)
                val cell = sheet.get(r, c)
                val inSel = r in lo.first..hi.first && c in lo.second..hi.second
                if (cell != null && cell.style.fill.isNotEmpty()) { fill.color = 0xFF000000.toInt() or cell.style.fill.toInt(16); cv.drawRect(x, y, x + w, y + rowH, fill) }
                if (inSel && !(r == selR && c == selC)) cv.drawRect(x, y, x + w, y + rowH, selFill)
                cv.drawLine(x + w, y, x + w, y + rowH, line); cv.drawLine(x, y + rowH, x + w, y + rowH, line)
                if (cell != null) {
                    val s = NumFmt.show(cell)
                    if (s.isNotEmpty()) {
                        text.typeface = Typeface.create(Typeface.DEFAULT, (if (cell.style.bold) Typeface.BOLD else 0) or (if (cell.style.italic) Typeface.ITALIC else 0))
                        text.color = when { cell.value is Err -> 0xFFC2395C.toInt(); cell.style.color.isNotEmpty() -> 0xFF000000.toInt() or cell.style.color.toInt(16); else -> Dg.INK }
                        val align = cell.style.align.ifEmpty { if (cell.value is Double || cell.value is Boolean) "right" else "left" }
                        val tw = text.measureText(s); val pad = context.dpf(5f) * zoom
                        val tx = when (align) { "right" -> x + w - pad - tw; "center" -> x + (w - tw) / 2; else -> x + pad }
                        cv.save(); cv.clipRect(x, y, if (align == "left" && cell.value is String) width.toFloat() else x + w, y + rowH)
                        if (align == "left" && cell.value is String && tw > w - pad) { fill.color = if (cell.style.fill.isNotEmpty()) fill.color else Color.WHITE }
                        cv.drawText(s, tx, y + rowH / 2 + ts / 3, text); cv.restore()
                    }
                }
                x += w
            }
            if (r >= sheet.frozenRows) cv.restore()
        }
        // selection frame + drag dot
        val fx0 = headW + colX(lo.second) - sx; val fx1 = headW + colX(hi.second + 1) - sx
        val fy0 = headH + rowY(lo.first); val fy1 = headH + rowY(hi.first + 1)
        cv.drawRect(fx0, fy0, fx1, fy1, sel)
        fill.color = Dg.WINE; cv.drawRect(fx1 - context.dpf(4f), fy1 - context.dpf(4f), fx1 + context.dpf(4f), fy1 + context.dpf(4f), fill)
        cv.restore()
        if (sheet.frozenRows > 0) { fill.color = 0xFFB9AED0.toInt(); cv.drawRect(headW, headH + frozenH - 1, width.toFloat(), headH + frozenH + 1, fill) }
        // headers
        text.typeface = Typeface.DEFAULT; text.textSize = context.dpf(11.5f) * zoom; text.color = Dg.SOFT
        cv.drawRect(0f, 0f, width.toFloat(), headH, head); cv.drawRect(0f, 0f, headW, height.toFloat(), head)
        var x = headW + colX(c0) - sx
        cv.save(); cv.clipRect(headW, 0f, width.toFloat(), headH)
        for (c in c0 until c1) {
            val w = colW(c); val n = Formula.colName(c)
            text.color = if (c in lo.second..hi.second) Dg.WINE else Dg.SOFT
            cv.drawText(n, x + (w - text.measureText(n)) / 2, headH / 2 + text.textSize / 3, text)
            cv.drawLine(x + w, 0f, x + w, headH, line); x += w
        }
        cv.restore()
        cv.save(); cv.clipRect(0f, headH, headW, height.toFloat())
        for (r in rows) {
            val y = headH + rowY(r); val n = (r + 1).toString()
            if (r >= sheet.frozenRows && y < headH + frozenH - 1) continue
            text.color = if (r in lo.first..hi.first) Dg.WINE else Dg.SOFT
            cv.drawText(n, (headW - text.measureText(n)) / 2, y + rowH / 2 + text.textSize / 3, text)
            cv.drawLine(0f, y + rowH, headW, y + rowH, line)
        }
        cv.restore()
        cv.drawLine(headW, 0f, headW, height.toFloat(), line); cv.drawLine(0f, headH, width.toFloat(), headH, line)
    }
}
