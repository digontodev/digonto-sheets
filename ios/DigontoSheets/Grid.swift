import UIKit

/// the cell grid: drawn by hand (fast for big sheets), headers and frozen rows stay in place
final class GridView: UIScrollView, UIScrollViewDelegate {
    var sheet: Sheet = Sheet("Sheet1") { didSet { relayout() } }
    var selR = 0, selC = 0          // the active cell
    var endR = 0, endC = 0          // the other corner of the selection
    var extend = false              // taps make a range
    var onSelect: (() -> Void)?
    var onEdit: (() -> Void)?

    let rowH: CGFloat = 30, headW: CGFloat = 46, headH: CGFloat = 26
    private let canvas = Canvas()

    var lo: (Int, Int) { (min(selR, endR), min(selC, endC)) }
    var hi: (Int, Int) { (max(selR, endR), max(selC, endC)) }

    override init(frame: CGRect) {
        super.init(frame: frame)
        backgroundColor = .white
        canvas.grid = self
        canvas.backgroundColor = .white
        canvas.isUserInteractionEnabled = false
        addSubview(canvas)
        delegate = self
        showsHorizontalScrollIndicator = true
        let tap = UITapGestureRecognizer(target: self, action: #selector(tapped(_:)))
        let dbl = UITapGestureRecognizer(target: self, action: #selector(doubleTapped(_:)))
        dbl.numberOfTapsRequired = 2
        tap.require(toFail: dbl)
        addGestureRecognizer(tap); addGestureRecognizer(dbl)
        relayout()
    }
    required init?(coder: NSCoder) { fatalError() }

    var rows: Int { max(sheet.maxRow + 60, 200) }
    var cols: Int { max(sheet.maxCol + 12, 26) }
    func colW(_ c: Int) -> CGFloat { CGFloat(sheet.width(c)) * 7.5 + 12 }
    func colX(_ c: Int) -> CGFloat { var x = headW; for i in 0..<c { x += colW(i) }; return x }
    var frozenH: CGFloat { CGFloat(sheet.frozenRows) * rowH }

    func relayout() {
        contentSize = CGSize(width: colX(cols) + 40, height: headH + CGFloat(rows) * rowH + 80)
        canvas.setNeedsDisplay()
    }
    func redraw() { relayout() }

    override func layoutSubviews() {
        super.layoutSubviews()
        canvas.frame = CGRect(origin: contentOffset, size: bounds.size)
        canvas.setNeedsDisplay()
    }

    func select(_ r: Int, _ c: Int, keepRange: Bool = false) {
        selR = max(0, r); selC = max(0, c)
        if !keepRange { endR = selR; endC = selC }
        scrollToCell(selR, selC)
        canvas.setNeedsDisplay()
        onSelect?()
    }

    private func scrollToCell(_ r: Int, _ c: Int) {
        let x = colX(c), w = colW(c), y = headH + CGFloat(r) * rowH
        var o = contentOffset
        if x - headW < o.x { o.x = x - headW } else if x + w > o.x + bounds.width { o.x = x + w - bounds.width }
        if r >= sheet.frozenRows {
            let top = o.y + headH + frozenH
            if y < top { o.y = y - headH - frozenH } else if y + rowH > o.y + bounds.height { o.y = y + rowH - bounds.height }
        }
        o.x = max(0, min(o.x, max(0, contentSize.width - bounds.width)))
        o.y = max(0, min(o.y, max(0, contentSize.height - bounds.height)))
        setContentOffset(o, animated: false)
    }

    /// which cell is at a point of the view (screen coordinates inside the grid)
    private func cellAt(_ p: CGPoint) -> (Int, Int)? {
        let vx = p.x - contentOffset.x, vy = p.y - contentOffset.y
        if vx < headW && vy < headH { return nil }
        let x = vx < headW ? -1 : p.x
        var c = -1
        if x >= 0 { var cx = headW; for i in 0..<cols { cx += colW(i); if x < cx { c = i; break } } }
        var r: Int
        if vy < headH { r = -1 }
        else if vy < headH + frozenH { r = Int((vy - headH) / rowH) }
        else { r = Int((p.y - headH) / rowH) }
        return (r, c)
    }

    @objc private func tapped(_ g: UITapGestureRecognizer) {
        guard let rc = cellAt(g.location(in: self)) else { return }
        let r = rc.0, c = rc.1
        if r < 0 && c >= 0 { selR = 0; selC = c; endR = max(sheet.maxRow, 0); endC = c; canvas.setNeedsDisplay(); onSelect?(); return }   // whole column
        if c < 0 && r >= 0 { selR = r; selC = 0; endR = r; endC = max(sheet.maxCol, 0); canvas.setNeedsDisplay(); onSelect?(); return }   // whole row
        if extend { endR = r; endC = c; canvas.setNeedsDisplay(); onSelect?(); return }
        select(r, c)
    }
    @objc private func doubleTapped(_ g: UITapGestureRecognizer) {
        guard let rc = cellAt(g.location(in: self)), rc.0 >= 0, rc.1 >= 0 else { return }
        let r = rc.0, c = rc.1
        select(r, c); onEdit?()
    }

    func scrollViewDidScroll(_ s: UIScrollView) { canvas.frame = CGRect(origin: contentOffset, size: bounds.size); canvas.setNeedsDisplay() }

    final class Canvas: UIView {
        weak var grid: GridView?

        static let wine = UIColor(red: 0x8A / 255, green: 0x21 / 255, blue: 0x50 / 255, alpha: 1)
        static let ink = UIColor(red: 0x1B / 255, green: 0x10 / 255, blue: 0x40 / 255, alpha: 1)
        static let line = UIColor(red: 0xE4 / 255, green: 0xDE / 255, blue: 0xEC / 255, alpha: 1)
        static let head = UIColor(red: 0xF3 / 255, green: 0xEF / 255, blue: 0xF8 / 255, alpha: 1)
        static let headOn = UIColor(red: 0xFF / 255, green: 0xE2 / 255, blue: 0xD0 / 255, alpha: 1)
        static let selFill = UIColor(red: 0xFF / 255, green: 0x6F / 255, blue: 0x8E / 255, alpha: 0.12)

        static func hex(_ s: String) -> UIColor? {
            guard s.count == 6, let v = UInt32(s, radix: 16) else { return nil }
            return UIColor(red: CGFloat(v >> 16 & 0xFF) / 255, green: CGFloat(v >> 8 & 0xFF) / 255, blue: CGFloat(v & 0xFF) / 255, alpha: 1)
        }

        override func draw(_ rect: CGRect) {
            guard let g = grid, let ctx = UIGraphicsGetCurrentContext() else { return }
            let off = g.contentOffset, W = bounds.width, H = bounds.height
            let sh = g.sheet, lo = g.lo, hi = g.hi

            // visible columns
            var colsVis: [(Int, CGFloat, CGFloat)] = []     // col, x on screen, width
            var x = g.headW
            for c in 0..<g.cols {
                let w = g.colW(c)
                let sx = x - off.x
                if sx > W { break }
                if sx + w >= g.headW { colsVis.append((c, sx, w)) }
                x += w
            }
            // visible rows: frozen ones first, then the scrolled ones
            var rowsVis: [(Int, CGFloat)] = []
            for r in 0..<sh.frozenRows { rowsVis.append((r, g.headH + CGFloat(r) * g.rowH)) }
            let top = g.headH + g.frozenH
            var r = max(sh.frozenRows, Int((off.y) / g.rowH))
            while true {
                let sy = g.headH + CGFloat(r) * g.rowH - off.y
                if sy > H { break }
                if sy + g.rowH > top { rowsVis.append((r, sy)) }
                r += 1
                if r > g.rows + 50 { break }
            }

            func drawCells(_ rows: [(Int, CGFloat)], clipTop: CGFloat) {
                ctx.saveGState()
                ctx.clip(to: CGRect(x: g.headW, y: clipTop, width: W - g.headW, height: H - clipTop))
                for (r, sy) in rows {
                    for (c, sx, w) in colsVis {
                        let cr = CGRect(x: sx, y: sy, width: w, height: g.rowH)
                        let cell = sh.get(r, c)
                        if let f = cell.flatMap({ Canvas.hex($0.style.fill) }) { f.setFill(); ctx.fill(cr) }
                        if r >= lo.0 && r <= hi.0 && c >= lo.1 && c <= hi.1 { Canvas.selFill.setFill(); ctx.fill(cr) }
                        Canvas.line.setStroke(); ctx.stroke(cr, width: 0.5)
                        guard let cell else { continue }
                        let text = NumFmt.show(cell)
                        if text.isEmpty { continue }
                        var font = UIFont.systemFont(ofSize: 14)
                        var traits: UIFontDescriptor.SymbolicTraits = []
                        if cell.style.bold { traits.insert(.traitBold) }
                        if cell.style.italic { traits.insert(.traitItalic) }
                        if !traits.isEmpty, let d = font.fontDescriptor.withSymbolicTraits(traits) { font = UIFont(descriptor: d, size: 14) }
                        var color = Canvas.hex(cell.style.color) ?? Canvas.ink
                        if cell.value.isErr { color = .systemRed }
                        let ps = NSMutableParagraphStyle()
                        ps.lineBreakMode = .byClipping
                        let align = cell.style.align.isEmpty ? (cell.value.isNum ? "right" : "left") : cell.style.align
                        ps.alignment = align == "right" ? .right : (align == "center" ? .center : .left)
                        let a: [NSAttributedString.Key: Any] = [.font: font, .foregroundColor: color, .paragraphStyle: ps]
                        (text as NSString).draw(in: cr.insetBy(dx: 5, dy: 6), withAttributes: a)
                    }
                }
                ctx.restoreGState()
            }
            drawCells(rowsVis.filter { $0.0 >= sh.frozenRows }, clipTop: top)
            drawCells(rowsVis.filter { $0.0 < sh.frozenRows }, clipTop: g.headH)
            if sh.frozenRows > 0 { Canvas.wine.setStroke(); ctx.stroke(CGRect(x: 0, y: top - 1, width: W, height: 0.01), width: 1.5) }

            // active cell frame
            if case let (_, sx, w)? = colsVis.first(where: { $0.0 == g.selC }), case let (_, sy)? = rowsVis.first(where: { $0.0 == g.selR }) {
                Canvas.wine.setStroke(); ctx.stroke(CGRect(x: sx, y: sy, width: w, height: g.rowH).insetBy(dx: 1, dy: 1), width: 2)
            }

            // headers
            let hf: [NSAttributedString.Key: Any] = {
                let ps = NSMutableParagraphStyle(); ps.alignment = .center
                return [.font: UIFont.systemFont(ofSize: 12, weight: .semibold), .foregroundColor: Canvas.ink.withAlphaComponent(0.7), .paragraphStyle: ps]
            }()
            for (c, sx, w) in colsVis {
                let cr = CGRect(x: sx, y: 0, width: w, height: g.headH)
                (c >= lo.1 && c <= hi.1 ? Canvas.headOn : Canvas.head).setFill(); ctx.fill(cr)
                Canvas.line.setStroke(); ctx.stroke(cr, width: 0.5)
                (Formula.colName(c) as NSString).draw(in: cr.insetBy(dx: 2, dy: 5), withAttributes: hf)
            }
            for (r, sy) in rowsVis {
                let cr = CGRect(x: 0, y: sy, width: g.headW, height: g.rowH)
                (r >= lo.0 && r <= hi.0 ? Canvas.headOn : Canvas.head).setFill(); ctx.fill(cr)
                Canvas.line.setStroke(); ctx.stroke(cr, width: 0.5)
                (String(r + 1) as NSString).draw(in: cr.insetBy(dx: 2, dy: 7), withAttributes: hf)
            }
            Canvas.head.setFill(); ctx.fill(CGRect(x: 0, y: 0, width: g.headW, height: g.headH))
        }
    }
}
