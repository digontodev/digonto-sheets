import Foundation

/// how a cell looks
struct Style: Equatable, Hashable {
    var bold = false, italic = false
    var align = ""          // "", left, center, right
    var fmt = "General"
    var fill = ""           // RRGGBB
    var color = ""          // RRGGBB
}

final class Cell {
    var input: String
    var style: Style
    var value: V = .empty
    init(_ input: String = "", _ style: Style = Style()) { self.input = input; self.style = style }
    var isFormula: Bool { input.hasPrefix("=") && input.count > 1 }
}

struct Pos: Hashable, Comparable {
    let r: Int, c: Int
    static func < (a: Pos, b: Pos) -> Bool { a.r != b.r ? a.r < b.r : a.c < b.c }
}

final class Sheet {
    var name: String
    var cells: [Pos: Cell] = [:]
    var colWidth: [Int: Double] = [:]    // in "characters" (Excel width)
    var frozenRows = 0
    init(_ name: String) { self.name = name }

    func get(_ r: Int, _ c: Int) -> Cell? { cells[Pos(r: r, c: c)] }
    func cell(_ r: Int, _ c: Int) -> Cell {
        if let x = cells[Pos(r: r, c: c)] { return x }
        let x = Cell(); cells[Pos(r: r, c: c)] = x; return x
    }
    var maxRow: Int { cells.keys.map(\.r).max() ?? -1 }
    var maxCol: Int { cells.keys.map(\.c).max() ?? -1 }
    func width(_ c: Int) -> Double { colWidth[c] ?? 10 }

    func insertRows(_ at: Int, _ n: Int) { move({ p in p.r >= at ? Pos(r: p.r + n, c: p.c) : p }) { Formula.adjust($0, at: at, n: n, rows: true) } }
    func deleteRows(_ at: Int, _ n: Int) {
        cells = cells.filter { !(at..<(at + n)).contains($0.key.r) }
        move({ p in p.r >= at + n ? Pos(r: p.r - n, c: p.c) : p }) { Formula.adjust($0, at: at, n: -n, rows: true) }
    }
    func insertCols(_ at: Int, _ n: Int) { move({ p in p.c >= at ? Pos(r: p.r, c: p.c + n) : p }) { Formula.adjust($0, at: at, n: n, rows: false) } }
    func deleteCols(_ at: Int, _ n: Int) {
        cells = cells.filter { !(at..<(at + n)).contains($0.key.c) }
        move({ p in p.c >= at + n ? Pos(r: p.r, c: p.c - n) : p }) { Formula.adjust($0, at: at, n: -n, rows: false) }
    }
    private func move(_ map: (Pos) -> Pos, _ fix: (String) -> String) {
        let old = cells; cells = [:]
        for (p, cell) in old {
            if cell.isFormula { cell.input = fix(cell.input) }
            cells[map(p)] = cell
        }
    }
}

final class Book {
    var sheets: [Sheet] = []
    func sheet(_ name: String?) -> Sheet? {
        guard let name else { return nil }
        return sheets.first { $0.name.compare(name, options: .caseInsensitive) == .orderedSame }
    }

    private struct Ctx: Source {
        let book: Book, sh: Sheet, calc: (Sheet, Pos) -> V
        func value(_ sheet: String?, _ r: Int, _ c: Int) -> V { calc(book.sheet(sheet) ?? sh, Pos(r: r, c: c)) }
        func hasSheet(_ name: String) -> Bool { book.sheet(name) != nil }
    }

    /// work out every formula again (cycles become #REF!)
    func recalc() {
        var done = Set<String>(), busy = Set<String>()
        func id(_ sh: Sheet, _ p: Pos) -> String { "\(ObjectIdentifier(sh).hashValue):\(p.r):\(p.c)" }
        func calc(_ sh: Sheet, _ p: Pos) -> V {
            guard let cell = sh.cells[p] else { return .empty }
            if !cell.isFormula { return cell.value }
            let k = id(sh, p)
            if done.contains(k) { return cell.value }
            if busy.contains(k) || busy.count > 4000 { return .err("#REF!") }
            busy.insert(k)
            cell.value = Formula.eval(cell.input, Ctx(book: self, sh: sh, calc: calc), home: sh.name)
            busy.remove(k); done.insert(k)
            return cell.value
        }
        for sh in sheets { for (_, cell) in sh.cells where !cell.isFormula { cell.value = Book.parseInput(cell.input) } }
        for sh in sheets { for p in Array(sh.cells.keys) { _ = calc(sh, p) } }
    }

    /// what typing turns into: a number, TRUE/FALSE, a date, or text
    static func parseInput(_ s: String) -> V {
        if s.isEmpty { return .empty }
        if s.hasPrefix("'") { return .str(String(s.dropFirst())) }
        let t = s.trimmingCharacters(in: .whitespaces)
        if t.uppercased() == "TRUE" { return .bool(true) }
        if t.uppercased() == "FALSE" { return .bool(false) }
        let n = Formula.num(.str(t))
        if case .num = n, !t.contains(" ") { return n }
        return .str(s)
    }

    static func blank() -> Book { let b = Book(); b.sheets = [Sheet("Sheet1")]; return b }
}

/// number formats: the common Excel codes
enum NumFmt {
    static let choices: [(String, String)] = [("General", "General"), ("Number (1,234.56)", "#,##0.00"), ("Whole number", "0"), ("Percent", "0%"),
        ("Percent 0.00%", "0.00%"), ("Euro", "#,##0.00 €"), ("Dollar", "$#,##0.00"), ("Date (31.12.2026)", "dd.mm.yyyy"),
        ("Date (2026-12-31)", "yyyy-mm-dd"), ("Time (13:45)", "hh:mm"), ("Text", "@")]

    static func isDate(_ f: String) -> Bool {
        let g = rxReplace("\"[^\"]*\"", f) { _ in "" }
        if rx("[dy]", g, [.caseInsensitive]) != nil { return true }
        let l = f.lowercased()
        return l.contains("h") && l.contains("m") && !f.contains("0")
    }

    static func format(_ v: Double, _ fmt: String) -> String {
        let parts = fmt.components(separatedBy: ";")
        let f = v < 0 && parts.count > 1 ? parts[1] : parts[0]
        if f.isEmpty || f.lowercased() == "general" || f == "@" { return Formula.fmtNum(v) }
        if isDate(f) { return date(v, f) }
        let pct = f.contains("%")
        var x = pct ? v * 100 : v
        if v < 0 && fmt.contains(";") { x = abs(x) }
        guard let core = rx("[#0,.]+", f)?[0] else { return f }
        let decimals = core.contains(".") ? core.split(separator: ".", omittingEmptySubsequences: false)[1].filter { $0 == "0" || $0 == "#" }.count : 0
        let nf = NumberFormatter()
        nf.locale = Locale(identifier: "en_US_POSIX")
        nf.numberStyle = .decimal
        nf.usesGroupingSeparator = core.contains(",")
        nf.groupingSeparator = ","; nf.decimalSeparator = "."; nf.groupingSize = 3
        nf.minimumFractionDigits = decimals; nf.maximumFractionDigits = decimals
        nf.roundingMode = .halfUp
        let body = nf.string(from: NSNumber(value: x)) ?? Formula.fmtNum(x)
        var out = f
        if let r = out.range(of: core) { out.replaceSubrange(r, with: body) }
        return out.replacingOccurrences(of: "\"", with: "").replacingOccurrences(of: "\\", with: "")
    }

    private static func date(_ v: Double, _ f: String) -> String {
        let (y, m, d, _) = Formula.ymd(v)
        let secs = Int(((v - v.rounded(.down)) * 86400).rounded())
        let h = secs / 3600, mi = secs / 60 % 60, s = secs % 60
        let months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
        func two(_ n: Int) -> String { String(format: "%02d", n) }
        var out = f.replacingOccurrences(of: "[", with: "").replacingOccurrences(of: "]", with: "")
        out = rxReplace("yyyy|YYYY", out) { _ in String(format: "%04d", y) }
        out = rxReplace("yy|YY", out) { _ in two(y % 100) }
        out = rxReplace("(?i)hh", out) { _ in two(h) }
        out = rxReplace("(?i)ss", out) { _ in two(s) }
        out = rxReplace("(?<=:)mm|mm(?=:)", out) { _ in two(mi) }
        out = out.replacingOccurrences(of: "mmm", with: months[max(0, min(11, m - 1))])
        out = rxReplace("(?i)mm", out) { _ in two(m) }
        out = rxReplace("(?i)(?<![a-z])m(?![a-z])", out) { _ in String(m) }
        out = rxReplace("(?i)dd", out) { _ in two(d) }
        out = rxReplace("(?i)(?<![a-z])d(?![a-z])", out) { _ in String(d) }
        return out.replacingOccurrences(of: "\"", with: "")
    }

    /// what a cell shows
    static func show(_ cell: Cell) -> String {
        switch cell.value {
        case .empty: return ""
        case .num(let d): return format(d, cell.style.fmt)
        case .bool(let b): return b ? "TRUE" : "FALSE"
        default: return Formula.text(cell.value)
        }
    }
}
