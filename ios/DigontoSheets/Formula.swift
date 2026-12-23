import Foundation

// Formulas like the desktop app and the Android app (Formula.kt): numbers, text, TRUE/FALSE, A1 refs, ranges, Sheet!A1,
// + - * / ^ & % and comparisons, and the functions people use most.

struct Area: Equatable {
    let rows: Int, cols: Int
    let v: [V]
    subscript(r: Int, c: Int) -> V { v[r * cols + c] }
}

/// a cell value
enum V: Equatable {
    case empty, num(Double), str(String), bool(Bool), err(String), area(Area)
    var isErr: Bool { if case .err = self { return true }; return false }
    var isNum: Bool { if case .num = self { return true }; return false }
    var double: Double? { if case .num(let d) = self { return d }; return nil }
}

/// regex helper: groups of the first match (whole match first), anchored where the pattern says
func rx(_ pattern: String, _ s: String, _ opts: NSRegularExpression.Options = []) -> [String]? {
    guard let re = try? NSRegularExpression(pattern: pattern, options: opts),
          let m = re.firstMatch(in: s, range: NSRange(s.startIndex..., in: s)) else { return nil }
    return (0..<m.numberOfRanges).map { i in Range(m.range(at: i), in: s).map { String(s[$0]) } ?? "" }
}
func rxReplace(_ pattern: String, _ s: String, _ f: ([String]) -> String) -> String {
    guard let re = try? NSRegularExpression(pattern: pattern) else { return s }
    var out = "", last = s.startIndex
    for m in re.matches(in: s, range: NSRange(s.startIndex..., in: s)) {
        guard let r = Range(m.range, in: s) else { continue }
        out += s[last..<r.lowerBound]
        out += f((0..<m.numberOfRanges).map { i in Range(m.range(at: i), in: s).map { String(s[$0]) } ?? "" })
        last = r.upperBound
    }
    return out + s[last...]
}

protocol Source {
    func value(_ sheet: String?, _ r: Int, _ c: Int) -> V
    func hasSheet(_ name: String) -> Bool
}

private struct ErrBox: Error { let code: String }
private struct ParseError: Error {}

enum Formula {
    static func colName(_ c: Int) -> String {
        var n = c + 1, s = ""
        while n > 0 { let m = (n - 1) % 26; s = String(UnicodeScalar(65 + m)!) + s; n = (n - 1) / 26 }
        return s
    }
    static func colIndex(_ s: String) -> Int { s.uppercased().unicodeScalars.reduce(0) { $0 * 26 + Int($1.value) - 64 } - 1 }
    static func cellName(_ r: Int, _ c: Int) -> String { colName(c) + String(r + 1) }
    static func parseCell(_ s: String) -> (Int, Int)? {
        guard let g = rx("^\\$?([A-Za-z]{1,3})\\$?(\\d+)$", s.trimmingCharacters(in: .whitespaces)), let r = Int(g[2]), r >= 1 else { return nil }
        return (r - 1, colIndex(g[1]))
    }

    // ------------------------------------------------------------ tokens
    enum T: Equatable { case num(Double), str(String), id(String), op(String) }

    static func lex(_ src: String) -> [T] {
        let s = Array(src)
        var out: [T] = [], i = 0
        func rest() -> String { String(s[i...]) }
        while i < s.count {
            let c = s[i]
            if c.isWhitespace { i += 1 }
            else if c.isASCII && c.isNumber || (c == "." && i + 1 < s.count && s[i + 1].isNumber) {
                let m = rx("^(?:\\d*\\.?\\d+(?:[eE][+-]?\\d+)?|\\d+\\.)", rest())![0]
                out.append(.num(Double(m) ?? 0)); i += m.count
            } else if c == "\"" {
                var t = ""; i += 1
                while i < s.count { if s[i] == "\"" { if i + 1 < s.count && s[i + 1] == "\"" { t.append("\""); i += 2; continue }; break }; t.append(s[i]); i += 1 }
                i += 1; out.append(.str(t))
            } else if c == "'" {
                var e = i + 1; while e < s.count && s[e] != "'" { e += 1 }
                let name = String(s[(i + 1)..<min(e, s.count)]); i = min(e + 1, s.count)
                if let m = rx("^!\\$?[A-Za-z]{1,3}\\$?\\d+(?::\\$?[A-Za-z]{1,3}\\$?\\d+)?", rest())?[0] { out.append(.id("'\(name)'" + m)); i += m.count }
                else { out.append(.id(name)) }
            } else if c.isLetter || c == "_" || c == "$" {
                let m = rx("^[A-Za-z_\\$][A-Za-z0-9_.\\$]*(?:![A-Za-z_\\$][A-Za-z0-9_\\$]*)?(?::\\$?[A-Za-z]{1,3}\\$?\\d+)?", rest())?[0] ?? String(c)
                out.append(.id(m)); i += max(1, m.count)
            } else {
                let two = i + 1 < s.count ? String(s[i...(i + 1)]) : ""
                if ["<=", ">=", "<>"].contains(two) { out.append(.op(two)); i += 2 } else { out.append(.op(String(c))); i += 1 }
            }
        }
        return out
    }

    // ------------------------------------------------------------ parser
    indirect enum Node {
        case val(V)
        case ref(sheet: String?, r1: Int, c1: Int, r2: Int, c2: Int, range: Bool)
        case bin(String, Node, Node)
        case neg(Node)
        case call(String, [Node])
    }

    private final class P {
        let t: [T]; var i = 0
        init(_ t: [T]) { self.t = t }
        func peek() -> T? { i < t.count ? t[i] : nil }
        func isOp(_ s: String) -> Bool { peek() == .op(s) }
        func opIn(_ set: [String]) -> String? { if case .op(let o)? = peek(), set.contains(o) { return o }; return nil }
        func expect(_ s: String) throws { guard isOp(s) else { throw ParseError() }; i += 1 }

        func expr() throws -> Node { try cmp() }
        func cmp() throws -> Node { var a = try concat(); while let o = opIn(["=", "<>", "<", ">", "<=", ">="]) { i += 1; a = .bin(o, a, try concat()) }; return a }
        func concat() throws -> Node { var a = try add(); while isOp("&") { i += 1; a = .bin("&", a, try add()) }; return a }
        func add() throws -> Node { var a = try mul(); while let o = opIn(["+", "-"]) { i += 1; a = .bin(o, a, try mul()) }; return a }
        func mul() throws -> Node { var a = try pow(); while let o = opIn(["*", "/"]) { i += 1; a = .bin(o, a, try pow()) }; return a }
        func pow() throws -> Node { var a = try unary(); while isOp("^") { i += 1; a = .bin("^", a, try unary()) }; return a }
        func unary() throws -> Node {
            if isOp("-") { i += 1; return .neg(try unary()) }
            if isOp("+") { i += 1; return try unary() }
            var a = try atom()
            while isOp("%") { i += 1; a = .bin("/", a, .val(.num(100))) }
            return a
        }
        func atom() throws -> Node {
            guard let tk = peek() else { throw ParseError() }
            i += 1
            switch tk {
            case .num(let d): return .val(.num(d))
            case .str(let s): return .val(.str(s))
            case .op(let o):
                if o == "(" { let e = try expr(); try expect(")"); return e }
                throw ParseError()
            case .id(let name):
                let up = name.uppercased()
                if isOp("(") {
                    i += 1; var args: [Node] = []
                    if !isOp(")") {
                        while true {
                            args.append(isOp(",") || isOp(";") || isOp(")") ? .val(.empty) : try expr())
                            if isOp(",") || isOp(";") { i += 1 } else { break }
                        }
                    }
                    try expect(")")
                    return .call(up, args)
                }
                if up == "TRUE" { return .val(.bool(true)) }
                if up == "FALSE" { return .val(.bool(false)) }
                return ref(name) ?? .val(.err("#NAME?"))
            }
        }
        func ref(_ s: String) -> Node? {
            var sheet: String?, rest = s
            if let bang = s.lastIndex(of: "!") {
                sheet = String(s[..<bang]).trimmingCharacters(in: CharacterSet(charactersIn: "'"))
                rest = String(s[s.index(after: bang)...])
            }
            let parts = rest.split(separator: ":", omittingEmptySubsequences: false).map(String.init)
            guard let a = Formula.parseCell(parts[0]) else { return nil }
            var b = a
            if parts.count > 1 { guard let x = Formula.parseCell(parts[1]) else { return nil }; b = x }
            return .ref(sheet: sheet, r1: min(a.0, b.0), c1: min(a.1, b.1), r2: max(a.0, b.0), c2: max(a.1, b.1), range: parts.count > 1)
        }
    }

    static func parse(_ src: String) throws -> Node {
        let p = P(lex(src.hasPrefix("=") ? String(src.dropFirst()) : src))
        let n = try p.expr()
        if p.peek() != nil { throw ParseError() }
        return n
    }

    // ------------------------------------------------------------ evaluation
    static func eval(_ src: String, _ ctx: Source, home: String?) -> V {
        guard let n = try? parse(src) else { return .err("#ERROR!") }
        let v = ev(n, ctx, home)
        switch v {
        case .area(let a): return a.v.first.map { $0 == .empty ? .num(0) : $0 } ?? .num(0)
        case .empty: return .num(0)
        default: return v
        }
    }

    private static func ev(_ n: Node, _ ctx: Source, _ home: String?) -> V {
        switch n {
        case .val(let v): return v
        case .ref(let sheet, let r1, let c1, let r2, let c2, let range):
            if let s = sheet, !ctx.hasSheet(s) { return .err("#REF!") }
            let sh = sheet ?? home
            if !range { return ctx.value(sh, r1, c1) }
            let rows = r2 - r1 + 1, cols = c2 - c1 + 1
            guard rows * cols <= 2_000_000 else { return .err("#REF!") }
            return .area(Area(rows: rows, cols: cols, v: (0..<(rows * cols)).map { ctx.value(sh, r1 + $0 / cols, c1 + $0 % cols) }))
        case .neg(let a):
            let v = scalar(ev(a, ctx, home))
            if v.isErr { return v }
            let x = num(v); if case .num(let d) = x { return .num(-d) }; return x
        case .bin(let op, let a, let b): return bin(op, scalar(ev(a, ctx, home)), scalar(ev(b, ctx, home)))
        case .call(let name, let args): return call(name, args, ctx, home)
        }
    }

    static func scalar(_ v: V) -> V {
        if case .area(let a) = v { return a.rows == 1 && a.cols == 1 ? a[0, 0] : .err("#VALUE!") }
        return v
    }

    static func num(_ v: V) -> V {
        switch v {
        case .empty: return .num(0)
        case .num: return v
        case .bool(let b): return .num(b ? 1 : 0)
        case .err: return v
        case .str(let s0):
            let s = s0.trimmingCharacters(in: .whitespaces)
            if s.isEmpty { return .num(0) }
            let pct = s.hasSuffix("%")
            let core = (pct ? String(s.dropLast()) : s).replacingOccurrences(of: ",", with: "")
            if rx("^[+-]?(\\d+\\.?\\d*|\\.\\d+)([eE][+-]?\\d+)?$", core) != nil, let d = Double(core) { return .num(pct ? d / 100 : d) }
            if let d = dateSerial(s) { return .num(d) }
            return .err("#VALUE!")
        case .area: return .err("#VALUE!")
        }
    }

    static func text(_ v: V) -> String {
        switch v {
        case .empty: return ""
        case .num(let d): return fmtNum(d)
        case .bool(let b): return b ? "TRUE" : "FALSE"
        case .str(let s): return s
        case .err(let e): return e
        case .area: return "#VALUE!"
        }
    }

    static func fmtNum(_ d: Double) -> String {
        if d.isNaN || d.isInfinite { return "#NUM!" }
        if d == d.rounded(.down) && abs(d) < 1e15 { return String(Int64(d)) }
        var s = String(format: "%.10g", locale: Locale(identifier: "en_US_POSIX"), d)
        if !s.contains("e") && s.contains(".") { while s.hasSuffix("0") { s.removeLast() }; if s.hasSuffix(".") { s.removeLast() } }
        return s
    }

    static func bool(_ v: V) -> V {
        switch v {
        case .empty: return .bool(false)
        case .bool: return v
        case .num(let d): return .bool(d != 0)
        case .err: return v
        case .str(let s): switch s.uppercased() { case "TRUE": return .bool(true); case "FALSE": return .bool(false); default: return .err("#VALUE!") }
        case .area: return .err("#VALUE!")
        }
    }

    static func compare(_ a: V, _ b: V) -> Int {
        func dflt(_ other: V) -> V { if case .str = other { return .str("") }; if case .bool = other { return .bool(false) }; return .num(0) }
        let x = a == .empty ? dflt(b) : a, y = b == .empty ? dflt(a) : b
        func rank(_ v: V) -> Int { switch v { case .num: return 0; case .str: return 1; case .bool: return 2; default: return 3 } }
        if rank(x) != rank(y) { return rank(x) < rank(y) ? -1 : 1 }
        switch (x, y) {
        case (.num(let p), .num(let q)): return p < q ? -1 : (p > q ? 1 : 0)
        case (.str(let p), .str(let q)): let l = p.lowercased(), r = q.lowercased(); return l < r ? -1 : (l > r ? 1 : 0)
        case (.bool(let p), .bool(let q)): return p == q ? 0 : (!p ? -1 : 1)
        default: return 0
        }
    }

    private static func bin(_ op: String, _ a: V, _ b: V) -> V {
        if a.isErr { return a }; if b.isErr { return b }
        if op == "&" { return .str(text(a) + text(b)) }
        if ["=", "<>", "<", ">", "<=", ">="].contains(op) {
            let c = compare(a, b)
            switch op { case "=": return .bool(c == 0); case "<>": return .bool(c != 0); case "<": return .bool(c < 0); case ">": return .bool(c > 0); case "<=": return .bool(c <= 0); default: return .bool(c >= 0) }
        }
        let xa = num(a), ya = num(b)
        guard case .num(let x) = xa else { return xa }
        guard case .num(let y) = ya else { return ya }
        switch op {
        case "+": return .num(x + y)
        case "-": return .num(x - y)
        case "*": return .num(x * y)
        case "/": return y == 0 ? .err("#DIV/0!") : .num(x / y)
        case "^": let r = Foundation.pow(x, y); return r.isNaN ? .err("#NUM!") : .num(r)
        default: return .err("#ERROR!")
        }
    }

    private static func flat(_ args: [V]) -> [V] { args.flatMap { v -> [V] in if case .area(let a) = v { return a.v }; return [v] } }

    /// numbers for SUM/AVERAGE...: in ranges only real numbers count, typed arguments are converted
    private static func nums(_ args: [V]) throws -> [Double] {
        var out: [Double] = []
        for a in args {
            if case .area(let ar) = a {
                for v in ar.v { if case .err(let e) = v { throw ErrBox(code: e) }; if case .num(let d) = v { out.append(d) } }
            } else {
                let n = num(a)
                switch n { case .num(let d): out.append(d); case .err(let e): throw ErrBox(code: e); default: break }
            }
        }
        return out
    }

    private static func crit(_ c: V) -> (V) -> Bool {
        guard case .str(let cs) = c else { return { compare($0, c) == 0 } }
        let g = rx("^(<=|>=|<>|<|>|=)?(.*)$", cs, [.dotMatchesLineSeparators]) ?? ["", "", cs]
        let op = g[1], rhsText = g[2]
        let rhs: V = Double(rhsText).map { .num($0) } ?? .str(rhsText)
        if case .str(let r) = rhs, ["", "=", "<>"].contains(op), r.contains("*") || r.contains("?") {
            let pat = "^" + NSRegularExpression.escapedPattern(for: r).replacingOccurrences(of: "\\*", with: ".*").replacingOccurrences(of: "\\?", with: ".") + "$"
            let re = try? NSRegularExpression(pattern: pat, options: [.caseInsensitive, .dotMatchesLineSeparators])
            return { v in let t = text(v); let hit = re?.firstMatch(in: t, range: NSRange(t.startIndex..., in: t)) != nil; return hit == (op != "<>") }
        }
        return { v in
            if rhs.isNum && !v.isNum && op != "<>" { return false }
            let k = compare(v, rhs)
            switch op { case "<": return k < 0; case ">": return k > 0; case "<=": return k <= 0; case ">=": return k >= 0; case "<>": return k != 0; default: return k == 0 }
        }
    }

    // ------------------------------------------------------------ dates (serial days since 1899-12-30, like Excel)
    static var cal: Calendar { var c = Calendar(identifier: .gregorian); c.timeZone = TimeZone(identifier: "UTC")!; return c }
    static let epoch: Date = Calendar(identifier: .gregorian).date(from: DateComponents(timeZone: TimeZone(identifier: "UTC"), year: 1899, month: 12, day: 30))!
    static func serial(_ y: Int, _ m: Int, _ d: Int) -> Double? {
        // months and days may overflow (DATE(2026,14,1)), like Excel
        guard let first = cal.date(from: DateComponents(year: y, month: 1, day: 1)),
              let a = cal.date(byAdding: .month, value: m - 1, to: first),
              let b = cal.date(byAdding: .day, value: d - 1, to: a) else { return nil }
        return Double(cal.dateComponents([.day], from: epoch, to: b).day ?? 0)
    }
    static func ymd(_ serial: Double) -> (Int, Int, Int, Int) {   // year, month, day, weekday (1 = Sunday)
        let d = cal.date(byAdding: .day, value: Int(serial.rounded(.down)), to: epoch) ?? epoch
        let c = cal.dateComponents([.year, .month, .day, .weekday], from: d)
        return (c.year ?? 1900, c.month ?? 1, c.day ?? 1, c.weekday ?? 1)
    }
    static func today() -> Double {
        let c = Calendar.current.dateComponents([.year, .month, .day], from: Date())
        return serial(c.year!, c.month!, c.day!) ?? 0
    }
    private static func dateSerial(_ s: String) -> Double? {
        if let g = rx("^(\\d{4})-(\\d{1,2})-(\\d{1,2})$", s), let y = Int(g[1]), let m = Int(g[2]), let d = Int(g[3]), (1...12).contains(m), (1...31).contains(d) { return serial(y, m, d) }
        if let g = rx("^(\\d{1,2})[./](\\d{1,2})[./](\\d{4})$", s), let d = Int(g[1]), let m = Int(g[2]), let y = Int(g[3]), (1...12).contains(m), (1...31).contains(d) { return serial(y, m, d) }
        return nil
    }

    private static func roundTo(_ x: Double, _ d: Int, _ mode: Int) -> Double {
        let f = Foundation.pow(10.0, Double(d)), v = x * f
        let r: Double
        switch mode {
        case 0: r = v >= 0 ? (v + 0.5 + 1e-9).rounded(.down) : -(-v + 0.5 + 1e-9).rounded(.down)
        case 1: r = v >= 0 ? (v - 1e-9).rounded(.up) : -(-v - 1e-9).rounded(.up)
        default: r = v >= 0 ? (v + 1e-9).rounded(.down) : -(-v + 1e-9).rounded(.down)
        }
        return r / f
    }

    private static func call(_ name: String, _ argNodes: [Node], _ ctx: Source, _ home: String?) -> V {
        // the lazy ones first
        switch name {
        case "IF":
            guard let first = argNodes.first else { return .err("#N/A") }
            let c = bool(scalar(ev(first, ctx, home)))
            if c.isErr { return c }
            if c == .bool(true) { return argNodes.count > 1 ? ev(argNodes[1], ctx, home) : .bool(true) }
            return argNodes.count > 2 ? ev(argNodes[2], ctx, home) : .bool(false)
        case "IFERROR", "IFNA":
            guard let first = argNodes.first else { return .err("#N/A") }
            let v = scalar(ev(first, ctx, home))
            let hit = name == "IFERROR" ? v.isErr : v == .err("#N/A")
            return hit ? (argNodes.count > 1 ? ev(argNodes[1], ctx, home) : .num(0)) : v
        default: break
        }
        let a = argNodes.map { ev($0, ctx, home) }
        func s(_ i: Int) -> V { i < a.count ? scalar(a[i]) : .empty }
        func d(_ i: Int, _ def: Double = 0) throws -> Double {
            if i >= a.count { return def }
            if case .val(.empty) = argNodes[i] { return def }
            switch num(s(i)) { case .num(let x): return x; case .err(let e): throw ErrBox(code: e); default: return def }
        }
        func t(_ i: Int) throws -> String { let v = s(i); if case .err(let e) = v { throw ErrBox(code: e) }; return text(v) }
        func area(_ i: Int) -> Area? { if i < a.count, case .area(let ar) = a[i] { return ar }; return nil }
        func n(_ x: Double) -> V { x.isNaN || x.isInfinite ? .err("#NUM!") : .num(x) }

        do {
            switch name {
            case "SUM": return .num(try nums(a).reduce(0, +))
            case "PRODUCT": return .num(try nums(a).reduce(1, *))
            case "AVERAGE": let l = try nums(a); return l.isEmpty ? .err("#DIV/0!") : .num(l.reduce(0, +) / Double(l.count))
            case "MIN": return .num(try nums(a).min() ?? 0)
            case "MAX": return .num(try nums(a).max() ?? 0)
            case "MEDIAN":
                let l = try nums(a).sorted(); if l.isEmpty { return .err("#NUM!") }
                return .num(l.count % 2 == 1 ? l[l.count / 2] : (l[l.count / 2 - 1] + l[l.count / 2]) / 2)
            case "COUNT": return .num(Double(flat(a).filter(\.isNum).count))
            case "COUNTA": return .num(Double(flat(a).filter { $0 != .empty && $0 != .str("") }.count))
            case "COUNTBLANK": return .num(Double(flat(a).filter { $0 == .empty || $0 == .str("") }.count))
            case "ABS": return .num(abs(try d(0)))
            case "INT": return .num((try d(0)).rounded(.down))
            case "SQRT": let x = try d(0); return x < 0 ? .err("#NUM!") : .num(x.squareRoot())
            case "MOD": let x = try d(0), y = try d(1); return y == 0 ? .err("#DIV/0!") : .num(x - y * (x / y).rounded(.down))
            case "POWER": return n(Foundation.pow(try d(0), try d(1)))
            case "ROUND": return .num(roundTo(try d(0), Int(try d(1)), 0))
            case "ROUNDUP": return .num(roundTo(try d(0), Int(try d(1)), 1))
            case "ROUNDDOWN", "TRUNC": return .num(roundTo(try d(0), Int(try d(1)), 2))
            case "PI": return .num(Double.pi)
            case "AND", "OR":
                let l = flat(a).filter { $0 != .empty }.map(bool)
                if let e = l.first(where: \.isErr) { return e }
                return .bool(name == "AND" ? l.allSatisfy { $0 == .bool(true) } : l.contains(.bool(true)))
            case "NOT": let b = bool(s(0)); if case .bool(let x) = b { return .bool(!x) }; return b
            case "TRUE": return .bool(true)
            case "FALSE": return .bool(false)
            case "CONCAT", "CONCATENATE":
                return .str(try flat(a).map { v -> String in if case .err(let e) = v { throw ErrBox(code: e) }; return text(v) }.joined())
            case "TEXTJOIN":
                let sep = try t(0), skip = bool(s(1)) == .bool(true)
                return .str(flat(Array(a.dropFirst(2))).filter { !skip || ($0 != .empty && $0 != .str("")) }.map(text).joined(separator: sep))
            case "LEN": return .num(Double(try t(0).count))
            case "LEFT": return .str(String(try t(0).prefix(max(0, Int(try d(1, 1))))))
            case "RIGHT": return .str(String(try t(0).suffix(max(0, Int(try d(1, 1))))))
            case "MID": return .str(String(try t(0).dropFirst(max(0, Int(try d(1)) - 1)).prefix(max(0, Int(try d(2))))))
            case "UPPER": return .str(try t(0).uppercased())
            case "LOWER": return .str(try t(0).lowercased())
            case "PROPER": return .str(try t(0).lowercased().split(separator: " ", omittingEmptySubsequences: false).map { $0.prefix(1).uppercased() + $0.dropFirst() }.joined(separator: " "))
            case "TRIM": return .str(rxReplace(" +", try t(0).trimmingCharacters(in: .whitespaces)) { _ in " " })
            case "SUBSTITUTE": let src = try t(0), f = try t(1), to = try t(2); return .str(f.isEmpty ? src : src.replacingOccurrences(of: f, with: to))
            case "REPT": return .str(String(repeating: try t(0), count: max(0, Int(try d(1)))))
            case "FIND", "SEARCH":
                var needle = try t(0), hay = try t(1)
                if name == "SEARCH" { needle = needle.lowercased(); hay = hay.lowercased() }
                let start = max(0, Int(try d(2, 1)) - 1)
                guard start <= hay.count else { return .err("#VALUE!") }
                let from = hay.index(hay.startIndex, offsetBy: start)
                if needle.isEmpty { return .num(Double(start + 1)) }
                guard let r = hay.range(of: needle, range: from..<hay.endIndex) else { return .err("#VALUE!") }
                return .num(Double(hay.distance(from: hay.startIndex, to: r.lowerBound) + 1))
            case "VALUE": return num(.str(try t(0)))
            case "TEXT": let x = num(s(0)); guard case .num(let v) = x else { return x }; return .str(NumFmt.format(v, try t(1)))
            case "TODAY": return .num(today())
            case "NOW":
                let c = Calendar.current.dateComponents([.hour, .minute, .second], from: Date())
                let h: Int = c.hour ?? 0, mi: Int = c.minute ?? 0, sec: Int = c.second ?? 0
                let secs = Double(h * 3600 + mi * 60 + sec)
                return .num(today() + secs / 86400)
            case "DATE": return serial(Int(try d(0)), Int(try d(1)), Int(try d(2))).map { .num($0) } ?? .err("#NUM!")
            case "YEAR": return .num(Double(ymd(try d(0)).0))
            case "MONTH": return .num(Double(ymd(try d(0)).1))
            case "DAY": return .num(Double(ymd(try d(0)).2))
            case "WEEKDAY": return .num(Double(ymd(try d(0)).3))
            case "DAYS": return .num(try d(0) - d(1))
            case "EDATE":
                let base = cal.date(byAdding: .day, value: Int(try d(0)), to: epoch)!
                let m = cal.date(byAdding: .month, value: Int(try d(1)), to: base)!
                return .num(Double(cal.dateComponents([.day], from: epoch, to: m).day ?? 0))
            case "SUMIF", "COUNTIF", "AVERAGEIF":
                let range = area(0) ?? Area(rows: 1, cols: 1, v: [s(0)])
                let p = crit(s(1)), sum = area(2) ?? range
                let hits = range.v.indices.filter { p(range.v[$0]) }
                func at(_ i: Int) -> Double? { i < sum.v.count ? sum.v[i].double : nil }
                switch name {
                case "COUNTIF": return .num(Double(hits.count))
                case "SUMIF": return .num(hits.compactMap(at).reduce(0, +))
                default: let l = hits.compactMap(at); return l.isEmpty ? .err("#DIV/0!") : .num(l.reduce(0, +) / Double(l.count))
                }
            case "SUMIFS", "COUNTIFS":
                let off = name == "SUMIFS" ? 1 : 0
                guard let first = area(off) else { return .err("#VALUE!") }
                var ok = Array(repeating: true, count: first.v.count)
                var i = off
                while i + 1 < a.count {
                    guard let r = area(i) else { return .err("#VALUE!") }
                    let p = crit(s(i + 1))
                    for k in ok.indices where !p(k < r.v.count ? r.v[k] : .empty) { ok[k] = false }
                    i += 2
                }
                if name == "COUNTIFS" { return .num(Double(ok.filter { $0 }.count)) }
                guard let sr = area(0) else { return .err("#VALUE!") }
                return .num(ok.indices.filter { ok[$0] }.compactMap { $0 < sr.v.count ? sr.v[$0].double : nil }.reduce(0, +))
            case "VLOOKUP", "HLOOKUP":
                let key = s(0)
                guard let tab = area(1) else { return .err("#N/A") }
                let idx = Int(try d(2)) - 1
                let approx = a.count < 4 || bool(s(3)) == .bool(true)
                let vert = name == "VLOOKUP"
                let count = vert ? tab.rows : tab.cols
                if idx < 0 || idx >= (vert ? tab.cols : tab.rows) { return .err("#REF!") }
                func keyAt(_ i: Int) -> V { vert ? tab[i, 0] : tab[0, i] }
                func valAt(_ i: Int) -> V { vert ? tab[i, idx] : tab[idx, i] }
                if !approx { let p = crit(key); return (0..<count).first { p(keyAt($0)) }.map(valAt) ?? .err("#N/A") }
                var best = -1
                for i in 0..<count { let k = keyAt(i); if k == .empty { continue }; if compare(k, key) <= 0 { best = i } else { break } }
                return best < 0 ? .err("#N/A") : valAt(best)
            case "INDEX":
                guard let tab = area(0) else { return s(0) }
                let r = Int(try d(1, 1)), c = Int(try d(2, 1))
                if tab.rows == 1 && a.count == 2 { return r >= 1 && r <= tab.v.count ? tab.v[r - 1] : .err("#REF!") }
                return (1...max(1, tab.rows)).contains(r) && (1...max(1, tab.cols)).contains(c) ? tab[r - 1, c - 1] : .err("#REF!")
            case "MATCH":
                let key = s(0)
                guard let tab = area(1) else { return .err("#N/A") }
                let type = Int(try d(2, 1))
                if type == 0 { let p = crit(key); return tab.v.firstIndex(where: p).map { .num(Double($0 + 1)) } ?? .err("#N/A") }
                var best = -1
                for (i, v) in tab.v.enumerated() { if v == .empty { continue }; let k = compare(v, key); if type > 0 ? k <= 0 : k >= 0 { best = i } else { break } }
                return best < 0 ? .err("#N/A") : .num(Double(best + 1))
            case "CHOOSE": let i = Int(try d(0)); return i >= 1 && i < a.count ? a[i] : .err("#VALUE!")
            case "ISBLANK": return .bool(s(0) == .empty)
            case "ISNUMBER": return .bool(s(0).isNum)
            case "ISTEXT": if case .str = s(0) { return .bool(true) }; return .bool(false)
            case "ISERROR": return .bool(s(0).isErr)
            case "NA": return .err("#N/A")
            case "ROWS": return .num(Double(area(0)?.rows ?? 1))
            case "COLUMNS": return .num(Double(area(0)?.cols ?? 1))
            case "PMT":
                let r = try d(0), nper = try d(1), pv = try d(2)
                if r == 0 { return nper == 0 ? .err("#DIV/0!") : .num(-pv / nper) }
                let f = Foundation.pow(1 + r, nper)
                return n(-(pv * r * f) / (f - 1))
            default: return .err("#NAME?")
            }
        } catch let e as ErrBox { return .err(e.code) } catch { return .err("#ERROR!") }
    }

    /// move the relative references of a formula by dr rows / dc columns (copy, fill down)
    static func shift(_ src: String, _ dr: Int, _ dc: Int) -> String {
        rxReplace("(?<![A-Za-z0-9_\"'])(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+)(?![A-Za-z0-9_(])", src) { g in
            let c = g[1].isEmpty ? colIndex(g[2]) + dc : colIndex(g[2])
            let r = g[3].isEmpty ? (Int(g[4]) ?? 1) - 1 + dr : (Int(g[4]) ?? 1) - 1
            return c < 0 || r < 0 ? "#REF!" : g[1] + colName(c) + g[3] + String(r + 1)
        }
    }

    /// rows (or columns) were inserted (n > 0) or deleted (n < 0) at `at`: move every reference behind it
    static func adjust(_ src: String, at: Int, n: Int, rows: Bool) -> String {
        rxReplace("(?<![A-Za-z0-9_\"'])(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+)(?![A-Za-z0-9_(])", src) { g in
            var c = colIndex(g[2]), r = (Int(g[4]) ?? 1) - 1
            let pos = rows ? r : c
            if n < 0 && pos >= at && pos < at - n { return "#REF!" }
            if pos >= at { if rows { r += n } else { c += n } }
            return g[1] + colName(c) + g[3] + String(r + 1)
        }
    }
}
