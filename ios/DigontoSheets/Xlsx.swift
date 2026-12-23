import Foundation

/// XLSX (read + write, with formulas, bold/italic, alignment, fills and number formats), ODS (read) and CSV, like Xlsx.kt.
enum Xlsx {
    struct Failure: LocalizedError { let errorDescription: String? }

    static let builtin: [Int: String] = [0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 14: "dd.mm.yyyy",
        15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 20: "hh:mm", 21: "hh:mm:ss", 22: "dd.mm.yyyy hh:mm", 49: "@"]

    static func read(_ bytes: Data) throws -> Book {
        let f = try Zip.read(bytes)
        guard let wbData = f["xl/workbook.xml"], let wb = XNode.parse(wbData) else { throw Failure(errorDescription: "This is not an Excel workbook (.xlsx).") }
        var rels: [String: String] = [:]
        if let d = f["xl/_rels/workbook.xml.rels"], let x = XNode.parse(d) { for r in x.all("Relationship") { rels[r.attrs["Id"] ?? ""] = r.attrs["Target"] ?? "" } }
        let shared: [String] = f["xl/sharedStrings.xml"].flatMap(XNode.parse).map { $0.all("si").map { si in si.deep("t").map(\.text).joined() } } ?? []
        let styles = f["xl/styles.xml"].flatMap(XNode.parse).map(readStyles) ?? []
        let book = Book()
        for s in wb.deep("sheet") {
            let name = s.attrs["name"] ?? "Sheet\(book.sheets.count + 1)"
            guard let target = rels[s.attrs["r:id"] ?? s.attrs["id"] ?? ""] else { continue }
            let path = target.hasPrefix("/") ? String(target.dropFirst()) : "xl/" + (target.hasPrefix("./") ? String(target.dropFirst(2)) : target)
            guard let data = f[path], let root = XNode.parse(data) else { continue }
            let sh = Sheet(name)
            for c in root.deep("col") {
                guard let w = Double(c.attrs["width"] ?? "") else { continue }
                let lo = Int(c.attrs["min"] ?? "") ?? 1, hi = min(Int(c.attrs["max"] ?? "") ?? 1, 200)
                if lo <= hi { for i in lo...hi { sh.colWidth[i - 1] = w } }
            }
            if let p = root.deep("pane").first, (p.attrs["state"] ?? "").hasPrefix("frozen") { sh.frozenRows = Int(Double(p.attrs["ySplit"] ?? "") ?? 0) }
            for c in root.deep("c") {
                guard let rc = Formula.parseCell(c.attrs["r"] ?? "") else { continue }
                let r = rc.0, col = rc.1
                let t = c.attrs["t"] ?? ""
                let v = c.kid("v")?.allText
                let fText = c.kid("f")?.allText ?? ""
                let cell = Cell()
                if let si = Int(c.attrs["s"] ?? ""), si < styles.count { cell.style = styles[si] }
                let value: V
                switch t {
                case "s": value = v.flatMap(Int.init).flatMap { $0 < shared.count ? .str(shared[$0]) : nil } ?? .empty
                case "inlineStr": value = .str(c.deep("t").map(\.text).joined())
                case "str": value = v.map { .str($0) } ?? .empty
                case "b": value = .bool(v == "1")
                case "e": value = .err(v ?? "#VALUE!")
                default: value = v.flatMap(Double.init).map { .num($0) } ?? .empty
                }
                if !fText.trimmingCharacters(in: .whitespaces).isEmpty { cell.input = "=" + fText }
                else {
                    switch value {
                    case .empty: cell.input = ""
                    case .num(let d): cell.input = NumFmt.isDate(cell.style.fmt) ? NumFmt.format(d, cell.style.fmt.contains("h") ? "yyyy-mm-dd hh:mm" : "yyyy-mm-dd") : Formula.fmtNum(d)
                    case .bool(let b): cell.input = b ? "TRUE" : "FALSE"
                    case .str(let s): cell.input = s.hasPrefix("=") || Formula.num(.str(s)).isNum ? "'" + s : s
                    default: cell.input = Formula.text(value)
                    }
                }
                cell.value = value
                if !cell.input.isEmpty || cell.style != Style() { sh.cells[Pos(r: r, c: col)] = cell }
            }
            book.sheets.append(sh)
        }
        if book.sheets.isEmpty { book.sheets.append(Sheet("Sheet1")) }
        book.recalc()
        return book
    }

    private static func readStyles(_ root: XNode) -> [Style] {
        var fmts = builtin
        for n in root.kid("numFmts")?.all("numFmt") ?? [] { if let id = Int(n.attrs["numFmtId"] ?? "") { fmts[id] = n.attrs["formatCode"] ?? "General" } }
        let fonts: [(Bool, Bool, String)] = (root.kid("fonts")?.all("font") ?? []).map { f in
            (f.on("b"), f.on("i"), String((f.kid("color")?.attrs["rgb"] ?? "").suffix(6)))
        }
        let fills: [String] = (root.kid("fills")?.all("fill") ?? []).map { f in
            guard let p = f.kid("patternFill"), p.attrs["patternType"] == "solid" else { return "" }
            return String((p.kid("fgColor")?.attrs["rgb"] ?? "").suffix(6))
        }
        return (root.kid("cellXfs")?.all("xf") ?? []).map { x in
            let fi = Int(x.attrs["fontId"] ?? "") ?? 0
            let font = fi < fonts.count ? fonts[fi] : (false, false, "")
            let align = x.kid("alignment")?.attrs["horizontal"] ?? ""
            let fl = Int(x.attrs["fillId"] ?? "") ?? 0
            return Style(bold: font.0, italic: font.1, align: ["left", "center", "right"].contains(align) ? align : "",
                         fmt: fmts[Int(x.attrs["numFmtId"] ?? "") ?? 0] ?? "General", fill: fl < fills.count ? fills[fl] : "",
                         color: font.2 == "000000" ? "" : font.2)
        }
    }

    static func write(_ book: Book) throws -> Data {
        var styleList: [Style] = [Style()]
        func sid(_ s: Style) -> Int { if let i = styleList.firstIndex(of: s) { return i }; styleList.append(s); return styleList.count - 1 }
        let head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        let sheetsXml: [String] = book.sheets.map { sh in
            var sb = head + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
            if sh.frozenRows > 0 { sb += "<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"\(sh.frozenRows)\" topLeftCell=\"A\(sh.frozenRows + 1)\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView></sheetViews>" }
            if !sh.colWidth.isEmpty {
                sb += "<cols>" + sh.colWidth.keys.sorted().map { c in "<col min=\"\(c + 1)\" max=\"\(c + 1)\" width=\"\(sh.colWidth[c]!)\" customWidth=\"1\"/>" }.joined() + "</cols>"
            }
            sb += "<sheetData>"
            let byRow = Dictionary(grouping: sh.cells.keys, by: \.r)
            for r in byRow.keys.sorted() {
                sb += "<row r=\"\(r + 1)\">"
                for p in byRow[r]!.sorted() {
                    let cell = sh.cells[p]!
                    let ref = Formula.cellName(p.r, p.c)
                    let i = sid(cell.style), s = i == 0 ? "" : " s=\"\(i)\""
                    let v = cell.value
                    if cell.isFormula {
                        let f = "<f>\(esc(String(cell.input.dropFirst())))</f>"
                        switch v {
                        case .num(let d): sb += "<c r=\"\(ref)\"\(s)>\(f)<v>\(Formula.fmtNum(d))</v></c>"
                        case .bool(let b): sb += "<c r=\"\(ref)\"\(s) t=\"b\">\(f)<v>\(b ? 1 : 0)</v></c>"
                        case .err(let e): sb += "<c r=\"\(ref)\"\(s) t=\"e\">\(f)<v>\(esc(e))</v></c>"
                        case .empty: sb += "<c r=\"\(ref)\"\(s)>\(f)</c>"
                        default: sb += "<c r=\"\(ref)\"\(s) t=\"str\">\(f)<v>\(esc(Formula.text(v)))</v></c>"
                        }
                    } else {
                        switch v {
                        case .empty: if !s.isEmpty { sb += "<c r=\"\(ref)\"\(s)/>" }
                        case .num(let d): sb += "<c r=\"\(ref)\"\(s)><v>\(d == d.rounded(.down) && abs(d) < 1e15 ? String(Int64(d)) : String(d))</v></c>"
                        case .bool(let b): sb += "<c r=\"\(ref)\"\(s) t=\"b\"><v>\(b ? 1 : 0)</v></c>"
                        default: sb += "<c r=\"\(ref)\"\(s) t=\"inlineStr\"><is><t xml:space=\"preserve\">\(esc(Formula.text(v)))</t></is></c>"
                        }
                    }
                }
                sb += "</row>"
            }
            return sb + "</sheetData><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></worksheet>"
        }
        // styles.xml
        var custom: [(String, Int)] = []
        let fmtIds: [Int] = styleList.map { st in
            if let b = builtin.first(where: { $0.value == st.fmt }) { return b.key }
            if let c = custom.first(where: { $0.0 == st.fmt }) { return c.1 }
            custom.append((st.fmt, 164 + custom.count)); return custom.last!.1
        }
        var fonts: [Style] = [Style()]       // only bold / italic / color are used
        var fills = ["none", "gray125"]
        let xfs: [String] = styleList.enumerated().map { i, st in
            let key = Style(bold: st.bold, italic: st.italic, color: st.color)
            let ft: Int = fonts.firstIndex(of: key) ?? { fonts.append(key); return fonts.count - 1 }()
            let fl: Int = st.fill.isEmpty ? 0 : (fills.firstIndex(of: st.fill) ?? { fills.append(st.fill); return fills.count - 1 }())
            var x = "<xf numFmtId=\"\(fmtIds[i])\" fontId=\"\(ft)\" fillId=\"\(fl)\" borderId=\"0\" xfId=\"0\""
            if fmtIds[i] != 0 { x += " applyNumberFormat=\"1\"" }
            if ft != 0 { x += " applyFont=\"1\"" }
            if fl != 0 { x += " applyFill=\"1\"" }
            x += st.align.isEmpty ? "/>" : " applyAlignment=\"1\"><alignment horizontal=\"\(st.align)\"/></xf>"
            return x
        }
        var stylesXml = head + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
        if !custom.isEmpty { stylesXml += "<numFmts count=\"\(custom.count)\">" + custom.map { "<numFmt numFmtId=\"\($0.1)\" formatCode=\"\(esc($0.0))\"/>" }.joined() + "</numFmts>" }
        stylesXml += "<fonts count=\"\(fonts.count)\">"
        for f in fonts {
            var x = "<font>"
            if f.bold { x += "<b/>" }
            if f.italic { x += "<i/>" }
            x += "<sz val=\"11\"/>"
            if !f.color.isEmpty { x += "<color rgb=\"FF\(f.color)\"/>" }
            stylesXml += x + "<name val=\"Calibri\"/></font>"
        }
        stylesXml += "</fonts>"
        stylesXml += "<fills count=\"\(fills.count)\">"
        for f in fills {
            if f == "none" || f == "gray125" { stylesXml += "<fill><patternFill patternType=\"\(f)\"/></fill>" }
            else { stylesXml += "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF\(f)\"/><bgColor indexed=\"64\"/></patternFill></fill>" }
        }
        stylesXml += "</fills>"
        stylesXml += "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
        stylesXml += "<cellXfs count=\"\(xfs.count)\">" + xfs.joined() + "</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>"

        let workbook = head + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>" +
            book.sheets.enumerated().map { i, s in "<sheet name=\"\(esc(s.name))\" sheetId=\"\(i + 1)\" r:id=\"rId\(i + 1)\"/>" }.joined() + "</sheets><calcPr fullCalcOnLoad=\"1\"/></workbook>"
        let wbRels = head + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
            book.sheets.indices.map { "<Relationship Id=\"rId\($0 + 1)\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet\($0 + 1).xml\"/>" }.joined() +
            "<Relationship Id=\"rIdS\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>"
        var types = head + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        types += "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        types += "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
        types += "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>"
        for i in book.sheets.indices { types += "<Override PartName=\"/xl/worksheets/sheet\(i + 1).xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" }
        types += "</Types>"
        let rootRels = head + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"
        var files: [(String, Data)] = [("[Content_Types].xml", Data(types.utf8)), ("_rels/.rels", Data(rootRels.utf8)), ("xl/workbook.xml", Data(workbook.utf8)),
                                       ("xl/_rels/workbook.xml.rels", Data(wbRels.utf8)), ("xl/styles.xml", Data(stylesXml.utf8))]
        for (i, s) in sheetsXml.enumerated() { files.append(("xl/worksheets/sheet\(i + 1).xml", Data(s.utf8))) }
        return try Zip.write(files)
    }

    // ------------------------------------------------------------ ODS (read)
    static func readOds(_ bytes: Data) throws -> Book {
        let f = try Zip.read(bytes)
        guard let d = f["content.xml"], let root = XNode.parse(d) else { throw Failure(errorDescription: "This is not an OpenDocument spreadsheet (.ods).") }
        let book = Book()
        for t in root.deep("table") {
            let sh = Sheet(t.attrs["table:name"] ?? "Sheet\(book.sheets.count + 1)")
            var r = 0
            for row in t.deep("table-row") {
                let rr = min(Int(row.attrs["table:number-rows-repeated"] ?? "") ?? 1, 1000)
                for _ in 0..<rr {
                    var c = 0
                    for cell in row.kids where cell.name == "table-cell" || cell.name == "covered-table-cell" {
                        let rep = min(Int(cell.attrs["table:number-columns-repeated"] ?? "") ?? 1, 200)
                        let type = cell.attrs["office:value-type"] ?? ""
                        var formula: String?
                        if var fm = cell.attrs["table:formula"], !fm.isEmpty {
                            if fm.hasPrefix("of:") { fm = String(fm.dropFirst(3)) }
                            fm = rxReplace("\\[\\.([A-Z]+\\d+)(?::\\.([A-Z]+\\d+))?\\]", fm) { g in g[1] + (g[2].isEmpty ? "" : ":" + g[2]) }
                            fm = fm.replacingOccurrences(of: ";", with: ",")
                            formula = fm.hasPrefix("=") ? fm : "=" + fm
                        }
                        let text = cell.deep("p").map(\.allText).joined(separator: "\n")
                        let input: String
                        if let formula { input = formula }
                        else if ["float", "percentage", "currency"].contains(type) { input = cell.attrs["office:value"] ?? text }
                        else if type == "date" { input = String((cell.attrs["office:date-value"] ?? "").prefix(10)) }
                        else if type == "boolean" { input = (cell.attrs["office:boolean-value"] ?? "").uppercased() }
                        else { input = text }
                        if !input.isEmpty { for i in 0..<rep { sh.cells[Pos(r: r, c: c + i)] = Cell(input, type == "percentage" ? Style(fmt: "0.00%") : Style()) } }
                        c += rep
                    }
                    r += 1
                }
            }
            book.sheets.append(sh)
        }
        if book.sheets.isEmpty { book.sheets.append(Sheet("Sheet1")) }
        book.recalc()
        return book
    }

    // ------------------------------------------------------------ CSV
    static func readCsv(_ text: String) -> Book {
        let firstLine = text.split(separator: "\n", maxSplits: 1, omittingEmptySubsequences: false).first.map(String.init) ?? ""
        let sep: Character = [";", ",", "\t"].max { a, b in firstLine.filter { $0 == a }.count < firstLine.filter { $0 == b }.count } ?? ","
        let sh = Sheet("Sheet1")
        var r = 0, c = 0, field = "", quoted = false
        func end() { if !field.isEmpty { sh.cells[Pos(r: r, c: c)] = Cell(field.hasPrefix("=") ? "'" + field : field) }; field = ""; c += 1 }
        let chars = Array(text.unicodeScalars.map(Character.init))
        var i = 0
        while i < chars.count {
            let ch = chars[i]
            if quoted {
                if ch == "\"" { if i + 1 < chars.count && chars[i + 1] == "\"" { field.append("\""); i += 1 } else { quoted = false } } else { field.append(ch) }
            } else if ch == "\"" { quoted = true }
            else if ch == sep { end() }
            else if ch == "\n" { end(); r += 1; c = 0 }
            else if ch != "\r" { field.append(ch) }
            i += 1
        }
        if !field.isEmpty || c > 0 { end() }
        let b = Book(); b.sheets = [sh]; b.recalc(); return b
    }

    static func writeCsv(_ sh: Sheet) -> String {
        var out = ""
        let mc = sh.maxCol
        guard sh.maxRow >= 0 else { return "" }
        for r in 0...sh.maxRow {
            out += (0...max(0, mc)).map { c -> String in
                let v = sh.get(r, c).map(NumFmt.show) ?? ""
                return v.contains(where: { $0 == "," || $0 == "\"" || $0 == "\n" }) ? "\"" + v.replacingOccurrences(of: "\"", with: "\"\"") + "\"" : v
            }.joined(separator: ",") + "\r\n"
        }
        return out
    }
}

/// open / save a workbook in the format its name says
enum BookFile {
    static let writable: Set<String> = ["xlsx", "csv"]
    static func read(_ d: Data, ext: String) throws -> Book {
        switch ext.lowercased() {
        case "xlsx", "xlsm": return try Xlsx.read(d)
        case "ods": return try Xlsx.readOds(d)
        case "csv", "tsv", "txt": return Xlsx.readCsv(String(decoding: d, as: UTF8.self))
        case "xls": throw Xlsx.Failure(errorDescription: "Old Excel .xls files are not supported - save it as .xlsx on the computer.")
        default: return (try? Xlsx.read(d)) ?? Xlsx.readCsv(String(decoding: d, as: UTF8.self))
        }
    }
    static func bytes(_ book: Book, ext: String, sheet: Int) throws -> Data {
        ext.lowercased() == "csv" ? Data(Xlsx.writeCsv(book.sheets[sheet]).utf8) : try Xlsx.write(book)
    }
}
