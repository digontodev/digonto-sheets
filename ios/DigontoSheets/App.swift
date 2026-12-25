import SwiftUI
import UIKit
import UniformTypeIdentifiers

// Digonto Sheets for iPhone and iPad: the same workbooks as the computer and Android apps (.xlsx, .ods, .csv),
// formulas, formats, colours, sort, fill down, several sheets. No account, nothing leaves the phone.

enum Dg {
    /// cards and bars: white in light mode, dark plum in dark mode
    static let card = dyn(0xFFFFFF, 0x221A36)
    static let wineFixed = Color(red: 0x8A / 255, green: 0x21 / 255, blue: 0x50 / 255)
    /// a colour that follows the device: light-mode value, dark-mode value
    static func dyn(_ light: UInt32, _ dark: UInt32) -> Color {
        func c(_ v: UInt32) -> UIColor { UIColor(red: CGFloat((v >> 16) & 255) / 255, green: CGFloat((v >> 8) & 255) / 255, blue: CGFloat(v & 255) / 255, alpha: 1) }
        return Color(UIColor { $0.userInterfaceStyle == .dark ? c(dark) : c(light) })
    }
    static let night = Color(red: 0x1D / 255, green: 0x15 / 255, blue: 0x48 / 255)
    static let plum = Color(red: 0x4A / 255, green: 0x1F / 255, blue: 0x6E / 255)
    static let wine = dyn(0x8A2150, 0xFF8FA8)      // text/icons: wine in light, soft rose in dark
    static let ink = dyn(0x1B1040, 0xF3EEFA)
    static let soft = dyn(0x8A7FA6, 0xA99FC4)
    static let paper = dyn(0xF6F2FA, 0x2B2240)
    static let rose = Color(red: 1, green: 0x6F / 255, blue: 0x8E / 255)
    static let amber = Color(red: 1, green: 0xB0 / 255, blue: 0x5A / 255)
    static let deep = dyn(0x2A1241, 0xFFFFFF)
    static let dusk = LinearGradient(colors: [night, plum, wineFixed], startPoint: .topLeading, endPoint: .bottomTrailing)
    static let main = LinearGradient(colors: [rose, amber], startPoint: .leading, endPoint: .trailing)
}

struct Opened: Identifiable { let id = UUID(); let url: URL? }

@main
struct DigontoSheetsApp: App {
    @State private var opened: Opened?
    var body: some Scene {
        WindowGroup {
            OpeningHost(title: "Digonto Sheets") {
                HomeView(opened: $opened).tint(Dg.wine)
                    .onOpenURL { opened = Opened(url: $0) }
        
            }
        }
    }
}

enum Recent {
    static func list() -> [URL] {
        (UserDefaults.standard.array(forKey: "recent") as? [Data] ?? []).compactMap { d in
            var stale = false
            return try? URL(resolvingBookmarkData: d, bookmarkDataIsStale: &stale)
        }
    }
    static func add(_ u: URL) {
        guard let b = try? u.bookmarkData() else { return }
        var l = (UserDefaults.standard.array(forKey: "recent") as? [Data] ?? []).filter { d in
            var s = false; return (try? URL(resolvingBookmarkData: d, bookmarkDataIsStale: &s)) != u
        }
        l.insert(b, at: 0)
        UserDefaults.standard.set(Array(l.prefix(20)), forKey: "recent")
    }
}

struct HomeView: View {
    @Binding var opened: Opened?
    @State private var importing = false
    @State private var recent: [URL] = []

    var body: some View {
        VStack(spacing: 0) {
            VStack(alignment: .leading, spacing: 2) {
                Text("Digonto Sheets").font(.title2.bold()).foregroundStyle(.white)
                Text("Spreadsheets - XLSX, ODS, CSV").font(.caption).foregroundStyle(.white.opacity(0.8))
            }
            .frame(maxWidth: .infinity, alignment: .leading).padding(.horizontal, 18).padding(.vertical, 14)
            .background(Dg.dusk.ignoresSafeArea(edges: .top))
            List {
                Section {
                    Button { opened = Opened(url: nil) } label: {
                        Text("New spreadsheet").font(.headline).foregroundStyle(.white).frame(maxWidth: .infinity).padding(.vertical, 12)
                            .background(RoundedRectangle(cornerRadius: 14).fill(Dg.main))
                    }.listRowBackground(Color.clear)
                    Button("Open…") { importing = true }.frame(maxWidth: .infinity)
                }
                if !recent.isEmpty {
                    Section("Recent") {
                        ForEach(recent, id: \.self) { u in
                            Button(u.lastPathComponent) { opened = Opened(url: u) }.foregroundStyle(Dg.ink)
                        }
                    }
                }
            }
        }
        .background(Dg.paper)
        .onAppear { recent = Recent.list() }
        .fileImporter(isPresented: $importing, allowedContentTypes: [UTType("org.openxmlformats.spreadsheetml.sheet") ?? .data, UTType("org.oasis-open.opendocument.spreadsheet") ?? .data, .commaSeparatedText, .tabSeparatedText, .data]) { r in
            if case .success(let u) = r { opened = Opened(url: u) }
        }
        .fullScreenCover(item: $opened, onDismiss: { recent = Recent.list() }) { o in BookView(url: o.url) }
    }
}

/// the open workbook and everything the screen needs
final class Doc: ObservableObject {
    var book = Book.blank()
    @Published var sheetIx = 0
    @Published var dirty = false
    @Published var refText = "A1"
    @Published var input = ""
    @Published var tick = 0                 // bump to redraw
    let grid = GridView(frame: .zero)
    private var undoStack: [Data] = []
    var clip: [[Cell?]]?
    var clipAt = (0, 0)

    var sheet: Sheet { book.sheets[min(sheetIx, book.sheets.count - 1)] }

    init() {
        grid.onSelect = { [weak self] in self?.showCell() }
        showSheet()
    }

    func showSheet() { grid.sheet = sheet; grid.select(0, 0); tick += 1 }

    func showCell() {
        let lo = grid.lo, hi = grid.hi
        refText = lo == hi ? Formula.cellName(lo.0, lo.1) : Formula.cellName(lo.0, lo.1) + ":" + Formula.cellName(hi.0, hi.1)
        input = sheet.get(grid.selR, grid.selC)?.input ?? ""
    }

    func snapshot() {
        if let d = try? Xlsx.write(book) { undoStack.append(d); if undoStack.count > 30 { undoStack.removeFirst() } }
    }
    func undo() {
        guard let d = undoStack.popLast(), let b = try? Xlsx.read(d) else { return }
        let keep = sheetIx
        book = b; sheetIx = min(keep, b.sheets.count - 1)
        grid.sheet = sheet; changed(); showCell()
    }
    var canUndo: Bool { !undoStack.isEmpty }

    func changed() {
        book.recalc(); grid.redraw()
        dirty = true; tick += 1
    }

    /// a short explanation when the selected cell shows an error
    var hint: String? {
        guard let c = sheet.get(grid.selR, grid.selC), c.isFormula, case .err(let code) = c.value else { return nil }
        let me = Formula.cellName(grid.selR, grid.selC)
        let refs = c.input.uppercased().replacingOccurrences(of: "$", with: "")
        if refs.range(of: "(^|[^A-Z0-9])\(me)([^0-9]|$)", options: .regularExpression) != nil {
            return "This formula uses its own cell \(me). Pick other cells."
        }
        switch code {
        case "#ERROR!": return "Can't read this formula. Use : for a range (E1:E6) and ; or , between values."
        case "#REF!": return "A cell here refers back to itself, or a sheet is missing."
        case "#NAME?": return "Unknown function or name."
        case "#DIV/0!": return "Division by zero."
        case "#VALUE!": return "Text where a number is needed."
        case "#N/A": return "Value not found."
        default: return nil
        }
    }

    func commit(down: Bool) {
        let old = sheet.get(grid.selR, grid.selC)?.input ?? ""
        if input != old {
            snapshot()
            let c = sheet.cell(grid.selR, grid.selC)
            c.input = input
            if input.isEmpty && c.style == Style() { sheet.cells[Pos(r: grid.selR, c: grid.selC)] = nil }
            changed()
        }
        if down { grid.select(grid.selR + 1, grid.selC) } else { showCell() }
    }

    func eachSelected(_ f: (Int, Int) -> Void) {
        let lo = grid.lo, hi = grid.hi
        let rmax = min(hi.0, max(sheet.maxRow, lo.0)), cmax = min(hi.1, max(sheet.maxCol, lo.1))
        for r in lo.0...rmax { for c in lo.1...cmax { f(r, c) } }
    }
    func restyle(_ f: (inout Style) -> Void) {
        snapshot()
        eachSelected { r, c in let cell = sheet.cell(r, c); var s = cell.style; f(&s); cell.style = s }
        changed()
    }

    /// Σ: one cell → sum of the numbers above; a range → sums under each column
    func autoSum() -> String? {
        let lo = grid.lo, hi = grid.hi
        if lo == hi {
            var top = grid.selR - 1
            while top >= 0, sheet.get(top, grid.selC)?.value.isNum == true { top -= 1 }
            if top + 1 > grid.selR - 1 { return "No numbers above to add up" }
            snapshot()
            sheet.cell(grid.selR, grid.selC).input = "=SUM(\(Formula.cellName(top + 1, grid.selC)):\(Formula.cellName(grid.selR - 1, grid.selC)))"
        } else {
            snapshot()
            for c in lo.1...hi.1 { sheet.cell(hi.0 + 1, c).input = "=SUM(\(Formula.cellName(lo.0, c)):\(Formula.cellName(hi.0, c)))" }
        }
        changed(); showCell(); return nil
    }

    func fillDown() -> String? {
        let lo = grid.lo, hi = grid.hi
        if hi.0 == lo.0 { return "Select the cells to fill first: turn on Select range, then tap the last cell." }
        snapshot()
        for c in lo.1...hi.1 {
            guard let src = sheet.get(lo.0, c) else { continue }
            for r in (lo.0 + 1)...hi.0 {
                let dst = sheet.cell(r, c)
                dst.input = src.isFormula ? Formula.shift(src.input, r - lo.0, 0) : src.input
                dst.style = src.style
            }
        }
        changed(); return nil
    }

    func copy() {
        let lo = grid.lo, hi = grid.hi
        let rmax = max(lo.0, min(hi.0, sheet.maxRow)), cmax = max(lo.1, min(hi.1, sheet.maxCol))
        clip = (lo.0...rmax).map { r in (lo.1...cmax).map { c in sheet.get(r, c).map { Cell($0.input, $0.style) } } }
        clipAt = lo
        UIPasteboard.general.string = (lo.0...rmax).map { r in (lo.1...cmax).map { c in sheet.get(r, c).map(NumFmt.show) ?? "" }.joined(separator: "\t") }.joined(separator: "\n")
    }

    func paste() {
        snapshot()
        if let c0 = clip {
            let dr = grid.selR - clipAt.0, dc = grid.selC - clipAt.1
            for (i, row) in c0.enumerated() {
                for (j, cell) in row.enumerated() {
                    let p = Pos(r: grid.selR + i, c: grid.selC + j)
                    if let cell { sheet.cells[p] = Cell(cell.isFormula ? Formula.shift(cell.input, dr, dc) : cell.input, cell.style) } else { sheet.cells[p] = nil }
                }
            }
        } else if let text = UIPasteboard.general.string {
            for (i, line) in text.trimmingCharacters(in: .newlines).components(separatedBy: "\n").enumerated() {
                for (j, v) in line.components(separatedBy: "\t").enumerated() { sheet.cell(grid.selR + i, grid.selC + j).input = v.trimmingCharacters(in: CharacterSet(charactersIn: "\r")) }
            }
        }
        changed(); showCell()
    }

    func clear() { snapshot(); eachSelected { r, c in sheet.cells[Pos(r: r, c: c)] = nil }; changed(); showCell() }

    func sort(ascending: Bool) -> String? {
        let lo = grid.lo, hi = grid.hi
        if lo.0 == hi.0 { return "Select the rows to sort first: turn on Select range, then tap the last row." }
        snapshot()
        let rmax = min(hi.0, sheet.maxRow), cmax = sheet.maxCol, col = grid.selC
        guard rmax >= lo.0, cmax >= 0 else { return nil }
        let rows = (lo.0...rmax).map { r in (0...cmax).map { c in sheet.get(r, c) } }
        let sorted = rows.sorted { a, b in
            let x = col < a.count ? a[col]?.value ?? .empty : .empty, y = col < b.count ? b[col]?.value ?? .empty : .empty
            if x == .empty { return false }
            if y == .empty { return true }
            let k: Int
            switch (x, y) {
            case (.num(let p), .num(let q)): k = p < q ? -1 : (p > q ? 1 : 0)
            case (.num, _): k = -1
            case (_, .num): k = 1
            default: let p = Formula.text(x).lowercased(), q = Formula.text(y).lowercased(); k = p < q ? -1 : (p > q ? 1 : 0)
            }
            return ascending ? k < 0 : k > 0
        }
        for (i, row) in sorted.enumerated() { for (j, cell) in row.enumerated() { sheet.cells[Pos(r: lo.0 + i, c: j)] = cell } }
        changed(); return nil
    }

    func rowsCols(_ w: Int) {
        let lo = grid.lo, hi = grid.hi
        snapshot()
        switch w {
        case 0: sheet.insertRows(lo.0, 1)
        case 1: sheet.insertRows(hi.0 + 1, 1)
        case 2: sheet.deleteRows(lo.0, hi.0 - lo.0 + 1)
        case 3: sheet.insertCols(lo.1, 1)
        case 4: sheet.insertCols(hi.1 + 1, 1)
        case 5: sheet.deleteCols(lo.1, hi.1 - lo.1 + 1)
        case 6: sheet.frozenRows = grid.selR + 1
        case 7: sheet.frozenRows = 0
        case 8: for c in lo.1...hi.1 { sheet.colWidth[c] = sheet.width(c) + 4 }
        default: for c in lo.1...hi.1 { sheet.colWidth[c] = max(3, sheet.width(c) - 3) }
        }
        changed(); showCell()
    }

    func addSheet() {
        snapshot()
        var n = book.sheets.count + 1
        while book.sheet("Sheet\(n)") != nil { n += 1 }
        book.sheets.append(Sheet("Sheet\(n)")); sheetIx = book.sheets.count - 1
        changed(); showSheet()
    }
}

struct GridWrap: UIViewRepresentable {
    let grid: GridView
    func makeUIView(context: Context) -> GridView { grid }
    func updateUIView(_ v: GridView, context: Context) {}
}

struct BookView: View {
    let url: URL?
    @Environment(\.dismiss) private var dismiss
    @StateObject private var doc = Doc()
    @FocusState private var editing: Bool
    @State private var name = "New spreadsheet"
    @State private var target: URL?
    @State private var message: String?
    @State private var exporting: ExportDoc?
    @State private var confirmClose = false
    @State private var askSort = false
    @State private var renaming: Int?
    @State private var newName = ""
    @State private var askDelete: Int?
    @State private var shareURL: URL?
    @State private var extend = false

    private var main: some View {
        VStack(spacing: 0) {
            formulaBar
            GridWrap(grid: doc.grid)
            tools
            tabs
        }
        .background(Dg.paper)
        .navigationTitle((doc.dirty ? "• " : "") + name)
        .navigationBarTitleDisplayMode(.inline)
        .toolbar {
            ToolbarItem(placement: .cancellationAction) { Button("Close") { commitIfEditing(); if doc.dirty { confirmClose = true } else { dismiss() } } }
            ToolbarItemGroup(placement: .primaryAction) {
                Button("Save") { save(to: target) }
                Menu {
                    Button("Save as Excel (.xlsx)") { saveAs("xlsx") }
                    Button("Save as CSV (this sheet)") { saveAs("csv") }
                    Button("Share") { share() }
                } label: { Image(systemName: "ellipsis.circle") }
            }
        }
        .task { load() }
    }

    private var withDialogs: some View {
        main
        .alert(message ?? "", isPresented: Binding(get: { message != nil }, set: { if !$0 { message = nil } })) { Button("OK") {} }
        .confirmationDialog("Save changes?", isPresented: $confirmClose, titleVisibility: .visible) {
            Button("Save") { if save(to: target) { dismiss() } }
            Button("Don't save", role: .destructive) { dismiss() }
        }
        .confirmationDialog("Sort by column \(Formula.colName(doc.grid.selC))", isPresented: $askSort, titleVisibility: .visible) {
            Button("A → Z / 1 → 9") { message = doc.sort(ascending: true) }
            Button("Z → A / 9 → 1") { message = doc.sort(ascending: false) }
        }
    }

    var body: some View {
        NavigationStack {
            withDialogs
            .alert("Rename sheet", isPresented: Binding(get: { renaming != nil }, set: { if !$0 { renaming = nil } })) {
                TextField("Name", text: $newName)
                Button("OK") {
                    let n = newName.trimmingCharacters(in: .whitespaces)
                    if let i = renaming, !n.isEmpty, doc.book.sheet(n) == nil { doc.snapshot(); doc.book.sheets[i].name = n; doc.changed() }
                }
                Button("Cancel", role: .cancel) {}
            }
            .confirmationDialog("Delete this sheet?", isPresented: Binding(get: { askDelete != nil }, set: { if !$0 { askDelete = nil } }), titleVisibility: .visible) {
                Button("Delete", role: .destructive) {
                    if let i = askDelete, doc.book.sheets.count > 1 {
                        doc.snapshot(); doc.book.sheets.remove(at: i); doc.sheetIx = min(doc.sheetIx, doc.book.sheets.count - 1); doc.changed(); doc.showSheet()
                    }
                }
            }
            .fileExporter(isPresented: Binding(get: { exporting != nil }, set: { if !$0 { exporting = nil } }), document: exporting, contentType: .data,
                          defaultFilename: exporting?.filename) { r in
                if case .success(let u) = r { target = u; name = u.lastPathComponent; doc.dirty = false; Recent.add(u) }
                exporting = nil
            }
            .sheet(item: Binding(get: { shareURL.map { SharedFile(url: $0) } }, set: { shareURL = $0?.url })) { s in ShareSheet(items: [s.url]) }
            .onAppear { doc.grid.onEdit = { editing = true } }
        }
    }

    private var formulaBar: some View {
        HStack(spacing: 8) {
            Text(doc.refText).font(.subheadline.bold()).foregroundStyle(Dg.wine).frame(minWidth: 54)
            TextField("Type a value or =formula", text: $doc.input)
                .foregroundStyle(Dg.ink)
                .textInputAutocapitalization(.never).autocorrectionDisabled()
                .focused($editing)
                .submitLabel(.done)
                .onSubmit { doc.commit(down: true); editing = true }
                .padding(.horizontal, 10).padding(.vertical, 8)
                .background(RoundedRectangle(cornerRadius: 10).fill(Dg.paper))
            Button { doc.commit(down: false); editing = false } label: { Image(systemName: "checkmark").font(.title3.bold()).foregroundStyle(Dg.wine) }
        }
        .padding(.horizontal, 8).padding(.vertical, 6)
        .background(Dg.card)
        .overlay(alignment: .bottomLeading) {
            if let h = doc.hint {
                Text(h).font(.caption).foregroundStyle(Dg.wine)
                    .padding(.horizontal, 10).padding(.vertical, 4)
                    .background(Capsule().fill(Dg.paper))
                    .offset(x: 70, y: 22)
            }
        }
        .zIndex(1)
    }

    private var tools: some View {
        ScrollView(.horizontal, showsIndicators: false) {
            HStack(spacing: 20) {
                tb("arrow.uturn.backward") { doc.undo() }
                Button { extend.toggle(); doc.grid.extend = extend } label: {
                    Label("Select range", systemImage: "rectangle.dashed").labelStyle(.iconOnly).foregroundStyle(extend ? Dg.rose : .white)
                }
                tt("Σ") { message = doc.autoSum() }
                tb("bold") { let on = !(doc.sheet.get(doc.grid.selR, doc.grid.selC)?.style.bold ?? false); doc.restyle { $0.bold = on } }
                tb("italic") { let on = !(doc.sheet.get(doc.grid.selR, doc.grid.selC)?.style.italic ?? false); doc.restyle { $0.italic = on } }
                tb("text.alignleft") { doc.restyle { $0.align = "left" } }
                tb("text.aligncenter") { doc.restyle { $0.align = "center" } }
                tb("text.alignright") { doc.restyle { $0.align = "right" } }
                Menu {
                    ForEach(NumFmt.choices, id: \.0) { c in Button(c.0) { doc.restyle { $0.fmt = c.1 } } }
                } label: { Text("123").bold().foregroundStyle(.white) }
                Menu {
                    ForEach([("No colour", ""), ("Amber", "FFD9A0"), ("Rose", "FFC2CF"), ("Green", "C8EBD9"), ("Blue", "CFE0FA"), ("Lilac", "E3D5F5"), ("Grey", "E6E6E6")], id: \.0) { c in
                        Button(c.0) { doc.restyle { $0.fill = c.1 } }
                    }
                    Divider()
                    Button("Text: red") { doc.restyle { $0.color = "C0392B" } }
                    Button("Text: blue") { doc.restyle { $0.color = "1F6FD1" } }
                    Button("Text: black") { doc.restyle { $0.color = "" } }
                } label: { Image(systemName: "paintpalette").foregroundStyle(Dg.rose) }
                tt("Fill ↓") { message = doc.fillDown() }
                tb("doc.on.doc") { doc.copy() }
                tb("doc.on.clipboard") { doc.paste() }
                Menu {
                    ForEach(Array(["Insert row above", "Insert row below", "Delete row(s)", "Insert column left", "Insert column right", "Delete column(s)",
                                   "Freeze the top row(s) down to here", "Unfreeze", "Column wider", "Column narrower"].enumerated()), id: \.0) { i, t in
                        Button(t) { doc.rowsCols(i) }
                    }
                } label: { Image(systemName: "tablecells").foregroundStyle(.white) }
                tb("arrow.up.arrow.down") { askSort = true }
                tb("eraser") { doc.clear() }
            }
            .padding(.horizontal, 16).padding(.vertical, 12)
        }
        .background(Dg.dusk)
    }

    private var tabs: some View {
        ScrollView(.horizontal, showsIndicators: false) {
            HStack(spacing: 4) {
                ForEach(Array(doc.book.sheets.enumerated()), id: \.offset) { i, s in
                    Text(s.name).font(.subheadline).padding(.horizontal, 14).padding(.vertical, 8)
                        .foregroundStyle(i == doc.sheetIx ? Dg.deep : Dg.ink)
                        .background(Capsule().fill(i == doc.sheetIx ? AnyShapeStyle(Dg.main) : AnyShapeStyle(Color.clear)))
                        .onTapGesture { commitIfEditing(); doc.sheetIx = i; doc.showSheet() }
                        .contextMenu {
                            Button("Rename") { newName = s.name; renaming = i }
                            if doc.book.sheets.count > 1 { Button("Delete", role: .destructive) { askDelete = i } }
                        }
                }
                Button { doc.addSheet() } label: { Image(systemName: "plus").font(.headline).foregroundStyle(Dg.wine).padding(.horizontal, 14) }
            }
            .padding(.horizontal, 6).padding(.vertical, 4)
            .id(doc.tick)
        }
        .background(Dg.dyn(0xECE6F3, 0x2B2240))
    }

    private func tb(_ icon: String, _ go: @escaping () -> Void) -> some View {
        Button(action: go) { Image(systemName: icon).foregroundStyle(.white) }
    }
    private func tt(_ t: String, _ go: @escaping () -> Void) -> some View {
        Button(action: go) { Text(t).bold().foregroundStyle(.white) }
    }

    private func commitIfEditing() { if editing { doc.commit(down: false); editing = false } }

    private func load() {
        guard let u = url else { return }
        let ok = u.startAccessingSecurityScopedResource(); defer { if ok { u.stopAccessingSecurityScopedResource() } }
        do {
            let d = try Data(contentsOf: u)
            doc.book = try BookFile.read(d, ext: u.pathExtension)
            doc.sheetIx = 0; doc.showSheet(); doc.dirty = false
            name = u.lastPathComponent
            target = BookFile.writable.contains(u.pathExtension.lowercased()) ? u : nil
            Recent.add(u)
        } catch { message = "Cannot open: \(error.localizedDescription)" }
    }

    @discardableResult private func save(to u: URL?) -> Bool {
        commitIfEditing()
        guard let u else { saveAs("xlsx"); return false }
        let ok = u.startAccessingSecurityScopedResource(); defer { if ok { u.stopAccessingSecurityScopedResource() } }
        do {
            try BookFile.bytes(doc.book, ext: u.pathExtension, sheet: doc.sheetIx).write(to: u, options: .atomic)
            doc.dirty = false
            if u.pathExtension.lowercased() == "csv" { message = "Saved (CSV keeps only this sheet's values)" }
            return true
        } catch { message = "Could not save here (\(error.localizedDescription)). Use Save as."; return false }
    }

    private var baseName: String { ((target ?? url)?.deletingPathExtension().lastPathComponent) ?? "Spreadsheet" }

    private func saveAs(_ ext: String) {
        commitIfEditing()
        do { exporting = ExportDoc(data: try BookFile.bytes(doc.book, ext: ext, sheet: doc.sheetIx), filename: baseName + "." + ext) }
        catch { message = error.localizedDescription }
    }

    private func share() {
        commitIfEditing()
        let ext = (target.map { BookFile.writable.contains($0.pathExtension.lowercased()) } ?? false) ? target!.pathExtension : "xlsx"
        do {
            let u = FileManager.default.temporaryDirectory.appendingPathComponent(baseName + "." + ext)
            try BookFile.bytes(doc.book, ext: ext, sheet: doc.sheetIx).write(to: u, options: .atomic)
            shareURL = u
        } catch { message = error.localizedDescription }
    }
}

struct ExportDoc: FileDocument {
    static var readableContentTypes: [UTType] { [.data] }
    let data: Data
    let filename: String
    init(data: Data, filename: String) { self.data = data; self.filename = filename }
    init(configuration: ReadConfiguration) throws { data = configuration.file.regularFileContents ?? Data(); filename = "Spreadsheet" }
    func fileWrapper(configuration: WriteConfiguration) throws -> FileWrapper { FileWrapper(regularFileWithContents: data) }
}

struct SharedFile: Identifiable { let url: URL; var id: String { url.path } }

struct ShareSheet: UIViewControllerRepresentable {
    let items: [Any]
    func makeUIViewController(context: Context) -> UIActivityViewController { UIActivityViewController(activityItems: items, applicationActivities: nil) }
    func updateUIViewController(_ vc: UIActivityViewController, context: Context) {}
}
