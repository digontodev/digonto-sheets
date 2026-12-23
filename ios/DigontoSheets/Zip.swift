import Foundation
import ZIPFoundation

// zip + a tiny XML tree (shared with Digonto Write)

enum Zip {
    static func read(_ data: Data) throws -> [String: Data] {
        let a = try Archive(data: data, accessMode: .read)
        var out: [String: Data] = [:]
        for e in a where e.type == .file {
            var d = Data()
            _ = try a.extract(e) { d.append($0) }
            out[e.path] = d
        }
        return out
    }

    static func write(_ files: [(String, Data)]) throws -> Data {
        let a = try Archive(data: Data(), accessMode: .create)
        for (name, d) in files {
            try a.addEntry(with: name, type: .file, uncompressedSize: Int64(d.count), compressionMethod: .deflate) { pos, size in
                d.subdata(in: Int(pos)..<Int(pos) + size)
            }
        }
        return a.data ?? Data()
    }
}

/// a tiny XML tree (iOS has no XMLDocument)
final class XNode {
    let name: String            // local name, without the prefix
    var attrs: [String: String] = [:]   // keys without the prefix
    var kids: [XNode] = []
    var text = ""
    init(_ n: String) { name = n }
    func kid(_ n: String) -> XNode? { kids.first { $0.name == n } }
    func all(_ n: String) -> [XNode] { kids.filter { $0.name == n } }
    func deep(_ n: String) -> [XNode] { var o: [XNode] = []; for k in kids { if k.name == n { o.append(k) }; o += k.deep(n) }; return o }
    var allText: String { name == "t" || name == "#text" ? text : kids.map(\.allText).joined() }
    func on(_ n: String) -> Bool {
        guard let k = kid(n) else { return false }
        let v = k.attrs["val"] ?? ""
        return v.isEmpty || !(v == "0" || v == "false" || v == "none")
    }

    static func parse(_ d: Data) -> XNode? {
        let p = XMLParser(data: d)
        let b = Builder()
        p.delegate = b
        p.shouldProcessNamespaces = false
        guard p.parse() else { return nil }
        return b.root
    }

    private final class Builder: NSObject, XMLParserDelegate {
        var root: XNode?
        var stack: [XNode] = []
        private func local(_ s: String) -> String { s.split(separator: ":").last.map(String.init) ?? s }
        func parser(_ p: XMLParser, didStartElement e: String, namespaceURI: String?, qualifiedName: String?, attributes a: [String: String]) {
            let n = XNode(local(e))
            for (k, v) in a { n.attrs[local(k)] = v; n.attrs[k] = v }
            stack.last?.kids.append(n)
            if root == nil { root = n }
            stack.append(n)
        }
        func parser(_ p: XMLParser, didEndElement e: String, namespaceURI: String?, qualifiedName: String?) { stack.removeLast() }
        func parser(_ p: XMLParser, foundCharacters s: String) {
            guard let top = stack.last else { return }
            if top.name == "t" { top.text += s } else { let t = XNode("#text"); t.text = s; top.kids.append(t) }
        }
    }
}

func esc(_ s: String) -> String {
    s.replacingOccurrences(of: "&", with: "&amp;").replacingOccurrences(of: "<", with: "&lt;").replacingOccurrences(of: ">", with: "&gt;").replacingOccurrences(of: "\"", with: "&quot;")
}

