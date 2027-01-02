import Foundation

// PsychQuant/ooxml-swift#90: one place that makes a serialized part
// namespace-well-formed before it is emitted.
//
// A part can use a prefix its root never declared: the authoring paths stamp
// `w14:paraId` on new paragraphs, and a source written by pandoc,
// python-docx or LibreOffice often has no `xmlns:w14` on its root; an
// API-built header or footer starts from a five-namespace template; a raw
// block element carries whatever prefixes its XML had. Guessing from the
// typed model which prefixes the output will use missed surfaces (nested
// tables, raw blocks), so the check reads the serialized part itself: every
// prefix used on an element or attribute name with no declaration in scope
// gets one on the root start tag, when its URI is known
// (`WordDocument.standardWordNamespaces`).
//
// The check is exact, not textual: "w14:" in character data, in an attribute
// value or in a comment is not a use, and a prefix bound further down (the
// surgical writer and the graft path bind on the block itself) is not
// unbound. A part with nothing unbound is returned as the same bytes.
// `mc:Ignorable` is never added or changed.

enum NamespaceDeclarationRepair {

    /// `xml` with an `xmlns:*` declaration added to its root start tag for
    /// every unbound prefix with a known URI; `xml` itself when there is none.
    static func declaringUnboundPrefixes(in xml: String) -> String {
        var text = xml
        let plan: (insertAt: Int, candidates: Set<String>)? = text.withUTF8 { bytes in
            guard let root = rootStartTag(bytes) else { return nil }
            let candidates = usedCandidates(bytes, declared: root.declared)
            return candidates.isEmpty ? nil : (root.insertAt, candidates)
        }
        guard let plan else { return xml }
        let data = Data(xml.utf8)
        guard let tree = try? XmlTreeReader.parse(data),
              let addition = addition(for: tree, among: plan.candidates) else { return xml }
        return String(decoding: inserting(addition, at: plan.insertAt, in: data), as: UTF8.self)
    }

    /// The same for a part's bytes. `parsed` is the tree these bytes were
    /// parsed into or serialized from, when the caller already has it.
    static func declaringUnboundPrefixes(in data: Data, parsed: XmlTree? = nil) -> Data {
        if let parsed {
            // The tree answers without reading the bytes.
            guard !BodySurgery.unboundPrefixes(parsed.root, scope: []).isEmpty else { return data }
        }
        let plan: (insertAt: Int, candidates: Set<String>)? = data.withUnsafeBytes { raw in
            let bytes = raw.bindMemory(to: UInt8.self)
            guard let root = rootStartTag(bytes) else { return nil }
            let candidates = parsed == nil
                ? usedCandidates(bytes, declared: root.declared)
                : knownPrefixes.subtracting(root.declared)
            return candidates.isEmpty ? nil : (root.insertAt, candidates)
        }
        guard let plan, let tree = parsed ?? (try? XmlTreeReader.parse(data)),
              let addition = addition(for: tree, among: plan.candidates) else { return data }
        return inserting(addition, at: plan.insertAt, in: data)
    }

    /// `XmlTreeWriter.serialize(tree)` with the declarations added: what a
    /// writer puts in the package for a part it emits from a tree.
    static func serialize(_ tree: XmlTree) throws -> Data {
        declaringUnboundPrefixes(in: try XmlTreeWriter.serialize(tree), parsed: tree)
    }

    // MARK: - Internals

    /// Prefixes this helper can declare.
    private static let knownPrefixes: Set<String> =
        Set(WordDocument.standardWordNamespaces.keys).subtracting(["xml", "xmlns"])

    /// The declarations to add: one per prefix the tree leaves unbound that
    /// is in `candidates`, sorted by prefix. Nil when there is none.
    private static func addition(for tree: XmlTree, among candidates: Set<String>) -> String? {
        let needed = BodySurgery.unboundPrefixes(tree.root, scope: []).intersection(candidates).sorted()
        guard !needed.isEmpty else { return nil }
        return needed.map { " xmlns:\($0)=\"\(WordDocument.standardWordNamespaces[$0]!)\"" }.joined()
    }

    private static func inserting(_ addition: String, at offset: Int, in data: Data) -> Data {
        var out = Data(capacity: data.count + addition.utf8.count)
        out.append(data.prefix(offset))
        out.append(contentsOf: addition.utf8)
        out.append(data.dropFirst(offset))
        return out
    }

    private static func isSpace(_ b: UInt8) -> Bool { b == 0x20 || b == 0x09 || b == 0x0A || b == 0x0D }

    /// The prefixes the root start tag declares, and where a new declaration
    /// goes: after the last `xmlns` attribute, or after the element name when
    /// there is none. Nil when the prolog or the tag is not what a writer
    /// here produces (a DOCTYPE, text before the root, a malformed attribute).
    private static func rootStartTag(_ b: UnsafeBufferPointer<UInt8>) -> (declared: Set<String>, insertAt: Int)? {
        let n = b.count
        var i = 0
        if n >= 3, b[0] == 0xEF, b[1] == 0xBB, b[2] == 0xBF { i = 3 }
        func find(_ pattern: [UInt8], from start: Int) -> Int? {
            guard n >= pattern.count else { return nil }
            var k = start
            while k <= n - pattern.count {
                if (0..<pattern.count).allSatisfy({ b[k + $0] == pattern[$0] }) { return k }
                k += 1
            }
            return nil
        }
        while true {
            while i < n, isSpace(b[i]) { i += 1 }
            guard i + 1 < n, b[i] == UInt8(ascii: "<") else { return nil }
            if b[i + 1] == UInt8(ascii: "?") {
                guard let end = find(Array("?>".utf8), from: i + 2) else { return nil }
                i = end + 2
            } else if b[i + 1] == UInt8(ascii: "!") {
                guard i + 3 < n, b[i + 2] == UInt8(ascii: "-"), b[i + 3] == UInt8(ascii: "-"),
                      let end = find(Array("-->".utf8), from: i + 4) else { return nil }
                i = end + 3
            } else {
                break
            }
        }
        var j = i + 1
        func atTagEnd() -> Bool { b[j] == UInt8(ascii: ">") || b[j] == UInt8(ascii: "/") }
        while j < n, !isSpace(b[j]), !atTagEnd() { j += 1 }
        guard j > i + 1, j < n else { return nil }
        var declared = Set<String>()
        var insertAt = j
        while true {
            while j < n, isSpace(b[j]) { j += 1 }
            guard j < n else { return nil }
            if atTagEnd() { break }
            let nameStart = j
            while j < n, b[j] != UInt8(ascii: "="), !isSpace(b[j]), !atTagEnd() { j += 1 }
            let name = String(decoding: UnsafeBufferPointer(rebasing: b[nameStart..<j]), as: UTF8.self)
            while j < n, isSpace(b[j]) { j += 1 }
            guard j < n, b[j] == UInt8(ascii: "=") else { return nil }
            j += 1
            while j < n, isSpace(b[j]) { j += 1 }
            guard j < n, b[j] == UInt8(ascii: "\"") || b[j] == UInt8(ascii: "'") else { return nil }
            let quote = b[j]
            j += 1
            while j < n, b[j] != quote { j += 1 }
            guard j < n else { return nil }
            j += 1
            if name.hasPrefix("xmlns:") {
                declared.insert(String(name.dropFirst(6)))
                insertAt = j
            } else if name == "xmlns" {
                insertAt = j
            }
        }
        return (declared, insertAt)
    }

    /// Known prefixes the root does not declare that appear somewhere in the
    /// bytes where a name can start (after `<` or after white space). Cheap
    /// and never misses a real use; it can also name a prefix that only
    /// appears in text, so the tree decides afterwards.
    private static func usedCandidates(_ b: UnsafeBufferPointer<UInt8>, declared: Set<String>) -> Set<String> {
        let candidates = knownPrefixes.subtracting(declared).map { Array($0.utf8) }
        guard let longest = candidates.map(\.count).max() else { return [] }
        var found = Set<String>()
        var k = 1
        let n = b.count
        while k < n {
            defer { k += 1 }
            guard b[k] == UInt8(ascii: ":") else { continue }
            var start = k
            while start > 0, k - start <= longest, isPrefixByte(b[start - 1]) { start -= 1 }
            let length = k - start
            guard length > 0, length <= longest, start > 0,
                  b[start - 1] == UInt8(ascii: "<") || isSpace(b[start - 1]) else { continue }
            for candidate in candidates where candidate.count == length
                && (0..<length).allSatisfy({ b[start + $0] == candidate[$0] }) {
                found.insert(String(decoding: candidate, as: UTF8.self))
            }
            if found.count == candidates.count { break }
        }
        return found
    }

    private static func isPrefixByte(_ b: UInt8) -> Bool {
        (b >= 0x30 && b <= 0x39) || (b >= 0x41 && b <= 0x5A) || (b >= 0x61 && b <= 0x7A)
    }
}
