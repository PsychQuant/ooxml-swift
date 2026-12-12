import Foundation

/// Describes where two serializations of one XML part first diverge, without
/// quoting either of them (PsychQuant/ooxml-swift#94).
///
/// The description goes into `ReverseExtractor.FormGap.xmlPath` and into test
/// failure messages, which callers print and CI stores. It therefore carries
/// markup structure only: the byte offset, both lengths and, for each side,
/// the element path to the divergence (element names with a same-name
/// sibling index), the attribute name when the offset falls inside an
/// attribute, and which kind of markup the offset is in. Text content,
/// attribute values, comments, processing instructions and CDATA are never
/// copied into it, and a name with a character outside `A-Z a-z 0-9 _ . : -`
/// is written as `?`.
enum ByteMismatchLocator {

    /// Longest element or attribute name copied into the description. Real
    /// names are short; the cap keeps a malformed "name" from carrying an
    /// arbitrary amount of the document.
    static let maxNameLength = 64

    static func describe(source: Data, rebuilt: Data) -> String {
        let a = [UInt8](source)
        let b = [UInt8](rebuilt)
        let n = min(a.count, b.count)
        var offset = 0
        while offset < n, a[offset] == b[offset] { offset += 1 }
        let src = locate(in: a, offset: offset)
        let out = locate(in: b, offset: offset)
        return "byte@\(offset) src-len=\(a.count) out-len=\(b.count)"
            + " src=\(src.path) (\(src.context)) out=\(out.path) (\(out.context))"
    }

    /// The structural position of `offset` in `bytes`: the open-element path
    /// and the kind of markup the offset is in. Lenient by design — it never
    /// throws, since its input may be a document cut short. It reads past
    /// `offset` only to finish the element or attribute name the offset is
    /// in.
    static func locate(in bytes: [UInt8], offset: Int) -> (path: String, context: String) {
        struct Frame {
            var name: String
            var childCounts: [String: Int] = [:]
        }
        var rootCounts: [String: Int] = [:]
        var stack: [Frame] = []
        let end = min(offset, bytes.count)

        func pathString(appending leaf: String? = nil) -> String {
            let names = stack.map(\.name) + (leaf.map { [$0] } ?? [])
            return names.isEmpty ? "/" : "/" + names.joined(separator: "/")
        }
        /// Registers a child of the current element and returns its indexed name.
        func indexedName(_ name: String) -> String {
            let count: Int
            if stack.isEmpty {
                count = (rootCounts[name] ?? 0) + 1
                rootCounts[name] = count
            } else {
                count = (stack[stack.count - 1].childCounts[name] ?? 0) + 1
                stack[stack.count - 1].childCounts[name] = count
            }
            return "\(name)[\(count)]"
        }
        func isNameByte(_ byte: UInt8) -> Bool {
            switch byte {
            case 0x20, 0x09, 0x0A, 0x0D, 0x3E, 0x2F, 0x3D, 0x3C, 0x22, 0x27: return false   // space > / = < " '
            default: return true
            }
        }
        /// A name is markup, so it is read whole even when `offset` cuts it.
        func name(from start: Int) -> (text: String, next: Int) {
            var i = start
            while i < bytes.count, isNameByte(bytes[i]) { i += 1 }
            let raw = bytes[start..<i]
            let plain = raw.count <= maxNameLength && raw.allSatisfy { byte in
                switch byte {
                case 0x30...0x39, 0x41...0x5A, 0x61...0x7A, 0x5F, 0x2E, 0x3A, 0x2D: return true
                default: return false
                }
            }
            return (plain && !raw.isEmpty ? String(decoding: raw, as: UTF8.self) : "?", i)
        }
        func starts(_ literal: String, at index: Int) -> Bool {
            let lit = Array(literal.utf8)
            guard index + lit.count <= bytes.count else { return false }
            return bytes[index..<(index + lit.count)].elementsEqual(lit)
        }
        /// Index just past `terminator` when it ends before `end`; nil when
        /// the construct is still open at `offset`.
        func skip(past terminator: String, from index: Int) -> Int? {
            let term = Array(terminator.utf8)
            var i = index
            while i + term.count <= end {
                if bytes[i..<(i + term.count)].elementsEqual(term) { return i + term.count }
                i += 1
            }
            return nil
        }

        var pos = 0
        while pos < end {
            guard bytes[pos] == 0x3C else {            // text up to the next '<'
                while pos < end, bytes[pos] != 0x3C { pos += 1 }
                continue
            }
            if starts("<!--", at: pos) {
                guard let next = skip(past: "-->", from: pos + 4) else { return (pathString(), "comment") }
                pos = next
                continue
            }
            if starts("<![CDATA[", at: pos) {
                guard let next = skip(past: "]]>", from: pos + 9) else { return (pathString(), "cdata") }
                pos = next
                continue
            }
            if starts("<?", at: pos) {
                guard let next = skip(past: "?>", from: pos + 2) else {
                    return (pathString(), "processing-instruction")
                }
                pos = next
                continue
            }
            if starts("<!DOCTYPE", at: pos) {
                // Same rule as `XmlTreeReader.skipDoctype`, which has already
                // accepted this source: a `>` inside the internal subset
                // (`[` … `]`) does not end the declaration. Ending it at the
                // first `>` would leave the scan inside an entity value, and
                // a quote there would flip the attribute state for the rest
                // of the document, so attribute values could be read as names.
                var i = pos + 9
                var depth = 0
                var next: Int?
                while i < end {
                    let byte = bytes[i]
                    if byte == 0x5B { depth += 1 }                 // [
                    else if byte == 0x5D { depth -= 1 }            // ]
                    else if byte == 0x3E, depth <= 0 { next = i + 1; break }   // >
                    i += 1
                }
                guard let next else { return (pathString(), "declaration") }
                pos = next
                continue
            }
            if starts("<!", at: pos) {
                guard let next = skip(past: ">", from: pos + 2) else { return (pathString(), "declaration") }
                pos = next
                continue
            }
            if starts("</", at: pos) {
                guard let next = skip(past: ">", from: pos + 2) else { return (pathString(), "end-tag") }
                if !stack.isEmpty { stack.removeLast() }
                pos = next
                continue
            }

            // Start tag (or empty-element tag).
            let (elementName, afterName) = name(from: pos + 1)
            let indexed = indexedName(elementName)
            var i = afterName
            var attribute: String?
            var closed = false
            var selfClosing = false
            while i < end {
                let byte = bytes[i]
                if byte == 0x3E {                       // '>'
                    closed = true
                    selfClosing = i > pos && bytes[i - 1] == 0x2F
                    i += 1
                    break
                }
                if byte == 0x22 || byte == 0x27 {       // quoted attribute value
                    var j = i + 1
                    while j < end, bytes[j] != byte { j += 1 }
                    if j >= end {
                        let suffix = attribute.map { "/@\($0)" } ?? ""
                        return (pathString(appending: indexed) + suffix, "attribute-value")
                    }
                    i = j + 1
                    attribute = nil
                    continue
                }
                if isNameByte(byte) {
                    let (attributeName, next) = name(from: i)
                    attribute = attributeName
                    i = next
                    continue
                }
                i += 1                                  // whitespace, '=', '/'
            }
            guard closed else {
                let suffix = attribute.map { "/@\($0)" } ?? ""
                return (pathString(appending: indexed) + suffix, "start-tag")
            }
            if !selfClosing { stack.append(Frame(name: indexed)) }
            pos = i
        }
        // `offset` is exactly at a markup boundary (or past the end).
        if offset >= bytes.count { return (pathString(), "end-of-data") }
        return (pathString(), bytes[offset] == 0x3C ? "markup-boundary" : "text")
    }
}
