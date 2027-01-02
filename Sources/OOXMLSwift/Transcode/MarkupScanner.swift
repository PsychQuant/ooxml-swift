// MarkupScanner.swift
// The one lexical scan behind every raw-channel slot (#258).

/// Walks the tags of an XML string once, front to back. Comments, CDATA
/// sections, processing instructions and other `<!` markup are passed over as
/// a whole, and a `>` inside a quoted attribute value does not end a tag.
///
/// By UTF-8 code unit: everything it looks for is ASCII, and a `Character`
/// can be markup together with the combining mark that follows it.
struct MarkupScanner {

    struct Tag {
        enum Kind { case open, close, empty }
        let kind: Kind
        let name: Substring
        /// From the `<` to just past the `>`.
        let range: Range<String.Index>
        /// Start of the attribute region (just past the tag name).
        let attrStart: String.Index
        /// Index of the `>` itself.
        let gtIndex: String.Index

        var end: String.Index { range.upperBound }
        var selfClosing: Bool { kind == .empty }
    }

    private let xml: String
    private let limit: String.Index
    private(set) var position: String.Index

    /// Scans `range` of `xml`, or all of it. The range must not start inside
    /// a tag or other markup.
    init(_ xml: String, in range: Range<String.Index>? = nil) {
        self.xml = xml
        position = range?.lowerBound ?? xml.startIndex
        limit = range?.upperBound ?? xml.endIndex
    }

    /// Goes on from `index`, which must lie ahead.
    mutating func move(to index: String.Index) { position = max(position, index) }

    /// The next tag, or nil at the end or where the rest is not a whole tag.
    mutating func next() -> Tag? {
        let bytes = xml.utf8
        while let lt = bytes[position..<limit].firstIndex(of: UInt8(ascii: "<")) {
            if let end = Self.endOfSkipped(at: lt, in: xml, limit: limit) {
                position = end
                continue
            }
            guard let tag = Self.tag(at: lt, in: xml, limit: limit) else { break }
            position = tag.end
            return tag
        }
        position = limit
        return nil
    }

    /// Where the comment, CDATA section, processing instruction or other `<!`
    /// markup that starts at `lt` ends; nil when something else starts there.
    /// One that is never closed takes the rest.
    static func endOfSkipped(
        at lt: String.Index, in xml: String, limit: String.Index
    ) -> String.Index? {
        let rest = xml.utf8[lt..<limit]
        let forms: [(opening: String, closing: String)] = [
            ("<!--", "-->"), (cdataOpening, cdataClosing), ("<?", "?>"), ("<!", ">"),
        ]
        guard let form = forms.first(where: { rest.starts(with: $0.opening.utf8) }) else { return nil }
        let closing = Array(form.closing.utf8)
        var i = xml.utf8.index(lt, offsetBy: form.opening.utf8.count)
        while let candidate = xml.utf8[i..<limit].firstIndex(of: closing[0]) {
            if xml.utf8[candidate..<limit].starts(with: closing) {
                return xml.utf8.index(candidate, offsetBy: closing.count)
            }
            i = xml.utf8.index(after: candidate)
        }
        return limit
    }

    /// The characters inside a CDATA section; nil for other markup.
    static func cdataText(_ markup: Substring) -> Substring? {
        let bytes = markup.utf8
        guard bytes.starts(with: cdataOpening.utf8) else { return nil }
        let start = bytes.index(bytes.startIndex, offsetBy: cdataOpening.utf8.count)
        let closed = bytes.count >= cdataOpening.utf8.count + cdataClosing.utf8.count
            && bytes.suffix(cdataClosing.utf8.count).elementsEqual(cdataClosing.utf8)
        let end = closed ? bytes.index(bytes.endIndex, offsetBy: -cdataClosing.utf8.count) : bytes.endIndex
        return markup[start..<end]
    }

    private static let cdataOpening = "<![CDATA["
    private static let cdataClosing = "]]>"

    private static func tag(at lt: String.Index, in xml: String, limit: String.Index) -> Tag? {
        let bytes = xml.utf8
        var nameStart = bytes.index(after: lt)
        guard nameStart < limit else { return nil }
        let closes = bytes[nameStart] == UInt8(ascii: "/")
        if closes { nameStart = bytes.index(after: nameStart) }
        let nameEnd = bytes[nameStart..<limit].firstIndex {
            isWhitespace($0) || $0 == UInt8(ascii: ">") || $0 == UInt8(ascii: "/")
        } ?? limit

        var quote: UInt8?
        var last: UInt8 = 0
        var i = nameEnd
        while i < limit {
            let byte = bytes[i]
            if let open = quote {
                if byte == open { quote = nil }
            } else if byte == UInt8(ascii: "\"") || byte == UInt8(ascii: "'") {
                quote = byte
            } else if byte == UInt8(ascii: ">") {
                let kind: Tag.Kind = closes ? .close : (last == UInt8(ascii: "/") ? .empty : .open)
                return Tag(kind: kind, name: xml[nameStart..<nameEnd],
                           range: lt..<bytes.index(after: i), attrStart: nameEnd, gtIndex: i)
            }
            last = byte
            i = bytes.index(after: i)
        }
        return nil
    }

    private static func isWhitespace(_ byte: UInt8) -> Bool {
        Unicode.Scalar(byte).isXMLWhitespace
    }
}
