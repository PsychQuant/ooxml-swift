// Hand-rolled, byte-offset-tracking XML parser for OOXML parts.
//
// Foundation `XMLParser` is a SAX-style parser that does not expose byte
// offsets per token. The byte-equal round-trip contract requires every node
// to know its source byte range, so this module implements a small
// recursive-descent parser specifically for the well-formed OOXML subset
// that Word produces. It is NOT a general-purpose XML parser:
//   - Assumes input is well-formed UTF-8 (Word always writes UTF-8). The
//     XML declaration is skipped: its `encoding` is not honoured, and bytes
//     that are not valid UTF-8 decode with U+FFFD replacement. Callers that
//     persist what they parse must gate encodings first (PsychQuant/macdoc#214,
//     `ProfileXML.requireUTF8`). Names are the exception: element names,
//     attribute names and PI targets are decoded strictly, and bytes there
//     that are not well-formed UTF-8 are an error (PsychQuant/ooxml-swift#126),
//     because a name stored with U+FFFD in it could not be written back as
//     the bytes it was read from.
//   - Does not resolve external entities or DOCTYPE.
//   - Supports the XML 1.0 productions actually present in OOXML files:
//     processing instructions, comments, elements, attributes, character
//     references, mixed content. Names follow the `Name` production of
//     XML 1.0 (Fifth Edition), non-ASCII characters included.
//
// Pure-Swift implementation; no `Foundation.XMLDocument` or `libxml2`.

import Foundation

public enum XmlTreeReaderError: Error, Equatable {
    case emptyInput
    case unexpectedEOF(at: Int)
    /// A character that cannot appear at this byte offset. Bytes in a name
    /// that are not well-formed UTF-8 are reported as U+FFFD, `at` the first
    /// offending byte (PsychQuant/ooxml-swift#126).
    case unexpectedCharacter(Character, at: Int)
    case malformedAttribute(at: Int)
    case malformedTag(at: Int)
    case mismatchedClosingTag(expected: String, found: String, at: Int)
    case invalidEntityReference(reference: String, at: Int)
    case invalidNumericReference(reference: String, at: Int)
    case unexpectedTrailingContent(at: Int)
    /// Element nesting exceeded the hostile-input guard (v1.0.1 — verify
    /// 7.1 finding: unbounded recursion was an uncatchable stack overflow).
    case nestingTooDeep(limit: Int, at: Int)
}

extension XmlTreeReaderError: LocalizedError {
    /// PsychQuant/ooxml-swift#146: none of `DocxReader`'s ~12 call sites of
    /// `XmlTreeReader.parse` catch this error, so it reaches the top-level
    /// caller exactly as thrown — every one of them, not only rels parts.
    /// Without this, `String(describing:)` on a case with an associated
    /// value renders as e.g. `unexpectedEOF(at: 248)`: a byte offset with no
    /// explanation of what the parser expected there. This does not change
    /// the error's TYPE (still `XmlTreeReaderError`, still `Equatable`, so
    /// existing case-based assertions are unaffected) — it only gives it
    /// something to say when a caller asks `localizedDescription` /
    /// `errorDescription` for one, matching the guarantee every other
    /// error type in this package (`WordError`, `XMLHardeningError`, …)
    /// already makes.
    ///
    /// **R2 correction (PsychQuant/ooxml-swift#150)**: the four cases below
    /// that carry a `Character` or `String` from the SOURCE bytes
    /// (`unexpectedCharacter`, `mismatchedClosingTag`, `invalidEntityReference`,
    /// `invalidNumericReference`) route that value through `ZipHelper.displayName`
    /// before it enters the message. The first round of this fix added
    /// `errorDescription` without that escaping — a review reproduced a
    /// 2,000,045-character message (an unterminated `&` followed by two
    /// million `A`s makes `decodeXmlEntities` capture "from `&` to the end of
    /// the text node" into `invalidEntityReference`'s `reference` with no cap)
    /// and a message containing a literal, unescaped U+000A (`<\n>` throws
    /// `unexpectedCharacter('\n', ...)`, and interpolating a `Character`
    /// drops it in verbatim) — the exact "a parser's own error text reaches a
    /// message unbounded, and a newline forges a second line" shape #150
    /// exists to close, reopened one type over. This was a regression, not a
    /// neutral gap: before `errorDescription` existed, `.localizedDescription`
    /// on this type returned Swift's generic "the operation couldn't be
    /// completed" text and leaked nothing.
    public var errorDescription: String? {
        switch self {
        case .emptyInput:
            return "the XML part is empty"
        case .unexpectedEOF(let at):
            return "the XML part ended before a tag or attribute was closed (byte offset \(at))"
        case .unexpectedCharacter(let char, let at):
            // U+FFFD is what the reader reports for bytes in a name that are
            // not well-formed UTF-8 (#126); say so, or the message shows a
            // lone replacement character and no cause.
            let cause = char == malformedUTF8Placeholder
                ? " (U+FFFD: the bytes at this offset may not be well-formed UTF-8)" : ""
            return "unexpected character '\(ZipHelper.displayName(String(char)))'\(cause) where a tag or attribute was expected (byte offset \(at))"
        case .malformedAttribute(let at):
            return "malformed attribute — expected `name=\"value\"` with matching quotes (byte offset \(at))"
        case .malformedTag(let at):
            return "malformed tag (byte offset \(at))"
        case .mismatchedClosingTag(let expected, let found, let at):
            return "closing tag </\(ZipHelper.displayName(found))> does not match the open tag <\(ZipHelper.displayName(expected))> (byte offset \(at))"
        case .invalidEntityReference(let reference, let at):
            return "invalid entity reference &\(ZipHelper.displayName(reference)); (byte offset \(at))"
        case .invalidNumericReference(let reference, let at):
            return "numeric character reference &#\(ZipHelper.displayName(reference)); does not resolve to a valid XML character (byte offset \(at))"
        case .unexpectedTrailingContent(let at):
            return "unexpected content after the document's root element (byte offset \(at))"
        case .nestingTooDeep(let limit, let at):
            return "element nesting exceeds the \(limit)-level limit (byte offset \(at))"
        }
    }
}

/// Parses a UTF-8 XML document into a lossless `XmlTree`.
public enum XmlTreeReader {

    /// Parse the given UTF-8 bytes into an `XmlTree`. The returned tree's
    /// `root` corresponds to the document element of the input. The original
    /// `data` is retained on the tree so the writer can copy clean
    /// sub-trees byte-equal.
    public static func parse(_ data: Data) throws -> XmlTree {
        guard !data.isEmpty else { throw XmlTreeReaderError.emptyInput }

        var parser = Parser(bytes: Array(data))
        try parser.skipProlog()
        let root = try parser.parseElement()
        try parser.skipTrailingWhitespaceAndComments()
        guard parser.position == parser.bytes.count else {
            throw XmlTreeReaderError.unexpectedTrailingContent(at: parser.position)
        }
        // Resolve namespace URIs throughout the tree so callers can compare
        // by URI instead of prefix.
        resolveNamespaces(root, scope: NamespaceScope())
        return XmlTree(root: root, sourceBytes: data)
    }

    // MARK: - Namespace resolution

    private static func resolveNamespaces(_ node: XmlNode, scope: NamespaceScope) {
        guard node.kind == .element else { return }
        var nextScope = scope
        for attribute in node.attributes where attribute.isNamespaceDeclaration {
            // declaredNamespacePrefix returns "" for default-NS decls.
            let prefix = attribute.declaredNamespacePrefix ?? ""
            nextScope.bind(prefix: prefix, uri: attribute.value)
        }
        node.namespaceURI = nextScope.lookup(prefix: node.prefix ?? "")
        for child in node.children {
            resolveNamespaces(child, scope: nextScope)
        }
    }
}

// MARK: - Namespace scope (immutable up-stack lookups)

private struct NamespaceScope {
    /// A prefix compared the way XML compares names: code point by code
    /// point. Swift's `String ==` is canonical equivalence, under which the
    /// prefixes `é` (U+00E9) and `é` (U+0065 U+0301) would share one binding
    /// (PsychQuant/ooxml-swift#126). Hashing the `String` is still correct:
    /// two prefixes equal here are also equal as `String`s, so they hash alike.
    private struct Prefix: Hashable {
        let name: String

        static func == (lhs: Prefix, rhs: Prefix) -> Bool {
            lhs.name.utf8.elementsEqual(rhs.name.utf8)
        }

        func hash(into hasher: inout Hasher) {
            hasher.combine(name)
        }
    }

    private var bindings: [Prefix: String] = [:]

    mutating func bind(prefix: String, uri: String) {
        bindings[Prefix(name: prefix)] = uri
    }

    func lookup(prefix: String) -> String? {
        bindings[Prefix(name: prefix)]
    }
}

// MARK: - Parser state machine

private struct Parser {
    let bytes: [UInt8]
    var position: Int = 0

    init(bytes: [UInt8]) {
        self.bytes = bytes
    }

    // MARK: - Prolog (XML decl + leading PI / comment / whitespace)

    mutating func skipProlog() throws {
        // UTF-8 BOM (EF BB BF): emitted by some tools (LibreOffice et al.);
        // skip it — total parse failure here rejected otherwise-valid parts
        // (v1.0.1 — verify 7.1 finding).
        if bytes.count >= 3, bytes[0] == 0xEF, bytes[1] == 0xBB, bytes[2] == 0xBF {
            position = max(position, 3)
        }
        skipWhitespace()
        // Optional XML declaration: <?xml ... ?>
        if peekString("<?xml") {
            _ = try parseProcessingInstruction(asNode: false)
            skipWhitespace()
        }
        // Optional sequence of comments / PIs / whitespace before root.
        while position < bytes.count {
            if peekString("<!--") {
                _ = try parseComment()
                skipWhitespace()
            } else if peekString("<?") {
                _ = try parseProcessingInstruction(asNode: false)
                skipWhitespace()
            } else if peekString("<!DOCTYPE") {
                try skipDoctype()
                skipWhitespace()
            } else {
                break
            }
        }
    }

    mutating func skipTrailingWhitespaceAndComments() throws {
        while position < bytes.count {
            skipWhitespace()
            if peekString("<!--") {
                _ = try parseComment()
            } else if peekString("<?") {
                _ = try parseProcessingInstruction(asNode: false)
            } else {
                break
            }
        }
    }

    // MARK: - Element

    /// Hostile-input guard. Word-authored content nests a handful of levels
    /// (tables ≤5); 1024 leaves enormous headroom while keeping the recursion
    /// safely inside the stack. Exceeding it throws (catchable) instead of
    /// overflowing (SIGSEGV).
    static let maxElementDepth = 1024
    var elementDepth = 0

    mutating func parseElement() throws -> XmlNode {
        elementDepth += 1
        defer { elementDepth -= 1 }
        guard elementDepth <= Self.maxElementDepth else {
            throw XmlTreeReaderError.nestingTooDeep(limit: Self.maxElementDepth, at: position)
        }
        let elementStart = position
        guard consumeByte(0x3C /* '<' */) else { // expect '<'
            throw XmlTreeReaderError.unexpectedCharacter(currentCharacter() ?? "?", at: position)
        }
        // Tag name
        let qualifiedName = try parseName()
        let (prefix, localName) = splitQualifiedName(qualifiedName)
        // Attributes
        var attributes: [XmlAttribute] = []
        while true {
            skipWhitespace()
            if position >= bytes.count {
                throw XmlTreeReaderError.unexpectedEOF(at: position)
            }
            let b = bytes[position]
            if b == 0x2F /* '/' */ {
                // Self-closing element: />
                position += 1
                guard consumeByte(0x3E /* '>' */) else {
                    throw XmlTreeReaderError.malformedTag(at: position)
                }
                let elementEnd = position
                return XmlNode.element(
                    prefix: prefix,
                    localName: localName,
                    attributes: attributes,
                    children: [],
                    sourceRange: elementStart..<elementEnd
                )
            }
            if b == 0x3E /* '>' */ {
                position += 1
                break
            }
            // Otherwise must be an attribute.
            attributes.append(try parseAttribute())
        }
        // Parse children until matching close tag.
        var children: [XmlNode] = []
        while true {
            if position >= bytes.count {
                throw XmlTreeReaderError.unexpectedEOF(at: position)
            }
            if peekString("</") {
                break
            }
            if peekString("<!--") {
                children.append(try parseComment())
                continue
            }
            if peekString("<?") {
                children.append(try parseProcessingInstruction(asNode: true))
                continue
            }
            if peekString("<![CDATA[") {
                children.append(try parseCDATA())
                continue
            }
            if bytes[position] == 0x3C /* '<' */ {
                children.append(try parseElement())
                continue
            }
            children.append(try parseText())
        }
        // Closing tag: </name>
        let closeStart = position
        guard consumeString("</") else {
            throw XmlTreeReaderError.malformedTag(at: position)
        }
        let closingName = try parseName()
        // Compared byte for byte, not with `String ==`: an end tag whose name
        // is only canonically equivalent to the start tag's (`é` precomposed
        // vs. decomposed) does not match it.
        if !closingName.utf8.elementsEqual(qualifiedName.utf8) {
            throw XmlTreeReaderError.mismatchedClosingTag(
                expected: qualifiedName, found: closingName, at: closeStart
            )
        }
        skipWhitespace()
        guard consumeByte(0x3E /* '>' */) else {
            throw XmlTreeReaderError.malformedTag(at: position)
        }
        let elementEnd = position
        return XmlNode.element(
            prefix: prefix,
            localName: localName,
            attributes: attributes,
            children: children,
            sourceRange: elementStart..<elementEnd
        )
    }

    // MARK: - Attribute

    mutating func parseAttribute() throws -> XmlAttribute {
        let qualifiedName = try parseName()
        let (prefix, localName) = splitQualifiedName(qualifiedName)
        skipWhitespace()
        guard consumeByte(0x3D /* '=' */) else {
            throw XmlTreeReaderError.malformedAttribute(at: position)
        }
        skipWhitespace()
        let quote: UInt8
        if position < bytes.count, bytes[position] == 0x22 /* '"' */ {
            quote = 0x22
        } else if position < bytes.count, bytes[position] == 0x27 /* '\'' */ {
            quote = 0x27
        } else {
            throw XmlTreeReaderError.malformedAttribute(at: position)
        }
        position += 1
        let valueStart = position
        while position < bytes.count, bytes[position] != quote {
            position += 1
        }
        guard position < bytes.count else {
            throw XmlTreeReaderError.unexpectedEOF(at: position)
        }
        let rawValue = stringFromBytes(start: valueStart, end: position)
        position += 1 // closing quote
        let decoded = try decodeXmlEntities(rawValue, position: valueStart)
        return XmlAttribute(prefix: prefix, localName: localName, value: decoded)
    }

    // MARK: - Comment

    mutating func parseComment() throws -> XmlNode {
        let start = position
        guard consumeString("<!--") else {
            throw XmlTreeReaderError.malformedTag(at: position)
        }
        let bodyStart = position
        while position + 2 < bytes.count {
            if bytes[position] == 0x2D /* '-' */ &&
               bytes[position + 1] == 0x2D /* '-' */ &&
               bytes[position + 2] == 0x3E /* '>' */ {
                let body = stringFromBytes(start: bodyStart, end: position)
                position += 3
                return XmlNode.comment(body, sourceRange: start..<position)
            }
            position += 1
        }
        throw XmlTreeReaderError.unexpectedEOF(at: position)
    }

    // MARK: - Processing instruction

    mutating func parseProcessingInstruction(asNode: Bool) throws -> XmlNode {
        let start = position
        guard consumeString("<?") else {
            throw XmlTreeReaderError.malformedTag(at: position)
        }
        let target = try parseName()
        skipWhitespace()
        let dataStart = position
        while position + 1 < bytes.count {
            if bytes[position] == 0x3F /* '?' */ &&
               bytes[position + 1] == 0x3E /* '>' */ {
                let data = stringFromBytes(start: dataStart, end: position)
                position += 2
                let node = XmlNode.processingInstruction(
                    target: target,
                    data: data,
                    sourceRange: start..<position
                )
                _ = asNode // consumed; XML decl is parsed identically but discarded by caller
                return node
            }
            position += 1
        }
        throw XmlTreeReaderError.unexpectedEOF(at: position)
    }

    // MARK: - DOCTYPE (skip; OOXML doesn't use it but be permissive)

    mutating func skipDoctype() throws {
        guard consumeString("<!DOCTYPE") else { return }
        var depth = 0
        while position < bytes.count {
            let b = bytes[position]
            if b == 0x5B /* '[' */ { depth += 1 }
            else if b == 0x5D /* ']' */ { depth -= 1 }
            else if b == 0x3E /* '>' */, depth <= 0 {
                position += 1
                return
            }
            position += 1
        }
        throw XmlTreeReaderError.unexpectedEOF(at: position)
    }

    // MARK: - CDATA

    mutating func parseCDATA() throws -> XmlNode {
        let start = position
        guard consumeString("<![CDATA[") else {
            throw XmlTreeReaderError.malformedTag(at: position)
        }
        let bodyStart = position
        while position + 2 < bytes.count {
            if bytes[position] == 0x5D /* ']' */ &&
               bytes[position + 1] == 0x5D /* ']' */ &&
               bytes[position + 2] == 0x3E /* '>' */ {
                let body = stringFromBytes(start: bodyStart, end: position)
                position += 3
                // CDATA content is character data that bypasses entity decoding.
                return XmlNode.text(body, sourceRange: start..<position)
            }
            position += 1
        }
        throw XmlTreeReaderError.unexpectedEOF(at: position)
    }

    // MARK: - Text content

    mutating func parseText() throws -> XmlNode {
        let start = position
        while position < bytes.count, bytes[position] != 0x3C /* '<' */ {
            position += 1
        }
        let raw = stringFromBytes(start: start, end: position)
        let decoded = try decodeXmlEntities(raw, position: start)
        return XmlNode.text(decoded, sourceRange: start..<position)
    }

    // MARK: - Name (Name production from XML 1.0)

    /// Reads a `Name` (XML 1.0 Fifth Edition, production [5]) and returns it
    /// decoded. ASCII bytes take the byte-wise path they always took. A
    /// non-ASCII byte starts a UTF-8 sequence that is decoded strictly and
    /// checked against the `NameStartChar` / `NameChar` ranges
    /// (PsychQuant/ooxml-swift#126):
    ///   - a scalar outside the ranges ends the name, exactly as an ASCII
    ///     non-name character does, and whatever comes next reports it;
    ///   - bytes that are not well-formed UTF-8 throw here, at the offset of
    ///     the offending byte, reported as U+FFFD.
    /// Only whole, well-formed sequences are consumed, so the returned
    /// string re-encodes to exactly the bytes `start..<position`.
    mutating func parseName() throws -> String {
        let start = position
        while position < bytes.count {
            let byte = bytes[position]
            if byte < 0x80 {
                guard isNameCharacter(byte, isFirst: position == start) else { break }
                position += 1
                continue
            }
            guard let decoded = decodeUTF8Scalar(at: position) else {
                throw XmlTreeReaderError.unexpectedCharacter(malformedUTF8Placeholder, at: position)
            }
            guard isNameScalar(decoded.scalar.value, isFirst: position == start) else { break }
            position += decoded.length
        }
        guard position > start else {
            throw XmlTreeReaderError.unexpectedCharacter(currentCharacter() ?? "?", at: position)
        }
        return stringFromBytes(start: start, end: position)
    }

    // MARK: - Low-level helpers

    /// The character at `position`, for error reports: the whole UTF-8
    /// scalar that starts there, or U+FFFD when the bytes there are not
    /// well-formed UTF-8.
    func currentCharacter() -> Character? {
        guard position < bytes.count else { return nil }
        guard let decoded = decodeUTF8Scalar(at: position) else { return malformedUTF8Placeholder }
        return Character(decoded.scalar)
    }

    /// Strictly decodes the UTF-8 sequence that starts at `offset`
    /// (RFC 3629): `nil` for a stray continuation byte, an invalid lead
    /// byte, a truncated sequence, an overlong form, a UTF-16 surrogate, or
    /// a value above U+10FFFF.
    func decodeUTF8Scalar(at offset: Int) -> (scalar: Unicode.Scalar, length: Int)? {
        let lead = bytes[offset]
        let length: Int
        let minimum: UInt32
        var value: UInt32
        switch lead {
        case 0x00...0x7F:
            return (Unicode.Scalar(lead), 1)
        case 0xC2...0xDF:
            length = 2; minimum = 0x80; value = UInt32(lead & 0x1F)
        case 0xE0...0xEF:
            length = 3; minimum = 0x800; value = UInt32(lead & 0x0F)
        case 0xF0...0xF4:
            length = 4; minimum = 0x1_0000; value = UInt32(lead & 0x07)
        default:
            // 0x80...0xBF: continuation byte with no lead. 0xC0, 0xC1: only
            // overlong forms start with them. 0xF5...0xFF: never valid.
            return nil
        }
        guard offset + length <= bytes.count else { return nil }
        for index in (offset + 1)..<(offset + length) {
            let continuation = bytes[index]
            guard continuation & 0xC0 == 0x80 else { return nil }
            value = (value << 6) | UInt32(continuation & 0x3F)
        }
        // `Unicode.Scalar(_: UInt32)` refuses surrogates and values above U+10FFFF.
        guard value >= minimum, let scalar = Unicode.Scalar(value) else { return nil }
        return (scalar, length)
    }

    func peekString(_ s: String) -> Bool {
        let s8 = Array(s.utf8)
        if position + s8.count > bytes.count { return false }
        for i in 0..<s8.count where bytes[position + i] != s8[i] { return false }
        return true
    }

    mutating func consumeByte(_ b: UInt8) -> Bool {
        guard position < bytes.count, bytes[position] == b else { return false }
        position += 1
        return true
    }

    mutating func consumeString(_ s: String) -> Bool {
        if peekString(s) {
            position += s.utf8.count
            return true
        }
        return false
    }

    mutating func skipWhitespace() {
        while position < bytes.count, isWhitespace(bytes[position]) {
            position += 1
        }
    }

    func stringFromBytes(start: Int, end: Int) -> String {
        guard start < end else { return "" }
        let slice = Array(bytes[start..<end])
        return String(decoding: slice, as: UTF8.self)
    }
}

// MARK: - Free functions

private func isWhitespace(_ b: UInt8) -> Bool {
    b == 0x20 || b == 0x09 || b == 0x0A || b == 0x0D
}

/// What an error reports in place of bytes that are not well-formed UTF-8.
private let malformedUTF8Placeholder: Character = "\u{FFFD}"

private func isNameStartCharacter(_ b: UInt8) -> Bool {
    // The ASCII part of NameStartChar: letters, underscore, colon. Word
    // produces ASCII tag names; the non-ASCII part is `isNameStartScalar`.
    if b >= 0x41 && b <= 0x5A { return true } // A-Z
    if b >= 0x61 && b <= 0x7A { return true } // a-z
    if b == 0x5F { return true } // _
    if b == 0x3A { return true } // :
    return false
}

private func isNameCharacter(_ b: UInt8, isFirst: Bool) -> Bool {
    if isNameStartCharacter(b) { return true }
    if isFirst { return false }
    if b >= 0x30 && b <= 0x39 { return true } // 0-9
    if b == 0x2D { return true } // -
    if b == 0x2E { return true } // .
    return false
}

/// The non-ASCII part of `NameStartChar`, XML 1.0 (Fifth Edition) production [4].
private func isNameStartScalar(_ value: UInt32) -> Bool {
    switch value {
    case 0xC0...0xD6, 0xD8...0xF6, 0xF8...0x2FF,
         0x370...0x37D, 0x37F...0x1FFF,
         0x200C...0x200D, 0x2070...0x218F,
         0x2C00...0x2FEF, 0x3001...0xD7FF,
         0xF900...0xFDCF, 0xFDF0...0xFFFD,
         0x1_0000...0xE_FFFF:
        return true
    default:
        return false
    }
}

/// The non-ASCII part of `NameChar`, production [4a]: `NameStartChar` plus,
/// after the first character, U+00B7, U+0300–U+036F and U+203F–U+2040.
private func isNameScalar(_ value: UInt32, isFirst: Bool) -> Bool {
    if isNameStartScalar(value) { return true }
    if isFirst { return false }
    switch value {
    case 0xB7, 0x300...0x36F, 0x203F...0x2040:
        return true
    default:
        return false
    }
}

/// Whether `name` is an XML 1.0 `Name` (production [5]).
func isXMLName(_ name: String) -> Bool {
    var isFirst = true
    for scalar in name.unicodeScalars {
        let accepted = scalar.isASCII
            ? isNameCharacter(UInt8(scalar.value), isFirst: isFirst)
            : isNameScalar(scalar.value, isFirst: isFirst)
        guard accepted else { return false }
        isFirst = false
    }
    return !isFirst
}

private func splitQualifiedName(_ qname: String) -> (prefix: String?, localName: String) {
    // Split on the `:` code point, not on a `Character`: a name character
    // that extends a grapheme cluster (U+200C, U+200D, a combining mark) may
    // follow the colon, and `:` + that character is one `Character` that a
    // `Character` search does not recognise as the colon.
    let scalars = qname.unicodeScalars
    if let colonIndex = scalars.firstIndex(of: ":") {
        let prefix = String(scalars[..<colonIndex])
        let local = String(scalars[scalars.index(after: colonIndex)...])
        return (prefix, local)
    }
    return (nil, qname)
}

func decodeXmlEntities(_ s: String, position: Int) throws -> String {
    guard s.utf8.contains(UInt8(ascii: "&")) else { return s }
    // By scalar: a combining mark after `;` is one Character with it.
    let scalars = s.unicodeScalars
    var result = String.UnicodeScalarView()
    var i = s.startIndex
    while i < s.endIndex {
        let c = scalars[i]
        if c != "&" {
            result.append(c)
            i = scalars.index(after: i)
            continue
        }
        guard let semi = scalars[i...].firstIndex(of: ";") else {
            throw XmlTreeReaderError.invalidEntityReference(
                reference: String(s[i...]), at: position
            )
        }
        let ref = String(scalars[scalars.index(after: i)..<semi])
        switch ref {
        case "amp": result.append("&")
        case "lt": result.append("<")
        case "gt": result.append(">")
        case "quot": result.append("\"")
        case "apos": result.append("'")
        default:
            if ref.hasPrefix("#x") || ref.hasPrefix("#X") {
                let hex = String(ref.dropFirst(2))
                guard let scalarValue = UInt32(hex, radix: 16),
                      let scalar = Unicode.Scalar(scalarValue) else {
                    throw XmlTreeReaderError.invalidNumericReference(
                        reference: ref, at: position
                    )
                }
                result.append(scalar)
            } else if ref.hasPrefix("#") {
                let dec = String(ref.dropFirst())
                guard let scalarValue = UInt32(dec),
                      let scalar = Unicode.Scalar(scalarValue) else {
                    throw XmlTreeReaderError.invalidNumericReference(
                        reference: ref, at: position
                    )
                }
                result.append(scalar)
            } else {
                throw XmlTreeReaderError.invalidEntityReference(
                    reference: ref, at: position
                )
            }
        }
        i = scalars.index(after: semi)
    }
    return String(result)
}
