import Foundation
import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// Regression tests for [PsychQuant/ooxml-swift#126](https://github.com/PsychQuant/ooxml-swift/issues/126).
///
/// `XmlTreeReader` read names byte by byte and accepted ASCII only, so a
/// document whose element names, attribute names or namespace prefixes use
/// the non-ASCII characters XML 1.0 allows (`<é.math:oMath xmlns:é.math="…">`)
/// failed with `unexpectedCharacter` on the first UTF-8 byte, although
/// Foundation's `XMLDocument` accepts it.
///
/// The reader now decodes UTF-8 scalars inside a name and accepts the
/// XML 1.0 (Fifth Edition) `NameStartChar` / `NameChar` ranges. What stays
/// an error: a scalar outside those ranges, a `NameChar`-only scalar in
/// first position, and bytes that are not well-formed UTF-8.
final class Issue126XmlTreeReaderUnicodeNamesTests: XCTestCase {

    private let mathNS = "http://schemas.openxmlformats.org/officeDocument/2006/math"

    private var cleanup: [URL] = []

    override func tearDown() {
        for url in cleanup { try? FileManager.default.removeItem(at: url) }
        cleanup = []
        super.tearDown()
    }

    // MARK: - Helpers

    private func parse(_ xml: String) throws -> XmlTree {
        try XmlTreeReader.parse(Data(xml.utf8))
    }

    private func scalars(_ s: String?) -> [UInt32] {
        (s ?? "").unicodeScalars.map(\.value)
    }

    /// The source range of `node` must be exactly the bytes of `fragment`.
    private func assertSourceRange(
        of node: XmlNode, is fragment: String, in xml: String,
        file: StaticString = #filePath, line: UInt = #line
    ) {
        let data = Data(xml.utf8)
        guard let expected = data.range(of: Data(fragment.utf8)) else {
            return XCTFail("fragment not found in the fixture", file: file, line: line)
        }
        XCTAssertEqual(node.sourceRange, expected.lowerBound..<expected.upperBound, file: file, line: line)
    }

    private func markAllDirty(_ node: XmlNode) {
        node.markDirty()
        for child in node.children { markAllDirty(child) }
    }

    /// Read → write, once untouched (blob copy) and once with every node
    /// dirty (every name re-emitted from the stored `prefix` / `localName`).
    /// `body` is the document element, written the way the writer emits a
    /// dirty element (double quotes, no optional whitespace, `<x/>` for an
    /// empty element); `prolog` is whatever precedes it in the source.
    private func assertRoundTripsByteEqual(
        prolog: String = "", _ body: String, file: StaticString = #filePath, line: UInt = #line
    ) throws {
        let data = Data((prolog + body).utf8)

        let clean = try XmlTreeWriter.serialize(try XmlTreeReader.parse(data))
        XCTAssertEqual(Array(clean), Array(data), "untouched round trip", file: file, line: line)

        // A dirty root has no source range, so the writer replaces the source
        // prolog with its own XML declaration; the document element follows.
        let tree = try XmlTreeReader.parse(data)
        markAllDirty(tree.root)
        let dirty = Array(try XmlTreeWriter.serialize(tree))
        let bodyBytes = Array(body.utf8)
        XCTAssertEqual(
            String(decoding: dirty.suffix(bodyBytes.count), as: UTF8.self), body,
            "round trip with every node re-serialized", file: file, line: line
        )
        XCTAssertEqual(
            Array(dirty.suffix(bodyBytes.count)), bodyBytes,
            "round trip with every node re-serialized (bytes)", file: file, line: line
        )
        let writerProlog = String(decoding: dirty.dropLast(bodyBytes.count), as: UTF8.self)
        XCTAssertTrue(
            writerProlog.hasPrefix("<?xml ") && !writerProlog.dropFirst().contains("<"),
            "only an XML declaration may precede the document element, got \(writerProlog.debugDescription)",
            file: file, line: line
        )
    }

    /// `bytes` must fail with `unexpectedCharacter(expected, at: offset)`.
    private func assertUnexpectedCharacter(
        _ bytes: [UInt8], _ expected: Unicode.Scalar, at offset: Int, _ label: String,
        file: StaticString = #filePath, line: UInt = #line
    ) {
        XCTAssertThrowsError(try XmlTreeReader.parse(Data(bytes)), label, file: file, line: line) { error in
            guard case .unexpectedCharacter(let character, let at) = error as? XmlTreeReaderError else {
                return XCTFail("\(label): expected .unexpectedCharacter, got \(error)", file: file, line: line)
            }
            XCTAssertEqual(
                character.unicodeScalars.map(\.value), [expected.value],
                "\(label): reported character", file: file, line: line
            )
            XCTAssertEqual(at, offset, "\(label): byte offset", file: file, line: line)
        }
    }

    private func assertUnexpectedCharacter(
        _ xml: String, _ expected: Unicode.Scalar, at offset: Int,
        file: StaticString = #filePath, line: UInt = #line
    ) {
        assertUnexpectedCharacter(Array(xml.utf8), expected, at: offset, xml.debugDescription, file: file, line: line)
    }

    // MARK: - Valid Unicode names

    func testElementWithMultibyteLocalNameParses() throws {
        let xml = "<文件><段落>內文</段落><表格/></文件>"
        let tree = try parse(xml)

        XCTAssertNil(tree.root.prefix)
        XCTAssertEqual(scalars(tree.root.localName), scalars("文件"))
        XCTAssertEqual(tree.root.sourceRange, 0..<xml.utf8.count)

        XCTAssertEqual(tree.root.children.count, 2)
        let paragraph = tree.root.children[0]
        XCTAssertEqual(scalars(paragraph.localName), scalars("段落"))
        XCTAssertEqual(paragraph.children.first?.textContent, "內文")
        assertSourceRange(of: paragraph, is: "<段落>內文</段落>", in: xml)

        let table = tree.root.children[1]
        XCTAssertEqual(scalars(table.localName), scalars("表格"))
        assertSourceRange(of: table, is: "<表格/>", in: xml)
    }

    /// The fixture from the issue: a dotted, multibyte namespace prefix.
    func testMultibyteDottedPrefixFromTheIssueParsesAndResolvesItsNamespace() throws {
        let xml = "<é.math:oMath xmlns:é.math=\"\(mathNS)\">\n  <é.math:r/>\n</é.math:oMath>"
        let tree = try parse(xml)

        XCTAssertEqual(scalars(tree.root.prefix), scalars("é.math"))
        XCTAssertEqual(tree.root.localName, "oMath")
        XCTAssertEqual(tree.root.namespaceURI, mathNS)

        let run = try XCTUnwrap(tree.root.children.first { $0.kind == .element })
        XCTAssertEqual(scalars(run.prefix), scalars("é.math"))
        XCTAssertEqual(run.localName, "r")
        XCTAssertEqual(run.namespaceURI, mathNS)
        assertSourceRange(of: run, is: "<é.math:r/>", in: xml)
    }

    func testAttributesWithMultibyteNamesParse() throws {
        let xml = "<a 屬性=\"1\" w:値=\"2\" 前綴:id=\"3\" plain=\"4\" xmlns:w=\"urn:w\" xmlns:前綴=\"urn:p\"/>"
        let tree = try parse(xml)
        let attributes = tree.root.attributes
        XCTAssertEqual(attributes.count, 6)

        XCTAssertNil(attributes[0].prefix)
        XCTAssertEqual(scalars(attributes[0].localName), scalars("屬性"))
        XCTAssertEqual(attributes[0].value, "1")

        XCTAssertEqual(attributes[1].prefix, "w")
        XCTAssertEqual(scalars(attributes[1].localName), scalars("値"))
        XCTAssertEqual(attributes[1].value, "2")

        XCTAssertEqual(scalars(attributes[2].prefix), scalars("前綴"))
        XCTAssertEqual(attributes[2].localName, "id")
        XCTAssertEqual(attributes[2].value, "3")

        XCTAssertEqual(scalars(attributes[2].qualifiedName), scalars("前綴:id"))
        XCTAssertEqual(tree.root.attributeValue(prefix: "前綴", localName: "id"), "3")
        XCTAssertEqual(tree.root.attributeValue(prefix: nil, localName: "plain"), "4")
    }

    func testNamespaceDeclarationWithMultibytePrefixBindsThatPrefix() throws {
        let xml = "<前綴:根 xmlns:前綴=\"urn:unicode\" xmlns:w=\"urn:ascii\"><前綴:子/><w:p/><w:子/></前綴:根>"
        let tree = try parse(xml)

        let declaration = try XCTUnwrap(tree.root.attributes.first)
        XCTAssertTrue(declaration.isNamespaceDeclaration)
        XCTAssertEqual(scalars(declaration.declaredNamespacePrefix), scalars("前綴"))
        XCTAssertEqual(declaration.value, "urn:unicode")

        XCTAssertEqual(scalars(tree.root.prefix), scalars("前綴"))
        XCTAssertEqual(scalars(tree.root.localName), scalars("根"))
        XCTAssertEqual(tree.root.namespaceURI, "urn:unicode")

        // Mixed ASCII / Unicode prefixes and local names side by side.
        XCTAssertEqual(tree.root.children.map(\.namespaceURI), ["urn:unicode", "urn:ascii", "urn:ascii"])
        XCTAssertEqual(tree.root.children.map { scalars($0.localName) }, [scalars("子"), scalars("p"), scalars("子")])
    }

    /// `.`, `-`, digits, U+00B7, combining marks (U+0300–U+036F) and the
    /// U+203F / U+2040 ties are `NameChar` but not `NameStartChar`.
    func testNameOnlyCharactersAreAcceptedAfterTheFirstCharacter() throws {
        let asciiStart = "a.b-c1\u{B7}d\u{301}e\u{203F}f\u{2040}g"
        let unicodeStart = "名.字-9\u{36F}\u{300}"
        let xml = "<\(asciiStart) \(unicodeStart)=\"v\"><\(unicodeStart)/></\(asciiStart)>"
        let tree = try parse(xml)

        XCTAssertNil(tree.root.prefix)
        XCTAssertEqual(scalars(tree.root.localName), scalars(asciiStart))
        XCTAssertEqual(scalars(tree.root.attributes.first?.localName), scalars(unicodeStart))
        XCTAssertEqual(tree.root.attributes.first?.value, "v")
        XCTAssertEqual(scalars(tree.root.children.first?.localName), scalars(unicodeStart))
    }

    /// The prefix / local-name split is on the `:` scalar. U+200D is a
    /// `NameStartChar`, so `前綴:\u{200D}名` is a legal QName, but `:` + U+200D
    /// is ONE grapheme cluster: a `Character`-based search never finds the colon.
    func testQualifiedNameSplitsOnTheColonScalarNotOnAGraphemeCluster() throws {
        let xml = "<前綴:\u{200D}名 xmlns:前綴=\"urn:x\" 前綴:\u{200C}a=\"1\" b:\u{301}c=\"2\" xmlns:b=\"urn:b\"/>"
        let tree = try parse(xml)

        XCTAssertEqual(scalars(tree.root.prefix), scalars("前綴"))
        XCTAssertEqual(scalars(tree.root.localName), [0x200D, 0x540D])
        XCTAssertEqual(tree.root.namespaceURI, "urn:x")

        let attributes = tree.root.attributes
        XCTAssertEqual(scalars(attributes[1].prefix), scalars("前綴"))
        XCTAssertEqual(scalars(attributes[1].localName), [0x200C, 0x61])
        // A combining mark straight after the colon: the XML 1.0 `Name`
        // production allows it (as it allows the ASCII `b:1c`).
        XCTAssertEqual(attributes[2].prefix, "b")
        XCTAssertEqual(scalars(attributes[2].localName), [0x301, 0x63])

        try assertRoundTripsByteEqual(xml)
    }

    func testFourByteScalarInNameParses() throws {
        let xml = "<\u{20000}\u{1F600} \u{EFFFF}=\"1\"/>"
        let tree = try parse(xml)
        XCTAssertEqual(scalars(tree.root.localName), [0x20000, 0x1F600])
        XCTAssertEqual(scalars(tree.root.attributes.first?.localName), [0xEFFFF])
        XCTAssertEqual(tree.root.sourceRange, 0..<xml.utf8.count)
    }

    func testProcessingInstructionTargetWithMultibyteNameParses() throws {
        let xml = "<?目標 序言?><a><?目標-2 資料?></a>"
        let tree = try parse(xml)
        let instruction = try XCTUnwrap(tree.root.children.first)
        XCTAssertEqual(instruction.kind, .processingInstruction)
        XCTAssertEqual(scalars(instruction.processingInstructionTarget), scalars("目標-2"))
        XCTAssertEqual(instruction.textContent, "資料")
        try assertRoundTripsByteEqual(prolog: "<?目標 序言?>", "<a><?目標-2 資料?></a>")
    }

    // MARK: - XML 1.0 (Fifth Edition) range boundaries

    func testNameStartCharRangeBoundaries() throws {
        // First and last scalar of every non-ASCII NameStartChar range.
        let accepted: [UInt32] = [
            0xC0, 0xD6, 0xD8, 0xF6, 0xF8, 0x2FF, 0x370, 0x37D, 0x37F, 0x1FFF,
            0x200C, 0x200D, 0x2070, 0x218F, 0x2C00, 0x2FEF, 0x3001, 0xD7FF,
            0xF900, 0xFDCF, 0xFDF0, 0xFFFD, 0x10000, 0xEFFFF,
        ]
        for value in accepted {
            let scalar = try XCTUnwrap(Unicode.Scalar(value))
            let xml = "<\(scalar) \(scalar)=\"1\"><x\(scalar)/></\(scalar)>"
            let label = String(format: "U+%04X", value)
            let tree = try XCTUnwrap(try? parse(xml), "\(label) must be accepted as a name start")
            XCTAssertEqual(scalars(tree.root.localName), [value], label)
            XCTAssertEqual(scalars(tree.root.attributes.first?.localName), [value], label)
            XCTAssertEqual(scalars(tree.root.children.first?.localName), [0x78, value], label)
        }

        // The scalars just outside those ranges, plus the NameChar-only ones.
        let rejected: [UInt32] = [
            0x80, 0xB7, 0xBF, 0xD7, 0xF7, 0x300, 0x36F, 0x37E, 0x2000, 0x200B,
            0x200E, 0x203F, 0x2040, 0x206F, 0x2190, 0x2BFF, 0x2FF0, 0x3000,
            0xE000, 0xF8FF, 0xFDD0, 0xFDEF, 0xFFFE, 0xFFFF, 0xF0000, 0x10FFFF,
        ]
        for value in rejected {
            let scalar = try XCTUnwrap(Unicode.Scalar(value))
            assertUnexpectedCharacter("<\(scalar)/>", scalar, at: 1)
            assertUnexpectedCharacter("<a \(scalar)=\"1\"/>", scalar, at: 3)
        }
    }

    func testNameCharRangeBoundaries() throws {
        let accepted: [UInt32] = [0xB7, 0x300, 0x36F, 0x203F, 0x2040]
        for value in accepted {
            let scalar = try XCTUnwrap(Unicode.Scalar(value))
            let label = String(format: "U+%04X", value)
            let tree = try XCTUnwrap(try? parse("<a\(scalar)b/>"), "\(label) must be accepted inside a name")
            XCTAssertEqual(scalars(tree.root.localName), [0x61, value, 0x62], label)
        }

        // Not name characters at all: the name ends in front of them and the
        // tag is malformed from there on.
        let rejected: [UInt32] = [
            0x80, 0xB6, 0xB8, 0xD7, 0xF7, 0x37E, 0x2000, 0x203E, 0x2041,
            0x3000, 0xE000, 0xFDD0, 0xFFFE, 0xF0000,
        ]
        for value in rejected {
            let scalar = try XCTUnwrap(Unicode.Scalar(value))
            assertUnexpectedCharacter("<a\(scalar)b/>", scalar, at: 2)
        }
    }

    // MARK: - Still rejected

    func testNameStartingWithANameOnlyCharacterIsRejected() {
        // Non-ASCII NameChar-only scalars in first position.
        assertUnexpectedCharacter("<\u{301}a/>", "\u{301}", at: 1)
        assertUnexpectedCharacter("<\u{B7}a/>", "\u{B7}", at: 1)
        assertUnexpectedCharacter("<\u{203F}a/>", "\u{203F}", at: 1)
        assertUnexpectedCharacter("<a \u{36F}b=\"1\"/>", "\u{36F}", at: 3)
        assertUnexpectedCharacter("<a><\u{2040}b/></a>", "\u{2040}", at: 4)
        // The ASCII ones behave as before.
        assertUnexpectedCharacter("<-a/>", "-", at: 1)
        assertUnexpectedCharacter("<.a/>", ".", at: 1)
        assertUnexpectedCharacter("<1a/>", "1", at: 1)
    }

    func testCharacterOutsideTheNameRangesIsRejected() {
        // U+00D7 MULTIPLICATION SIGN and U+3000 IDEOGRAPHIC SPACE are not
        // name characters (and U+3000 is not XML whitespace either).
        assertUnexpectedCharacter("<\u{D7}/>", "\u{D7}", at: 1)
        assertUnexpectedCharacter("<a\u{D7}b/>", "\u{D7}", at: 2)
        assertUnexpectedCharacter("<名\u{3000}屬性=\"1\"/>", "\u{3000}", at: 4)

        // In an attribute name the name ends in front of the character, so
        // the `=` is missing there.
        XCTAssertThrowsError(try parse("<a b\u{D7}c=\"1\"/>")) { error in
            XCTAssertEqual(error as? XmlTreeReaderError, .malformedAttribute(at: 4))
        }
    }

    func testMalformedUTF8InsideANameIsRejected() {
        let sequences: [(label: String, bytes: [UInt8])] = [
            ("lone continuation byte", [0x80]),
            ("lone continuation byte BF", [0xBF]),
            ("invalid lead FF", [0xFF]),
            ("invalid lead F8", [0xF8, 0x88, 0x80, 0x80, 0x80]),
            ("truncated two-byte sequence", [0xC3]),
            ("truncated three-byte sequence", [0xE6, 0x96]),
            ("truncated four-byte sequence", [0xF0, 0xA0, 0x80]),
            ("overlong C0 80", [0xC0, 0x80]),
            ("overlong 'A' as C1 81", [0xC1, 0x81]),
            ("overlong three-byte E0 9F BF", [0xE0, 0x9F, 0xBF]),
            ("overlong four-byte F0 8F BF BF", [0xF0, 0x8F, 0xBF, 0xBF]),
            ("UTF-16 surrogate ED A0 80", [0xED, 0xA0, 0x80]),
            ("UTF-16 surrogate ED BF BF", [0xED, 0xBF, 0xBF]),
            ("above U+10FFFF, F4 90 80 80", [0xF4, 0x90, 0x80, 0x80]),
            ("above U+10FFFF, F5 80 80 80", [0xF5, 0x80, 0x80, 0x80]),
            ("second byte is not a continuation", [0xE6, 0x41, 0x80]),
        ]
        let replacement: Unicode.Scalar = "\u{FFFD}"
        for (label, bad) in sequences {
            // First character of an element name.
            assertUnexpectedCharacter(Array("<".utf8) + bad + Array("/>".utf8), replacement, at: 1, "\(label), name start")
            // Inside an element name, after ASCII and after a multibyte character.
            assertUnexpectedCharacter(Array("<a".utf8) + bad + Array("b/>".utf8), replacement, at: 2, "\(label), inside element name")
            assertUnexpectedCharacter(Array("<名".utf8) + bad + Array("/>".utf8), replacement, at: 4, "\(label), after a multibyte character")
            // Prefix, attribute name, closing tag.
            assertUnexpectedCharacter(Array("<w".utf8) + bad + Array(":p/>".utf8), replacement, at: 2, "\(label), prefix")
            assertUnexpectedCharacter(Array("<a b".utf8) + bad + Array("=\"1\"/>".utf8), replacement, at: 4, "\(label), attribute name")
            assertUnexpectedCharacter(Array("<a></a".utf8) + bad + Array(">".utf8), replacement, at: 6, "\(label), closing tag")
            // End of input in the middle of the name.
            assertUnexpectedCharacter(Array("<a".utf8) + bad, replacement, at: 2, "\(label), at end of input")
        }
    }

    /// A PI target is a name too. Before, the target ended in front of the
    /// bad byte and the rest was taken as the PI's data.
    func testMalformedUTF8AfterAProcessingInstructionTargetIsRejected() {
        assertUnexpectedCharacter(
            Array("<a><?t".utf8) + [0xFF] + Array("?></a>".utf8), "\u{FFFD}", at: 6, "PI target"
        )
        XCTAssertNoThrow(try parse("<a><?t \u{D7}?></a>"), "PI data is not a name")
    }

    /// The message for malformed UTF-8 names its cause and the byte offset,
    /// and carries none of the raw bytes.
    func testMalformedUTF8ErrorDescriptionNamesTheCauseAndTheOffset() {
        let head = Array("<w:p xmlns:w=\"urn:w\"><w:r".utf8)
        XCTAssertEqual(head.count, 25)
        let bytes = head + [0xE6, 0x96] + Array("/></w:p>".utf8)
        XCTAssertThrowsError(try XmlTreeReader.parse(Data(bytes))) { error in
            XCTAssertEqual(error as? XmlTreeReaderError, .unexpectedCharacter("\u{FFFD}", at: 25))
            let description = (error as? XmlTreeReaderError)?.errorDescription ?? ""
            XCTAssertTrue(description.contains("UTF-8"), description)
            XCTAssertTrue(description.contains("byte offset 25"), description)
            XCTAssertTrue(description.unicodeScalars.allSatisfy { $0.value != 0xE6 && $0.value != 0x96 }, description)
        }
        // A character that is simply not allowed keeps the plain message.
        XCTAssertThrowsError(try parse("<a\u{D7}/>")) { error in
            let description = (error as? XmlTreeReaderError)?.errorDescription ?? ""
            XCTAssertTrue(description.contains("'\u{D7}'"), description)
            XCTAssertFalse(description.contains("UTF-8"), description)
        }
    }

    /// `é` precomposed (U+00E9) and decomposed (U+0065 U+0301) are canonically
    /// equivalent, so Swift's `String ==` calls them equal. XML compares
    /// names character by character: the end tag does not match.
    func testClosingTagMustMatchTheOpenTagScalarForScalar() {
        XCTAssertThrowsError(try parse("<\u{E9}></e\u{301}>")) { error in
            guard case .mismatchedClosingTag(let expected, let found, let at) = error as? XmlTreeReaderError else {
                return XCTFail("expected .mismatchedClosingTag, got \(error)")
            }
            XCTAssertEqual(scalars(expected), [0xE9])
            XCTAssertEqual(scalars(found), [0x65, 0x301])
            XCTAssertEqual(at, 4)
        }
        XCTAssertThrowsError(try parse("<w:\u{E9}t xmlns:w=\"urn:w\">x</w:e\u{301}t>")) { error in
            guard case .mismatchedClosingTag = error as? XmlTreeReaderError else {
                return XCTFail("expected .mismatchedClosingTag, got \(error)")
            }
        }
        XCTAssertNoThrow(try parse("<e\u{301}></e\u{301}>"))
    }

    /// Two prefixes that differ only in normalization form are two prefixes.
    func testCanonicallyEquivalentPrefixesBindSeparateNamespaces() throws {
        let nfc = "\u{E9}"
        let nfd = "e\u{301}"
        let xml = "<r xmlns:\(nfc)=\"urn:nfc\" xmlns:\(nfd)=\"urn:nfd\"><\(nfc):a/><\(nfd):b/><\(nfc):c xmlns:\(nfd)=\"urn:inner\"><\(nfd):d/><\(nfc):e/></\(nfc):c></r>"
        let tree = try parse(xml)
        let a = tree.root.children[0], b = tree.root.children[1], c = tree.root.children[2]
        XCTAssertEqual(a.namespaceURI, "urn:nfc")
        XCTAssertEqual(b.namespaceURI, "urn:nfd")
        XCTAssertEqual(c.namespaceURI, "urn:nfc")
        XCTAssertEqual(c.children.map(\.namespaceURI), ["urn:inner", "urn:nfc"])
    }

    /// A non-ASCII character where `<` was expected is reported as itself,
    /// not as the Latin-1 reading of its first UTF-8 byte.
    func testUnexpectedMultibyteCharacterIsReportedAsThatCharacter() {
        assertUnexpectedCharacter("文<a/>", "文", at: 0)
        assertUnexpectedCharacter("<a 屬性=\"1\" =\"2\"/>", "=", at: 14)
    }

    // MARK: - ASCII names are unaffected

    func testASCIINamesParseAsBefore() throws {
        let xml = "<w:document xmlns:w=\"urn:w\" xmlns=\"urn:d\"><w:p w:rsidR=\"00AB\" _x=\"1\"><a:b:c/><plain-1.2_3/></w:p></w:document>"
        let tree = try parse(xml)
        XCTAssertEqual(tree.root.prefix, "w")
        XCTAssertEqual(tree.root.localName, "document")
        XCTAssertEqual(tree.root.namespaceURI, "urn:w")
        let paragraph = tree.root.children[0]
        XCTAssertEqual(paragraph.attributes.map(\.qualifiedName), ["w:rsidR", "_x"])
        // Only the first colon splits, as before.
        XCTAssertEqual(paragraph.children[0].prefix, "a")
        XCTAssertEqual(paragraph.children[0].localName, "b:c")
        XCTAssertNil(paragraph.children[1].prefix)
        XCTAssertEqual(paragraph.children[1].localName, "plain-1.2_3")
        XCTAssertEqual(paragraph.children[1].namespaceURI, "urn:d")
        try assertRoundTripsByteEqual(xml)
    }

    // MARK: - Byte offsets and round trip

    func testSourceRangesAreByteOffsetsAfterMultibyteNames() throws {
        let xml = "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<文:根 xmlns:文=\"urn:x\" 屬性=\"值\"><文:甲 a=\"1\"/>字<文:乙>內</文:乙><w:t xmlns:w=\"urn:w\">t</w:t></文:根>"
        let tree = try parse(xml)
        let data = Data(xml.utf8)

        let rootStart = try XCTUnwrap(data.range(of: Data("<文:根".utf8))).lowerBound
        XCTAssertEqual(tree.root.sourceRange, rootStart..<data.count)

        XCTAssertEqual(tree.root.children.count, 4)
        assertSourceRange(of: tree.root.children[0], is: "<文:甲 a=\"1\"/>", in: xml)
        assertSourceRange(of: tree.root.children[1], is: "字", in: xml)
        assertSourceRange(of: tree.root.children[2], is: "<文:乙>內</文:乙>", in: xml)
        assertSourceRange(of: tree.root.children[3], is: "<w:t xmlns:w=\"urn:w\">t</w:t>", in: xml)
    }

    func testDocumentWithUnicodeNamesRoundTripsToIdenticalBytes() throws {
        let body = "<é.math:oMath xmlns:é.math=\"\(mathNS)\" xmlns:前綴=\"urn:p\" xmlns:w=\"urn:w\">"
            + "<é.math:r 前綴:屬性-1=\"值&amp;1\" w:val=\"x\"><é.math:t>x²</é.math:t></é.math:r>"
            + "<前綴:節點.a\u{B7}b\u{301}\u{203F}9/><w:p><w:r><w:t xml:space=\"preserve\"> 字 </w:t></w:r></w:p>"
            + "<\u{20000}:\u{200D}名 xmlns:\u{20000}=\"urn:q\"/><e\u{301}/><\u{E9}/>"
            + "</é.math:oMath>"
        try assertRoundTripsByteEqual(body)
        try assertRoundTripsByteEqual(prolog: "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n", body)
    }

    /// A mutation next to Unicode-named nodes re-emits only the touched
    /// element; its Unicode name comes back byte-identical.
    func testMutatingAnElementWithAUnicodeNameKeepsItsNameBytes() throws {
        let xml = "<前綴:根 xmlns:前綴=\"urn:p\"><前綴:甲 前綴:屬=\"1\"/><前綴:乙/></前綴:根>"
        let tree = try parse(xml)
        tree.root.children[0].setAttribute(prefix: "前綴", localName: "屬", value: "2")

        let output = try XmlTreeWriter.serialize(tree)
        XCTAssertEqual(
            String(decoding: output, as: UTF8.self),
            xml.replacingOccurrences(of: "\"1\"", with: "\"2\"")
        )
        // And the output is itself readable again.
        let reparsed = try XmlTreeReader.parse(output)
        XCTAssertEqual(reparsed.root.children[0].attributeValue(prefix: "前綴", localName: "屬"), "2")
    }

    // MARK: - Through the package: read, typed edit, save, reload

    private func makeDocx(_ documentXML: String) throws -> URL {
        let parts: [String: Data] = [
            "[Content_Types].xml": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.utf8),
            "_rels/.rels": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.utf8),
            "word/document.xml": Data(documentXML.utf8),
            "word/_rels/document.xml.rels": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#.utf8),
        ]
        let archive = try Archive(accessMode: .create)
        for name in parts.keys.sorted() {
            let data = parts[name]!
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count), compressionMethod: .deflate) { position, size in
                let start = data.startIndex.advanced(by: Int(position))
                return data.subdata(in: start..<start.advanced(by: size))
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i126-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        cleanup.append(url)
        return url
    }

    private func save(_ document: WordDocument) throws -> (url: URL, documentXML: Data) {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i126-out-\(UUID().uuidString).docx")
        cleanup.append(url)
        try DocxWriter.write(document, to: url)
        let archive = try Archive(data: Data(contentsOf: url), accessMode: .read)
        let entry = try XCTUnwrap(archive["word/document.xml"])
        var part = Data()
        _ = try archive.extract(entry) { part.append($0) }
        return (url, part)
    }

    /// Every element named `prefix:localName` in the tree, in document order.
    private func elements(in node: XmlNode, prefix: String, localName: String) -> [XmlNode] {
        var found: [XmlNode] = []
        if node.kind == .element, scalars(node.prefix) == scalars(prefix), node.localName == localName {
            found.append(node)
        }
        for child in node.children {
            found += elements(in: child, prefix: prefix, localName: localName)
        }
        return found
    }

    private var unicodePrefixedMath: String {
        "<é.math:oMath xmlns:é.math=\"\(mathNS)\"><é.math:r><é.math:t>x</é.math:t></é.math:r></é.math:oMath>"
    }

    private var documentWithUnicodePrefixedMath: String {
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
            + "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>"
            + "<w:p><w:r><w:t>甲段</w:t></w:r></w:p>"
            + "<w:p><w:r><w:t>前</w:t></w:r>\(unicodePrefixedMath)<w:r><w:t>後</w:t></w:r></w:p>"
            + "<w:sectPr/></w:body></w:document>"
    }

    /// The path the issue reports: a package whose `document.xml` carries an
    /// OMath under a Unicode prefix could not even be read, and a save
    /// failed when the writer reparsed the serialized part.
    func testPackageWithUnicodePrefixedMathReadsAndSavesUntouched() throws {
        var document = try DocxReader.read(from: makeDocx(documentWithUnicodePrefixedMath))
        defer { document.close() }
        let saved = try save(document)
        XCTAssertEqual(
            String(decoding: saved.documentXML, as: UTF8.self), documentWithUnicodePrefixedMath,
            "an untouched save keeps document.xml byte for byte"
        )
    }

    func testUnicodePrefixedMathSurvivesATypedEditSaveAndReload() throws {
        var document = try DocxReader.read(from: makeDocx(documentWithUnicodePrefixedMath))
        defer { document.close() }
        // Rewrites the paragraph that holds the math from the typed model.
        try document.applyStyle(at: 1, style: "Title")
        try document.updateParagraph(at: 0, text: "新甲")

        let saved = try save(document)
        let savedXML = String(decoding: saved.documentXML, as: UTF8.self)
        XCTAssertTrue(savedXML.contains("新甲"), savedXML)
        XCTAssertTrue(savedXML.contains("w:pStyle"), "the math paragraph must have been rewritten:\n\(savedXML)")

        // The saved part is readable again and still holds the math under
        // its Unicode prefix, bound to the math namespace.
        let tree = try XmlTreeReader.parse(saved.documentXML)
        let math = elements(in: tree.root, prefix: "é.math", localName: "oMath")
        XCTAssertEqual(math.count, 1, savedXML)
        XCTAssertEqual(math.first?.namespaceURI, mathNS)
        let text = elements(in: tree.root, prefix: "é.math", localName: "t")
        XCTAssertEqual(text.first?.children.first?.textContent, "x")
        XCTAssertEqual(text.first?.namespaceURI, mathNS)

        var reloaded = try DocxReader.read(from: saved.url)
        defer { reloaded.close() }
        XCTAssertEqual(reloaded.body.children.count, 2)
        // A second save of the reloaded document works too.
        let second = try save(reloaded)
        XCTAssertEqual(Array(second.documentXML), Array(saved.documentXML))
    }

    /// The prefix declared on the part's root element. The root attribute
    /// names have a check of their own, which accepted ASCII only.
    func testUnicodePrefixDeclaredOnTheRootElementReadsAndSaves() throws {
        let source = documentWithUnicodePrefixedMath
            .replacingOccurrences(of: " xmlns:é.math=\"\(mathNS)\"", with: "")
            .replacingOccurrences(of: "<w:document ", with: "<w:document xmlns:é.math=\"\(mathNS)\" ")
        var document = try DocxReader.read(from: makeDocx(source))
        defer { document.close() }
        XCTAssertEqual(document.documentRootAttributes["xmlns:é.math"], mathNS)
        XCTAssertEqual(String(decoding: try save(document).documentXML, as: UTF8.self), source)

        try document.updateParagraph(at: 0, text: "新甲")
        // A new root attribute makes the writer build the root tag itself.
        document.documentRootAttributes["xmlns:x"] = "urn:x"
        let saved = try save(document)
        let tree = try XmlTreeReader.parse(saved.documentXML)
        let math = elements(in: tree.root, prefix: "é.math", localName: "oMath")
        XCTAssertEqual(math.first?.namespaceURI, mathNS)
        var reloaded = try DocxReader.read(from: saved.url)
        reloaded.close()
    }

    /// What the root check still refuses: the rule is the one names are read with.
    func testRootAttributeNamesFollowTheXMLNameRule() {
        for name in ["xmlns:é.math", "é", "_a", "a\u{B7}", "名:前"] {
            XCTAssertNoThrow(try DocxReader.validateAttrName(name, context: "test"), name)
        }
        for name in ["", "1a", "\u{B7}a", "a b", "a\n", "a\u{D7}", "a>", "a=\"b"] {
            XCTAssertThrowsError(try DocxReader.validateAttrName(name, context: "test"), name)
        }
    }
}
