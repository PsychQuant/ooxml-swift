import XCTest
@testable import OOXMLSwift

/// #296: characters that XML reserves are escaped whatever follows them. A joiner or
/// a combining mark after `<` makes one Character with it.
final class ScalarEscapingTests: XCTestCase {

    private static let texts = ["a<\u{200D}b", "a&\u{0301}b", ">\u{FE0F}", "\"\u{0301}", "'\u{0301}", "x\r\ny", "\t\u{0301}"]

    private func parsed(_ xml: String) throws -> XmlNode {
        try XmlTreeReader.parse(Data(xml.utf8)).root
    }

    func testEveryWriterEscapesByScalar() throws {
        for text in Self.texts {
            let node = XmlNode.element(prefix: nil, localName: "a", children: [.text(text)])
            node.setAttribute(prefix: nil, localName: "b", value: text)
            let written = String(decoding: try XmlTreeWriter.serialize(.synthesized(root: node)), as: UTF8.self)
            let root = try parsed(written)
            XCTAssertEqual(root.attributes.first?.value, text, written)
            // Line ends in text are normalized by every XML parser.
            let content = root.children.map(\.textContent).joined()
            XCTAssertEqual(Array(content.replacingOccurrences(of: "\r\n", with: "\n").unicodeScalars),
                           Array(text.replacingOccurrences(of: "\r\n", with: "\n").unicodeScalars), written)

            for escaping in [XMLEscaping.text, .quoted, .attribute] {
                let escaped = text.xmlEscaped(escaping)
                XCTAssertEqual(Array(try parsed("<a>\(escaped)</a>").children.map(\.textContent).joined().unicodeScalars),
                               Array(text.unicodeScalars), escaped)
            }
            XCTAssertEqual(try parsed("<a b=\"\(escapeXMLAttribute(text))\"/>").attributes.first?.value, text)
        }
    }

    /// `&amp;lt;` is the text `&lt;`, and a reference is one whatever follows.
    func testReferencesInMathAreReadOnce() {
        let math = UnknownMath(rawXML: "<m:r><m:t>&amp;lt; &lt;\u{0301}</m:t></m:r>")
        XCTAssertEqual(Array(math.visibleText.unicodeScalars), Array("&lt; <\u{0301}".unicodeScalars))
    }

    func testBlankLinesInALogWithCRLFAreSkipped() throws {
        var log = OperationLog()
        log.append(.setText(target: ElementID(rawString: "w14:paraId=0000000A"), text: "a"), source: .swift)
        log.append(.setText(target: ElementID(rawString: "w14:paraId=0000000A"), text: "b"), source: .swift)
        let lines = String(decoding: log.encodeJSONL(), as: UTF8.self).replacingOccurrences(of: "\n", with: "\r\n\r\n")
        XCTAssertEqual(try OperationLog.decodeJSONL(Data(lines.utf8)).entries.map(\.op), log.entries.map(\.op))
        XCTAssertThrowsError(try OperationLog.decodeJSONL(Data("x\r\n".utf8)))
    }

    func testWriterErrorsSayWhatIsWrong() {
        let error: Error = XmlTreeWriterError.sourceRangeOutOfBounds(start: 3, end: 9, bufferLength: 5)
        XCTAssertTrue(error.localizedDescription.contains("3 to 9"), error.localizedDescription)
    }

    func testADocumentWithSuchTextOpensAgain() throws {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("escape-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        let text = "a<\u{200D}b &\u{0301} c>\u{FE0F}"
        var document = WordDocument()
        document.appendParagraph(Paragraph(text: text))
        var linked = Paragraph()
        linked.hyperlinks = [Hyperlink(id: "h", text: text, anchor: "x", tooltip: text)]
        document.appendParagraph(linked)
        try DocxWriter.write(document, to: url)
        let read = try DocxReader.read(from: url)
        XCTAssertEqual(read.getParagraphs().first?.text, text)
        XCTAssertEqual(read.getParagraphs().last?.hyperlinks.first?.text, text)
        XCTAssertEqual(read.getParagraphs().last?.hyperlinks.first?.tooltip, text)
    }
}
