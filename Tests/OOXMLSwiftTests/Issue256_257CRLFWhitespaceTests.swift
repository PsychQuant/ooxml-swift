import XCTest
@testable import OOXMLSwift

/// CR LF is a single Swift `Character`, and that `Character` equals none of
/// `" "`, `"\t"`, `"\n"`, `"\r"`. Three places compared against those four and
/// so missed a CRLF line ending (#256, #257; same shape as #163):
///
/// - `OperationReducer.setFragmentText`: edge whitespace of a split fragment.
/// - `WhitespaceOverlay`: the character after `<w:t` / `<w:delText`.
/// - `BodySurgery.repairNamespaces`: the end of the start tag's name.
final class Issue256_257CRLFWhitespaceTests: XCTestCase {

    // MARK: - Character.isXMLWhitespace

    func testIsXMLWhitespaceAcceptsExactlyTheFourXMLSpacesAndCRLF() {
        for c: Character in [" ", "\t", "\n", "\r", "\r\n"] {
            XCTAssertTrue(c.isXMLWhitespace, "\(c.unicodeScalars.map(\.value))")
        }
        // Unicode spaces that XML treats as ordinary text.
        for c: Character in ["\u{00A0}", "\u{3000}", "\u{2003}", "a", ">", "/"] {
            XCTAssertFalse(c.isXMLWhitespace, "\(c.unicodeScalars.map(\.value))")
        }
    }

    // MARK: - #256 setFragmentText

    private func paragraph(text: String) -> (XmlTree, ElementID) {
        let wt = XmlNode.element(prefix: "w", localName: "t", children: [XmlNode.text(text)])
        let wr = XmlNode.element(prefix: "w", localName: "r", children: [wt])
        wr.libraryUUID = UUID()
        let paraUUID = UUID()
        let wp = XmlNode.element(prefix: "w", localName: "p", children: [wr])
        wp.libraryUUID = paraUUID
        let body = XmlNode.element(prefix: "w", localName: "body", children: [wp])
        let doc = XmlNode.element(prefix: "w", localName: "document", children: [body])
        return (XmlTree.synthesized(root: doc), ElementID(libraryUUID: paraUUID))
    }

    private func splitRuns(_ text: String, bolding substring: String) throws -> [XmlNode] {
        let (base, paragraphID) = paragraph(text: text)
        var log = OperationLog()
        log.append(
            .setRunFormatInRange(target: paragraphID, substring: substring, instance: 1,
                                 format: RunFormatPayload(bold: true)),
            source: .swift)
        let result = try OperationReducer.materialize(log: log, base: base)
        let node = try XCTUnwrap(OperationReducer.findNode(elementID: paragraphID, in: result))
        return node.children.filter { $0.kind == .element && $0.localName == "r" }
    }

    private func textElement(_ run: XmlNode) -> XmlNode? {
        run.children.first { $0.kind == .element && $0.localName == "t" }
    }

    private func text(_ run: XmlNode) -> String {
        textElement(run)?.children.filter { $0.kind == .text }.map(\.textContent).joined() ?? ""
    }

    private func space(_ run: XmlNode) -> String? {
        textElement(run)?.attributeValue(prefix: "xml", localName: "space")
    }

    /// The split leaves "Hello\r\n" (ends with CRLF) and "\r\ntoday" (starts
    /// with CRLF). Both need `xml:space="preserve"`.
    func testSplitFragmentEdgedByCRLFGetsPreserve() throws {
        let runs = try splitRuns("Hello\r\nworld\r\ntoday", bolding: "world")
        XCTAssertEqual(runs.map(text), ["Hello\r\n", "world", "\r\ntoday"])
        XCTAssertEqual(space(runs[0]), "preserve", "\"Hello\\r\\n\" ends with CRLF")
        XCTAssertNil(space(runs[1]), "\"world\" has no edge whitespace")
        XCTAssertEqual(space(runs[2]), "preserve", "\"\\r\\ntoday\" starts with CRLF")
    }

    /// The four single-scalar spaces keep working, and a fragment without
    /// edge whitespace still gets no attribute.
    func testSplitFragmentEdgedBySingleScalarWhitespaceStillGetsPreserve() throws {
        for ws in [" ", "\t", "\n", "\r"] {
            let runs = try splitRuns("Hello\(ws)world\(ws)today", bolding: "world")
            XCTAssertEqual(runs.count, 3)
            XCTAssertEqual(space(runs[0]), "preserve", "trailing \(ws.unicodeScalars.map(\.value))")
            XCTAssertEqual(space(runs[2]), "preserve", "leading \(ws.unicodeScalars.map(\.value))")
        }
        let plain = try splitRuns("HelloXworldXtoday", bolding: "world")
        XCTAssertEqual(plain.map(space), [nil, nil, nil])
    }

    /// A space followed by a combining mark is one `Character` whose first
    /// scalar is still a space. The edge is judged per scalar, so the
    /// fragment that starts with it gets the attribute.
    func testSplitFragmentEdgedBySpacePlusCombiningMarkGetsPreserve() throws {
        let runs = try splitRuns("Hello world \u{0301}today", bolding: "world")
        XCTAssertEqual(runs.map(text), ["Hello ", "world", " \u{0301}today"])
        XCTAssertEqual(space(runs[2]), "preserve", "starts with U+0020 U+0301")
    }

    // MARK: - #257 WhitespaceOverlay

    /// A self-closing `<w:t` with CRLF before the slash is counted, and the
    /// element after it keeps its own index.
    func testOverlayCountsSelfClosingTextElementWithCRLF() {
        let xml = "<w:p><w:r><w:t\r\n/></w:r><w:r><w:t xml:space=\"preserve\"> </w:t></w:r></w:p>"
        XCTAssertEqual(WhitespaceOverlay.countWtElements(in: xml), 2)
        let overlay = WhitespaceOverlay(scanning: Data(xml.utf8))
        XCTAssertNil(overlay.text(forElementSequenceIndex: 0))
        XCTAssertEqual(overlay.text(forElementSequenceIndex: 1), " ")
    }

    /// `<w:t` followed by CRLF is still a `<w:t>` start tag. Missing it shifts
    /// every later sequence index by one, so the second element's whitespace
    /// was handed to the first.
    func testOverlayCountsTextElementWhoseNameIsFollowedByCRLF() {
        let xml = "<w:p><w:r><w:t\r\n xml:space=\"preserve\"> </w:t></w:r>"
            + "<w:r><w:tab/><w:t xml:space=\"preserve\">\t</w:t></w:r></w:p>"
        XCTAssertEqual(WhitespaceOverlay.countWtElements(in: xml), 2)
        let overlay = WhitespaceOverlay(scanning: Data(xml.utf8))
        XCTAssertEqual(overlay.text(forElementSequenceIndex: 0), " ")
        XCTAssertEqual(overlay.text(forElementSequenceIndex: 1), "\t")
        XCTAssertNil(overlay.text(forElementSequenceIndex: 2))
    }

    func testOverlayCountsDelTextElementWhoseNameIsFollowedByCRLF() {
        let xml = "<w:p><w:del><w:r><w:delText\r\nxml:space=\"preserve\"> </w:delText></w:r>"
            + "<w:r><w:delText xml:space=\"preserve\">\t</w:delText></w:r></w:del></w:p>"
        XCTAssertEqual(WhitespaceOverlay.countDelTextElements(in: xml), 2)
        let overlay = WhitespaceOverlay(scanning: Data(xml.utf8))
        XCTAssertEqual(overlay.delText(forElementSequenceIndex: 0), " ")
        XCTAssertEqual(overlay.delText(forElementSequenceIndex: 1), "\t")
    }

    /// Prefix collisions stay excluded: `<w:tab/>`, `<w:tbl>`, `<w:tc>` are not
    /// `<w:t>`, with or without a CRLF after the name.
    func testOverlayStillSkipsPrefixCollisions() {
        let xml = "<w:tbl\r\n><w:tr><w:tc><w:p><w:r><w:tab\r\n/><w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
        XCTAssertEqual(WhitespaceOverlay.countWtElements(in: xml), 1)
        XCTAssertTrue(WhitespaceOverlay.isTagNameBoundary("\r\n"))
        XCTAssertFalse(WhitespaceOverlay.isTagNameBoundary("a"))
        XCTAssertFalse(WhitespaceOverlay.isTagNameBoundary("\u{00A0}"))
    }

    /// Whitespace before the `>` of a closing tag: the element used to run on
    /// to the next `</w:t>`, and the ones between were not counted.
    func testOverlayReadsClosingTagsWithWhitespace() {
        for name in ["w:t", "w:delText"] {
            let xml = "<w:p><\(name) xml:space=\"preserve\"> </\(name) ><\(name)>x</\(name)\r\n>"
                + "<\(name) xml:space=\"preserve\">\t</\(name)></w:p>"
            let overlay = WhitespaceOverlay(scanning: Data(xml.utf8))
            let read = (0..<3).map {
                name == "w:t" ? overlay.text(forElementSequenceIndex: $0) : overlay.delText(forElementSequenceIndex: $0)
            }
            XCTAssertEqual(read, [" ", nil, "\t"], name)
        }
    }

    // MARK: - #257 BodySurgery.repairNamespaces

    /// The declaration goes right after the element name. With a CRLF after
    /// the name the old scan ran on to the next space, which here sits inside
    /// an attribute value, and wrote the declaration into that value.
    func testRepairNamespacesFindsNameEndBeforeCRLF() throws {
        let xml = "<w:p\r\nw:rsidR=\"a b\"><w:r><w:t>x</w:t></w:r></w:p>"
        let repaired = try XCTUnwrap(BodySurgery.repairNamespaces(xml, rootBindings: [:]))
        let w = try XCTUnwrap(WordDocument.standardWordNamespaces["w"])
        XCTAssertTrue(repaired.hasPrefix("<w:p xmlns:w=\"\(w)\"\r\nw:rsidR=\"a b\">"), repaired)
        let parsed = try XmlTreeReader.parse(Data(repaired.utf8))
        XCTAssertEqual(parsed.root.attributeValue(prefix: "w", localName: "rsidR"), "a b")
    }
}
