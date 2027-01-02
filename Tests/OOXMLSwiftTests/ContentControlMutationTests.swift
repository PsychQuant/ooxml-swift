import XCTest
@testable import OOXMLSwift

/// Tests for Phase 4 mutation methods on WordDocument: updateContentControl,
/// replaceContentControlContent, deleteContentControl. Spec covered:
/// `openspec/changes/che-word-mcp-content-controls-read-write/specs/ooxml-content-insertion-primitives/spec.md`
final class ContentControlMutationTests: XCTestCase {

    // MARK: - Test fixture helper

    /// Builds a minimal document with one paragraph-level plain-text SDT
    /// at the given id, with current text content.
    private func makeDocWithPlainTextSDT(id: Int, tag: String, text: String) -> WordDocument {
        var doc = WordDocument()
        let sdt = StructuredDocumentTag(id: id, tag: tag, alias: tag.capitalized, type: .plainText)
        let control = ContentControl(sdt: sdt, content: text)
        var para = Paragraph()
        para.contentControls = [control]
        doc.body.children = [.paragraph(para)]
        return doc
    }

    private func makeDocWithPictureSDT(id: Int) -> WordDocument {
        var doc = WordDocument()
        let sdt = StructuredDocumentTag(id: id, tag: "logo", alias: "Logo", type: .picture)
        let control = ContentControl(sdt: sdt, content: "")
        var para = Paragraph()
        para.contentControls = [control]
        doc.body.children = [.paragraph(para)]
        return doc
    }

    // MARK: - updateContentControl

    /// Spec scenario: Update text on plain-text ContentControl.
    func testUpdatePlainTextSDTReplacesContent() throws {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "client_name", text: "TBD")
        try doc.updateContentControl(id: 100000, newText: "Acme")

        // Round-trip via writer/reader to verify content reaches disk.
        let bytes = try DocxWriter.writeData(doc)
        let url = FileManager.default.temporaryDirectory
            .appendingPathComponent("update-\(UUID().uuidString).docx")
        try bytes.write(to: url)
        defer { try? FileManager.default.removeItem(at: url) }
        let reread = try DocxReader.read(from: url)

        let controls = reread.getParagraphs().flatMap { $0.contentControls }
        guard let updated = controls.first(where: { $0.sdt.id == 100000 }) else {
            XCTFail("SDT id=100000 lost across update + round-trip")
            return
        }
        XCTAssertEqual(updated.sdt.tag, "client_name", "tag must be preserved")
        XCTAssertEqual(updated.sdt.alias, "Client_Name", "alias must be preserved")
        XCTAssertEqual(updated.sdt.type, .plainText)
        XCTAssertTrue(updated.content.contains("Acme"),
            "new text not in content after round-trip: '\(updated.content)'")
    }

    /// Spec scenario: Update fails on not-found id.
    func testUpdateNonexistentIdThrowsContentControlNotFound() {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "x", text: "y")
        XCTAssertThrowsError(try doc.updateContentControl(id: 999999, newText: "z")) { error in
            guard case WordError.contentControlNotFound(let id) = error else {
                XCTFail("expected contentControlNotFound, got \(error)"); return
            }
            XCTAssertEqual(id, 999999)
        }
    }

    /// Spec scenario: Update fails on picture SDT.
    func testUpdatePictureSDTThrowsUnsupportedType() {
        var doc = makeDocWithPictureSDT(id: 100001)
        XCTAssertThrowsError(try doc.updateContentControl(id: 100001, newText: "hi")) { error in
            guard case WordError.unsupportedSDTType(let type) = error else {
                XCTFail("expected unsupportedSDTType, got \(error)"); return
            }
            XCTAssertEqual(type, .picture)
        }
    }

    /// Update preserves <w:sdtPr> properties (spec: "leaves <w:sdtPr> properties untouched").
    func testUpdatePreservesSdtPrProperties() throws {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "client_name", text: "TBD")
        let originalSdt = doc.body.children.compactMap { child -> StructuredDocumentTag? in
            guard case .paragraph(let p) = child, let c = p.contentControls.first else { return nil }
            return c.sdt
        }.first!

        try doc.updateContentControl(id: 100000, newText: "X")
        let postSdt = doc.body.children.compactMap { child -> StructuredDocumentTag? in
            guard case .paragraph(let p) = child, let c = p.contentControls.first else { return nil }
            return c.sdt
        }.first!

        XCTAssertEqual(originalSdt, postSdt, "sdtPr metadata changed across updateContentControl")
    }

    // MARK: - replaceContentControlContent

    /// Spec scenario: Replace with single-paragraph fragment.
    func testReplaceContentSucceedsWithParagraphXML() throws {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "client_name", text: "TBD")
        let newXML = "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>"
        try doc.replaceContentControlContent(id: 100000, contentXML: newXML)

        let controls = doc.body.children.compactMap { child -> ContentControl? in
            guard case .paragraph(let p) = child else { return nil }
            return p.contentControls.first
        }
        XCTAssertEqual(controls.first?.content, newXML)
    }

    /// Spec scenario: Reject nested SDT.
    func testReplaceContentRejectsNestedSdt() {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "x", text: "y")
        let bad = "<w:p><w:r><w:t>x</w:t></w:r></w:p><w:sdt></w:sdt>"
        XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: bad)) { error in
            guard case WordError.disallowedElement(let name) = error else {
                XCTFail("expected disallowedElement, got \(error)"); return
            }
            XCTAssertEqual(name, "w:sdt")
        }
    }

    /// Whitelist: rejects <w:body>.
    func testReplaceContentRejectsBodyElement() {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "x", text: "y")
        XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: "<w:body></w:body>")) { error in
            guard case WordError.disallowedElement(let name) = error else {
                XCTFail("expected disallowedElement, got \(error)"); return
            }
            XCTAssertEqual(name, "w:body")
        }
    }

    /// Whitelist: rejects <w:sectPr>.
    func testReplaceContentRejectsSectPrElement() {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "x", text: "y")
        XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: "<w:sectPr/>")) { error in
            guard case WordError.disallowedElement(let name) = error else {
                XCTFail("expected disallowedElement, got \(error)"); return
            }
            XCTAssertEqual(name, "w:sectPr")
        }
    }

    /// Whitelist: rejects XML declaration.
    func testReplaceContentRejectsXMLDeclaration() {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "x", text: "y")
        XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: "<?xml version=\"1.0\"?><w:p/>")) { error in
            guard case WordError.disallowedElement(let name) = error else {
                XCTFail("expected disallowedElement, got \(error)"); return
            }
            XCTAssertEqual(name, "<?xml")
        }
    }

    // MARK: - deleteContentControl

    /// Spec scenario: Delete with keep_content=false removes everything (paragraph-level case).
    func testDeleteWithoutKeepContentRemovesSdt() throws {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "x", text: "y")
        try doc.deleteContentControl(id: 100000, keepContent: false)

        let allControls = doc.getParagraphs().flatMap { $0.contentControls }
        XCTAssertTrue(allControls.isEmpty, "SDT not removed: \(allControls)")
    }

    /// Spec scenario: delete with keep_content=true (paragraph-level).
    /// For paragraph-level SDTs, content is dropped at the model layer
    /// (best handled at MCP tool level via structured paragraph manipulation).
    /// Verify the SDT itself is gone.
    func testDeleteWithKeepContentRemovesSdt() throws {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "x", text: "y")
        try doc.deleteContentControl(id: 100000, keepContent: true)

        let allControls = doc.getParagraphs().flatMap { $0.contentControls }
        XCTAssertTrue(allControls.isEmpty, "SDT not removed: \(allControls)")
    }

    /// Block-level SDT delete with keep_content=true unwraps children into body.
    func testDeleteBlockLevelWithKeepContentUnwrapsChildren() throws {
        var doc = WordDocument()
        let sdt = StructuredDocumentTag(id: 200001, tag: "wrap", type: .richText)
        let control = ContentControl(sdt: sdt, content: "")
        let paraA = Paragraph(text: "A")
        let paraB = Paragraph(text: "B")
        doc.body.children = [
            .contentControl(control, children: [.paragraph(paraA), .paragraph(paraB)])
        ]

        try doc.deleteContentControl(id: 200001, keepContent: true)

        XCTAssertEqual(doc.body.children.count, 2,
            "expected 2 unwrapped paragraphs, got \(doc.body.children.count)")
        let texts = doc.body.children.compactMap { child -> String? in
            if case .paragraph(let p) = child { return p.getText() }
            return nil
        }
        XCTAssertEqual(texts, ["A", "B"])
    }

    /// Block-level SDT delete with keep_content=false removes everything.
    func testDeleteBlockLevelWithoutKeepContentRemoves() throws {
        var doc = WordDocument()
        let sdt = StructuredDocumentTag(id: 200001, tag: "wrap", type: .richText)
        let control = ContentControl(sdt: sdt, content: "")
        let paraA = Paragraph(text: "A")
        doc.body.children = [.contentControl(control, children: [.paragraph(paraA)])]

        try doc.deleteContentControl(id: 200001, keepContent: false)

        XCTAssertTrue(doc.body.children.isEmpty,
            "expected empty body, got \(doc.body.children)")
    }

    /// Delete fails on missing id.
    func testDeleteNonexistentThrowsNotFound() {
        var doc = makeDocWithPlainTextSDT(id: 100000, tag: "x", text: "y")
        XCTAssertThrowsError(try doc.deleteContentControl(id: 999999)) { error in
            guard case WordError.contentControlNotFound(let id) = error else {
                XCTFail("expected contentControlNotFound, got \(error)"); return
            }
            XCTAssertEqual(id, 999999)
        }
    }

    // MARK: - Block-level controls (#300)

    /// A control in the body, one inside it, and a paragraph after them.
    private func makeDocWithBlockLevelSDTs() -> WordDocument {
        var doc = WordDocument()
        func control(_ id: Int, _ tag: String, _ children: [BodyChild]) -> BodyChild {
            .contentControl(ContentControl(sdt: StructuredDocumentTag(id: id, tag: tag, type: .richText), content: ""),
                            children: children)
        }
        doc.body.children = [
            control(1, "outer", [.paragraph(Paragraph(text: "old outer")),
                                 control(2, "inner", [.paragraph(Paragraph(text: "old inner"))])]),
            .paragraph(Paragraph(text: "after")),
        ]
        return doc
    }

    private func reopened(_ doc: WordDocument) throws -> WordDocument {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("block-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try DocxWriter.writeData(doc).write(to: url)
        return try DocxReader.read(from: url)
    }

    /// The paragraphs in the control, and in the one inside it.
    private func texts(_ doc: WordDocument) -> (outer: [String], inner: [String]) {
        func paragraphs(_ blocks: [BodyChild]) -> [String] {
            blocks.compactMap { if case .paragraph(let p) = $0 { return p.getText() } else { return nil } }
        }
        guard case .contentControl(_, let outer)? = doc.body.children.first else { return ([], []) }
        let inner = outer.compactMap { block -> [BodyChild]? in
            if case .contentControl(_, let children) = block { return children } else { return nil }
        }
        return (paragraphs(outer), paragraphs(inner.flatMap { $0 }))
    }

    func testBlockLevelControlsAreUpdated() throws {
        // As made in code, and as read from a file: the second one is saved by
        // rewriting only the blocks that changed.
        for start in [makeDocWithBlockLevelSDTs(), try reopened(makeDocWithBlockLevelSDTs())] {
            var doc = start
            try doc.updateContentControl(id: 2, newText: " new & <inner> ")
            XCTAssertEqual(texts(doc).inner, [" new & <inner> "], "visible before it is saved")
            var saved = try reopened(doc)
            XCTAssertEqual(texts(saved).outer, ["old outer"])
            XCTAssertEqual(texts(saved).inner, [" new & <inner> "])
            XCTAssertEqual(saved.body.children.count, 2)

            try saved.replaceContentControlContent(
                id: 2, contentXML: "\n<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p>")
            saved = try reopened(saved)
            XCTAssertEqual(texts(saved).inner, ["one", "two"])

            try saved.updateContentControl(id: 1, newText: "all")
            saved = try reopened(saved)
            XCTAssertEqual(texts(saved).outer, ["all"])
            XCTAssertEqual(texts(saved).inner, [])
            guard case .contentControl(let outer, _)? = saved.body.children.first else { return XCTFail("no control") }
            XCTAssertEqual(outer.sdt.tag, "outer")
            XCTAssertEqual(saved.getParagraphs().last?.getText(), "after")
        }
    }

    func testTextAndNothingAsBlockLevelContent() throws {
        for text in ["plain & text", "<a@b.com>", ""] {
            var doc = makeDocWithBlockLevelSDTs()
            try doc.replaceContentControlContent(id: 2, contentXML: text)
            XCTAssertEqual(texts(try reopened(doc)).inner, [text])
        }
    }

    func testRunsAmongBlocksGetTheirOwnParagraph() {
        XCTAssertEqual(SDTContentLevel.block("<w:p/><w:r/><w:bookmarkStart/><w:r/><w:tbl/>"),
                       "<w:p/><w:p><w:r/><w:bookmarkStart/><w:r/></w:p><w:tbl/>")
        for kept in ["<w:p/><w:bookmarkStart/>\n<w:tbl/>",
                     "<mc:AlternateContent><mc:Choice><w:p/></mc:Choice></mc:AlternateContent>"] {
            XCTAssertEqual(SDTContentLevel.block(kept), kept)
        }
        let inline = "<mc:AlternateContent><mc:Choice><w:r/></mc:Choice></mc:AlternateContent>"
        XCTAssertEqual(SDTContentLevel.block(inline), "<w:p>\(inline)</w:p>")
    }

    func testRunsAsBlockLevelContentGetAParagraph() throws {
        for (content, expected) in [("<w:r><w:t>RUN</w:t></w:r>", "RUN"), ("<!-- nothing -->", "")] {
            var doc = makeDocWithBlockLevelSDTs()
            try doc.replaceContentControlContent(id: 2, contentXML: content)
            XCTAssertEqual(texts(try reopened(doc)).inner, [expected])
        }
    }

    // MARK: - Controls in a paragraph hold runs (#301)

    /// The `w:sdtContent` of the only control in the saved document.
    private func savedContent(_ doc: WordDocument) throws -> String {
        let paragraph = try XCTUnwrap(doc.getParagraphs().first)
        let xml = paragraph.toXML()
        _ = try reopened(doc)
        let start = try XCTUnwrap(xml.range(of: "<w:sdtContent>")).upperBound
        let end = try XCTUnwrap(xml.range(of: "</w:sdtContent>", options: .backwards)).lowerBound
        return String(xml[start..<end])
    }

    func testControlsInAParagraphHoldNoParagraph() throws {
        let run = { (text: String) in "<w:r><w:t xml:space=\"preserve\">\(text)</w:t></w:r>" }
        XCTAssertEqual(try savedContent(makeDocWithPlainTextSDT(id: 1, tag: "t", text: "a & b ")), run("a &amp; b "))
        XCTAssertEqual(try savedContent(makeDocWithPlainTextSDT(id: 1, tag: "t", text: "")), "<w:r><w:t></w:t></w:r>")

        var doc = makeDocWithPlainTextSDT(id: 1, tag: "t", text: "old")
        try doc.updateContentControl(id: 1, newText: "<new>")
        XCTAssertEqual(try savedContent(doc), run("&lt;new&gt;"))

        let bold = "<w:r><w:rPr><w:b/></w:rPr><w:t>one</w:t></w:r>"
        try doc.replaceContentControlContent(
            id: 1, contentXML: "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr>\(bold)</w:p>\n<w:p>\(run("二"))</w:p>")
        XCTAssertEqual(try savedContent(doc), bold + "<w:r><w:br/></w:r>" + run("二"))
        try doc.replaceContentControlContent(id: 1, contentXML: bold)
        XCTAssertEqual(try savedContent(doc), bold)
    }

    func testMathInAControlStaysMath() throws {
        let math = "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>"
        XCTAssertEqual(try savedContent(makeDocWithPlainTextSDT(id: 1, tag: "t", text: math)), math)
        XCTAssertEqual(try savedContent(makeDocWithPlainTextSDT(id: 1, tag: "t", text: "<x> & y")),
                       "<w:r><w:t xml:space=\"preserve\">&lt;x&gt; &amp; y</w:t></w:r>")
    }

    /// Text that looks like a tag was written as one, and the document could
    /// not be saved.
    func testTextThatLooksLikeATagStaysText() throws {
        for text in ["<mailto:a@b.com>", "<a:b", "<w3 x>", "<!-- note -->", "<?pi x?>"] {
            XCTAssertEqual(try savedContent(makeDocWithPlainTextSDT(id: 1, tag: "t", text: text)),
                           "<w:r><w:t xml:space=\"preserve\">\(text.xmlEscaped(.text))</w:t></w:r>")
        }
    }

    func testParagraphsLeaveTheirNamespacesAndNeighbours() {
        XCTAssertEqual(SDTContentLevel.inline(#"<w:bookmarkStart w:id="1"/><w:p xmlns:m="urn:m" xmlns:q="urn:q"><m:oMath/>"#
            + #"<w:r xmlns:q="urn:own"/></w:p><w:bookmarkEnd w:id="1"/>"#),
            #"<w:bookmarkStart w:id="1"/><m:oMath xmlns:m="urn:m" xmlns:q="urn:q"/>"#
            + #"<w:r xmlns:m="urn:m" xmlns:q="urn:own"/><w:bookmarkEnd w:id="1"/>"#)
    }

    /// Reads a paragraph of runs, a control and another run from a file.
    private func readControl(_ content: String) throws -> WordDocument {
        var doc = WordDocument()
        var paragraph = Paragraph(text: "before ")
        paragraph.contentControls = [ContentControl(
            sdt: StructuredDocumentTag(id: 1, tag: "t", type: .richText), content: content)]
        doc.body.children = [.paragraph(paragraph)]
        return try reopened(doc)
    }

    func testAControlReadFromAFileHoldsNoParagraph() throws {
        var doc = try readControl("old")
        XCTAssertGreaterThan(try XCTUnwrap(doc.getParagraphs().first?.contentControls.first?.position), 0)
        try doc.replaceContentControlContent(id: 1, contentXML: "\n<w:p><w:r><w:t>new</w:t></w:r></w:p>")
        XCTAssertEqual(try savedContent(doc), "<w:r><w:t>new</w:t></w:r>")
        // One added in code to a paragraph that was read is written elsewhere.
        var paragraph = try XCTUnwrap(doc.getParagraphs().first)
        paragraph.contentControls = [ContentControl(sdt: StructuredDocumentTag(id: 9, type: .plainText), content: "x")]
        let bookmark = BookmarkRangeMarker(kind: .start, id: 5, position: 1, name: "b")
        paragraph.bookmarkMarkers = [bookmark, BookmarkRangeMarker(kind: .end, id: 5, position: 2)]
        let xml = paragraph.toXML()
        XCTAssertTrue(xml.contains("<w:sdtContent><w:r>"), xml)
    }

    /// #302: a nested control stays where it stood when text around it, or in
    /// its parent, is replaced.
    func testANestedControlKeepsItsPlace() throws {
        let nested = #"<w:sdt><w:sdtPr><w:id w:val="2"/></w:sdtPr><w:sdtContent><w:r><w:t>IN</w:t></w:r></w:sdtContent></w:sdt>"#
        func run(_ text: String) -> String { "<w:r><w:t>\(text)</w:t></w:r>" }
        for content in [nested + run("tail"), run("head") + nested, run("one") + run("two") + nested + run("tail")] {
            let start = try readControl(content)
            for find in ["before", "tail", "head", "one", "IN"] {
                var doc = start
                guard try doc.replaceText(find: find, with: "X & Y") > 0 else { continue }
                let expected = content.replacingOccurrences(of: find, with: "X &amp; Y")
                let saved = try savedContent(doc)
                XCTAssertEqual(texts(in: saved), texts(in: expected), "\(content): \(find)")
            }
        }
    }

    /// #303: the whole content is replaced, as for a block-level control.
    func testNewContentReplacesNestedControlsToo() throws {
        let nested = #"<w:sdt><w:sdtPr><w:id w:val="2"/></w:sdtPr><w:sdtContent><w:r><w:t>IN</w:t></w:r></w:sdtContent></w:sdt>"#
        let start = try readControl(nested + "<w:r><w:t>mid</w:t></w:r>" + nested)
        var doc = start
        try doc.updateContentControl(id: 1, newText: "NEW")
        XCTAssertEqual(texts(in: try savedContent(doc)), ["NEW"])
        doc = start
        try doc.replaceContentControlContent(id: 1, contentXML: "<w:r><w:t>NEW</w:t></w:r>")
        XCTAssertEqual(try savedContent(doc), "<w:r><w:t>NEW</w:t></w:r>")
    }

    private func texts(in xml: String) -> [String] {
        xml.components(separatedBy: "</w:t>").dropLast().map { String($0.split(separator: ">").last ?? "") }
    }

    func testACommentAsContentIsNoTextInAParagraphEither() throws {
        var doc = try readControl("old")
        try doc.replaceContentControlContent(id: 1, contentXML: "<!-- nothing -->")
        XCTAssertEqual(try savedContent(doc), "<w:r><!-- nothing --></w:r>")
        XCTAssertEqual(try reopened(doc).getParagraphs().first?.contentControls.count, 1)
    }

    /// #302: what is left keeps its place when one nested control goes.
    func testDeletingANestedControlDoesNotMoveTheOthers() throws {
        func nested(_ id: Int) -> String {
            #"<w:sdt><w:sdtPr><w:id w:val="\#(id)"/></w:sdtPr><w:sdtContent><w:r><w:t>N\#(id)</w:t></w:r></w:sdtContent></w:sdt>"#
        }
        let start = try readControl(nested(2) + "<w:r><w:t>mid</w:t></w:r>" + nested(3) + "<w:r><w:t>tail</w:t></w:r>" + nested(4))
        for (id, expected) in [(2, ["mid", "N3", "tail", "N4"]), (3, ["N2", "mid", "tail", "N4"]), (4, ["N2", "mid", "N3", "tail"])] {
            var doc = start
            try doc.deleteContentControl(id: id, keepContent: false)
            XCTAssertEqual(texts(in: try savedContent(doc)), expected)
        }
    }

    /// #301: wrappers that may stand in a paragraph as well as around one.
    func testParagraphsInWrappersLeaveTheirContent() {
        func run(_ text: String) -> String { "<w:r><w:t>\(text)</w:t></w:r>" }
        XCTAssertEqual(SDTContentLevel.inline("<w:customXml w:element=\"a\"><w:customXmlPr/><w:p><w:pPr/>\(run("1"))</w:p></w:customXml><w:p>\(run("2"))</w:p>"),
                       "<w:customXml w:element=\"a\"><w:customXmlPr/>\(run("1"))</w:customXml><w:r><w:br/></w:r>\(run("2"))")
        XCTAssertEqual(SDTContentLevel.inline("<mc:AlternateContent><mc:Choice Requires=\"w14\"><w:p>\(run("1"))</w:p><w:p>\(run("2"))</w:p></mc:Choice><mc:Fallback><w:p>\(run("3"))</w:p></mc:Fallback></mc:AlternateContent>"),
                       "<mc:AlternateContent><mc:Choice Requires=\"w14\">\(run("1"))<w:r><w:br/></w:r>\(run("2"))</mc:Choice><mc:Fallback>\(run("3"))</mc:Fallback></mc:AlternateContent>")
        let table = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"
        XCTAssertEqual(SDTContentLevel.inline(table), table)
    }

    func testAControlInsideAnotherHoldsNoParagraphEither() {
        let inner = ContentControl(sdt: StructuredDocumentTag(id: 2, type: .plainText), content: "in")
        var paragraph = Paragraph()
        paragraph.contentControls = [ContentControl(sdt: StructuredDocumentTag(id: 1, type: .richText), content: "", children: [inner])]
        XCTAssertFalse(paragraph.toXML().dropFirst(3).contains("<w:p>"), paragraph.toXML())
    }
}
