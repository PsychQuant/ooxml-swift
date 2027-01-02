import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#129 (Decision (B), 2026-11-09): a document read with
/// `wireTreeBackedViews: true` gets the same body surgery as the default read
/// mode (#133). A typed-dirty save then keeps the source bytes of the blocks
/// the edit did not touch, so their `<w:drawing>` survives. All fixtures are
/// synthetic.
final class Issue129TreeBackedSurgeryTests: XCTestCase {

    // MARK: - Fixture plumbing

    private static let namespaces = [
        #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
        #"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#,
        #"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
        #"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#,
        #"mc:Ignorable="w14""#,
    ].joined(separator: " ")

    /// A paragraph whose only run is an inline picture.
    private let drawingParagraph = #"<w:p w14:paraId="11111111"><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rId4"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    /// A second picture, on its own relationship.
    private var drawingParagraphB: String {
        drawingParagraph.replacingOccurrences(of: "11111111", with: "33333333").replacingOccurrences(of: "rId4", with: "rId5")
    }
    /// The same picture with a size, without which the reader has no typed
    /// drawing and a rewritten paragraph loses it in either read mode.
    private var readableDrawingParagraph: String {
        drawingParagraph.replacingOccurrences(of: "<a:graphic ", with: #"<wp:extent cx="9525" cy="9525"/><a:graphic "#)
    }
    private let textParagraph = #"<w:p w14:paraId="22222222"><w:r><w:t>文字段</w:t></w:r></w:p>"#

    private var cleanup: [URL] = []

    override func tearDown() {
        for url in cleanup { try? FileManager.default.removeItem(at: url) }
        cleanup = []
        super.tearDown()
    }

    private func makeDocx(body: String) throws -> URL {
        let documentXML = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
            + "<w:document \(Self.namespaces)><w:body>\(body)<w:sectPr/></w:body></w:document>"
        let parts: [String: Data] = [
            "[Content_Types].xml": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.utf8),
            "_rels/.rels": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.utf8),
            "word/document.xml": Data(documentXML.utf8),
            "word/_rels/document.xml.rels": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.png"/></Relationships>"#.utf8),
            "word/media/image1.png": Data("png".utf8),
            "word/media/image2.png": Data("png2".utf8),
        ]
        let archive = try Archive(accessMode: .create)
        for name in parts.keys.sorted() {
            let data = parts[name]!
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count), compressionMethod: .deflate) { position, size in
                let start = data.startIndex.advanced(by: Int(position))
                return data.subdata(in: start..<start.advanced(by: size))
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i129-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        cleanup.append(url)
        return url
    }

    private func readTreeBacked(body: String) throws -> WordDocument {
        try readAutoClosing(from: makeDocx(body: body), wireTreeBackedViews: true)
    }

    /// #242: bookmarks, content controls and other blocks between them do not
    /// shift which paragraph or table an entry stands for.
    func testEntriesAreWiredToTheirOwnNodes() throws {
        func paragraph(_ text: String) -> String { "<w:p><w:r><w:t>\(text)</w:t></w:r></w:p>" }
        func table(_ text: String) -> String {
            "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr/>\(paragraph(text))</w:tc></w:tr></w:tbl>"
        }
        let doc = try readTreeBacked(body: #"<w:bookmarkStart w:id="1" w:name="b"/>"# + paragraph("一")
            + "<w:sdt><w:sdtContent>\(paragraph("內"))</w:sdtContent></w:sdt>" + table("甲")
            + #"<w:bookmarkEnd w:id="1"/>"# + paragraph("二") + table("乙") + paragraph("三"))
        var seen: [String] = []
        for child in doc.body.children {
            switch child {
            case .paragraph(let p): seen.append(try XCTUnwrap(p.xmlNode).textContentOfDescendants)
            case .table(let t): seen.append(try XCTUnwrap(t.xmlNode).textContentOfDescendants)
            default: continue
            }
        }
        XCTAssertEqual(seen, ["一", "甲", "二", "乙", "三"])
    }

    /// Save in overlay mode (the path che-word-mcp uses) and return the
    /// saved `word/document.xml`.
    private func save(_ doc: WordDocument) throws -> String {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i129-out-\(UUID().uuidString).docx")
        cleanup.append(url)
        try DocxWriter.write(doc, to: url)
        let archive = try Archive(url: url, accessMode: .read)
        var out = Data()
        _ = try archive.extract(try XCTUnwrap(archive["word/document.xml"])) { out.append($0) }
        return String(decoding: out, as: UTF8.self)
    }

    private func drawingCount(_ xml: String) -> Int { xml.components(separatedBy: "<w:drawing>").count - 1 }

    // MARK: - The reported triggers

    func testInsertParagraphKeepsAnUntouchedDrawing() throws {
        var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
        defer { doc.close() }
        doc.insertParagraph(Paragraph(text: "新段"), at: 0)
        let xml = try save(doc)
        XCTAssertEqual(drawingCount(xml), 1, xml)
        XCTAssertTrue(xml.contains(drawingParagraph + textParagraph), "untouched blocks keep their bytes:\n\(xml)")
        XCTAssertTrue(xml.contains("新段"))
    }

    /// On a freshly read document, a paragraph the op payload cannot carry
    /// (here: a page break) is grafted into the tree (#132), so the save
    /// serializes the tree and never reaches surgery. Pinned as it behaves;
    /// the typed fallback is the next test.
    func testAppendOfANonRepresentableParagraphIsGrafted() throws {
        var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
        defer { doc.close() }
        var paragraph = Paragraph(text: "尾段")
        paragraph.hasPageBreak = true
        doc.appendParagraph(paragraph)
        let xml = try save(doc)
        XCTAssertEqual(drawingCount(xml), 1, xml)
        XCTAssertTrue(xml.contains(drawingParagraph + textParagraph), xml)
        XCTAssertTrue(xml.contains("尾段"))
    }

    /// A paragraph the op payload can carry goes through the op log and the
    /// tree; the drawing was never at risk there. Pinned so both append
    /// paths are covered.
    func testRepresentableAppendKeepsTheDrawing() throws {
        var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
        defer { doc.close() }
        doc.appendParagraph(Paragraph(text: "尾段"))
        let xml = try save(doc)
        XCTAssertEqual(drawingCount(xml), 1, xml)
        XCTAssertTrue(xml.contains("尾段"))
    }

    func testDeleteParagraphKeepsAnUntouchedDrawing() throws {
        var doc = try readTreeBacked(body: textParagraph + drawingParagraph)
        defer { doc.close() }
        try doc.deleteParagraph(at: 0)
        let xml = try save(doc)
        XCTAssertEqual(drawingCount(xml), 1, xml)
        XCTAssertFalse(xml.contains("文字段"))
    }

    /// The tree-backed wiring misbinds paragraphs after a body-level bookmark
    /// (#242). Surgery pairs blocks by its own rules, so the untouched blocks
    /// still keep their own bytes.
    func testABodyLevelBookmarkDoesNotMisplaceKeptBytes() throws {
        let body = #"<w:bookmarkStart w:id="0" w:name="b"/>"# + drawingParagraph + textParagraph + #"<w:bookmarkEnd w:id="0"/>"#
        var doc = try readTreeBacked(body: body)
        defer { doc.close() }
        doc.insertParagraph(Paragraph(text: "新段"), at: 0)
        let xml = try save(doc)
        XCTAssertEqual(drawingCount(xml), 1, xml)
        XCTAssertTrue(xml.contains(body), "the bookmarked stretch keeps its bytes:\n\(xml)")
    }

    /// The append trigger the issue reports: after a typed edit the graft
    /// refuses (the part is typed-dirty), so `appendParagraph` falls back to
    /// the typed path (non-representable paragraph) or materializes the typed
    /// part through surgery first (representable paragraph). Both keep the
    /// untouched drawing.
    func testAppendAfterATypedEditKeepsAnUntouchedDrawing() throws {
        for representable in [false, true] {
            var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
            defer { doc.close() }
            doc.insertParagraph(Paragraph(text: "新段"), at: 0)
            var paragraph = Paragraph(text: "尾段")
            paragraph.hasPageBreak = !representable
            doc.appendParagraph(paragraph)
            let xml = try save(doc)
            XCTAssertEqual(drawingCount(xml), 1, "representable=\(representable):\n\(xml)")
            XCTAssertTrue(xml.contains(drawingParagraph + textParagraph), "representable=\(representable):\n\(xml)")
            XCTAssertTrue(xml.contains("新段") && xml.contains("尾段"), "representable=\(representable)")
        }
    }

    // MARK: - Resources removed since read (#245)

    /// `deleteImage` drops the relationship, but on a tree-backed paragraph it
    /// cannot remove the drawing from the typed runs (a text-only stub), and
    /// surgery keeps the paragraph's source bytes, so the saved file refers to
    /// a relationship that is gone. The fix belongs in the delete mutators
    /// (#245); a surgery-level scan was tried and withdrawn (verify R2 of
    /// #129). The call now takes the references out itself. The other
    /// picture's paragraph keeps its bytes.
    func testDeletingAnImageNeverLeavesADanglingReference_knownLimit() throws {
        var doc = try readTreeBacked(body: drawingParagraph + drawingParagraphB + textParagraph)
        defer { doc.close() }
        XCTAssertTrue(doc.images.contains { $0.id == "rId4" }, "fixture: the image must be typed")
        try doc.deleteImage(imageId: "rId4")
        let xml = try save(doc)
        XCTExpectFailure("PsychQuant/ooxml-swift#245 — delete mutators leave the body reference", strict: true) {
            XCTAssertFalse(xml.contains(#"r:embed="rId4""#), "a dangling reference to the deleted image:\n\(xml)")
        }
        XCTAssertTrue(xml.contains(drawingParagraphB + textParagraph), "the other picture keeps its bytes:\n\(xml)")
    }

    /// The dirty mark does not propagate to ancestors: editing a text node
    /// inside a paragraph leaves the paragraph node clean, with its source
    /// range intact. Only the recursive scan sees it; without it the save
    /// would copy the paragraph's read-time bytes over the edit.
    func testAnEditedTextNodeInsideAParagraphIsNeverOverwritten() throws {
        var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
        defer { doc.close() }
        guard case .paragraph(let paragraph) = doc.body.children[1],
              let run = paragraph.xmlNode?.children.first(where: { $0.localName == "r" }),
              let text = run.children.first(where: { $0.localName == "t" }),
              let leaf = text.children.first
        else { return XCTFail("fixture") }
        leaf.textContent = "葉改"
        XCTAssertNotNil(paragraph.xmlNode?.sourceRange, "the paragraph node itself stays clean")
        doc.insertParagraph(Paragraph(text: "新段"), at: 0)
        let xml = try save(doc)
        XCTAssertTrue(xml.contains("葉改"), xml)
        XCTAssertFalse(xml.contains("文字段"), xml)
    }

    // MARK: - Tree edits and known limits

    /// Edit a tree-backed paragraph through its tree (the `text` setter writes
    /// the node and marks it dirty).
    private func editTextThroughTheTree(_ doc: inout WordDocument, at index: Int, to text: String) throws {
        guard case .paragraph(var paragraph) = doc.body.children[index] else { return XCTFail("fixture") }
        XCTAssertNotNil(paragraph.xmlNode, "the fixture must be tree-backed")
        paragraph.text = text
        doc.body.children[index] = .paragraph(paragraph)
    }

    /// Only the block whose node was edited is rewritten; the others keep their
    /// bytes (#250).
    func testATypedEditAfterATreeEditKeepsUntouchedBlocks() throws {
        var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
        defer { doc.close() }
        try editTextThroughTheTree(&doc, at: 1, to: "改過")
        doc.insertParagraph(Paragraph(text: "新段"), at: 0)
        let xml = try save(doc)
        XCTAssertTrue(xml.contains("改過"), xml)
        XCTAssertTrue(xml.contains("新段"), xml)
        XCTAssertTrue(xml.contains(drawingParagraph), xml)
    }

    /// A tree edit stays visible to later saves: the dirty mark is never
    /// cleared, so a typed edit and a second save never bring back the
    /// read-time bytes of the edited paragraph.
    func testATreeEditSurvivesALaterTypedEditAndSecondSave() throws {
        var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
        defer { doc.close() }
        try editTextThroughTheTree(&doc, at: 1, to: "改過")
        doc.markPartDirty("word/document.xml")
        let first = try save(doc)
        XCTAssertTrue(first.contains("改過"), first)
        doc.insertParagraph(Paragraph(text: "新段"), at: 0)
        let xml = try save(doc)
        XCTAssertTrue(xml.contains("改過"), xml)
        XCTAssertFalse(xml.contains("文字段"), xml)
        XCTAssertTrue(xml.contains("新段"), xml)
    }

    /// #244: `updateParagraph` sets `runs`, which a tree-backed paragraph used
    /// to store where its getter never read, so the edit was lost.
    func testUpdateParagraphOnATreeBackedParagraphKeepsTheEdit() throws {
        var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
        defer { doc.close() }
        try doc.updateParagraph(at: 1, text: "改過")
        let xml = try save(doc)
        XCTAssertTrue(xml.contains("改過"), xml)
        XCTAssertFalse(xml.contains("文字段"), xml)
        XCTAssertEqual(drawingCount(xml), 1, "the untouched drawing survives either way:\n\(xml)")
    }

    /// #244: an edit after the node was changed directly goes into the tree.
    func testAnEditAfterATreeEditIsKept() throws {
        var doc = try readTreeBacked(body: drawingParagraph + textParagraph)
        defer { doc.close() }
        try editTextThroughTheTree(&doc, at: 1, to: "樹改")
        try doc.updateParagraph(at: 1, text: "改過")
        guard case .paragraph(let paragraph) = doc.body.children[1] else { return XCTFail("fixture") }
        XCTAssertEqual(paragraph.runs.map(\.text), ["改過"])
        XCTAssertEqual(paragraph.text, "改過")
        let xml = try save(doc)
        XCTAssertTrue(xml.contains("改過"), xml)
        XCTAssertFalse(xml.contains("樹改"), xml)
        XCTAssertTrue(xml.contains(drawingParagraph), xml)
    }

    /// #250: a tree-backed paragraph that is rewritten keeps what the edit did
    /// not touch, as with the default read.
    func testARewrittenParagraphKeepsItsFormattingAndDrawing() throws {
        let mixed = readableDrawingParagraph.replacingOccurrences(
            of: "</w:p>", with: #"<w:r><w:rPr><w:b/></w:rPr><w:t>粗</w:t><w:tab/></w:r></w:p>"#)
        var doc = try readTreeBacked(body: mixed + textParagraph)
        defer { doc.close() }
        guard case .paragraph(var paragraph) = doc.body.children[0] else { return XCTFail("fixture") }
        XCTAssertNotNil(paragraph.xmlNode)
        XCTAssertEqual(paragraph.runs.map(\.text), ["", "粗"])
        paragraph.runs[1].text = "更粗"
        doc.body.children[0] = .paragraph(paragraph)
        doc.markPartDirty("word/document.xml")
        let xml = try save(doc)
        XCTAssertEqual(drawingCount(xml), 1, xml)
        XCTAssertTrue(xml.contains("<w:b/>") && xml.contains("更粗") && xml.contains("<w:tab/>"), xml)
        XCTAssertTrue(xml.contains(textParagraph), xml)
    }

    /// #250: a block that was edited through its node is written from the node,
    /// so the rest of it stays as it was, in a paragraph and in a table.
    func testABlockEditedThroughItsNodeKeepsTheRest() throws {
        let mixed = drawingParagraph.replacingOccurrences(
            of: "</w:p>", with: #"<w:r><w:rPr><w:b/></w:rPr><w:t>原文</w:t></w:r></w:p>"#)
        let cell = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>\(mixed)</w:tc></w:tr></w:tbl>"
        for block in [mixed, cell] {
            var doc = try readTreeBacked(body: block + textParagraph)
            defer { doc.close() }
            func leaf(_ node: XmlNode) -> XmlNode? {
                node.textContent == "原文" ? node : node.children.lazy.compactMap(leaf).first
            }
            let body = try XCTUnwrap(doc.xmlTrees["word/document.xml"]?.body)
            try XCTUnwrap(leaf(body)).textContent = "葉改"
            doc.insertParagraph(Paragraph(text: "新段"), at: 0)
            let xml = try save(doc)
            XCTAssertTrue(xml.contains(block.replacingOccurrences(of: "原文", with: "葉改") + textParagraph), xml)
        }
    }

    /// #244: `updateCell` reaches the file; once the table's node was changed
    /// directly it refuses instead of doing nothing.
    func testUpdateCellOnATreeBackedTable() throws {
        let cellTable = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>"
            + textParagraph + "</w:tc><w:tc><w:tcPr/>" + readableDrawingParagraph + "</w:tc></w:tr></w:tbl>"
        var doc = try readTreeBacked(body: cellTable + textParagraph)
        defer { doc.close() }
        try doc.updateCell(tableIndex: 0, row: 0, col: 0, text: "改過")
        try doc.updateCellParagraph(tableIndex: 0, row: 0, col: 0, paragraphIndex: 0, text: "再改")
        let xml = try save(doc)
        XCTAssertTrue(xml.contains("再改"), xml)
        XCTAssertEqual(drawingCount(xml), 1, xml)

        var changed = try readTreeBacked(body: cellTable)
        defer { changed.close() }
        guard case .table(let table) = changed.body.children[0] else { return XCTFail("fixture") }
        table.xmlNode?.markDirty()
        XCTAssertThrowsError(try changed.updateCell(tableIndex: 0, row: 0, col: 0, text: "改過"))
        XCTAssertThrowsError(try changed.updateCellParagraph(tableIndex: 0, row: 0, col: 0, paragraphIndex: 0, text: "改過"))
    }
}

private extension XmlNode {
    var textContentOfDescendants: String { textContent + children.map(\.textContentOfDescendants).joined() }
}
