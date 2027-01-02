import XCTest
@testable import OOXMLSwift

/// #232: every id allocator computed `max + 1` over ids that come from the
/// file. An id at `Int.max` made that trap, which takes the whole host
/// process down (che-word-mcp lost every open document). Sister of
/// PsychQuant/che-word-mcp#275, which fixed `allocateRevisionId()` only.
///
/// Each "ceiling" test below would crash the test process (not fail) on the
/// old code, so there is no RED run to record for them; the "ordinary ids"
/// tests pin that nothing changes below the ceiling.
final class Issue232IdAllocatorCeilingTests: XCTestCase {

    // MARK: - IdAllocation

    func testOrdinaryIdsStillGetMaxPlusOne() {
        XCTAssertEqual(IdAllocation.nextId(after: [], whenEmpty: 1, floor: 1), 1)
        XCTAssertEqual(IdAllocation.nextId(after: [], whenEmpty: 0, floor: 0), 0)
        XCTAssertEqual(IdAllocation.nextId(after: [1, 2, 7], whenEmpty: 1, floor: 1), 8)
        XCTAssertEqual(IdAllocation.nextId(after: [0], whenEmpty: 0, floor: 0), 1)
        // Reserved separators (-1, 0) never push the result below the floor.
        XCTAssertEqual(IdAllocation.nextId(after: [-1, 0], whenEmpty: 1, floor: 1), 1)
        XCTAssertEqual(IdAllocation.nextId(after: [-5], whenEmpty: 1, floor: 1), 1)
    }

    func testIdAtIntMaxContinuesAfterLargestOrdinaryIdInsteadOfTrapping() {
        XCTAssertEqual(IdAllocation.nextId(after: [Int.max], whenEmpty: 1, floor: 1), 1)
        XCTAssertEqual(IdAllocation.nextId(after: [1, 2, Int.max], whenEmpty: 1, floor: 1), 3)
        XCTAssertEqual(IdAllocation.nextId(after: [0, 1, Int.max], whenEmpty: 0, floor: 0), 2)
        // Continues after the largest ordinary id; the gap at 2 is not reused.
        XCTAssertEqual(IdAllocation.nextId(after: [1, 3, Int.max - 1], whenEmpty: 1, floor: 1), 4)
        // Only reserved low ids below the ceiling: the floor still applies.
        XCTAssertEqual(IdAllocation.nextId(after: [-1, 0, Int.max], whenEmpty: 1, floor: 1), 1)
        // The id right after the largest ordinary one is itself in use.
        XCTAssertEqual(
            IdAllocation.nextId(
                after: [IdAllocation.ceiling - 1, IdAllocation.ceiling, Int.max],
                whenEmpty: 1, floor: 1),
            IdAllocation.ceiling + 1
        )
        // Just below the ceiling is still `max + 1`; at the ceiling it is not.
        XCTAssertEqual(
            IdAllocation.nextId(after: [IdAllocation.ceiling - 1], whenEmpty: 1, floor: 1),
            IdAllocation.ceiling
        )
        XCTAssertEqual(IdAllocation.nextId(after: [IdAllocation.ceiling], whenEmpty: 1, floor: 1), 1)
    }

    // MARK: - Comments

    func testNextCommentIdWithCommentAtIntMax() {
        var comments = CommentsCollection()
        comments.comments = [
            Comment(id: 1, author: "A", text: "a", paragraphIndex: 0),
            Comment(id: Int.max, author: "A", text: "b", paragraphIndex: 0),
        ]
        XCTAssertEqual(comments.nextCommentId(), 2)
    }

    func testInsertCommentWithExistingCommentAtIntMax() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "hello"))
        doc.comments.comments = [
            Comment(id: Int.max, author: "A", text: "from the file", paragraphIndex: 0)
        ]
        let id = try doc.insertComment(text: "new", author: "B", paragraphIndex: 0)
        XCTAssertEqual(id, 1)
        XCTAssertEqual(Set(doc.comments.comments.map { $0.id }), [1, Int.max])
    }

    func testNextCommentIdUnchangedForOrdinaryIds() {
        var comments = CommentsCollection()
        XCTAssertEqual(comments.nextCommentId(), 1)
        comments.comments = [Comment(id: 4, author: "A", text: "a", paragraphIndex: 0)]
        XCTAssertEqual(comments.nextCommentId(), 5)
    }

    // MARK: - Footnotes / endnotes

    func testNextFootnoteAndEndnoteIdWithNoteAtIntMax() {
        var footnotes = FootnotesCollection()
        footnotes.footnotes = [
            Footnote(id: 1, text: "a", paragraphIndex: 0),
            Footnote(id: Int.max, text: "b", paragraphIndex: 0),
        ]
        XCTAssertEqual(footnotes.nextFootnoteId(), 2)

        var endnotes = EndnotesCollection()
        endnotes.endnotes = [Endnote(id: Int.max, text: "a", paragraphIndex: 0)]
        XCTAssertEqual(endnotes.nextEndnoteId(), 1)
    }

    func testInsertFootnoteAndEndnoteWithExistingNoteAtIntMax() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "hello"))
        doc.footnotes.footnotes = [Footnote(id: Int.max, text: "from the file", paragraphIndex: 0)]
        doc.endnotes.endnotes = [Endnote(id: Int.max, text: "from the file", paragraphIndex: 0)]
        XCTAssertEqual(try doc.insertFootnote(text: "new", paragraphIndex: 0), 1)
        XCTAssertEqual(try doc.insertEndnote(text: "new", paragraphIndex: 0), 1)
    }

    func testNextFootnoteAndEndnoteIdUnchangedForOrdinaryIds() {
        var footnotes = FootnotesCollection()
        XCTAssertEqual(footnotes.nextFootnoteId(), 1)
        footnotes.footnotes = [Footnote(id: 3, text: "a", paragraphIndex: 0)]
        XCTAssertEqual(footnotes.nextFootnoteId(), 4)

        var endnotes = EndnotesCollection()
        XCTAssertEqual(endnotes.nextEndnoteId(), 1)
        endnotes.endnotes = [Endnote(id: 3, text: "a", paragraphIndex: 0)]
        XCTAssertEqual(endnotes.nextEndnoteId(), 4)
    }

    // MARK: - Numbering

    func testNumberingIdsWithIdAtIntMax() {
        var numbering = Numbering()
        numbering.abstractNums = [
            AbstractNum(abstractNumId: 0, levels: []),
            AbstractNum(abstractNumId: Int.max, levels: []),
        ]
        numbering.nums = [
            Num(numId: 1, abstractNumId: 0),
            Num(numId: Int.max, abstractNumId: 0),
        ]
        XCTAssertEqual(numbering.nextAbstractNumId, 1)
        XCTAssertEqual(numbering.nextNumId, 2)
    }

    func testNumberingIdsUnchangedForOrdinaryIds() {
        var numbering = Numbering()
        XCTAssertEqual(numbering.nextAbstractNumId, 0)
        XCTAssertEqual(numbering.nextNumId, 1)
        numbering.abstractNums = [AbstractNum(abstractNumId: 5, levels: [])]
        numbering.nums = [Num(numId: 9, abstractNumId: 5)]
        XCTAssertEqual(numbering.nextAbstractNumId, 6)
        XCTAssertEqual(numbering.nextNumId, 10)
    }

    // MARK: - Content controls

    func testAllocateSdtIdWithControlAtIntMax() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "hello"))
        try doc.insertContentControl(
            ContentControl(sdt: StructuredDocumentTag(id: Int.max, tag: "t"), content: "x"),
            at: 0
        )
        XCTAssertEqual(doc.allocateSdtId(), 1)
        try doc.insertContentControl(
            ContentControl(sdt: StructuredDocumentTag(id: 1, tag: "u"), content: "y"),
            at: 0
        )
        XCTAssertEqual(doc.allocateSdtId(), 2)
    }

    func testAllocateSdtIdWithNestedAndBlockLevelControlAtIntMax() {
        var doc = WordDocument()
        let nested = ContentControl(
            sdt: StructuredDocumentTag(id: 1, tag: "outer"),
            content: "",
            children: [ContentControl(sdt: StructuredDocumentTag(id: Int.max, tag: "inner"), content: "x")]
        )
        var para = Paragraph()
        para.contentControls = [nested]
        doc.body.children.append(.contentControl(
            ContentControl(sdt: StructuredDocumentTag(id: 2, tag: "block"), content: ""),
            children: [.paragraph(para)]
        ))
        XCTAssertEqual(doc.allocateSdtId(), 3)
    }

    func testAllocateSdtIdUnchangedForOrdinaryIds() throws {
        var doc = WordDocument()
        XCTAssertEqual(doc.allocateSdtId(), 1)
        doc.appendParagraph(Paragraph(text: "hello"))
        try doc.insertContentControl(
            ContentControl(sdt: StructuredDocumentTag(id: 41, tag: "t"), content: "x"),
            at: 0
        )
        XCTAssertEqual(doc.allocateSdtId(), 42)
    }

    /// The id of a content control that is kept as raw XML on a run is found
    /// by the text scan, not through the typed tree.
    func testAllocateSdtIdWithRawXMLControlAtIntMax() {
        var doc = WordDocument()
        var run = Run(text: "")
        run.rawXML = "<w:sdt><w:sdtPr><w:id w:val=\"\(Int.max)\"/></w:sdtPr><w:sdtContent/></w:sdt>"
        var other = Run(text: "")
        other.rawXML = "<w:sdt><w:sdtPr><w:id w:val=\"5\"/></w:sdtPr><w:sdtContent/></w:sdt>"
        var para = Paragraph()
        para.runs = [run, other]
        doc.appendParagraph(para)
        XCTAssertEqual(doc.allocateSdtId(), 6)
    }

    // MARK: - Header file index

    /// The next header index comes from the `N` in `headerN.xml`.
    func testAddAndCloneHeaderWithHeaderFileIndexAtIntMax() throws {
        var doc = WordDocument()
        doc.headers = [
            Header(id: "rId8", paragraphs: [Paragraph(text: "a")], type: .default,
                   originalFileName: "header2.xml"),
            Header(id: "rId9", paragraphs: [Paragraph(text: "b")], type: .first,
                   originalFileName: "header\(Int.max).xml"),
        ]
        XCTAssertEqual(try doc.addHeaderOfType(text: "even", type: .even), "header3.xml")
        XCTAssertEqual(
            try doc.cloneHeaderForSection(sourceFileName: "header2.xml", targetSectionIndex: 0, type: .default),
            "header4.xml"
        )
    }

    func testAddHeaderIndexUnchangedForOrdinaryFileNames() throws {
        var doc = WordDocument()
        XCTAssertEqual(try doc.addHeaderOfType(text: "first", type: .first), "header1.xml")
        doc.headers.append(Header(id: "rId9", type: .default, originalFileName: "header6.xml"))
        XCTAssertEqual(try doc.addHeaderOfType(text: "even", type: .even), "header7.xml")
    }

    // MARK: - Relationship ids

    func testRelationshipIdAllocatorWithRIdAtIntMax() {
        let rels = """
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\
        <Relationship Id="rId1" Type="t" Target="a.xml"/>\
        <Relationship Id="rId\(Int.max)" Type="t" Target="b.xml"/>\
        </Relationships>
        """
        let allocator = RelationshipIdAllocator(originalRelsXML: rels)
        XCTAssertEqual(allocator.allocate(), "rId2")
        allocator.reserve("rId\(Int.max - 1)")
        allocator.reserve("rId\(Int.max)")
        allocator.reserve("rId3")
        XCTAssertEqual(allocator.allocate(), "rId4")
    }

    func testRelationshipIdAllocatorUnchangedForOrdinaryIds() {
        let rels = #"<Relationships><Relationship Id="rId7" Type="t" Target="a.xml"/></Relationships>"#
        let allocator = RelationshipIdAllocator(originalRelsXML: rels, additionalReservedIds: ["rId9"])
        XCTAssertEqual(allocator.allocate(), "rId10")
        allocator.reserve("rId20")
        XCTAssertEqual(allocator.allocate(), "rId21")
    }

    // MARK: - Bookmarks (read path)

    /// A bookmark id at `Int.max` trapped in `calibrateNextBookmarkId`, i.e.
    /// while *reading* the file. Build a document, write it, patch the id in
    /// the saved XML, read it back.
    func testReadingDocumentWithBookmarkIdAtIntMaxDoesNotTrap() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "first"))
        doc.appendParagraph(Paragraph(text: "second"))
        _ = try doc.insertBookmark(name: "ordinary", at: 0)
        _ = try doc.insertBookmark(name: "huge", at: 1)

        let dir = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue232-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: dir, withIntermediateDirectories: true)
        defer { try? FileManager.default.removeItem(at: dir) }
        let original = dir.appendingPathComponent("original.docx")
        try DocxWriter.write(doc, to: original)

        // Rewrite word/document.xml so the second bookmark's id is Int.max.
        let unzipped = try ZipHelper.unzip(original)
        defer { ZipHelper.cleanup(unzipped) }
        let documentXML = unzipped.appendingPathComponent("word/document.xml")
        var xml = try String(contentsOf: documentXML, encoding: .utf8)
        let hugeId = "\(Int.max)"
        XCTAssertTrue(xml.contains(#"w:id="2""#), "fixture assumption: second bookmark has id 2")
        xml = xml.replacingOccurrences(of: #"w:id="2""#, with: "w:id=\"\(hugeId)\"")
        try xml.write(to: documentXML, atomically: true, encoding: .utf8)
        let patched = dir.appendingPathComponent("patched.docx")
        try ZipHelper.zip(unzipped, to: patched)

        var reread = try DocxReader.read(from: patched)
        let ids = reread.getParagraphs().flatMap { $0.bookmarks.map { $0.id } }
            + reread.getParagraphs().flatMap { $0.bookmarkMarkers.map { $0.id } }
        XCTAssertTrue(ids.contains(Int.max), "the out-of-range id should survive the read")
        // The counter starts past the largest ordinary id.
        XCTAssertEqual(reread.nextBookmarkId, 2)
        let newId = try reread.insertBookmark(name: "added", at: 0)
        XCTAssertEqual(newId, 2)
    }
}
