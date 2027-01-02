import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#106 — after an op-log operation the typed body says
/// what `DocxReader` would say about the same XML. The reader is the oracle,
/// so a kind of block nobody listed here is covered too.
final class Issue106ResyncMatchesReaderTests: XCTestCase {

    private let first = #"<w:p w14:paraId="11111111"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>甲</w:t></w:r></w:p>"#
    private let bold = #"<w:p w14:paraId="22222222"><w:pPr><w:spacing w:after="120"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>粗</w:t></w:r><w:r><w:tab/><w:t xml:space="preserve"> </w:t></w:r></w:p>"#
    private let table = #"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:rPr><w:i/></w:rPr><w:t>格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#

    private var body: String {
        first
            + #"<w:bookmarkStart w:id="1" w:name="mark"/>"#
            + bold
            + #"<w:bookmarkEnd w:id="1"/><w:bookmarkEnd w:id="x"/>"#
            + #"<w:sdt><w:sdtPr><w:alias w:val="區塊"/><w:id w:val="5"/></w:sdtPr><w:sdtContent>"# + table + #"<w:p><w:r><w:t>丙</w:t></w:r></w:p></w:sdtContent></w:sdt>"#
            + #"<w:sdt><w:sdtPr><w:id w:val="6"/></w:sdtPr></w:sdt>"#
            + table
            + #"<w:moveFromRangeStart w:id="7" w:name="mv"/><x:note xmlns:x="urn:x"><x:a/></x:note>"#
            + "<w:p/>"
    }

    /// What a block holds, whatever its node.
    private func describe(_ blocks: [BodyChild]) throws -> [String] {
        try blocks.map { block in
            switch block {
            case .paragraph(var paragraph):
                let runs = paragraph.runs
                paragraph.xmlNode = nil
                paragraph.runs = runs
                return try DocxWriter.xmlForBodyChild(.paragraph(paragraph))
            case .table(var table):
                let rows = table.rows
                table.xmlNode = nil
                table.rows = rows
                return try DocxWriter.xmlForBodyChild(.table(table))
            default:
                return try DocxWriter.xmlForBodyChild(block)
            }
        }
    }

    private func read(_ body: String, treeBacked: Bool = true) throws -> WordDocument {
        let url = try BodyFixture.makeDocx(body: body)
        addTeardownBlock { try? FileManager.default.removeItem(at: url) }
        return try readAutoClosing(from: url, wireTreeBackedViews: treeBacked)
    }

    /// The operation changes nothing, so every block must be as first read.
    func testEveryKindOfBlockIsAsTheReaderGivesIt() throws {
        for treeBacked in [true, false] {
            var document = try read(body, treeBacked: treeBacked)
            let expected = try describe(document.body.children)
            XCTAssertEqual(expected.count, 10)
            XCTAssertEqual(document.body.tables.count, 2)
            try document.apply(operations: [])
            document.resyncBodyFromDocumentTree()
            XCTAssertEqual(try describe(document.body.children), expected)
            XCTAssertEqual(document.body.tables.count, 2)
        }
    }

    /// The paragraph that was written to has only its text in the typed view;
    /// the others keep their formatting.
    func testAnOperationKeepsTheOtherBlocks() throws {
        var document = try read(body)
        let expected = try describe(document.body.children)
        try document.setParagraphText(id: ElementID(rawString: "w14:paraId=11111111"), "新甲")
        let actual = try describe(document.body.children)
        XCTAssertEqual(Array(actual.dropFirst()), Array(expected.dropFirst()))
        guard case .paragraph(let paragraph) = document.body.children[0] else { return XCTFail("no paragraph") }
        XCTAssertEqual(paragraph.text, "新甲")
        // Each paragraph is still addressable, and holds the node that is in the tree.
        try document.setParagraphText(id: ElementID(rawString: "w14:paraId=22222222"), "新粗")
        XCTAssertEqual(try BodyFixture.savedDocumentXML(document).contains("新粗"), true)
    }

    /// A typed edit after an operation used to write every paragraph as plain
    /// text: the typed view had nothing else.
    func testATypedEditAfterAnOperationKeepsFormatting() throws {
        var document = try read(body)
        try document.setParagraphText(id: ElementID(rawString: "w14:paraId=11111111"), "新甲")
        document.appendParagraph(Paragraph(text: "尾"))
        document.insertParagraph(Paragraph(text: "頭"), at: 0)
        let xml = try BodyFixture.savedDocumentXML(document)
        XCTAssertTrue(xml.contains(bold), xml)
        XCTAssertEqual(xml.components(separatedBy: table).count - 1, 2, xml)
        XCTAssertTrue(xml.contains("新甲") && xml.contains("頭") && xml.contains("尾"), xml)
        XCTAssertTrue(xml.contains(#"<x:note xmlns:x="urn:x"><x:a/></x:note>"#), xml)
    }

    /// What the operation itself wrote is kept too, although the typed view of
    /// that paragraph has only its text.
    func testATypedEditKeepsWhatAnOperationWrote() throws {
        var document = try read(body)
        try document.apply(operations: [
            .setParagraphStyle(target: ElementID(rawString: "w14:paraId=22222222"), styleId: "Title")
        ])
        document.insertParagraph(Paragraph(text: "頭"), at: 0)
        let xml = try BodyFixture.savedDocumentXML(document)
        XCTAssertTrue(xml.contains(#"<w:pStyle w:val="Title"/>"#), xml)
        XCTAssertTrue(xml.contains(#"<w:spacing w:after="120"/>"#), xml)
        XCTAssertTrue(xml.contains("<w:tab/>"), xml)
    }

    /// Typed edits first: the operation works on a tree made from them, whose
    /// nodes are not the ones that were read.
    func testAnOperationAfterATypedEditKeepsFormatting() throws {
        var document = try read(body)
        document.insertParagraph(Paragraph(text: "頭"), at: 0)
        let expected = try describe(document.body.children)
        try document.setParagraphText(id: ElementID(rawString: "w14:paraId=11111111"), "新甲")
        let actual = try describe(document.body.children)
        XCTAssertEqual(Array(actual.dropFirst(2)), Array(expected.dropFirst(2)))
        document.insertParagraph(Paragraph(text: "頂"), at: 0)
        let xml = try BodyFixture.savedDocumentXML(document)
        XCTAssertEqual(xml.components(separatedBy: "<w:b/>").count - 1, 1, xml)
        XCTAssertEqual(xml.components(separatedBy: "<w:i/>").count - 1, 2, xml)
    }
}
