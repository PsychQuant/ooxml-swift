// MacdocIssue373To375Tests.swift — what trying the commands on published blank
// forms showed: paragraphs without ids (macdoc#373), a field size that a few
// fields decided (macdoc#374), and label cells tidied by mistake (macdoc#375).

import XCTest
@testable import DocxForm

final class MacdocIssue373To375Tests: XCTestCase {

    // MARK: - Paragraph ids (macdoc#373)

    private let w = #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#
    private let w14 = #"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
    private let mc = #"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#

    private func filled(_ xml: String, avoiding: Set<String> = []) throws -> (xml: String, added: Int) {
        let result = try FormParagraphIds.fill(documentXML: Array(xml.utf8), avoiding: avoiding)
        return (TestXML.string(result.documentXML), result.added)
    }

    func testIdsAreAddedAndNothingElseChanges() throws {
        let xml = "<?xml version=\"1.0\"?>\r\n<w:document \(w)><w:body><w:p/><w:p w:rsidR=\"00A1\"><w:r><w:t>一</w:t></w:r></w:p><w:p ></w:p></w:body></w:document>\n"
        XCTAssertEqual(try FormParagraphIds.countMissing(documentXML: Array(xml.utf8)), 3)
        let result = try filled(xml)
        XCTAssertEqual(result.added, 3)
        XCTAssertEqual(result.xml, "<?xml version=\"1.0\"?>\r\n<w:document \(w) \(w14) \(mc) mc:Ignorable=\"w14\"><w:body>"
            + "<w:p w14:paraId=\"10000001\"/><w:p w14:paraId=\"10000002\" w:rsidR=\"00A1\"><w:r><w:t>一</w:t></w:r></w:p>"
            + "<w:p w14:paraId=\"10000003\" ></w:p></w:body></w:document>\n")
        XCTAssertEqual(try FormParagraphIds.countMissing(documentXML: Array(result.xml.utf8)), 0)
        let again = try filled(result.xml)
        XCTAssertEqual(again.added, 0)
        XCTAssertEqual(again.xml, result.xml)
        let paragraphs = try FormClassifier.classify(documentXML: Array(result.xml.utf8), numberingXML: nil)
        XCTAssertEqual(paragraphs.map(\.text), ["", "一", ""])
    }

    func testExistingIdsAndDeclarationsAreKept() throws {
        let start = "<w:document \(w) \(w14) \(mc) mc:Ignorable=\"w15\"><w:body>"
        // The table row's id counts as used too, in either case of letters.
        let result = try filled(start + "<w:p w14:paraId=\"10000001\"/><w:tbl><w:tr w14:paraId=\"10000002\"><w:tc><w:p/></w:tc></w:tr></w:tbl></w:body></w:document>",
                                avoiding: ["10000003"])
        XCTAssertEqual(result.xml, "<w:document \(w) \(w14) \(mc) mc:Ignorable=\"w15 w14\"><w:body><w:p w14:paraId=\"10000001\"/><w:tbl><w:tr w14:paraId=\"10000002\"><w:tc><w:p w14:paraId=\"10000004\"/></w:tc></w:tr></w:tbl></w:body></w:document>")
    }

    func testAPrefixWithAnotherMeaningIsRefused() {
        let xml = "<w:document \(w) xmlns:w14=\"urn:other\"><w:body><w:p/></w:body></w:document>"
        XCTAssertThrowsError(try filled(xml)) { XCTAssertTrue("\($0)".contains("urn:other"), "\($0)") }
    }

    // MARK: - Derived size (macdoc#374)

    private func styles(_ content: String) -> [UInt8] {
        Array("<w:styles \(w)>\(content)</w:styles>".utf8)
    }

    private func style(_ type: String, _ id: String, size: Int?, basedOn: String? = nil, isDefault: Bool = false) -> String {
        "<w:style w:type=\"\(type)\"\(isDefault ? " w:default=\"1\"" : "") w:styleId=\"\(id)\">"
            + (basedOn.map { "<w:basedOn w:val=\"\($0)\"/>" } ?? "")
            + (size.map { "<w:rPr><w:sz w:val=\"\($0)\"/></w:rPr>" } ?? "") + "</w:style>"
    }

    private func result(_ paragraphs: [String], ids: [String], table: String = "", styles: [UInt8]?) throws -> FormResult {
        let body = "<w:tbl><w:tblPr>\(table)</w:tblPr><w:tblGrid/><w:tr>"
            + paragraphs.map { TestXML.cell($0) }.joined() + "</w:tr></w:tbl>" + TestXML.bodySection
        return try FormPlan(fields: ids).apply(toDocumentXML: TestXML.document(body), stylesXML: styles)
    }

    private let docDefaults24 = "<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val=\"24\"/></w:rPr></w:rPrDefault></w:docDefaults>"

    func testFieldsWithoutASizeCountWithTheOneTheyShow() throws {
        let ids = (1...10).map { String(format: "%08X", $0) }
        let fields = ids.enumerated().map { number, id in
            TestXML.paragraph(id, TestXML.run("x", rPr: number == 0 ? "<w:rPr><w:sz w:val=\"28\"/></w:rPr>" : ""))
        }
        let derived = try result(fields, ids: ids, styles: styles(docDefaults24))
        XCTAssertEqual(derived.fieldSize, FieldSize(halfPoints: 24))
        XCTAssertEqual(derived.fieldSizeSources, FieldSizeSources(written: 1, inherited: 9, unknown: 0))
        // Without the styles part the one field decides, and the result says so.
        for unreadable in [nil, Array("<w:styles".utf8)] {
            let derived = try result(fields, ids: ids, styles: unreadable)
            XCTAssertEqual(derived.fieldSize, FieldSize(halfPoints: 28))
            XCTAssertEqual(derived.fieldSizeSources, FieldSizeSources(written: 1, inherited: 0, unknown: 9))
        }
    }

    func testTheNearestStyleDecides() throws {
        let part = styles(docDefaults24
            + style("paragraph", "Normal", size: nil, isDefault: true)
            + style("paragraph", "Big", size: 40) + style("paragraph", "Bigger", size: nil, basedOn: "Big")
            + style("character", "Small", size: 16) + style("character", "Plain", size: nil)
            + style("table", "Grid", size: 18) + style("paragraph", "Loop", size: nil, basedOn: "Loop"))
        func size(_ pStyle: String?, _ rStyle: String?, table: String? = nil, styles: [UInt8]? = nil, empty: Bool = false) throws -> Int? {
            let rPr = rStyle.map { "<w:rPr><w:rStyle w:val=\"\($0)\"/></w:rPr>" } ?? ""
            let pPr = "<w:pPr>" + (pStyle.map { "<w:pStyle w:val=\"\($0)\"/>" } ?? "") + (empty ? rPr : "") + "</w:pPr>"
            return try result([TestXML.paragraph("00000001", pPr: pPr, empty ? "" : TestXML.run("x", rPr: rPr))], ids: ["00000001"],
                              table: table.map { "<w:tblStyle w:val=\"\($0)\"/>" } ?? "", styles: styles ?? part).fieldSize?.halfPoints
        }
        XCTAssertEqual(try size("Bigger", "Small"), 16)
        XCTAssertEqual(try size("Bigger", "Plain"), 40)
        XCTAssertEqual(try size("Bigger", nil, table: "Grid"), 40)
        XCTAssertEqual(try size(nil, nil, table: "Grid"), 18)
        XCTAssertEqual(try size(nil, nil), 24)
        XCTAssertEqual(try size("Loop", nil), 24)
        XCTAssertEqual(try size("Missing", nil), 24)
        XCTAssertEqual(try size("Bigger", "Small", empty: true), 16)
        XCTAssertEqual(try size("Bigger", nil, empty: true), 40)
        XCTAssertEqual(try size(nil, nil, styles: styles("")), 20)
    }

    func testAGivenSizeHasNoSources() throws {
        let given = try FormPlan(fields: ["00000001"], fieldSize: FieldSize(halfPoints: 22)).apply(
            toDocumentXML: TestXML.document(TestXML.table([TestXML.cell(TestXML.paragraph("00000001"))]) + TestXML.bodySection))
        XCTAssertNil(given.fieldSizeSources)
        XCTAssertFalse(given.fieldSizeWasDerived)
    }

    // MARK: - Tidied cells (macdoc#375)

    func testTheCellsThatWereTidiedAreListedOnce() throws {
        func cell(_ id: String, _ text: String) -> String { TestXML.cell(TestXML.paragraph(id, TestXML.run(text))) }
        let two = TestXML.cell(TestXML.paragraph("00000004", TestXML.run("a")) + TestXML.table([cell("00000009", "nested")])
            + TestXML.paragraph("00000005", TestXML.run("b")))
        let table = "<w:tbl><w:tblPr/><w:tblGrid/><w:tr>" + cell("00000001", "Name") + cell("00000002", "Ann") + "</w:tr><w:tr>"
            + cell("00000003", "Age") + two + "</w:tr></w:tbl>"
        let plan = FormPlan(fieldSize: FieldSize(halfPoints: 24),
                            tableDefaults: [try .parse("00000001=col:2"), try .parse("00000001=row:2")])
        let result = try plan.apply(toDocumentXML: TestXML.document(TestXML.table([cell("00000008", "first")]) + table + TestXML.bodySection))
        XCTAssertEqual(result.tidiedCells.map(\.position.description), ["t2:r1c2", "t2:r2c2", "t2:r2c1"])
        XCTAssertEqual(result.tidiedCells.map(\.text), ["Ann", "a\nb", "Age"])
        XCTAssertEqual(result.tableDefaultsReports.map(\.fillCells), [2, 2])
    }
}
