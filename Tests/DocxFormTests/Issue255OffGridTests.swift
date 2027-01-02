import XCTest
@testable import DocxForm

/// A paragraph that is in no cell of a grid that can be read (#255).
final class Issue255OffGridTests: XCTestCase {

    private func p(_ id: String) -> String { "<w:p w14:paraId=\"\(id)\"><w:r><w:t>字</w:t></w:r></w:p>" }

    func testAParagraphOffTheGridIsNotAnUnreadableTable() throws {
        let wrapped = "<mc:AlternateContent><mc:Choice Requires=\"wps\"><w:tc>\(p("0000A002"))</w:tc></mc:Choice></mc:AlternateContent>"
        let box = "<w:p w14:paraId=\"0000A006\"><w:r><w:pict><w:txbxContent>\(p("0000A005"))</w:txbxContent></w:pict></w:r></w:p>"
        let table = "<w:tbl><w:tblPr/><w:tr><w:tc>\(p("0000A001"))\(box)</w:tc>\(wrapped)</w:tr>\(p("0000A003"))"
            + "<w:sdt><w:sdtContent>\(p("0000A004"))</w:sdtContent></w:sdt></w:tbl>"
        let document = TestXML.document(table + p("0000B001") + TestXML.bodySection)
        let classified = try FormClassifier.classify(documentXML: document, numberingXML: nil, withCells: true)
        func position(_ id: String) -> CellPosition? { classified.first { $0.paraId == id }?.cell }
        XCTAssertEqual(position("0000A001"), .cell(table: 1, rows: 1...1, columns: 1...1))
        for id in ["0000A002", "0000A003", "0000A004"] {
            XCTAssertEqual(position(id), .notOnGrid(table: 1), id)
            XCTAssertEqual(position(id)?.description, "t1:-")
            // The same table that this paragraph names for a table selection.
            let plan = FormPlan(tableDefaults: [try .parse("\(id)=col:1")])
            XCTAssertEqual(try plan.previewTableDefaults(in: document).map(\.position),
                           [.cell(table: 1, rows: 1...1, columns: 1...1)], id)
        }
        XCTAssertNil(position("0000A005"), "a text box is a story of its own")
        XCTAssertNil(position("0000B001"))
        XCTAssertEqual(classified.first { $0.paraId == "0000A003" }?.kind, .body)
    }
}
