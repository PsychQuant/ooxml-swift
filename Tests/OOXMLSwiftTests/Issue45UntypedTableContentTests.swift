import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#45 — a cell has no typed form for a content control
/// or a bookmark marker between its paragraphs, and neither have a table and a
/// row for one around a row or a cell. Editing anything in the table dropped
/// them, with the text inside. They are now written back where they stood.
final class Issue45UntypedTableContentTests: XCTestCase {

    private func paragraph(_ text: String) -> String { "<w:p><w:r><w:t>\(text)</w:t></w:r></w:p>" }
    private func cell(_ content: String) -> String { "<w:tc><w:tcPr><w:tcW w:w=\"2000\" w:type=\"dxa\"/></w:tcPr>\(content)</w:tc>" }
    private func control(_ id: Int, _ content: String) -> String {
        "<w:sdt><w:sdtPr><w:id w:val=\"\(id)\"/></w:sdtPr><w:sdtContent>\(content)</w:sdtContent></w:sdt>"
    }
    private func table(_ rows: String) -> String {
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>"
            + "<w:tr>\(cell(paragraph("一")))\(cell(paragraph("二")))</w:tr>\(rows)</w:tbl><w:p/>"
    }

    /// Edits the first cell of the table and returns the saved XML.
    private func editingAnotherRow(_ rows: String) throws -> String {
        let xml = try BodyFixture.edited(body: table(rows)) { document in
            try document.updateCell(tableIndex: 0, row: 0, col: 0, text: "新值")
        }
        XCTAssertTrue(xml.contains("新值"), xml)
        return xml
    }

    func testBlocksBetweenTheParagraphsOfACellStay() throws {
        let marked = "<w:tr>" + cell(
            paragraph("甲") + control(1, paragraph("控制項")) + "<w:bookmarkStart w:id=\"4\" w:name=\"m\"/>"
                + paragraph("乙") + "<w:bookmarkEnd w:id=\"4\"/>") + cell(paragraph("丙")) + "</w:tr>"
        XCTAssertTrue(try editingAnotherRow(marked).contains(marked))
    }

    /// The reader gives such a cell an empty paragraph, which is not written.
    func testACellWithOnlyAContentControlStays() throws {
        let row = "<w:tr>" + cell(control(1, paragraph("控制項"))) + cell(paragraph("丙")) + "</w:tr>"
        XCTAssertTrue(try editingAnotherRow(row).contains(row))
    }

    /// Writing to that cell adds the text and keeps the control.
    func testWritingToACellWithOnlyAContentControl() throws {
        let held = control(1, paragraph("控制項"))
        let xml = try BodyFixture.edited(body: table("<w:tr>\(cell(held))\(cell(paragraph("丙")))</w:tr>")) { document in
            try document.updateCell(tableIndex: 0, row: 1, col: 0, text: "新值")
        }
        XCTAssertTrue(xml.contains(held + "<w:p>"), xml)
        XCTAssertTrue(xml.contains("新值"), xml)
    }

    func testAContentControlAroundARowOrACellStays() throws {
        let rows = control(1, "<w:tr>\(cell(paragraph("列")))\(cell(paragraph("列二")))</w:tr>")
            + "<w:tr>\(cell(paragraph("甲")))\(control(2, cell(paragraph("格"))))</w:tr>"
            + "<w:bookmarkEnd w:id=\"9\"/>"
        XCTAssertTrue(try editingAnotherRow(rows).contains(rows))
    }

    /// The same in a nested table, which is written with the outer one.
    func testANestedTableKeepsThem() throws {
        let nested = "<w:tbl><w:tblPr><w:tblW w:w=\"2000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>"
            + control(1, "<w:tr>\(cell(paragraph("內列")))</w:tr>")
            + "<w:tr>\(cell(control(2, paragraph("內格"))))</w:tr></w:tbl>"
        let row = "<w:tr>" + cell(nested + paragraph("後")) + cell(paragraph("丙")) + "</w:tr>"
        XCTAssertTrue(try editingAnotherRow(row).contains(row))
    }

    /// Rows that come and go around them do not move them.
    func testAddingAndDeletingRowsKeepsThemInPlace() throws {
        let held = control(1, "<w:tr>\(cell(paragraph("列")))\(cell(paragraph("列二")))</w:tr>")
        let last = "<w:tr>\(cell(paragraph("末")))\(cell(paragraph("末二")))</w:tr>"
        let xml = try BodyFixture.edited(body: table(held + last)) { document in
            guard case .table(var table) = document.body.children[0] else { return XCTFail("no table") }
            XCTAssertEqual(table.rows.count, 2)
            table.rows.removeFirst()
            table.rows.append(TableRow(cells: [TableCell(text: "新"), TableCell(text: "新二")]))
            table.rows.append(TableRow(cells: [TableCell(text: "尾"), TableCell(text: "尾二")]))
            document.body.children[0] = .table(table)
            document.markPartDirty("word/document.xml")
        }
        let order = ["列二", "末二", "新二", "尾二"].map { xml.range(of: $0)?.lowerBound }
        XCTAssertFalse(order.contains(nil), xml)
        XCTAssertEqual(order.compactMap { $0 }, order.compactMap { $0 }.sorted(), xml)
        XCTAssertFalse(xml.contains("一"), xml)
    }

    /// The cells of the first row do not give the columns when one of them is in
    /// a content control or spans columns; the grid of the file does.
    func testTheGridStaysWhenTheFirstRowDoesNotGiveIt() throws {
        let grid = "<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"3000\"/></w:tblGrid>"
        let second = "<w:tr>\(cell(paragraph("三")))\(cell(paragraph("四")))</w:tr>"
        let spanning = "<w:tr><w:tc><w:tcPr><w:tcW w:w=\"5000\" w:type=\"dxa\"/><w:gridSpan w:val=\"2\"/></w:tcPr>\(paragraph("一"))</w:tc></w:tr>"
        for first in ["<w:tr>\(control(1, cell(paragraph("一"))))\(cell(paragraph("二")))</w:tr>", control(2, second), spanning] {
            let source = "<w:tbl><w:tblPr/>\(grid)\(first)\(second)</w:tbl><w:p/>"
            let xml = try BodyFixture.edited(body: source) { document in
                guard case .table(var table)? = document.body.children.first else { return XCTFail("no table") }
                table.rows[table.rows.count - 1].cells[0].paragraphs[0] = Paragraph(text: "新值")
                document.body.children[0] = .table(table)
                document.markPartDirty("word/document.xml")
            }
            XCTAssertTrue(xml.contains("新值"), xml)
            XCTAssertTrue(xml.contains(grid), xml)
        }
        // A first row that changed gives the columns, as in any other table.
        let xml = try BodyFixture.edited(body: "<w:tbl><w:tblPr/>\(grid)\(spanning)\(second)</w:tbl><w:p/>") { document in
            guard case .table(var table)? = document.body.children.first else { return XCTFail("no table") }
            table.rows.removeFirst()
            document.body.children[0] = .table(table)
            document.markPartDirty("word/document.xml")
        }
        XCTAssertTrue(xml.contains("<w:tblGrid><w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>"), xml)
    }

    /// A cell ends with a paragraph. One in a table in the last content control
    /// does not count.
    func testACellThatEndsWithATableInAContentControlGetsAParagraph() throws {
        let nested = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr>\(cell(paragraph("內")))</w:tr></w:tbl>"
        let row = "<w:tr>\(cell(control(1, nested) + paragraph("末")))\(cell(paragraph("丙")))</w:tr>"
        let xml = try BodyFixture.edited(body: table(row)) { document in
            guard case .table(var table)? = document.body.children.first else { return XCTFail("no table") }
            table.rows[1].cells[0].paragraphs = []
            document.body.children[0] = .table(table)
            document.markPartDirty("word/document.xml")
        }
        XCTAssertFalse(xml.contains("末"), xml)
        XCTAssertTrue(xml.contains(control(1, nested) + "<w:p>"), xml)
    }

    /// What reaches raw elements in the body reaches them in a table too.
    func testAcceptAllReachesThem() throws {
        let ins = "<w:p><w:ins w:id=\"7\" w:author=\"T\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:t>插入</w:t></w:r></w:ins>"
            + "<w:del w:id=\"8\" w:author=\"T\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:delText>刪除</w:delText></w:r></w:del></w:p>"
        let rows = "<w:tr>\(cell(control(1, ins)))\(control(2, cell(ins)))</w:tr>" + control(3, "<w:tr>\(cell(ins))\(cell(ins))</w:tr>")
        let xml = try BodyFixture.edited(body: table(rows)) { try $0.acceptAllRevisions() }
        XCTAssertEqual(xml.components(separatedBy: "插入").count - 1, 4, xml)
        XCTAssertFalse(xml.contains("<w:ins") || xml.contains("<w:del ") || xml.contains("刪除"), xml)
    }

    /// The typed view says nothing of them; a cell still equals one a caller builds.
    func testEqualityIgnoresThem() throws {
        let source = try BodyFixture.makeDocx(body: table("<w:tr>\(cell(paragraph("甲") + "<w:bookmarkEnd w:id=\"9\"/>"))\(cell(paragraph("丙")))</w:tr>"))
        defer { try? FileManager.default.removeItem(at: source) }
        let document = try readAutoClosing(from: source)
        guard case .table(let table)? = document.body.children.first else { return XCTFail("no table") }
        XCTAssertEqual(table.rows[1].cells.count, 2)
        XCTAssertEqual(table.rows[1].cells[0].paragraphs.count, 1)
        XCTAssertEqual(table.rows[1].cells[0].getText(), "甲")
    }
}
