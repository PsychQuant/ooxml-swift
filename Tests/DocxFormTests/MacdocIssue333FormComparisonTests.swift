// MacdocIssue333FormComparisonTests.swift — two filled copies of one form:
// what only one copy has is reported, what both have is not (macdoc#333).

import XCTest
@testable import DocxForm

final class MacdocIssue333FormComparisonTests: XCTestCase {

    // MARK: builders

    private func tc(_ content: String, vMerge: String? = nil, span: Int = 1) -> String {
        let merge = vMerge.map { $0.isEmpty ? "<w:vMerge/>" : "<w:vMerge w:val=\"\($0)\"/>" } ?? ""
        return TestXML.cell(content, tcPr: "<w:tcPr><w:gridSpan w:val=\"\(span)\"/>\(merge)</w:tcPr>")
    }

    private func p(_ runs: String...) -> String { TestXML.paragraph(nil, runs.joined()) }

    private func text(_ value: String, _ rPr: String = "") -> String {
        TestXML.run(value, rPr: rPr.isEmpty ? "" : "<w:rPr>\(rPr)</w:rPr>")
    }

    private func tbl(_ rows: [String]...) -> String {
        "<w:tbl><w:tblPr/><w:tblGrid/>\(rows.map { "<w:tr>\($0.joined())</w:tr>" }.joined())</w:tbl>"
    }

    private func form(_ body: String, core: String? = nil) -> FormComparisonInput {
        FormComparisonInput(documentXML: TestXML.document(body + TestXML.bodySection),
                            corePropertiesXML: core.map { Array($0.utf8) })
    }

    private func compare(_ a: String, _ b: String) throws -> [FormDifference] {
        try FormComparison.compare(form(a), form(b))
    }

    /// Differences in the only cell of a one-cell table.
    private func compareCells(_ a: String, _ b: String) throws -> [FormDifference] {
        try compare(tbl([tc(a)]), tbl([tc(b)]))
    }

    private let r1c1 = CellPosition.cell(table: 1, rows: 1...1, columns: 1...1)
    private let black = "<w:highlight w:val=\"black\"/>"

    // MARK: cells

    func testSameFormHasNoDifferences() throws {
        let table = tbl([tc(p(text("Name", black))), tc(p(text("A")), vMerge: "restart")],
                        [tc(p(text("Unit"))), tc(p(text("hidden")), vMerge: "")])
        XCTAssertEqual(try compare(table, table), [])
    }

    func testTextIsReportedAtItsCell() throws {
        XCTAssertEqual(
            try compare(tbl([tc(p(text("Name"))), tc(p(text("A")) + p(text("B")))]),
                        tbl([tc(p(text("Name"))), tc(p(text("A")))])),
            [.text(.cell(table: 1, rows: 1...1, columns: 2...2), first: "A\nB", second: "A")])
    }

    func testRunSplitsAreNotADifference() throws {
        XCTAssertEqual(try compareCells(p(text("ab", black)), p(text("a", black), text("b", black))), [])
    }

    func testSymbolCharactersCountAsText() throws {
        func box(_ code: String) -> String { p("<w:r><w:sym w:font=\"Wingdings\" w:char=\"\(code)\"/></w:r>") }
        XCTAssertEqual(try compareCells(box("F0A8"), box("F0FE")),
                       [.text(r1c1, first: "\u{F0A8}", second: "\u{F0FE}")])
    }

    func testParagraphsOutsideTablesAreNotCompared() throws {
        XCTAssertEqual(try compare(p(text("x")), p(text("y"))), [])
    }

    func testNestedTableIsItsOwnTable() throws {
        func nested(_ value: String) -> String { tbl([tc(tbl([tc(p(text(value)))]) + p())]) }
        XCTAssertEqual(try compare(nested("x"), nested("y")),
                       [.text(.cell(table: 2, rows: 1...1, columns: 1...1), first: "x", second: "y")])
    }

    // MARK: highlight and shading

    func testHighlightOnOneSide() throws {
        XCTAssertEqual(try compareCells(p(text("□", black), text("yes")), p(text("□yes"))),
                       [.highlight(r1c1, first: [FormattedText(value: "black", text: "□")], second: [])])
        XCTAssertEqual(try compareCells(p(text("x", "<w:highlight w:val=\"none\"/>")), p(text("x"))), [])
    }

    func testSameMarkOnAnotherBoxIsADifference() throws {
        let mark = [FormattedText(value: "black", text: "□")]
        XCTAssertEqual(
            try compareCells(p(text("□", black), text("A"), text("□"), text("B")),
                             p(text("□"), text("A"), text("□", black), text("B"))),
            [.highlight(r1c1, first: mark, second: mark)])
    }

    func testSharedHighlightAfterDifferentTextIsNotListed() throws {
        XCTAssertEqual(try compareCells(p(text("long"), text("□", black)), p(text("x"), text("□", black))),
                       [.text(r1c1, first: "long□", second: "x□")])
    }

    func testShading() throws {
        let yellow = "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"ffff00\"/>"
        XCTAssertEqual(try compareCells(p(text("x")), p(text("x", yellow))),
                       [.shading(r1c1, first: [], second: [FormattedText(value: "clear/FFFF00", text: "x")])])
        let plain = "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"auto\"/>"
        XCTAssertEqual(try compareCells(p(text("x")), p(text("x", plain))), [])
    }

    // MARK: structure

    func testTextInAContinuationCell() throws {
        func table(_ hidden: String) -> String {
            tbl([tc(p(text("A")), vMerge: "restart"), tc(p())], [tc(hidden, vMerge: ""), tc(p())])
        }
        XCTAssertEqual(try compare(table(p(text("left over"))), table(p())),
                       [.hiddenText(.cell(table: 1, rows: 2...2, columns: 1...1), first: "left over", second: "")])
    }

    func testTablesThatDoNotLineUpAreReportedOnce() throws {
        func row(_ count: Int, _ value: String) -> [String] { (0..<count).map { tc(p(text("\(value)\($0)"))) } }
        XCTAssertEqual(try compare(tbl(row(2, "a")), tbl(row(5, "b"))),
                       [.table(1, .size(firstRows: 1, firstColumns: 2, secondRows: 1, secondColumns: 5))])
        XCTAssertEqual(try compare(tbl([tc(p()), tc(p(), span: 2)]), tbl([tc(p(), span: 2), tc(p())])),
                       [.table(1, .mergedCells(first: ["r1c1", "r1c2-3"], second: ["r1c1-2", "r1c3"]))])
        XCTAssertEqual(try compare(tbl(row(1, "a")), tbl(row(1, "a")) + p() + tbl(row(1, "b"))),
                       [.table(2, .onlyInSecond)])
    }

    func testUnreadableGridIsReportedEvenWhenBothSidesHaveIt() throws {
        let table = tbl([tc(p(text("x")), vMerge: "")])
        guard case .table(1, .unreadable(let first?, let second?))? = try compare(table, table).first else {
            return XCTFail("expected an unreadable table")
        }
        XCTAssertEqual(first, second)
    }

    // MARK: properties

    func testCoreProperties() throws {
        func core(_ creator: String, _ editor: String) -> String {
            "<cp:coreProperties xmlns:cp=\"c\" xmlns:dc=\"d\"><dc:creator>\(creator)</dc:creator>"
                + "<cp:lastModifiedBy>\(editor)</cp:lastModifiedBy></cp:coreProperties>"
        }
        XCTAssertEqual(try FormComparison.compare(form("", core: core("A", "B")), form("", core: core("A", "C"))),
                       [.lastModifiedBy(first: "B", second: "C")])
        XCTAssertEqual(try FormComparison.compare(form("", core: core("A", "")), form("")),
                       [.creator(first: "A", second: "")])
        XCTAssertThrowsError(try FormComparison.compare(form("", core: "<a>"), form("")))
    }
}
