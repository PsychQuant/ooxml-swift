import Foundation
import XCTest
@testable import OOXMLSwift

/// Tests for the shared `BodyChildVisitor` / `BodyChildWalker` traversal
/// ([PsychQuant/ooxml-swift#28](https://github.com/PsychQuant/ooxml-swift/issues/28)).
///
/// `BodyChildWalker.walk` has a read-only and a mutating overload with separate
/// implementations, so most tests here run both and compare.
final class Issue28BodyChildWalkerTests: XCTestCase {

    // MARK: - Fixtures

    /// Records what it was shown, in order, and marks what it may change.
    private struct RecordingVisitor: BodyChildVisitor {
        let initialState: [String] = []
        var recursesIntoTableCells = true
        var recursesIntoNestedTables = true
        var recursesIntoContentControls = true

        mutating func visitParagraph(_ paragraph: inout Paragraph, state: inout [String]) {
            let text = paragraph.runs.map(\.text).joined()
            state.append(text)
            paragraph.runs = [Run(text: text + "!")]
        }

        mutating func visitSkippedTable(_ table: inout Table, state: inout [String]) {
            state.append("skipped-table")
            table.tableIndent = 7
        }

        mutating func visitSkippedBodyChild(_ child: inout BodyChild, state: inout [String]) {
            state.append("marker")
        }
    }

    /// Body: `top`, a table whose cell holds `cell-1`, a nested table
    /// (`nested`) and `cell-2`, a bookmark marker, and a content control
    /// holding `sdt` and a table (`sdt-cell`).
    private func makeChildren() -> [BodyChild] {
        var cell = TableCell(paragraphs: [Paragraph(text: "cell-1"), Paragraph(text: "cell-2")])
        cell.nestedTables = [Table(rows: [TableRow(cells: [TableCell(text: "nested")])])]
        cell._blockOrder = [.paragraph, .table, .paragraph]
        return [
            .paragraph(Paragraph(text: "top")),
            .table(Table(rows: [TableRow(cells: [cell])])),
            .bookmarkMarker(BookmarkRangeMarker(kind: .start, id: 1, position: 0)),
            .contentControl(
                ContentControl.richText(tag: "T", alias: "A", content: ""),
                children: [
                    .paragraph(Paragraph(text: "sdt")),
                    .table(Table(rows: [TableRow(cells: [TableCell(text: "sdt-cell")])])),
                ])
        ]
    }

    /// Walks `makeChildren()` through both overloads and returns what each showed.
    private func visited(by visitor: RecordingVisitor) -> (read: [String], mutating: [String]) {
        var readVisitor = visitor
        var mutatingVisitor = visitor
        var children = makeChildren()
        return (BodyChildWalker.walk(makeChildren(), visitor: &readVisitor),
                BodyChildWalker.walk(&children, visitor: &mutatingVisitor))
    }

    // MARK: - Recursion policy

    /// In a cell, all paragraphs come before the nested tables: the order the
    /// hand-written walkers had.
    func testBothOverloadsVisitEverythingByDefault() {
        let (read, mutating) = visited(by: RecordingVisitor())
        XCTAssertEqual(read, ["top", "cell-1", "cell-2", "nested", "marker", "sdt", "sdt-cell"])
        XCTAssertEqual(mutating, read)
    }

    func testSkippingTableCellsSkipsEveryTableButStillEntersContentControls() {
        let (read, mutating) = visited(by: RecordingVisitor(recursesIntoTableCells: false))
        XCTAssertEqual(read, ["top", "skipped-table", "marker", "sdt", "skipped-table"])
        XCTAssertEqual(mutating, read)
    }

    func testSkippingNestedTablesStillVisitsTheOuterCells() {
        let (read, mutating) = visited(by: RecordingVisitor(recursesIntoNestedTables: false))
        XCTAssertEqual(read, ["top", "cell-1", "cell-2", "skipped-table", "marker", "sdt", "sdt-cell"])
        XCTAssertEqual(mutating, read)
    }

    func testSkippingContentControlsVisitsNothingInsideThem() {
        let (read, mutating) = visited(by: RecordingVisitor(recursesIntoContentControls: false))
        XCTAssertEqual(read, ["top", "cell-1", "cell-2", "nested", "marker"])
        XCTAssertEqual(mutating, read)
    }

    // MARK: - Write-back

    func testMutatingWalkWritesChangesBackAtEveryLevel() {
        var children = makeChildren()
        var visitor = RecordingVisitor()
        BodyChildWalker.walk(&children, visitor: &visitor)

        var reader = RecordingVisitor()
        XCTAssertEqual(
            BodyChildWalker.walk(children, visitor: &reader),
            ["top!", "cell-1!", "cell-2!", "nested!", "marker", "sdt!", "sdt-cell!"])
    }

    func testMutatingWalkWritesSkippedTablesBack() throws {
        var bodyLevel = makeChildren()
        var skipsTables = RecordingVisitor(recursesIntoTableCells: false)
        BodyChildWalker.walk(&bodyLevel, visitor: &skipsTables)
        guard case .table(let table) = bodyLevel[1] else { return XCTFail("expected a table") }
        XCTAssertEqual(table.tableIndent, 7)

        var inCell = makeChildren()
        var skipsNested = RecordingVisitor(recursesIntoNestedTables: false)
        BodyChildWalker.walk(&inCell, visitor: &skipsNested)
        guard case .table(let outer) = inCell[1] else { return XCTFail("expected a table") }
        XCTAssertNil(outer.tableIndent)
        XCTAssertEqual(outer.rows[0].cells[0].nestedTables[0].tableIndent, 7)
    }

    /// #248: a cell read from a file records whether a paragraph came before or
    /// after a nested table, and a write that changes the number of blocks
    /// drops the record. Editing every paragraph must not.
    func testMutatingWalkKeepsTheBlockOrderOfACell() throws {
        var children = makeChildren()
        var visitor = RecordingVisitor()
        BodyChildWalker.walk(&children, visitor: &visitor)

        guard case .table(let table) = children[1] else { return XCTFail("expected a table") }
        let xml = table.rows[0].cells[0].toXML()
        let positions = try ["cell-1!", "nested!", "cell-2!"].map {
            try XCTUnwrap(xml.range(of: $0), "\($0) missing from \(xml)").lowerBound
        }
        XCTAssertEqual(positions, positions.sorted(), "blocks were moved: \(xml)")
    }

    // MARK: - DocumentWalker

    /// Compiles only while `walkAllParagraphs` takes a non-escaping closure:
    /// an escaping one may not capture the `inout` parameter.
    func testWalkAllParagraphsAcceptsAClosureThatCapturesAnInoutParameter() {
        func collect(from document: WordDocument, into texts: inout [String]) {
            DocumentWalker.walkAllParagraphs(in: document) { paragraph, _ in
                texts.append(paragraph.runs.map(\.text).joined())
            }
        }
        var document = WordDocument()
        document.body.children = makeChildren()
        var texts: [String] = []
        collect(from: document, into: &texts)
        XCTAssertEqual(texts, ["top", "cell-1", "cell-2", "nested", "sdt", "sdt-cell"])
    }

    // MARK: - Scaling

    /// `Table.rows` and the accessors below it are computed. A walk that reaches
    /// each paragraph through `table.rows[r].cells[c].paragraphs[p]` as an
    /// `inout` argument copies the rows array every time, so it is quadratic in
    /// rows. `DocxReader` runs the read-only walk on every read.
    ///
    /// Scale: 1000 → 4000 rows. In a debug build that indexed form measured a
    /// ratio of 16 to 19 between these sizes, while the linear walks take about
    /// 50 ms at the small end. The 32 cells per row only raise the linear cost
    /// above `XCTAssertScalesLinearly`'s noise floor; the rows share one cells
    /// array, which keeps the input small. A regression makes each of the two
    /// tests take one to two minutes, not hours.
    private func makeLongTable(rows: Int) -> [BodyChild] {
        let row = TableRow(cells: (0..<32).map { TableCell(text: "c\($0)") })
        return [.table(Table(rows: Array(repeating: row, count: rows)))]
    }

    private struct CountingVisitor: BodyChildVisitor {
        let initialState = 0
        mutating func visitParagraph(_ paragraph: inout Paragraph, state: inout Int) { state += 1 }
    }

    func testWalkAllParagraphsScalesLinearlyInTableRows() {
        XCTAssertScalesLinearly("walkAllParagraphs", baseSize: 1000, prepare: { rows -> (WordDocument, Int) in
            var document = WordDocument()
            document.body.children = makeLongTable(rows: rows)
            return (document, rows * 32)
        }) { document, expected in
            var count = 0
            DocumentWalker.walkAllParagraphs(in: document) { _, _ in count += 1 }
            XCTAssertEqual(count, expected)
        }
    }

    func testMutatingWalkScalesLinearlyInTableRows() {
        XCTAssertScalesLinearly("mutating walk", baseSize: 1000, prepare: { rows -> ([BodyChild], Int) in
            (makeLongTable(rows: rows), rows * 32)
        }) { input, expected in
            var children = input
            var visitor = CountingVisitor()
            XCTAssertEqual(BodyChildWalker.walk(&children, visitor: &visitor), expected)
        }
    }
}
