import XCTest
@testable import OOXMLSwift

/// The merge calls throw for cells that do not exist instead of stopping the
/// process or changing part of them.
final class MergeCellsBoundsTests: XCTestCase {

    private func document() -> WordDocument {
        var document = WordDocument()
        document.appendTable(Table(rowCount: 3, columnCount: 3))
        return document
    }

    func testCellsThatCannotBeMergedAreRefused() {
        let original = document()
        for (start, end) in [(1, 1), (2, 1), (-1, 1), (0, 3), (3, 4)] {
            var document = original
            XCTAssertThrowsError(try document.mergeCellsHorizontal(tableIndex: 0, row: 0, startCol: start, endCol: end), "\(start)...\(end)")
            XCTAssertThrowsError(try document.mergeCellsVertical(tableIndex: 0, col: 0, startRow: start, endRow: end), "\(start)...\(end)")
            XCTAssertEqual(document.body.children, original.body.children)
        }
        for column in [-1, 3] {
            var document = original
            XCTAssertThrowsError(try document.mergeCellsVertical(tableIndex: 0, col: column, startRow: 0, endRow: 1), "\(column)")
            XCTAssertEqual(document.body.children, original.body.children)
        }
    }

    func testAColumnThatOneRowLacksIsRefusedAsAWhole() throws {
        var document = document()
        try document.mergeCellsHorizontal(tableIndex: 0, row: 1, startCol: 1, endCol: 2)
        let before = document.body.children
        XCTAssertThrowsError(try document.mergeCellsVertical(tableIndex: 0, col: 2, startRow: 0, endRow: 1))
        XCTAssertEqual(document.body.children, before)
        XCTAssertNoThrow(try document.mergeCellsVertical(tableIndex: 0, col: 0, startRow: 0, endRow: 2))
    }
}
