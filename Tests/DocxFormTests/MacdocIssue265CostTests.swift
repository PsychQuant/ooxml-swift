// MacdocIssue265CostTests.swift — a plan reads the part a fixed number of
// times whatever number of paragraphs it names (macdoc#265), and its output
// is the same as when each operation ran on its own. Passes are counted, not timed.

import XCTest
@testable import DocxForm

final class MacdocIssue265CostTests: XCTestCase {
    private func id(_ prefix: String, _ n: Int) -> String { prefix + String(format: "%06d", n) }

    private func counting<T>(_ body: () throws -> T) rethrows -> (T, CostProbe.Counts) {
        let counts = CostProbe.Counts()
        return (try CostProbe.$counts.withValue(counts, operation: body), counts)
    }

    // MARK: Fields

    private func fieldCell(_ n: Int, extra: String = "") -> String {
        TestXML.cell(TestXML.paragraph(id("AA", n), TestXML.run("值\(n)", rPr: "<w:rPr><w:sz w:val=\"20\"/></w:rPr>"))
            + extra + TestXML.paragraph(nil))
    }

    func testFieldsInDifferentCellsShareOneEdit() throws {
        let ids = (0..<50).map { id("AA", $0) }
        let input = TestXML.document(TestXML.table(ids.indices.map { fieldCell($0) }))
        let size = FieldSize(halfPoints: 24)
        var oneByOne = input
        for one in ids { oneByOne = try FormPlan(fields: [one], fieldSize: size).apply(toDocumentXML: oneByOne).documentXML }

        var editor = try XMLEditor(input)
        let (_, counts) = try counting {
            try FormOperations.normalizeFields(ids, halfPoints: 24, protected: [], styles: nil, editor: &editor)
        }
        XCTAssertEqual(editor.bytes, oneByOne)
        // Property fragments are edited too, so the part's own rebuild shows as
        // the one thing that does not grow: compare 50 fields with 25.
        var half = try XMLEditor(input)
        let (_, halfCounts) = try counting {
            try FormOperations.normalizeFields(Array(ids.prefix(25)), halfPoints: 24, protected: [], styles: nil, editor: &half)
        }
        XCTAssertEqual((counts.editBatches - 1) % 50, 0)
        XCTAssertEqual((counts.editBatches - 1) / 50, (halfCounts.editBatches - 1) / 25)
        XCTAssertEqual((halfCounts.editBatches - 1) % 25, 0)
    }

    /// The second field of a cell sees the cell the first one left, and skips come in plan order.
    func testSeveralFieldsOfOneCell() throws {
        let nested = TestXML.table([TestXML.cell(TestXML.paragraph(nil))])
        let second = TestXML.paragraph("BB000000", TestXML.run("乙"))
        let input = TestXML.document(TestXML.table([fieldCell(0, extra: second), fieldCell(1, extra: nested), fieldCell(2, extra: nested)]))
        let ids = [id("AA", 2), id("AA", 0), "BB000000", id("AA", 1)]
        let size = FieldSize(halfPoints: 24)
        let together = try FormPlan(fields: ids, fieldSize: size).apply(toDocumentXML: input)
        var oneByOne = input
        for one in ids { oneByOne = try FormPlan(fields: [one], fieldSize: size).apply(toDocumentXML: oneByOne).documentXML }
        XCTAssertEqual(together.documentXML, oneByOne)
        XCTAssertEqual(together.skippedCleanups.map(\.paragraphId), [id("AA", 2), id("AA", 1)])
    }

    /// A field in a table nested in another field's cell: their edits never overlap.
    func testFieldsInNestedCells() throws {
        let inner = TestXML.table([fieldCell(1)])
        let box = TestXML.paragraph(id("AA", 2), "<w:r><w:pict><w:txbxContent>" + TestXML.table([fieldCell(3)]) + TestXML.paragraph(nil)
            + "</w:txbxContent></w:pict></w:r>" + TestXML.run("外"))
        let input = TestXML.document(TestXML.table([fieldCell(0, extra: inner), TestXML.cell(box)]))
        let ids = (0..<4).map { id("AA", $0) }
        let size = FieldSize(halfPoints: 24)
        var oneByOne = input
        for one in ids { oneByOne = try FormPlan(fields: [one], fieldSize: size).apply(toDocumentXML: oneByOne).documentXML }
        XCTAssertEqual(try FormPlan(fields: ids, fieldSize: size).apply(toDocumentXML: input).documentXML, oneByOne)
    }

    // MARK: Deletions

    func testTheMarkersAreReadOncePerCheck() throws {
        let body = (0..<300).map {
            TestXML.paragraph(id("AA", $0), "<w:bookmarkStart w:id=\"\($0)\" w:name=\"_Toc\($0)\"/>" + TestXML.run("題") + "<w:bookmarkEnd w:id=\"\($0)\"/>")
        }.joined()
        for removed in [1, 100] {
            let (_, counts) = try counting {
                try FormPlan(removals: (0..<removed).map { id("AA", $0) }).apply(toDocumentXML: TestXML.document(body))
            }
            XCTAssertEqual(counts.markerTables, 2, "the plan's check and the deletion's own")
            XCTAssertEqual(counts.editBatches, 1)
            XCTAssertEqual(counts.tagIndexes, 2, "the input and the result")
        }
    }

    /// The selection as it was written before the table: every marker walked for every span.
    private func referenceKept(in span: Range<Int>, deleted: [Range<Int>], index: XMLTagIndex) -> [Int] {
        let markers = index.tags.indices.filter { index.tags[$0].kind != .close && FormRanges.pairedMarkers[index.tags[$0].name] != nil }
        return markers.filter { i in
            guard span.contains(index.tags[i].start) else { return false }
            guard let id = index.attribute("w:id", of: i) else { return true }
            let own = FormRanges.pairedMarkers[index.tags[i].name]!
            return !markers.contains { j in
                let other = FormRanges.pairedMarkers[index.tags[j].name]!
                return other.kind == own.kind && other.isStart != own.isStart && index.attribute("w:id", of: j) == id
                    && deleted.contains { $0.contains(index.tags[j].start) }
            }
        }
    }

    func testTheTableSelectsTheSameMarkers() throws {
        var random = SystemRandomNumberGenerator()
        let names = ["w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart", "w:commentRangeEnd", "w:permStart"]
        for round in 0..<200 {
            let body = (0..<12).map { p in
                TestXML.paragraph(id("AA", p), (0..<Int.random(in: 0...3, using: &random)).map { _ in
                    let idAttribute = Int.random(in: 0..<8, using: &random) == 0 ? "" : " w:id=\"\(Int.random(in: 0..<6, using: &random))\""
                    return "<\(names.randomElement(using: &random)!)\(idAttribute)/>"
                }.joined())
            }.joined()
            let index = try XMLTagIndex(TestXML.document(body))
            let ranges = index.elements(named: "w:p").filter { _ in Bool.random(using: &random) }.shuffled(using: &random)
                .map { index.elementRange($0) }
            let table = FormRanges.MarkerTable(index: index)
            let deleted = FormRanges.DeletedRanges(ranges)
            for span in ranges {
                XCTAssertEqual(table.kept(in: span, deleted: deleted), referenceKept(in: span, deleted: ranges, index: index),
                               "round \(round): \(body)")
            }
        }
    }

    func testDeletedRangesAnswerLikeTheRangesThemselves() {
        for ranges in [[], [3..<3], [5..<8, 1..<3], [1..<4, 4..<6], [2..<9, 3..<5, 8..<12], [0..<1, 0..<4]] as [[Range<Int>]] {
            let deleted = FormRanges.DeletedRanges(ranges)
            for offset in -1...13 {
                XCTAssertEqual(deleted.contains(offset), ranges.contains { $0.contains(offset) }, "\(ranges) \(offset)")
            }
        }
    }

    /// Took 26 s when every removed paragraph was compared with every other.
    func testManyRemovalsAreCheckedInLinearTime() throws {
        let ids = (0..<8_000).map { id("AA", $0) }
        let body = ids.map { TestXML.paragraph($0, TestXML.run("x")) }.joined() + "<w:p/>"
        let start = Date()
        let result = try FormPlan(removals: ids).apply(toDocumentXML: TestXML.document(body))
        XCTAssertLessThan(Date().timeIntervalSince(start), 8)
        XCTAssertTrue(TestXML.string(result.documentXML).contains("<w:body><w:p/></w:body>"))
    }
}
