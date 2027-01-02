// MacdocIssue262CommentReportTests.swift — the comments a deletion leaves
// without an anchor, or without a range (macdoc#262).

import XCTest
@testable import DocxForm

final class MacdocIssue262CommentReportTests: XCTestCase {
    private func start(_ id: Int) -> String { "<w:commentRangeStart w:id=\"\(id)\"/>" }
    private func end(_ id: Int) -> String { "<w:commentRangeEnd w:id=\"\(id)\"/>" }
    private func reference(_ id: Int) -> String { "<w:r><w:commentReference w:id=\"\(id)\"/></w:r>" }
    private func comment(_ id: Int) -> String { start(id) + TestXML.run("文") + end(id) + reference(id) }

    private func assertReport(_ body: String, _ plan: FormPlan, noAnchor: [String], noRange: [String],
                              line: UInt = #line) throws {
        let out = try plan.apply(toDocumentXML: TestXML.document(body + TestXML.bodySection))
        XCTAssertEqual(out.commentsWithoutAnchor, noAnchor, line: line)
        XCTAssertEqual(out.commentsWithoutRange, noRange, line: line)
    }

    func testAWhollyDeletedCommentIsReportedInDocumentOrder() throws {
        let keep = TestXML.paragraph("0000A001", comment(1))
        let gone = TestXML.paragraph("0000A002", comment(9) + comment(5))
        try assertReport(keep + gone, FormPlan(removals: ["0000A002"]), noAnchor: ["9", "5"], noRange: [])
        try assertReport(keep + gone, FormPlan(truncateFrom: "0000A002"), noAnchor: ["9", "5"], noRange: [])
        try assertReport(keep + TestXML.table([TestXML.cell(gone)]) + TestXML.paragraph(nil),
                         FormPlan(removedTables: ["0000A002"]), noAnchor: ["9", "5"], noRange: [])
    }

    func testACommentThatKeepsOnlyItsReferenceIsReported() throws {
        let body = TestXML.paragraph("0000A001", start(5) + TestXML.run("文") + end(5)) + TestXML.paragraph("0000A002", reference(5))
        try assertReport(body, FormPlan(removals: ["0000A001"]), noAnchor: [], noRange: ["5"])
    }

    /// A marker whose partner stays is kept, so the comment still has its range.
    func testAMovedMarkerIsNoLoss() throws {
        let body = TestXML.paragraph("0000A001", start(5) + TestXML.run("文")) + TestXML.paragraph("0000A002", end(5) + reference(5))
        try assertReport(body, FormPlan(removals: ["0000A001"]), noAnchor: [], noRange: [])
    }

    /// Neither a comment elsewhere, nor one that never had a range, is reported.
    func testUntouchedCommentsAreNotReported() throws {
        let body = TestXML.paragraph("0000A001", comment(1) + reference(2)) + TestXML.paragraph("0000A002", TestXML.run("刪"))
        try assertReport(body, FormPlan(removals: ["0000A002"]), noAnchor: [], noRange: [])
        try assertReport(body, FormPlan(insertions: [FormInsertion(anchor: "0000A001", text: "x")]), noAnchor: [], noRange: [])
    }
}
