import XCTest
@testable import OOXMLSwift

/// Pins the behaviour written up in `references/updateAllFields-isolation.md`
/// (PsychQuant/ooxml-swift#47), one test per row of its tables. Also covers
/// #50: footnotes and endnotes are each one container family, headers and
/// footers are one family per instance.
final class UpdateAllFieldsIsolationSemanticsTests: XCTestCase {

    private func caption(_ identifier: String, resetLevel: Int? = nil) -> Paragraph {
        let field = SequenceField(identifier: identifier, resetLevel: resetLevel, cachedResult: "0")
        var run = Run(text: "")
        run.rawXML = field.toFieldXML()
        var para = Paragraph()
        para.runs = [Run(text: "\(identifier) "), run]
        para.properties.style = "Caption"
        return para
    }

    private func heading(_ level: Int) -> Paragraph {
        var para = Paragraph()
        para.runs = [Run(text: "Chapter")]
        para.properties.style = "Heading \(level)"
        return para
    }

    private func footnote(id: Int, _ paragraphs: [Paragraph]) -> Footnote {
        var note = Footnote(id: id, text: "", paragraphIndex: 0)
        note.bodyChildren = paragraphs.map { .paragraph($0) }
        return note
    }

    private func endnote(id: Int, _ paragraphs: [Paragraph]) -> Endnote {
        var note = Endnote(id: id, text: "", paragraphIndex: 0)
        note.bodyChildren = paragraphs.map { .paragraph($0) }
        return note
    }

    /// Cached value of the first SEQ field in the paragraph.
    private func cached(_ para: Paragraph, file: StaticString = #filePath, line: UInt = #line) -> String? {
        let pattern = #"fldCharType="separate"[^>]*/>\s*</w:r>\s*<w:r[^>]*>\s*<w:t[^>]*>([^<]+)</w:t>"#
        for run in para.runs {
            guard let raw = run.rawXML,
                  let regex = try? NSRegularExpression(pattern: pattern),
                  let match = regex.firstMatch(in: raw, range: NSRange(raw.startIndex..., in: raw)),
                  let range = Range(match.range(at: 1), in: raw) else { continue }
            return String(raw[range])
        }
        XCTFail("no SEQ cached value found", file: file, line: line)
        return nil
    }

    /// Body: two Figure captions. Two headers, two footers, two footnotes and
    /// two endnotes, each with one Figure caption.
    private func makeDocument() -> WordDocument {
        var doc = WordDocument()
        doc.appendParagraph(caption("Figure"))
        doc.appendParagraph(caption("Figure"))
        doc.headers = [Header(id: "rId10", paragraphs: [caption("Figure")]),
                       Header(id: "rId11", paragraphs: [caption("Figure")], type: .first)]
        doc.footers = [Footer(id: "rId12", paragraphs: [caption("Figure")]),
                       Footer(id: "rId13", paragraphs: [caption("Figure")], type: .first)]
        doc.footnotes.footnotes = [footnote(id: 1, [caption("Figure")]), footnote(id: 2, [caption("Figure")])]
        doc.endnotes.endnotes = [endnote(id: 1, [caption("Figure")]), endnote(id: 2, [caption("Figure")])]
        return doc
    }

    // MARK: - Counters

    func testSharedModeCountsThroughEveryContainerInOrder() {
        var doc = makeDocument()
        let result = doc.updateAllFields()

        XCTAssertEqual(doc.headers.map { cached($0.paragraphs[0]) }, ["3", "4"])
        XCTAssertEqual(doc.footers.map { cached($0.paragraphs[0]) }, ["5", "6"])
        XCTAssertEqual(doc.footnotes.footnotes.map { cached($0.paragraphs[0]) }, ["7", "8"])
        XCTAssertEqual(doc.endnotes.endnotes.map { cached($0.paragraphs[0]) }, ["9", "10"])
        XCTAssertEqual(result, ["Figure": 10], "shared mode returns the count after the last container")
    }

    func testIsolationModeStartsEachHeaderAndFooterInstanceAtOne() {
        var doc = makeDocument()
        let result = doc.updateAllFields(isolatePerContainer: true)

        XCTAssertEqual(doc.headers.map { cached($0.paragraphs[0]) }, ["1", "1"])
        XCTAssertEqual(doc.footers.map { cached($0.paragraphs[0]) }, ["1", "1"])
        XCTAssertEqual(result, ["Figure": 2], "isolation mode returns the body's counters only")
    }

    /// #50: all footnotes are one family, and so are all endnotes.
    func testIsolationModeCountsFootnotesAndEndnotesAsOneFamilyEach() {
        var doc = makeDocument()
        doc.updateAllFields(isolatePerContainer: true)

        XCTAssertEqual(doc.footnotes.footnotes.map { cached($0.paragraphs[0]) }, ["1", "2"])
        XCTAssertEqual(doc.endnotes.endnotes.map { cached($0.paragraphs[0]) }, ["1", "2"])
    }

    func testIsolationModeReturnOmitsIdentifiersThatOnlyContainersUse() {
        var doc = WordDocument()
        doc.appendParagraph(caption("Figure"))
        doc.headers = [Header(id: "rId10", paragraphs: [caption("Table")])]

        XCTAssertEqual(doc.updateAllFields(isolatePerContainer: true), ["Figure": 1])
        var shared = WordDocument()
        shared.appendParagraph(caption("Figure"))
        shared.headers = [Header(id: "rId10", paragraphs: [caption("Table")])]
        XCTAssertEqual(shared.updateAllFields(), ["Figure": 1, "Table": 1])
    }

    // MARK: - Heading resets (`\s N`)

    /// Body: H1, Figure, H1, Figure. Each chapter restarts at 1.
    private func makeChapterDocument() -> WordDocument {
        var doc = WordDocument()
        doc.appendParagraph(heading(1))
        doc.appendParagraph(caption("Figure", resetLevel: 1))
        doc.appendParagraph(heading(1))
        doc.appendParagraph(caption("Figure", resetLevel: 1))
        return doc
    }

    func testSharedModeContainerContinuesTheLastChapterWithoutAFalseReset() {
        var doc = makeChapterDocument()
        doc.footnotes.footnotes = [footnote(id: 1, [caption("Figure", resetLevel: 1)]),
                                   footnote(id: 2, [caption("Figure", resetLevel: 1)])]
        let result = doc.updateAllFields()

        // Body's last chapter ended at Figure 1; the footnotes continue it.
        XCTAssertEqual(doc.footnotes.footnotes.map { cached($0.paragraphs[0]) }, ["2", "3"])
        XCTAssertEqual(result, ["Figure": 3])
    }

    func testIsolationModeContainerIgnoresTheBodyOutline() {
        var doc = makeChapterDocument()
        doc.footnotes.footnotes = [footnote(id: 1, [caption("Figure", resetLevel: 1)]),
                                   footnote(id: 2, [caption("Figure", resetLevel: 1)])]
        let result = doc.updateAllFields(isolatePerContainer: true)

        XCTAssertEqual(doc.footnotes.footnotes.map { cached($0.paragraphs[0]) }, ["1", "2"])
        XCTAssertEqual(result, ["Figure": 1], "the body's second chapter restarted at 1")
    }

    /// Shared-mode caveat from the reference doc: an identifier that the body's
    /// last chapter never used still remembers an older heading count, so its
    /// first `\s 1` occurrence in a container restarts at 1.
    func testSharedModeIdentifierAbsentFromTheLastChapterRestartsInAContainer() {
        var doc = WordDocument()
        doc.appendParagraph(heading(1))
        doc.appendParagraph(caption("Table", resetLevel: 1))
        doc.appendParagraph(caption("Table", resetLevel: 1))
        doc.appendParagraph(heading(1))
        doc.appendParagraph(caption("Figure", resetLevel: 1))
        doc.footnotes.footnotes = [footnote(id: 1, [caption("Table", resetLevel: 1), caption("Figure", resetLevel: 1)])]
        let result = doc.updateAllFields()

        let note = doc.footnotes.footnotes[0].paragraphs
        XCTAssertEqual(cached(note[0]), "1", "Table last reset in chapter 1; the body ended in chapter 2")
        XCTAssertEqual(cached(note[1]), "2", "Figure continues the last chapter")
        XCTAssertEqual(result, ["Table": 1, "Figure": 2])
    }

    /// A heading inside a container never counts, in either mode.
    func testHeadingInsideAContainerNeverResetsACounter() {
        for isolate in [false, true] {
            var doc = WordDocument()
            doc.appendParagraph(heading(1))
            doc.footnotes.footnotes = [
                footnote(id: 1, [caption("Figure", resetLevel: 1), heading(1), caption("Figure", resetLevel: 1)]),
                footnote(id: 2, [heading(1), caption("Figure", resetLevel: 1)]),
            ]
            doc.updateAllFields(isolatePerContainer: isolate)

            let first = doc.footnotes.footnotes[0].paragraphs
            XCTAssertEqual([cached(first[0]), cached(first[2])], ["1", "2"], "isolate=\(isolate)")
            XCTAssertEqual(cached(doc.footnotes.footnotes[1].paragraphs[1]), "3", "isolate=\(isolate)")
        }
    }

    // MARK: - Dirty marking

    func testFirstPassMarksRewrittenPartsAndSecondPassMarksNothing() {
        var doc = makeDocument()
        doc.modifiedParts.removeAll()
        doc.updateAllFields(isolatePerContainer: true)
        // First pass: the fixture's cached values are all stale, so the parts
        // that hold them are marked.
        XCTAssertFalse(doc.modifiedParts.isEmpty, "the first pass rewrote cached values")
        doc.modifiedParts.removeAll()

        // Second pass: every cached value is already right.
        doc.updateAllFields(isolatePerContainer: true)
        XCTAssertTrue(doc.modifiedParts.isEmpty, "\(doc.modifiedParts)")
    }
}
