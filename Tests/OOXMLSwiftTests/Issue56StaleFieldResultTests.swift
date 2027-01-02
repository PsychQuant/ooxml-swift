import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#56 — a SEQ whose result could not be written was
/// only reported on standard error, so a caller could not tell it from a
/// document without such fields.
final class Issue56StaleFieldResultTests: XCTestCase {

    private func sequence() -> [Run] {
        func raw(_ xml: String) -> Run { var run = Run(text: ""); run.rawXML = "<w:r>\(xml)</w:r>"; return run }
        return [
            raw("<w:fldChar w:fldCharType=\"begin\"/>"),
            raw("<w:instrText xml:space=\"preserve\"> SEQ Figure \\* ARABIC </w:instrText>"),
            raw("<w:fldChar w:fldCharType=\"separate\"/>"),
            Run(text: "9"),
            raw("<w:fldChar w:fldCharType=\"end\"/>"),
        ]
    }

    func testAResultThatCannotBeWrittenIsReported() throws {
        // The raw XML, which is what gets saved, does not hold the field the
        // typed runs have.
        var stale = Paragraph()
        stale.alternateContents = [AlternateContent(
            rawXML: "<mc:AlternateContent><mc:Fallback><w:r><w:t>9</w:t></w:r></mc:Fallback></mc:AlternateContent>",
            fallbackRuns: sequence(), position: 0)]
        var document = WordDocument()
        document.appendParagraph(Paragraph(runs: sequence()))
        document.appendParagraph(stale)

        var reported: [StaleFieldResult] = []
        XCTAssertEqual(document.updateAllFields(onStaleResult: { reported.append($0) }), ["Figure": 2])
        XCTAssertEqual(reported.map(\.identifier), ["Figure"])
        XCTAssertEqual(reported.map(\.isCounted), [true])
        XCTAssertEqual(reported.first?.instruction.contains("SEQ Figure"), true)
        XCTAssertEqual(reported.first?.message.contains("AlternateContent"), true)
    }

    /// A caption in a content control of a cell: kept as raw XML, so the
    /// numbers the other captions get are wrong, and the caller is told.
    func testAFieldTheLibraryDoesNotReadIsReported() throws {
        let caption = "<w:p>" + ["<w:fldChar w:fldCharType=\"begin\"/>", "<w:instrText> SEQ Table </w:instrText>",
                                 "<w:fldChar w:fldCharType=\"separate\"/>", "<w:t>1</w:t>",
                                 "<w:fldChar w:fldCharType=\"end\"/>"].map { "<w:r>\($0)</w:r>" }.joined() + "</w:p>"
        let source = try BodyFixture.makeDocx(body:
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:sdt><w:sdtContent>"
                + caption + "</w:sdtContent></w:sdt></w:tc></w:tr></w:tbl>" + caption)
        defer { try? FileManager.default.removeItem(at: source) }
        var document = try readAutoClosing(from: source)
        var reported: [StaleFieldResult] = []
        XCTAssertEqual(document.updateAllFields(onStaleResult: { reported.append($0) }), ["Table": 1])
        XCTAssertEqual(reported.map(\.identifier), ["Table"])
        XCTAssertEqual(reported.map(\.isCounted), [false])
    }

    /// The same for the one-element form of a field.
    func testASimpleFieldTheLibraryDoesNotReadIsReported() throws {
        let caption = #"<w:p><w:fldSimple w:instr=" SEQ Figure \* ARABIC "><w:r><w:t>8</w:t></w:r></w:fldSimple></w:p>"#
        let source = try BodyFixture.makeDocx(body:
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc><w:sdt><w:sdtContent>"
                + caption + "</w:sdtContent></w:sdt></w:tc></w:tr></w:tbl>" + caption)
        defer { try? FileManager.default.removeItem(at: source) }
        var document = try readAutoClosing(from: source)
        var reported: [StaleFieldResult] = []
        XCTAssertEqual(document.updateAllFields(onStaleResult: { reported.append($0) }), ["Figure": 1])
        XCTAssertEqual(reported.map(\.instruction), [" SEQ Figure \\* ARABIC "])
        XCTAssertEqual(reported.map(\.isCounted), [false])
    }

    /// Inside a paragraph: each place keeps the field, none counts it.
    func testAFieldInRawPartsOfAParagraphIsReported() throws {
        let field = #"<w:fldSimple w:instr=" SEQ Figure "><w:r><w:t>9</w:t></w:r></w:fldSimple>"#
        for body in [
            "<w:hyperlink w:anchor=\"q\">\(field)</w:hyperlink>",
            "<w:sdt><w:sdtPr/><w:sdtContent>\(field)</w:sdtContent></w:sdt>",
            "<w:ins w:id=\"3\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\">\(field)</w:ins>",
        ] {
            let source = try BodyFixture.makeDocx(body: "<w:p>\(body)</w:p>")
            defer { try? FileManager.default.removeItem(at: source) }
            var document = try readAutoClosing(from: source)
            var reported: [StaleFieldResult] = []
            XCTAssertEqual(document.updateAllFields(onStaleResult: { reported.append($0) }), [:], body)
            XCTAssertEqual(reported.map(\.identifier), ["Figure"], body)
        }
    }

    func testNothingIsReportedWhenEveryResultIsWritten() throws {
        var document = WordDocument()
        document.appendParagraph(Paragraph(runs: sequence()))
        var reported: [StaleFieldResult] = []
        XCTAssertEqual(document.updateAllFields(onStaleResult: { reported.append($0) }), ["Figure": 1])
        XCTAssertEqual(reported, [])
    }
}
