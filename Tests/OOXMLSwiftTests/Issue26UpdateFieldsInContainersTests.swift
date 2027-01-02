import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#26: `updateAllFields` counts and rewrites SEQ fields
/// inside hyperlinks, `fldSimple`, AlternateContent and inline content
/// controls. `FieldParser` already reported them; the update skipped them.
final class Issue26UpdateFieldsInContainersTests: XCTestCase {

    private let begin = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
    private let separate = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
    private let end = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"

    private func fieldXML(_ instruction: String = " SEQ Figure ", results: [String]) -> String {
        begin + "<w:r><w:instrText xml:space=\"preserve\">\(instruction)</w:instrText></w:r>" + separate
            + results.map { "<w:r><w:t>\($0)</w:t></w:r>" }.joined() + end
    }

    /// The runs of a field as the reader returns them.
    private func fieldRuns(_ instruction: String = " SEQ Figure ", result: String) -> [Run] {
        func raw(_ name: String, _ xml: String) -> Run {
            var run = Run(text: "")
            run.rawElements = [RawElement(name: name, xml: xml)]
            return run
        }
        return [
            raw("fldChar", "<w:fldChar w:fldCharType=\"begin\"/>"),
            raw("instrText", "<w:instrText xml:space=\"preserve\">\(instruction)</w:instrText>"),
            raw("fldChar", "<w:fldChar w:fldCharType=\"separate\"/>"),
            Run(text: result),
            raw("fldChar", "<w:fldChar w:fldCharType=\"end\"/>"),
        ]
    }

    private func document(_ paragraphs: Paragraph...) -> WordDocument {
        var document = WordDocument()
        document.body.children = paragraphs.map { .paragraph($0) }
        return document
    }

    private func paragraph(_ index: Int, of document: WordDocument) throws -> Paragraph {
        guard case .paragraph(let paragraph) = document.body.children[index] else {
            struct NotAParagraph: Error {}
            throw NotAParagraph()
        }
        return paragraph
    }

    /// The example of the issue.
    func testFieldSimple() throws {
        var first = Paragraph(text: "Figure ")
        first.fieldSimples = [FieldSimple(instr: " SEQ Figure \\* ARABIC ", runs: [Run(text: "9")])]
        var second = Paragraph(text: "Figure ")
        second.fieldSimples = [
            // A result in two runs, and a field without any result.
            FieldSimple(instr: " SEQ Figure ", runs: [Run(text: "1"), Run(text: "0")]),
            FieldSimple(instr: " SEQ Figure "),
            FieldSimple(instr: " SEQ Hidden \\h "),
            FieldSimple(instr: " PAGE ", runs: [Run(text: "7")]),
        ]
        var doc = document(first, second)
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 3, "Hidden": 1])
        XCTAssertEqual(try paragraph(0, of: doc).fieldSimples[0].runs.map(\.text), ["1"])
        XCTAssertEqual(
            try paragraph(1, of: doc).fieldSimples.map { $0.runs.map(\.text).joined() }, ["2", "3", "", "7"])
        XCTAssertTrue(doc.modifiedParts.contains("word/document.xml"))
    }

    func testHyperlinkKeepsItsOtherChildrenInPlace() throws {
        let runs = fieldRuns(result: "9")
        let marker = "<w:bookmarkEnd w:id=\"1\"/>"
        var para = Paragraph(runs: [])
        para.hyperlinks = [Hyperlink(
            id: "h", runs: runs, anchor: "x",
            children: [.rawXML(marker)] + runs.map { .run($0) })]
        var doc = document(para)
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 1])
        let link = try paragraph(0, of: doc).hyperlinks[0]
        XCTAssertEqual(link.text, "1")
        XCTAssertEqual(link.children, [.rawXML(marker)] + link.runs.map { .run($0) })
    }

    func testContentControlAndTheOnesNestedInIt() throws {
        let sdt = StructuredDocumentTag(id: 1, tag: "outer")
        let nested = ContentControl(
            sdt: StructuredDocumentTag(id: 2, tag: "inner"), content: fieldXML(results: ["9"]))
        var para = Paragraph(runs: [])
        para.contentControls = [ContentControl(
            sdt: sdt,
            content: "<w:r><w:t>Figure </w:t></w:r>" + fieldXML(" PAGE ", results: ["7"])
                + fieldXML(results: ["1", "0"]),
            children: [nested])]
        var doc = document(para)
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 2])
        let control = try paragraph(0, of: doc).contentControls[0]
        XCTAssertEqual(
            control.content,
            "<w:r><w:t>Figure </w:t></w:r>" + fieldXML(" PAGE ", results: ["7"]) + fieldXML(results: ["1", ""]))
        XCTAssertEqual(control.children[0].content, fieldXML(results: ["2"]))
    }

    /// The choice is what Word shows and the fallback holds the same field:
    /// one number, written in both. The document can still be saved.
    func testAlternateContentCountsOnceAndUpdatesBothBranches() throws {
        func raw(_ result: String) -> String {
            "<mc:AlternateContent><mc:Choice Requires=\"wps\">" + fieldXML(results: [result])
                + "</mc:Choice><mc:Fallback>" + fieldXML(results: [result]) + "</mc:Fallback></mc:AlternateContent>"
        }
        var para = Paragraph(runs: [])
        para.alternateContents = [AlternateContent(rawXML: raw("9"), fallbackRuns: fieldRuns(result: "9"), position: 1)]
        var after = Paragraph(runs: fieldRuns(result: "9"))
        after.properties.style = "Caption"
        var doc = document(para, after)
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 2])
        let alternate = try paragraph(0, of: doc).alternateContents[0]
        XCTAssertEqual(alternate.rawXML, raw("1"))
        XCTAssertEqual(alternate.fallbackRuns.map(\.text).joined(), "1")
        XCTAssertFalse(alternate.fallbackRunsModified)
        XCTAssertEqual(try paragraph(1, of: doc).runs.map(\.text).joined(), "2")
        XCTAssertNoThrow(try DocxWriter.writeData(doc))
    }

    /// Raw XML that disagrees with the typed runs is left as it is.
    func testAlternateContentThatDoesNotMatchIsLeftAlone() throws {
        let raw = "<mc:AlternateContent><mc:Fallback/></mc:AlternateContent>"
        let old = AlternateContent(rawXML: raw, fallbackRuns: fieldRuns(result: "9"), position: 1)
        var para = Paragraph(runs: [])
        para.alternateContents = [old]
        var doc = document(para)
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 1])
        XCTAssertEqual(try paragraph(0, of: doc).alternateContents, [old])
    }

    /// Numbers follow the order on the page, not the order of the containers.
    func testNumbersFollowDocumentOrder() throws {
        var direct = Run(text: "")
        direct.rawXML = SequenceField(identifier: "Figure", cachedResult: "9").toFieldXML()
        direct.position = 3
        var para = Paragraph(runs: [direct])
        para.fieldSimples = [FieldSimple(instr: " SEQ Figure ", runs: [Run(text: "9")], position: 4)]
        para.hyperlinks = [Hyperlink(id: "h", runs: fieldRuns(result: "9"), anchor: "x", position: 1)]
        para.contentControls = [ContentControl(
            sdt: StructuredDocumentTag(id: 1, tag: "t"), content: fieldXML(results: ["9"]), position: 2)]
        var doc = document(para)
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 4])
        let result = try paragraph(0, of: doc)
        XCTAssertEqual(result.hyperlinks[0].text, "1")
        XCTAssertEqual(result.contentControls[0].content, fieldXML(results: ["2"]))
        XCTAssertTrue(result.runs[0].rawXML?.contains("<w:t>3</w:t>") ?? false, result.runs[0].rawXML ?? "")
        XCTAssertEqual(result.fieldSimples[0].runs.map(\.text), ["4"])
    }

    /// Word splits an instruction over several runs after an edit inside the
    /// field code. The parser kept only the last piece of a field made of
    /// separate runs, so such a SEQ was not recognized.
    func testInstructionSplitOverSeveralRuns() throws {
        func raw(_ xml: String) -> Run {
            var run = Run(text: "")
            run.rawElements = [RawElement(name: "instrText", xml: xml)]
            return run
        }
        var runs = fieldRuns(result: "9")
        runs.replaceSubrange(1...1, with: [
            raw("<w:instrText xml:space=\"preserve\"> SEQ Fig</w:instrText>"),
            raw("<w:instrText xml:space=\"preserve\">ure \\* ARABIC </w:instrText>"),
        ])
        let fields = FieldParser.parse(paragraph: Paragraph(runs: runs))
        XCTAssertEqual(fields.map(\.instrText), [" SEQ Figure \\* ARABIC "])
        var doc = document(Paragraph(runs: runs))
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 1])
        XCTAssertEqual(try paragraph(0, of: doc).runs.map(\.text).joined(), "1")
    }

    func testNothingIsMarkedWhenTheNumbersAreRight() throws {
        var para = Paragraph(runs: [])
        para.fieldSimples = [FieldSimple(instr: " SEQ Figure ", runs: [Run(text: "1")])]
        para.contentControls = [ContentControl(
            sdt: StructuredDocumentTag(id: 1, tag: "t"), content: fieldXML(" SEQ Table ", results: ["1"]))]
        var doc = document(para)
        let before = doc.modifiedParts
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 1, "Table": 1])
        XCTAssertEqual(doc.modifiedParts, before)
    }

    /// A result split over several runs became the new number followed by the
    /// rest of the old one ("1" and "0" gave "20" for the second field).
    func testResultSplitOverSeveralRunsIsReplacedWhole() throws {
        var runs = fieldRuns(result: "1")
        runs.insert(Run(text: "0"), at: 4)
        var raw = Run(text: "")
        raw.rawXML = "<w:t>0</w:t>"
        runs.insert(raw, at: 5)
        var para = Paragraph(runs: runs + [Run(text: " after")])
        para.hyperlinks = [Hyperlink(id: "h", runs: runs, anchor: "x", children: runs.map { .run($0) })]
        var doc = document(para)
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 2])
        let result = try paragraph(0, of: doc)
        XCTAssertEqual(result.runs.map(\.text).joined(), "1 after")
        XCTAssertEqual(result.runs[5].rawXML, "<w:t></w:t>")
        XCTAssertEqual(result.hyperlinks[0].text, "2")
        XCTAssertEqual(result.hyperlinks[0].children, result.hyperlinks[0].runs.map { .run($0) })
    }

    /// The number is written in the format the field asks for.
    func testNumbersKeepTheirFormat() throws {
        var para = Paragraph(runs: [])
        para.fieldSimples = ["ROMAN", "roman", "ALPHABETIC", "alphabetic"].flatMap { format in
            (1...28).map { _ in FieldSimple(instr: " SEQ \(format) \\* \(format) ", runs: [Run(text: "0")]) }
        }
        para.contentControls = [ContentControl(
            sdt: StructuredDocumentTag(id: 1, tag: "t"), content: fieldXML(" SEQ Other \\* ROMAN ", results: ["X"]))]
        var doc = document(para)
        doc.updateAllFields()
        let texts = try paragraph(0, of: doc).fieldSimples.map { $0.runs[0].text }
        XCTAssertEqual([texts[3], texts[8], texts[27]], ["IV", "IX", "XXVIII"])
        XCTAssertEqual(texts[28 + 13], "xiv")
        XCTAssertEqual([texts[56], texts[56 + 25], texts[56 + 27]], ["A", "Z", "BB"])
        XCTAssertEqual(texts[84 + 2], "c")
        XCTAssertEqual(try paragraph(0, of: doc).contentControls[0].content, fieldXML(" SEQ Other \\* ROMAN ", results: ["I"]))
    }

    /// A hidden number has no result; the one beside it is still written.
    func testAHiddenNumberDoesNotHoldBackItsNeighbour() throws {
        let hidden = begin + "<w:r><w:instrText xml:space=\"preserve\"> SEQ Hidden \\h </w:instrText></w:r>" + end
        func raw(_ result: String) -> String {
            "<mc:AlternateContent><mc:Fallback>" + hidden + fieldXML(results: [result])
                + "</mc:Fallback></mc:AlternateContent>"
        }
        var hiddenRuns = fieldRuns(" SEQ Hidden \\h ", result: "")
        hiddenRuns.removeSubrange(2...3)
        var para = Paragraph(runs: [])
        para.alternateContents = [AlternateContent(rawXML: raw("9"), fallbackRuns: hiddenRuns + fieldRuns(result: "9"))]
        var doc = document(para)
        XCTAssertEqual(doc.updateAllFields(), ["Hidden": 1, "Figure": 1])
        XCTAssertEqual(try paragraph(0, of: doc).alternateContents[0].rawXML, raw("1"))
    }
}
