import XCTest
@testable import OOXMLSwift

/// A field instruction is text: `<`, `>` and `&` in it must not end up as
/// markup, and come back as they were.
final class FieldInstructionEscapingTests: XCTestCase {

    private struct Plain: FieldCode {
        var fieldInstruction: String
        var cachedResult: String? = nil
    }

    private func instruction(in xml: String) throws -> String {
        let document = try XMLDocument(
            xmlString: "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">\(xml)</w:p>", options: [])
        return try XCTUnwrap(document.rootElement()).elements(forName: "w:r")
            .flatMap { $0.elements(forName: "w:instrText") }.compactMap(\.stringValue).joined()
    }

    func testTheInstructionIsEscapedOnce() throws {
        for comparison in [IFField.ComparisonOperator.lessThan, .lessThanOrEqual, .notEqual, .greaterThan] {
            let field = IFField(leftOperand: "1", comparisonOperator: comparison, rightOperand: "2", trueText: "A & B", falseText: "&lt;")
            XCTAssertEqual(try instruction(in: field.toFieldXML()), " \(field.fieldInstruction) ")
        }
    }

    /// A caller that had to escape by itself finds out from the output whether
    /// it still has to: it looks for the instruction as it is. That must hold
    /// for each character that is escaped, or the caller escapes it twice.
    func testACallerCanSeeThatTheInstructionIsEscaped() {
        for text in ["a < b", "a > b", "a & b"] {
            XCTAssertFalse(Plain(fieldInstruction: text).toFieldXML().contains("> \(text) </w:instrText>"), text)
        }
        XCTAssertTrue(Plain(fieldInstruction: "PAGE").toFieldXML().contains("> PAGE </w:instrText>"))
    }

    func testTheParserReturnsTheInstructionAsText() throws {
        let field = IFField(leftOperand: "1", comparisonOperator: .lessThanOrEqual, rightOperand: "2", trueText: "A & B", falseText: "C")
        var document = WordDocument()
        document.appendParagraph(Paragraph(text: "x"))
        try document.insertFieldCode(field, at: 0)
        let paragraph = try XCTUnwrap(document.getParagraphs().first)
        XCTAssertEqual(FieldParser.parse(paragraph: paragraph).map { $0.instrText.trimmingCharacters(in: .whitespaces) }, [field.fieldInstruction])

        // The same field after a save and a read, in runs of its own.
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("field-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try DocxWriter.write(document, to: url)
        let read = try readAutoClosing(from: url)
        let again = try XCTUnwrap(read.getParagraphs().first)
        XCTAssertEqual(FieldParser.parse(paragraph: again).map { $0.instrText.trimmingCharacters(in: .whitespaces) }, [field.fieldInstruction])
    }
}
