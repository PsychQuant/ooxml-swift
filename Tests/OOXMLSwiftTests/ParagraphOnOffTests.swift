import XCTest
@testable import OOXMLSwift

/// `w:keepNext`, `w:keepLines` and `w:pageBreakBefore` are ST_OnOff: an
/// explicit off is off, and it stays, because it cancels what a style turns on.
final class ParagraphOnOffTests: XCTestCase {

    private func properties(_ content: String) throws -> ParagraphProperties {
        let xml = "<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">\(content)</w:pPr>"
        return DocxReader.parseParagraphProperties(from: try XCTUnwrap(XMLDocument(xmlString: xml, options: []).rootElement()))
    }

    private let names = ["keepNext", "keepLines", "pageBreakBefore"]
    private func flags(_ value: String?) -> String {
        names.map { "<w:\($0)\(value.map { " w:val=\"\($0)\"" } ?? "")/>" }.joined()
    }

    func testExplicitOffIsReadAsOffAndKept() throws {
        for value in ["0", "false", "off"] {
            let read = try properties("<w:pStyle w:val=\"H\"/>" + flags(value) + "<w:jc w:val=\"center\"/>")
            XCTAssertFalse(read.keepNext || read.keepLines || read.pageBreakBefore, value)
            XCTAssertEqual(read.toXML(), "<w:pStyle w:val=\"H\"/>" + flags(value) + "<w:jc w:val=\"center\"/>")
        }
    }

    func testOnIsReadAsOn() throws {
        for value in [nil, "1", "true", "on"] as [String?] {
            let read = try properties(flags(value))
            XCTAssertTrue(read.keepNext && read.keepLines && read.pageBreakBefore)
            XCTAssertEqual(read.toXML(), flags(nil))
        }
    }

    /// Setting the flag replaces the off that was read.
    func testSettingAFlagReplacesTheExplicitOff() throws {
        var read = try properties(flags("0"))
        read.keepLines = true
        XCTAssertEqual(read.toXML(), "<w:keepNext w:val=\"0\"/><w:keepLines/><w:pageBreakBefore w:val=\"0\"/>")
    }

    /// A paragraph with an explicit off can be appended without losing it.
    func testAnAppendedParagraphKeepsTheExplicitOff() throws {
        let first = FileManager.default.temporaryDirectory.appendingPathComponent("onoff-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: first) }
        var source = WordDocument()
        source.appendParagraph(Paragraph(text: "a"))
        try DocxWriter.write(source, to: first)
        var document = try readAutoClosing(from: first)
        var paragraph = Paragraph(text: "b")
        paragraph.properties = try properties("<w:keepNext w:val=\"0\"/>")
        document.appendParagraph(paragraph)
        try DocxWriter.write(document, to: first)
        let again = try readAutoClosing(from: first)
        XCTAssertEqual(again.getParagraphs().last?.properties.toXML(), "<w:keepNext w:val=\"0\"/>")
    }

    /// The same for the flags of a table row.
    func testExplicitOffOfARowIsOff() throws {
        let row = { (value: String) in "<w:tr><w:trPr><w:cantSplit\(value)/><w:tblHeader\(value)/></w:trPr><w:tc><w:p/></w:tc></w:tr>" }
        let xml = "<w:tbl xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">\(row(" w:val=\"0\""))\(row(""))</w:tbl>"
        let element = try XCTUnwrap(XMLDocument(xmlString: xml, options: []).rootElement())
        let rows = element.elements(forName: "w:tr").compactMap { $0.elements(forName: "w:trPr").first }
            .map { DocxReader.parseTableRowProperties(from: $0) }
        XCTAssertEqual(rows.map(\.cantSplit), [false, true])
        XCTAssertEqual(rows.map(\.isHeader), [false, true])
    }
}
