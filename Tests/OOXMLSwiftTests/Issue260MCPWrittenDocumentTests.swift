// Issue260MCPWrittenDocumentTests.swift
// PsychQuant/ooxml-swift#260 — the document the issue is about is one that
// che-word-mcp writes. These tests make the same typed calls its tools make
// and check the file it would save, through the entry point its
// `execute_script` tool uses:
//
//   create_document        WordDocument()
//   insert_paragraph       appendParagraph(Paragraph(text:))
//   set_paragraph_format   setParagraphFormat(at:properties:)
//   format_text            formatParagraph(at:with:) with `fontName`, size, …
//   save_document          DocxWriter.write
//   open_document          DocxReader.read
//   export_script          ReverseExtractor.reverse + ScriptExporter
//   execute_script         scriptPipelineExecute(verifyAgainst:)
//
// The calls are reproduced here because this package cannot depend on the
// server; the server's own argument parsing is not covered. Every part of
// the package is compared, not only document.xml.

import XCTest
@testable import OOXMLSwift

final class Issue260MCPWrittenDocumentTests: XCTestCase {

    private var directory: URL!

    override func setUpWithError() throws {
        directory = FileManager.default.temporaryDirectory
            .appendingPathComponent("i260-mcp-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: directory, withIntermediateDirectories: true)
    }

    override func tearDownWithError() throws {
        try FileManager.default.removeItem(at: directory)
    }

    /// `format_text(font_name:font_size:bold:italic:underline:color:)`; the
    /// tool passes the size on in half-points.
    private func fontFormat(_ name: String) -> RunProperties {
        var format = RunProperties()
        format.fontName = name
        return format
    }

    private func richFormat(_ name: String) -> RunProperties {
        var format = fontFormat(name)
        format.fontSize = 24
        format.bold = true
        format.italic = true
        format.underline = .single
        format.color = "336699"
        return format
    }

    private func fourAxisRFonts(_ name: String) -> String {
        #"<w:rFonts w:ascii="\#(name)" w:hAnsi="\#(name)" w:eastAsia="\#(name)" w:cs="\#(name)"/>"#
    }

    /// export_script → execute_script(verify_against: the file itself).
    private func assertScriptRebuilds(_ docx: URL, expecting fonts: [String],
                                      file: StaticString = #filePath, line: UInt = #line) throws {
        let parts = try RawPartChannel.readAllParts(from: docx)
        let xml = String(decoding: try XCTUnwrap(parts["word/document.xml"]), as: UTF8.self)
        for name in fonts {
            XCTAssertTrue(xml.contains(fourAxisRFonts(name)),
                          "precondition: \(name) is written on all four axes; got: \(xml)",
                          file: file, line: line)
        }

        let result = try ReverseExtractor.reverse(parts: parts)
        XCTAssertTrue(result.dslParts.contains("word/document.xml"),
                      "document.xml must upgrade; form gaps: "
                      + result.formGaps.map { "\($0.contentClass)@\($0.xmlPath)" }.joined(separator: ", "),
                      file: file, line: line)

        let script = directory.appendingPathComponent("\(UUID().uuidString).mdocx.swift")
        try ScriptExporter.exportSwift(log: result.log)
            .write(to: script, atomically: true, encoding: .utf8)
        let rebuilt = directory.appendingPathComponent("\(UUID().uuidString).docx")
        let execution = try scriptPipelineExecute(
            scriptPath: script.path, outputPath: rebuilt.path, verifyAgainst: docx.path)
        XCTAssertEqual(execution.verified, true,
                       "parts that differ: \(execution.brokenParts)", file: file, line: line)
        XCTAssertEqual(try RawPartChannel.readAllParts(from: rebuilt), parts, file: file, line: line)
    }

    /// The issue's third document: one paragraph, one `format_text` call.
    func testFontOnlyDocumentRebuildsByteEqual() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "Font 字型"))
        try doc.formatParagraph(at: 0, with: fontFormat("Times New Roman"))
        let url = directory.appendingPathComponent("font.docx")
        try DocxWriter.write(doc, to: url)
        try assertScriptRebuilds(url, expecting: ["Times New Roman"])
    }

    /// Paragraph formatting, several fonts, every `format_text` argument, and
    /// an unformatted paragraph in one document.
    func testFormattedDocumentRebuildsByteEqual() throws {
        var doc = WordDocument()
        for text in ["Title 標題", "Body 內文", "plain"] {
            doc.appendParagraph(Paragraph(text: text))
        }
        var layout = ParagraphProperties()
        layout.alignment = .center
        layout.spacing = Spacing(line: 480)
        try doc.setParagraphFormat(at: 0, properties: layout)
        try doc.formatParagraph(at: 0, with: richFormat("Times New Roman"))
        try doc.formatParagraph(at: 1, with: fontFormat("標楷體"))
        let url = directory.appendingPathComponent("formatted.docx")
        try DocxWriter.write(doc, to: url)
        try assertScriptRebuilds(url, expecting: ["Times New Roman", "標楷體"])
    }

    /// A second session: open the saved file, change one font, add a
    /// paragraph and set its font, save. The reopened document is written
    /// from the reader's model (`rFonts` struct), not from `fontName` alone.
    func testReopenedAndEditedDocumentRebuildsByteEqual() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "kept"))
        doc.appendParagraph(Paragraph(text: "changed"))
        try doc.formatParagraph(at: 0, with: fontFormat("Arial"))
        let first = directory.appendingPathComponent("first.docx")
        try DocxWriter.write(doc, to: first)

        var reopened = try DocxReader.read(from: first)
        try reopened.formatParagraph(at: 1, with: fontFormat("Georgia"))
        reopened.appendParagraph(Paragraph(text: "added"))
        try reopened.formatParagraph(at: 2, with: richFormat("Courier New"))
        let second = directory.appendingPathComponent("second.docx")
        try DocxWriter.write(reopened, to: second)
        try assertScriptRebuilds(second, expecting: ["Arial", "Georgia", "Courier New"])
    }
}
