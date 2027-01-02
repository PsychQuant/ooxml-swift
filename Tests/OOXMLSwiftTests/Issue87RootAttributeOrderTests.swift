import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#87: a rewritten `<w:document>` start tag keeps the
/// attribute order of the source. The captured attributes are a dictionary,
/// so the writer used to sort them.
final class Issue87RootAttributeOrderTests: XCTestCase {

    private func rootTag(_ xml: String) throws -> String {
        let start = try XCTUnwrap(xml.range(of: "<w:document "))
        let end = try XCTUnwrap(xml.range(of: ">", range: start.upperBound..<xml.endIndex))
        return String(xml[start.lowerBound..<end.upperBound])
    }

    func testARewrittenRootKeepsTheSourceOrder() throws {
        let attributes = #"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#
            + #" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
            + #" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#
            + #" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml""#
            + #" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14 w15""#
        let url = try DocumentXmlFixture.write("<w:p><w:r><w:t>甲</w:t></w:r></w:p><w:sectPr/>", rootAttributes: attributes)
        defer { try? FileManager.default.removeItem(at: url) }
        var document = try DocxReader.read(from: url)
        defer { document.close() }

        // An added attribute makes the writer render the tag again.
        document.documentRootAttributes["xmlns:foo"] = "urn:example:foo"
        try document.updateParagraph(at: 0, text: "乙")

        XCTAssertEqual(try rootTag(DocumentXmlFixture.documentXML(of: document)),
                       #"<w:document \#(attributes) xmlns:foo="urn:example:foo">"#)
    }

    /// The case in the issue: a document this library wrote, opened, edited
    /// and saved.
    func testADocumentWrittenHereKeepsItsRootWhenRewritten() throws {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i87-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        var created = WordDocument()
        created.appendParagraph(Paragraph(text: "甲"))
        try DocxWriter.write(created, to: url)

        var document = try DocxReader.read(from: url)
        defer { document.close() }
        try document.updateParagraph(at: 0, text: "乙")
        let order = try XCTUnwrap(document.xmlTrees["word/document.xml"]).root.attributes.map {
            "\($0.prefix ?? ""):\($0.localName)"
        }
        let tag = try DocxWriter.renderDocumentRootOpenTag(document.documentRootAttributes, sourceOrder: order)
        XCTAssertEqual(tag, DocxWriter.wordCanonicalRootOpenTag)
    }

    func testNamesWithoutASourceOrderAreStillSorted() throws {
        let tag = try DocxWriter.renderDocumentRootOpenTag(
            ["xmlns:b": "urn:b", "xmlns:a": "urn:a", "xmlns:w": "urn:w"], sourceOrder: ["xmlns:b"])
        XCTAssertTrue(tag.hasPrefix(#"<w:document xmlns:b="urn:b" xmlns:w="urn:w" xmlns:r="#), tag)
        XCTAssertTrue(tag.hasSuffix(#" xmlns:a="urn:a">"#), tag)
    }
}
