import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#228: a section break in a paragraph's `<w:pPr>` is
/// kept when that paragraph is written from the typed model. The reader used
/// to skip it, so the section merged into the next one and lost its page
/// setup.
final class Issue228ParagraphSectionBreakTests: XCTestCase {

    private let landscape = #"<w:sectPr w:rsidR="00AB12CD"><w:headerReference w:type="default" r:id="rId8"/>"#
        + #"<w:type w:val="continuous"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape" w:code="9"/>"#
        + #"<w:pgMar w:top="1800" w:right="1440" w:bottom="1800" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/>"#
        + #"<w:cols w:num="2" w:space="425"/><w:textDirection w:val="tbRl"/></w:sectPr>"#
    private let final = #"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#

    private func open(_ section: String) throws -> WordDocument {
        let url = try DocumentXmlFixture.write(
            #"<w:p><w:r><w:t>甲</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="center"/>\#(section)</w:pPr>"#
                + #"<w:r><w:t>乙</w:t></w:r></w:p><w:p><w:r><w:t>丙</w:t></w:r></w:p>\#(final)"#)
        defer { try? FileManager.default.removeItem(at: url) }
        return try DocxReader.read(from: url)
    }

    private func sectionParagraph(_ document: WordDocument) throws -> Paragraph {
        guard case .paragraph(let paragraph) = document.body.children[1] else {
            throw CocoaError(.featureUnsupported)
        }
        return paragraph
    }

    func testEditingTheParagraphKeepsItsSection() throws {
        var document = try open(landscape)
        defer { document.close() }
        try document.updateParagraph(at: 1, text: "新文字")
        let out = try DocumentXmlFixture.documentXML(of: document)
        XCTAssertTrue(out.contains("新文字"), out)
        XCTAssertTrue(out.contains(#"<w:pPr><w:jc w:val="center"/>\#(landscape)</w:pPr>"#), out)
        XCTAssertTrue(out.contains(final), out)
    }

    /// A rewrite of the whole body (a changed root rules out keeping blocks).
    func testRewritingTheWholeBodyKeepsEverySection() throws {
        var document = try open(landscape)
        defer { document.close() }
        document.documentRootAttributes["xmlns:foo"] = "urn:example:foo"
        try document.updateParagraph(at: 0, text: "新文字")
        let out = try DocumentXmlFixture.documentXML(of: document)
        XCTAssertTrue(out.contains(landscape), out)
        XCTAssertTrue(out.contains(final), out)
    }

    func testTheTypeIsReadAndCanBeChangedAlone() throws {
        let document = try open(landscape)
        defer { var d = document; d.close() }
        var paragraph = try sectionParagraph(document)
        XCTAssertEqual(paragraph.properties.sectionBreak, .continuous)

        paragraph.properties.sectionBreak = .oddPage
        let expected = landscape.replacingOccurrences(of: "continuous", with: "oddPage")
        XCTAssertTrue(paragraph.toXML().contains(expected), paragraph.toXML())
    }

    func testABreakWithoutATypeIsNextPageAndStaysWithoutOne() throws {
        let document = try open(#"<w:sectPr><w:pgSz w:w="16838" w:h="11906"/></w:sectPr>"#)
        defer { var d = document; d.close() }
        let paragraph = try sectionParagraph(document)
        XCTAssertEqual(paragraph.properties.sectionBreak, .nextPage)
        XCTAssertTrue(paragraph.toXML().contains(#"<w:sectPr><w:pgSz w:w="16838" w:h="11906"/></w:sectPr>"#),
                      paragraph.toXML())
    }

    /// A caller that copies the properties to another paragraph without the
    /// break sets `sectionBreak` to nil; the page setup goes with it.
    func testRemovingTheBreakRemovesAllOfIt() throws {
        let document = try open(landscape)
        defer { var d = document; d.close() }
        var paragraph = try sectionParagraph(document)
        paragraph.properties.sectionBreak = nil
        XCTAssertFalse(paragraph.toXML().contains("sectPr"), paragraph.toXML())
        paragraph.properties.sectionBreak = .nextPage
        XCTAssertTrue(paragraph.toXML().contains(#"<w:sectPr><w:type w:val="nextPage"/></w:sectPr>"#),
                      paragraph.toXML())
    }

    func testMergingFormattingKeepsTheSection() throws {
        let document = try open(landscape)
        defer { var d = document; d.close() }
        var paragraph = try sectionParagraph(document)
        var format = ParagraphProperties()
        format.keepNext = true
        paragraph.properties.merge(with: format)
        XCTAssertTrue(paragraph.toXML().contains(landscape), paragraph.toXML())
    }

    /// A tracked format change cannot record that a section was removed.
    func testATrackedFormatChangeKeepsTheSection() throws {
        var document = try open(landscape)
        defer { document.close() }
        document.enableTrackChanges(author: "A")
        var format = ParagraphProperties()
        format.alignment = .right
        _ = try document.applyParagraphPropertiesAsRevision(atParagraph: 1, newProperties: format)
        let xml = try sectionParagraph(document).toXML()
        XCTAssertTrue(xml.contains(landscape + "<w:pPrChange"), xml)
        XCTAssertEqual(xml.components(separatedBy: "<w:sectPr").count, 2, xml)
    }

    /// `<w:sectPr>` is the last child before `<w:pPrChange>`.
    func testTheMarkFormattingComesBeforeTheSection() throws {
        let document = try open(#"<w:rPr><w:b/></w:rPr>"# + landscape)
        defer { var d = document; d.close() }
        let xml = try sectionParagraph(document).toXML()
        XCTAssertTrue(xml.contains("</w:rPr>" + landscape + "</w:pPr>"), xml)
    }
}
