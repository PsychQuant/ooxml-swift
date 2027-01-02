import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#249 — editing one cell writes the whole table from
/// the typed model, and what the reader lost in the other cells was lost in
/// the file. Each test edits row 0 and looks at the content of row 1.
final class Issue249EditedTableTests: XCTestCase {

    private func table(_ cell: String) -> String {
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid>"
            + "<w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>第一列</w:t></w:r></w:p></w:tc></w:tr>"
            + "<w:tr><w:tc><w:tcPr/>\(cell)</w:tc></w:tr></w:tbl>"
    }

    private func afterEditingTheOtherRow(_ cell: String, file: StaticString = #filePath, line: UInt = #line) throws -> String {
        let xml = try BodyFixture.edited(body: table(cell) + "<w:p/>") { document in
            try document.updateCell(tableIndex: 0, row: 0, col: 0, text: "新值")
        }
        XCTAssertTrue(xml.contains("新值"), "the edit must be saved", file: file, line: line)
        return xml
    }

    private let equation = "<w:p><w:r><w:t>欄位甲</w:t></w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>"
    private let spaced = #"<w:p><w:r><w:t>甲</w:t></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r><w:r><w:t>乙</w:t></w:r></w:p>"#
    private let space = #"<w:t xml:space="preserve"> </w:t>"#

    private func textBox(_ paragraph: String) -> String {
        let text = "<w:txbxContent>\(paragraph)</w:txbxContent>"
        return "<w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"wps\"><w:drawing><wp:inline><wp:extent cx=\"914400\" cy=\"457200\"/>"
            + "<wp:docPr id=\"1\" name=\"TextBox 1\"/><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\">"
            + "<wps:wsp><wps:spPr/><wps:txbx>\(text)</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>"
            + "<mc:Fallback><w:pict><v:shape id=\"s1\"><v:textbox>\(text)</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>"
    }

    // MARK: - Shape 1: an equation in a text box

    func testATextBoxWithAnEquationStays() throws {
        let cell = textBox(equation)
        XCTAssertTrue(try afterEditingTheOtherRow(cell).contains(cell))
    }

    func testAVMLTextBoxWithAnEquationStays() throws {
        let cell = "<w:p><w:r><w:rPr><w:b/></w:rPr><w:pict><v:shape id=\"s1\"><v:textbox><w:txbxContent>"
            + equation + "</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"
        XCTAssertTrue(try afterEditingTheOtherRow(cell).contains(cell))
    }

    /// An equation that is a child of its run reads as before.
    func testAnEquationDirectlyInARunIsStillTyped() throws {
        let source = try BodyFixture.makeDocx(body: "<w:p><w:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:r></w:p>")
        defer { try? FileManager.default.removeItem(at: source) }
        let document = try readAutoClosing(from: source)
        guard case .paragraph(let paragraph)? = document.body.children.first else { return XCTFail("no paragraph") }
        XCTAssertEqual(paragraph.runs.first?.semantic?.type, SemanticAnnotation.ommlFormula.type)
        XCTAssertEqual(paragraph.runs.first?.rawXML?.contains("<m:oMath"), true)
    }

    // MARK: - Shapes 2a and 4: whitespace next to and inside raw XML

    func testWhitespaceAfterAContentControlStays() throws {
        let control = "<w:sdt><w:sdtPr><w:id w:val=\"101\"/></w:sdtPr><w:sdtContent><w:r>\(space)</w:r><w:r><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>"
        let xml = try afterEditingTheOtherRow("<w:p>\(control)<w:r>\(space)</w:r><w:r><w:t>乙</w:t></w:r></w:p>")
        XCTAssertEqual(xml.components(separatedBy: space).count - 1, 2, xml)
    }

    func testWhitespaceInsideATextBoxStays() throws {
        let cell = textBox(spaced)
        XCTAssertTrue(try afterEditingTheOtherRow(cell).contains(cell))
    }

    func testWhitespaceInsideAMixedRevisionStays() throws {
        for (tag, text) in [("ins", "t"), ("del", "delText")] {
            let cell = "<w:p><w:\(tag) w:id=\"7\" w:author=\"T\" w:date=\"2026-01-01T00:00:00Z\"><w:bookmarkStart w:id=\"3\" w:name=\"m\"/>"
                + "<w:r><w:\(text) xml:space=\"preserve\"> </w:\(text)></w:r><w:r><w:\(text)>乙</w:\(text)></w:r>"
                + "<w:bookmarkEnd w:id=\"3\"/></w:\(tag)></w:p>"
            let xml = try afterEditingTheOtherRow(cell)
            XCTAssertTrue(xml.contains("<w:\(text) xml:space=\"preserve\"> </w:\(text)>"), xml)
        }
    }

    /// Text elements the reader does not number: a space in an equation, and
    /// whitespace other than U+0020.
    func testWhitespaceInsideAnEquationAndATabStay() throws {
        let cell = "<w:p><m:oMath><m:r><m:t xml:space=\"preserve\"> </m:t></m:r><m:r><m:t>x</m:t></m:r></m:oMath></w:p>"
            + "<w:p><w:smartTag w:element=\"e\"><w:r><w:t xml:space=\"preserve\">\t\u{3000}</w:t></w:r></w:smartTag></w:p>"
        let xml = try afterEditingTheOtherRow(cell)
        XCTAssertTrue(xml.contains("<m:t xml:space=\"preserve\"> </m:t>"), xml)
        XCTAssertTrue(xml.contains("<w:t xml:space=\"preserve\">\t\u{3000}</w:t>"), xml)
    }

    /// The attribute in single quotes, which the text scan does not recognise.
    func testWhitespaceIsKeptHoweverTheAttributeIsQuoted() throws {
        let source = try BodyFixture.makeDocx(body: "<w:p><w:r><w:t xml:space='preserve'> </w:t></w:r><w:r><w:t>乙</w:t></w:r></w:p>")
        defer { try? FileManager.default.removeItem(at: source) }
        let document = try readAutoClosing(from: source)
        guard case .paragraph(let paragraph)? = document.body.children.first else { return XCTFail("no paragraph") }
        XCTAssertEqual(paragraph.runs.map(\.text), [" ", "乙"])
    }

    /// What macOS does when it parses, done by hand: Foundation on Linux keeps
    /// these texts, so the tests above cannot fail there.
    func testDroppedTextIsPutBackIntoTheParsedDocument() throws {
        let source = #"<r xmlns:w="urn:w" xmlns:m="urn:m"><w:t xml:space="preserve"> </w:t><w:b><m:t xml:space="preserve">&#9;</m:t>"#
            + #"<w:t xml:space="preserve">a </w:t></w:b><w:t>x</w:t><w:t xml:space="preserve"/><w:delText xml:space="preserve">  </w:delText></r>"#
        let dropped = source.replacingOccurrences(of: #""> </w:t>"#, with: #""></w:t>"#)
            .replacingOccurrences(of: "&#9;", with: "")
            .replacingOccurrences(of: ">  </w:delText>", with: "></w:delText>")
        let root = try XCTUnwrap(XMLDocument(xmlString: dropped, options: []).rootElement())
        WhitespaceOverlay.restorePreservedText(in: root, from: try XmlTreeReader.parse(Data(source.utf8)).root)
        let xml = root.xmlString(options: .nodeCompactEmptyElement)
        for kept in [#"<w:t xml:space="preserve"> </w:t>"#, "<m:t xml:space=\"preserve\">\t</m:t>",
                     #"<w:t xml:space="preserve">a </w:t>"#, #"<w:delText xml:space="preserve">  </w:delText>"#,
                     #"<w:t xml:space="preserve"/>"#, "<w:t>x</w:t>"] {
            XCTAssertTrue(xml.contains(kept), "\(kept) in \(xml)")
        }
    }

    /// Where the two do not match, nothing is written into the wrong element.
    func testADocumentThatDoesNotMatchItsSourceIsLeftAlone() throws {
        let source = #"<r xmlns:w="urn:w"><w:a/><w:t xml:space="preserve"> </w:t></r>"#
        let root = try XCTUnwrap(XMLDocument(
            xmlString: #"<r xmlns:w="urn:w"><w:t xml:space="preserve"/></r>"#, options: []).rootElement())
        WhitespaceOverlay.restorePreservedText(in: root, from: try XmlTreeReader.parse(Data(source.utf8)).root)
        XCTAssertEqual(root.stringValue, "")
    }

    /// The same raw XML in a block that is edited itself, outside a table.
    func testAParagraphEditKeepsTheWhitespaceOfItsRawParts() throws {
        let box = textBox(spaced)
        let xml = try BodyFixture.edited(body: box) { document in
            try document.applyStyle(at: 0, style: "Title")
        }
        XCTAssertTrue(xml.contains("w:pStyle"), xml)
        XCTAssertEqual(xml.components(separatedBy: space).count - 1, 2, xml)
    }
}
