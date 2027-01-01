import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#220: the reader captured raw XML subtrees (OMath
/// above all) with `XMLElement.xmlString`, which writes an empty element as
/// `<w:rFonts …></w:rFonts>`. Whenever such a paragraph was re-serialized,
/// every `<w:rFonts/>`, `<w:i/>`, `<m:ctrlPr/>` … inside the captured subtree
/// came out in the long form. Raw captures now keep empty elements
/// self-closing.
final class Issue220RawCaptureCompactEmptyElementsTests: XCTestCase {

    private static let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    private static let m = "http://schemas.openxmlformats.org/officeDocument/2006/math"

    private static let mathRunProperties =
        #"<w:rPr><w:rFonts w:ascii="Cambria Math" w:eastAsia="DFKai-SB" w:hAnsi="Cambria Math"/><w:i/><w:iCs/></w:rPr>"#

    private static let oMath =
        "<m:oMath><m:sSub><m:sSubPr><m:ctrlPr>\(mathRunProperties)</m:ctrlPr></m:sSubPr>"
        + "<m:e><m:r>\(mathRunProperties)<m:t>x</m:t></m:r></m:e>"
        + "<m:sub><m:r>\(mathRunProperties)<m:t>i</m:t></m:r></m:sub></m:sSub></m:oMath>"

    private func document(body: String) -> String {
        #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"# + "\n"
            + "<w:document xmlns:w=\"\(Self.w)\" xmlns:m=\"\(Self.m)\"><w:body>\(body)</w:body></w:document>"
    }

    private func tempURL(_ name: String) -> URL {
        let url = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue220-\(name)-\(UUID().uuidString)")
        addTeardownBlock { try? FileManager.default.removeItem(at: url) }
        return url
    }

    private func buildDocx(documentXML: String) throws -> URL {
        let staging = tempURL("staging")
        let fm = FileManager.default
        try fm.createDirectory(at: staging.appendingPathComponent("_rels"), withIntermediateDirectories: true)
        try fm.createDirectory(at: staging.appendingPathComponent("word/_rels"), withIntermediateDirectories: true)
        try """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>
        """.write(to: staging.appendingPathComponent("[Content_Types].xml"), atomically: true, encoding: .utf8)
        try """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>
        """.write(to: staging.appendingPathComponent("_rels/.rels"), atomically: true, encoding: .utf8)
        try """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>
        """.write(to: staging.appendingPathComponent("word/_rels/document.xml.rels"), atomically: true, encoding: .utf8)
        try documentXML.write(to: staging.appendingPathComponent("word/document.xml"), atomically: true, encoding: .utf8)
        let url = tempURL("in").appendingPathExtension("docx")
        try ZipHelper.zip(staging, to: url)
        return url
    }

    private func writtenDocumentXML(_ doc: WordDocument) throws -> String {
        let out = tempURL("out").appendingPathExtension("docx")
        try DocxWriter.write(doc, to: out)
        let unzipped = try ZipHelper.unzip(out)
        defer { ZipHelper.cleanup(unzipped) }
        return try String(contentsOf: unzipped.appendingPathComponent("word/document.xml"), encoding: .utf8)
    }

    /// Every element in `xml` that has no content must be written `<x …/>`.
    private func assertNoExpandedEmptyElements(_ xml: String, file: StaticString = #filePath, line: UInt = #line) throws {
        let expanded = try NSRegularExpression(pattern: #"<([A-Za-z0-9]+:[A-Za-z0-9]+)(\s[^<>]*)?></\1>"#)
        let matches = expanded.matches(in: xml, range: NSRange(xml.startIndex..., in: xml))
        let found = matches.prefix(3).compactMap { Range($0.range, in: xml).map { String(xml[$0]) } }
        XCTAssertTrue(matches.isEmpty, "\(matches.count) empty element(s) written in the long form, e.g. \(found)",
                      file: file, line: line)
    }

    // MARK: - Captured raw XML

    func testParagraphLevelOMathIsCapturedWithSelfClosingEmptyElements() throws {
        let url = try buildDocx(documentXML: document(
            body: "<w:p><w:r><w:t>式 </w:t></w:r>\(Self.oMath)</w:p>"))
        let doc = try DocxReader.read(from: url)
        guard case .paragraph(let paragraph) = doc.body.children[0] else { return XCTFail("expected paragraph") }
        let math = try XCTUnwrap(paragraph.unrecognizedChildren.first { $0.name == "oMath" })
        try assertNoExpandedEmptyElements(math.rawXML)
        XCTAssertTrue(math.rawXML.contains(Self.mathRunProperties), math.rawXML)
    }

    func testOMathInsideARunIsCapturedWithSelfClosingEmptyElements() throws {
        let url = try buildDocx(documentXML: document(body: "<w:p><w:r>\(Self.oMath)</w:r></w:p>"))
        let doc = try DocxReader.read(from: url)
        guard case .paragraph(let paragraph) = doc.body.children[0] else { return XCTFail("expected paragraph") }
        let raw = try XCTUnwrap(paragraph.runs.compactMap(\.rawXML).first { $0.contains("oMath") })
        try assertNoExpandedEmptyElements(raw)
        XCTAssertTrue(raw.contains(Self.mathRunProperties), raw)
    }

    // MARK: - Text of the captured math

    /// The library reads the text of a formula from the captured XML, so an
    /// empty slot must read as empty in the self-closing form too: once for
    /// math beside the runs, once for math inside a run.
    func testDisplayTextOfMathWithEmptySlots() throws {
        let sum = #"<m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide m:val="1"/><m:supHide m:val="1"/></m:naryPr><m:sub/><m:sup/>"#
            + "<m:e><m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub></m:e></m:nary></m:oMath>"
        let cubeRoot = "<m:oMath><m:rad><m:deg><m:r><m:t>3</m:t></m:r></m:deg><m:e>"
            + #"<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad></m:e></m:rad></m:oMath>"#
        let url = try buildDocx(documentXML: document(
            body: "<w:p><w:r><w:t>和</w:t></w:r>\(sum)</w:p><w:p><w:r><w:t>根</w:t></w:r><w:r>\(cubeRoot)</w:r></w:p>"))
        let doc = try DocxReader.read(from: url)
        let texts = doc.body.children.compactMap { child -> String? in
            guard case .paragraph(let paragraph) = child else { return nil }
            return paragraph.flattenedDisplayText()
        }
        XCTAssertEqual(texts, ["和∑xi", "根3x"])
    }

    // MARK: - Written document

    /// The reported symptom: a paragraph holding OMath is re-serialized (here
    /// because a run was added to it) and its math comes out with
    /// `<w:rFonts …></w:rFonts>`.
    func testEditedParagraphWritesMathWithSelfClosingEmptyElements() throws {
        let url = try buildDocx(documentXML: document(
            body: "<w:p><w:r><w:t>式 </w:t></w:r>\(Self.oMath)</w:p><w:p><w:r><w:t>後</w:t></w:r></w:p>"))
        var doc = try DocxReader.read(from: url)
        guard case .paragraph(var paragraph) = doc.body.children[0] else { return XCTFail("expected paragraph") }
        paragraph.runs[0].text = "算式 "
        doc.body.children[0] = .paragraph(paragraph)
        doc.modifiedParts.insert("word/document.xml")

        let xml = try writtenDocumentXML(doc)
        XCTAssertTrue(xml.contains("算式 "), "the edit must be written: \(xml)")
        XCTAssertTrue(xml.contains("<m:oMath"), xml)
        try assertNoExpandedEmptyElements(xml)
        XCTAssertEqual(xml.components(separatedBy: Self.mathRunProperties).count - 1, 3,
                       "all three math rPr blocks keep the source form: \(xml)")
    }

    /// Other raw carriers on the same code path: a smart tag, a tracked
    /// insertion wrapper whose child is not a plain run, an inline content
    /// control's content, and a block-level content control's content.
    func testOtherRawCarriersKeepEmptyElementsSelfClosing() throws {
        let body = "<w:p><w:r><w:t>甲</w:t></w:r>"
            + #"<w:smartTag w:uri="urn:x" w:element="e"><w:r><w:rPr><w:b/><w:rFonts w:ascii="Arial"/></w:rPr><w:t>乙</w:t></w:r></w:smartTag>"#
            + #"<w:ins w:id="1" w:author="a"><w:smartTag w:uri="urn:x" w:element="f"><w:r><w:rPr><w:u w:val="single"/><w:strike/></w:rPr><w:t>丁</w:t></w:r></w:smartTag></w:ins>"#
            + #"<w:sdt><w:sdtPr><w:id w:val="8"/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:caps/><w:vanish/></w:rPr><w:t>戊</w:t></w:r></w:sdtContent></w:sdt>"#
            + "</w:p>"
            + #"<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent><w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>丙</w:t></w:r></w:p></w:sdtContent></w:sdt>"#
        let url = try buildDocx(documentXML: document(body: body))
        var doc = try DocxReader.read(from: url)
        guard case .paragraph(var paragraph) = doc.body.children[0] else { return XCTFail("expected paragraph") }
        try assertNoExpandedEmptyElements(try XCTUnwrap(paragraph.smartTags.first).rawXML)
        try assertNoExpandedEmptyElements(try XCTUnwrap(paragraph.contentControls.first).content)
        paragraph.runs[0].text = "甲甲"
        doc.body.children[0] = .paragraph(paragraph)
        doc.modifiedParts.insert("word/document.xml")

        let xml = try writtenDocumentXML(doc)
        XCTAssertTrue(xml.contains("甲甲"), xml)
        XCTAssertTrue(xml.contains(#"<w:rPr><w:b/><w:rFonts w:ascii="Arial"/></w:rPr>"#), xml)
        XCTAssertTrue(xml.contains(#"<w:rPr><w:u w:val="single"/><w:strike/></w:rPr>"#), xml)
        XCTAssertTrue(xml.contains("丁"), xml)
        XCTAssertTrue(xml.contains(#"<w:rPr><w:caps/><w:vanish/></w:rPr>"#), xml)
        try assertNoExpandedEmptyElements(xml)
    }

    /// An element that has content is untouched (here text with an inner
    /// space under `xml:space="preserve"`). Whitespace-only text is not
    /// covered: whether Foundation keeps it differs between platforms.
    func testNonEmptyElementsAreUnchanged() throws {
        let url = try buildDocx(documentXML: document(
            body: #"<w:p><w:smartTag w:uri="urn:x" w:element="e"><w:r><w:t xml:space="preserve">a b</w:t></w:r></w:smartTag></w:p>"#))
        let doc = try DocxReader.read(from: url)
        guard case .paragraph(let paragraph) = doc.body.children[0] else { return XCTFail("expected paragraph") }
        let raw = try XCTUnwrap(paragraph.smartTags.first).rawXML
        XCTAssertTrue(raw.contains(#"<w:t xml:space="preserve">a b</w:t>"#), raw)
    }
}
