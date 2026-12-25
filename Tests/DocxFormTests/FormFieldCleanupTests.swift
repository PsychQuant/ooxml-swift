// FormFieldCleanupTests.swift — which empty paragraphs the cleanup of a
// field's cell removes: numbering that comes from the style (macdoc#260) and
// structures inside a paragraph (macdoc#261).

import XCTest
@testable import DocxForm

final class FormFieldCleanupTests: XCTestCase {
    private let field = TestXML.paragraph("0000F001", TestXML.run("值", rPr: "<w:rPr><w:sz w:val=\"24\"/></w:rPr>"))

    private func styles(_ content: String) -> [UInt8] {
        Array("<w:styles xmlns:w=\"x\">\(content)</w:styles>".utf8)
    }

    private func style(_ id: String, numId: String? = nil, basedOn: String? = nil, attributes: String = "") -> String {
        "<w:style w:type=\"paragraph\"\(attributes) w:styleId=\"\(id)\">" + (basedOn.map { "<w:basedOn w:val=\"\($0)\"/>" } ?? "")
            + (numId.map { "<w:pPr><w:numPr><w:numId w:val=\"\($0)\"/></w:numPr></w:pPr>" } ?? "") + "</w:style>"
    }

    /// Whether the empty paragraph next to the field survives the cleanup.
    private func keeps(_ pPr: String, _ stylesXML: [UInt8]?) throws -> Bool {
        let empty = TestXML.paragraph("0000E001", pPr: pPr.isEmpty ? "" : "<w:pPr>\(pPr)</w:pPr>")
        let out = try FormPlan(fields: ["0000F001"])
            .apply(toDocumentXML: TestXML.document(TestXML.table([TestXML.cell(field + empty)])), stylesXML: stylesXML)
        XCTAssertEqual(out.skippedCleanups, [])
        return TestXML.string(out.documentXML).contains("0000E001")
    }

    private func named(_ id: String) -> String { "<w:pStyle w:val=\"\(id)\"/>" }

    // MARK: Numbering from the style (macdoc#260)

    func testNumberingFromTheStyleChainKeepsTheParagraph() throws {
        let part = styles(style("L1", numId: "1") + style("L2", basedOn: "L1") + style("L3", basedOn: "L2")
            + style("Off", numId: "0", basedOn: "L1") + style("Plain") + style("Plain2", basedOn: "Plain"))
        for id in ["L1", "L2", "L3"] { XCTAssertTrue(try keeps(named(id), part), id) }
        for id in ["Off", "Plain", "Plain2", "Missing"] { XCTAssertFalse(try keeps(named(id), part), id) }
        XCTAssertFalse(try keeps("", part))
    }

    func testTheParagraphsOwnNumberingWinsOverTheStyle() throws {
        let part = styles(style("L1", numId: "1"))
        XCTAssertFalse(try keeps(named("L1") + "<w:numPr><w:numId w:val=\"0\"/></w:numPr>", part))
        XCTAssertFalse(try keeps(named("L1") + "<w:numPr><w:numId w:val=\"0\"/></w:numPr>", nil))
        XCTAssertTrue(try keeps(named("Plain") + "<w:numPr><w:numId w:val=\"2\"/></w:numPr>", part))
    }

    /// The default paragraph style applies to a paragraph that names none, or one that is not there.
    func testNumberingOfTheDefaultStyle() throws {
        for flag in ["1", "true", "on"] {
            let part = styles(style("Normal", numId: "1", attributes: " w:default=\"\(flag)\"") + style("Plain"))
            XCTAssertTrue(try keeps("", part), flag)
            XCTAssertTrue(try keeps(named("Missing"), part), flag)
            XCTAssertFalse(try keeps(named("Plain"), part), flag)
        }
        XCTAssertFalse(try keeps("", styles(style("Normal", numId: "1", attributes: " w:default=\"0\""))))
    }

    func testOnlyParagraphStylesCount() throws {
        let character = "<w:style w:type=\"character\" w:styleId=\"C\"><w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr></w:pPr></w:style>"
        XCTAssertFalse(try keeps(named("C"), styles(character)))
    }

    func testAStyleChainThatLoopsEnds() throws {
        XCTAssertFalse(try keeps(named("A"), styles(style("A", basedOn: "B") + style("B", basedOn: "A"))))
        XCTAssertFalse(try keeps(named("A"), styles(style("A", basedOn: "A"))))
    }

    /// Without the part, or with one that cannot be read, a named style may number the paragraph.
    func testWithoutAReadableStylesPartANamedStyleKeepsTheParagraph() throws {
        let unreadable = [Array("<w:styles xmlns:w=\"x\">".utf8), Array("<w:styles xmlns:w=\"x\" xmlns:w=\"x\"/>".utf8)]
        for part in [nil] + unreadable.map(Optional.some) {
            XCTAssertTrue(try keeps(named("Plain"), part))
            XCTAssertFalse(try keeps("", part))
        }
        XCTAssertFalse(try keeps(named("Plain"), styles("")), "an empty styles part says there is no numbering")
    }

    // MARK: Structures inside a paragraph (macdoc#261)

    private func clean(_ cell: String) throws -> (xml: String, skips: [CleanupSkip]) {
        let out = try FormPlan(fields: ["0000F001"])
            .apply(toDocumentXML: TestXML.document(TestXML.table([TestXML.cell(cell + TestXML.paragraph("0000E001"))])))
        return (TestXML.string(out.documentXML), out.skippedCleanups)
    }

    func testStructuresInsideAParagraphDoNotStopTheCleanup() throws {
        let inline = [
            "<w:sdt><w:sdtPr/><w:sdtContent>" + TestXML.run("選") + "</w:sdtContent></w:sdt>",
            "<w:customXml w:element=\"x\">" + TestXML.run("c") + "</w:customXml>",
            "<w:r><w:pict><w:txbxContent>" + TestXML.table([TestXML.cell(TestXML.paragraph("0000A003"))])
                + TestXML.paragraph(nil) + "</w:txbxContent></w:pict></w:r>",
        ]
        for content in inline {
            let own = TestXML.paragraph("0000F001", TestXML.run("值", rPr: "<w:rPr><w:sz w:val=\"24\"/></w:rPr>") + content)
            for cell in [own, field + TestXML.paragraph("0000A002", content)] {
                let out = try clean(cell)
                XCTAssertFalse(out.xml.contains("0000E001"), content)
                XCTAssertEqual(out.skips, [], content)
            }
        }
    }

    func testOnlyTheBlockLevelStructuresAreNamed() throws {
        let inline = TestXML.paragraph("0000A002", "<w:sdt><w:sdtContent>" + TestXML.run("選") + "</w:sdtContent></w:sdt>")
        let out = try clean(field + inline + TestXML.table([TestXML.cell(TestXML.paragraph(nil))]))
        XCTAssertTrue(out.xml.contains("0000E001"))
        XCTAssertEqual(out.skips, [CleanupSkip(paragraphId: "0000F001", reasons: [.nestedTable])])
    }
}
