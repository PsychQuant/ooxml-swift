#if canImport(FoundationXML)
import FoundationXML
#endif
import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#200: `<w:sectPr>` children come out in
/// `EG_SectPrContents` order.
///
/// PsychQuant/ooxml-swift#307: changing one layout setting keeps every other
/// child of the source `<w:sectPr>` as it was. The rewrite used to write only
/// what the typed fields hold, so text direction, paper source, footnote
/// numbering and a start page without a number format vanished without notice.
final class Issue200_307SectPrRewriteTests: XCTestCase {

    private let pageSetup = #"<w:pgSz w:w="11906" w:h="16838" w:code="9"/>"#
        + #"<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>"#

    private func section(_ children: String) throws -> SectionProperties {
        let xml = #"<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#
            + #" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
            + #" xmlns:x="urn:example:x"><w:sectPr>\#(children)</w:sectPr></w:body>"#
        let root = try XCTUnwrap(try XMLDocument(xmlString: xml).rootElement())
        return DocxReader.parseSectionProperties(try XCTUnwrap(root.elements(forName: "w:sectPr").first))
    }

    private func childNames(_ xml: String) throws -> [String] {
        let wrapped = #"<w:r xmlns:w="urn:w" xmlns:r="urn:r" xmlns:x="urn:example:x">\#(xml)</w:r>"#
        let root = try XCTUnwrap(try XMLDocument(xmlString: wrapped).rootElement())
        let sectPr = try XCTUnwrap(root.elements(forName: "w:sectPr").first)
        return (sectPr.children ?? []).compactMap { $0.name }
    }

    // MARK: - #200

    func testEveryModelledChildComesOutInSchemaOrder() throws {
        var props = SectionProperties()
        props.headerReference = "rId5"
        props.footerReference = "rId6"
        props.sectionBreakType = .continuous
        props.pageBorders = PageBorders(top: PageBorderSide(style: "single", size: 4, color: "auto", space: 24))
        props.lineNumbers = LineNumbers(countBy: 5)
        props.pageNumberFormat = .lowerRoman
        props.columns = 2
        props.verticalAlignment = .center
        props.titlePageDistinct = true

        XCTAssertEqual(try childNames(props.toXML()), [
            "w:headerReference", "w:footerReference", "w:type", "w:pgSz", "w:pgMar", "w:pgBorders",
            "w:lnNumType", "w:pgNumType", "w:cols", "w:vAlign", "w:titlePg", "w:docGrid",
        ])
    }

    /// Files written before the fix have the three in the wrong order.
    func testAWrongSourceOrderIsCorrectedOnTheNextRewrite() throws {
        let props = try section(pageSetup
            + #"<w:pgNumType w:fmt="decimal"/><w:cols w:num="2" w:space="425"/><w:lnNumType w:countBy="1"/>"#)
        XCTAssertEqual(try childNames(props.toXML()), ["w:pgSz", "w:pgMar", "w:lnNumType", "w:pgNumType", "w:cols"])
    }

    // MARK: - #307

    private let everything = #"<w:headerReference w:type="even" r:id="rId8"/><w:footerReference w:type="even" r:id="rId9"/>"#
        + #"<w:headerReference w:type="first" r:id="rId10"/>"#
        + #"<w:footnotePr><w:numFmt w:val="lowerRoman"/><w:numRestart w:val="eachPage"/></w:footnotePr>"#
        + #"<w:endnotePr><w:numFmt w:val="decimal"/></w:endnotePr><w:type w:val="nextColumn"/>"#
        + #"<w:pgSz w:w="11906" w:h="16838" w:code="9"/>"#
        + #"<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="851" w:footer="992" w:gutter="0"/>"#
        + #"<w:paperSrc w:first="7" w:other="7"/><w:lnNumType w:countBy="5" w:distance="360"/><w:pgNumType w:start="3"/>"#
        + #"<w:cols w:space="425"/><w:formProt w:val="0"/><w:noEndnote/><w:titlePg w:val="0"/>"#
        + #"<w:textDirection w:val="tbRl"/><w:bidi/><w:rtlGutter/><w:docGrid w:type="lines" w:linePitch="360"/>"#

    func testAnUnchangedSectionIsWrittenAsItWas() throws {
        XCTAssertEqual(try section(everything).toXML(), "<w:sectPr>\(everything)</w:sectPr>")
    }

    /// No `<w:cols>` or `<w:docGrid>` appears where the source has none.
    func testNothingIsAddedToAnUnchangedSection() throws {
        XCTAssertEqual(try section(pageSetup).toXML(), "<w:sectPr>\(pageSetup)</w:sectPr>")
    }

    func testChangingOneSettingLeavesTheOthersAsTheyWere() throws {
        var props = try section(everything)
        props.pageMargins.left = 1440
        props.verticalAlignment = .center
        props.headerReference = "rId20"
        let expected = everything
            .replacingOccurrences(of: #"w:left="1800""#, with: #"w:left="1440""#)
            .replacingOccurrences(of: "<w:noEndnote/>", with: #"<w:vAlign w:val="center"/><w:noEndnote/>"#)
            .replacingOccurrences(of: "<w:footnotePr>",
                                  with: #"<w:headerReference w:type="default" r:id="rId20"/><w:footnotePr>"#)
        XCTAssertEqual(props.toXML(), "<w:sectPr>\(expected)</w:sectPr>")
    }

    func testASettingCanBeRemoved() throws {
        var props = try section(everything)
        props.pageNumberStartValue = nil
        props.headerReferences.firstRef = nil
        let xml = props.toXML()
        XCTAssertFalse(xml.contains("pgNumType"), xml)
        XCTAssertFalse(xml.contains("rId10"), xml)
        XCTAssertTrue(xml.contains("rId8"), xml)
    }

    /// `<w:titlePg w:val="0"/>` is off, and an absent `w:restart` means
    /// "newPage". Read as their opposites, setting them would change nothing.
    func testSettingsWhoseSourceFormIsOffOrDefaultCanBeChanged() throws {
        var props = try section(everything)
        XCTAssertFalse(props.titlePageDistinct)
        XCTAssertEqual(props.lineNumbers?.restart, .newPage)
        props.titlePageDistinct = true
        props.lineNumbers?.restart = .continuous
        XCTAssertTrue(props.toXML().contains("<w:titlePg/>"), props.toXML())
        XCTAssertTrue(props.toXML().contains(#"w:restart="continuous""#), props.toXML())
    }

    func testAStartPageWithoutAFormatIsWritten() {
        var props = SectionProperties()
        props.pageNumberStartValue = 3
        XCTAssertTrue(props.toXML().contains(#"<w:pgNumType w:start="3"/>"#), props.toXML())
    }

    /// An element outside the schema stays after the child it followed.
    func testAnElementFromAnotherNamespaceKeepsItsPlace() throws {
        var props = try section(pageSetup + #"<x:mark x:v="1"/><w:cols w:space="425"/>"#)
        props.lineNumbers = LineNumbers(countBy: 1)
        XCTAssertEqual(try childNames(props.toXML()), ["w:pgSz", "w:pgMar", "x:mark", "w:lnNumType", "w:cols"])
    }

    func testSectionsThatDifferOnlyInAnUnmodelledChildAreNotEqual() throws {
        XCTAssertNotEqual(try section(pageSetup), try section(pageSetup + "<w:bidi/>"))
        XCTAssertEqual(try section(pageSetup + "<w:bidi/>"), try section(pageSetup + "<w:bidi/>"))
    }

    // MARK: - In a document

    func testAddingAHeaderKeepsTheLayoutSettingsOfTheSource() throws {
        let settings = #"<w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr>"# + pageSetup
            + #"<w:paperSrc w:first="7" w:other="7"/><w:pgNumType w:start="3"/><w:cols w:space="425"/>"#
            + #"<w:textDirection w:val="tbRl"/><w:bidi/><w:rtlGutter/><w:docGrid w:type="lines" w:linePitch="360"/>"#
        let url = try DocumentXmlFixture.write(
            "<w:p><w:r><w:t>甲</w:t></w:r></w:p><w:sectPr>\(settings)</w:sectPr>")
        defer { try? FileManager.default.removeItem(at: url) }

        var document = try DocxReader.read(from: url)
        defer { document.close() }
        let header = document.addHeader(text: "頁首")
        let out = try DocumentXmlFixture.documentXML(of: document)

        XCTAssertTrue(out.contains(
            #"<w:sectPr><w:headerReference w:type="default" r:id="\#(header.id)"/>\#(settings)</w:sectPr>"#), out)
    }

    /// A prefix declared on `<w:sectPr>` or above it, not on the root, goes
    /// with the children that are kept as they were.
    func testAKeptChildKeepsTheNamespaceItUses() throws {
        let local = #"<w:sectPr xmlns:q="urn:example:q" xmlns:unused="urn:example:u"><w:pgSz w:w="111" w:h="222" q:a="1"/></w:sectPr>"#
        let inherited = #"<w:p xmlns:v2="urn:example:v2"><w:pPr><w:sectPr><w:pgSz w:w="333" w:h="444" v2:a="1"/></w:sectPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#
        let url = try DocumentXmlFixture.write(inherited + local)
        var document = try readAutoClosing(from: url)
        try document.updateParagraph(at: 0, text: "y")
        try document.setTitlePageDistinct(sectionIndex: 0, enabled: true)
        let out = try DocumentXmlFixture.documentXML(of: document)
        XCTAssertTrue(out.contains(#"<w:sectPr xmlns:q="urn:example:q"><w:pgSz w:w="111" w:h="222" q:a="1"/><w:titlePg/></w:sectPr>"#), out)
        XCTAssertTrue(out.contains(#"<w:sectPr xmlns:v2="urn:example:v2"><w:pgSz w:w="333" w:h="444" v2:a="1"/></w:sectPr>"#), out)
        XCTAssertEqual(BodySurgery.unboundPrefixes(try XmlTreeReader.parse(Data(out.utf8)).root, scope: []), [])
    }
}
