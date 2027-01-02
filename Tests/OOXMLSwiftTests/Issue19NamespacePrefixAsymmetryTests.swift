import XCTest
@testable import OOXMLSwift

/// Regression coverage for PsychQuant/ooxml-swift#19.
///
/// `parseRun` looks up `rPr` by namespace URI, while its raw-child skip list
/// matches by `localName` only. This pins the documented malformed-input
/// policy: a foreign-namespace `<x:rPr>` lookalike is silently dropped, not
/// parsed as WordprocessingML run properties and not preserved as raw XML.
/// Another prefix bound to the WordprocessingML namespace is not a lookalike:
/// the part reads like one with the prefix `w`.
final class Issue19NamespacePrefixAsymmetryTests: XCTestCase {

    func testForeignNamespaceRPrLookalikeIsDocumentedSilentDrop() throws {
        // `<w:b/>` inside the lookalike: `b` is looked up by namespace URI
        // too, so with only `<x:b/>` the bold check below would hold even if
        // the container were parsed.
        let element = try XMLElement(xmlString: """
        <w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
             xmlns:x="urn:foreign">
          <x:rPr>
            <x:b/>
            <w:b/>
          </x:rPr>
          <w:t>body</w:t>
          <x:custom>keep me</x:custom>
        </w:r>
        """)

        let run = try DocxReader.parseRun(
            from: element,
            relationships: RelationshipsCollection()
        )

        XCTAssertEqual(run.text, "body")
        XCTAssertFalse(run.properties.bold, "foreign-namespace rPr must not be parsed as OOXML run properties")

        let rawElements = run.rawElements ?? []
        let rawNames = rawElements.map(\.name)
        XCTAssertFalse(rawNames.contains("rPr"), "foreign-namespace rPr is intentionally skipped by localName allowlist")
        XCTAssertEqual(rawNames, ["custom"], "unrelated foreign children should still be preserved as rawElements")
        XCTAssertEqual(rawElements.first?.xml.contains("<x:custom>keep me</x:custom>"), true)
    }

    private let content = """
    <w:p><w:pPr><w:jc w:val="center"/><w:spacing w:after="120"/></w:pPr>\
    <w:r><w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="36"/></w:rPr><w:t>甲</w:t></w:r>\
    <w:r><w:tab/><w:t xml:space="preserve"> </w:t></w:r></w:p>\
    <w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>\
    <w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>格</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>
    """

    /// The same document with `w` bound to another prefix.
    private func read(prefix: String, content: String? = nil) throws -> WordDocument {
        let url = try BodyFixture.makeDocx(body: content ?? self.content)
        addTeardownBlock { try? FileManager.default.removeItem(at: url) }
        if prefix != "w" {
            let xml = String(decoding: try CorpusFixtureBuilder.readPart("word/document.xml", from: url), as: UTF8.self)
                .replacingOccurrences(of: "<w:", with: "<\(prefix):")
                .replacingOccurrences(of: "</w:", with: "</\(prefix):")
                .replacingOccurrences(of: " w:", with: " \(prefix):")
                .replacingOccurrences(of: "xmlns:w=", with: "xmlns:\(prefix)=")
            try replacePart("word/document.xml", with: xml, in: url)
        }
        return try readAutoClosing(from: url)
    }

    func testAnotherPrefixForWordprocessingMLReadsTheSame() throws {
        let expected = try read(prefix: "w")
        let actual = try read(prefix: "ns0")
        XCTAssertEqual(actual.body.children, expected.body.children)
        guard case .paragraph(let paragraph)? = actual.body.children.first else { return XCTFail("no paragraph") }
        XCTAssertEqual(paragraph.properties.alignment, .center)
        XCTAssertEqual(paragraph.runs.first?.properties.fontSize, 36)
    }

    /// A rewritten paragraph keeps its formatting, and the part its own prefix.
    func testEditingAPartWithAnotherPrefix() throws {
        var document = try read(prefix: "ns0")
        try document.applyStyle(at: 0, style: "Title")
        let xml = try BodyFixture.savedDocumentXML(document)
        XCTAssertTrue(xml.contains("<ns0:tbl>"), "an untouched block keeps its bytes: \(xml)")
        for kept in ["w:val=\"center\"", "w:val=\"FF0000\"", "<w:sz w:val=\"36\"/>", "<w:pStyle w:val=\"Title\"/>"] {
            XCTAssertTrue(xml.contains(kept), "\(kept) in \(xml)")
        }
        // Asked of the document: on macOS a `//` path fails on an element whose
        // document is gone.
        let saved = try XMLDocument(xmlString: xml, options: [])
        let paragraphs = try saved.nodes(forXPath: "//*[local-name()='p']").compactMap { $0 as? XMLElement }
        XCTAssertEqual(paragraphs.count, 3)
        XCTAssertEqual(Set(paragraphs.map(\.uri)), ["http://schemas.openxmlformats.org/wordprocessingml/2006/main"])
    }

    /// The blocks are paired with their source nodes, and the change records
    /// counted, by namespace: a bookmark between the paragraphs used to make a
    /// save rewrite the whole body, and accepting everything left
    /// `tblGridChange` in the file and said nothing was left.
    func testBookmarksAndChangeRecordsUnderAnotherPrefix() throws {
        let table = #"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:tblGridChange w:id="9"><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid></w:tblGridChange></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#
        let body = #"<w:bookmarkStart w:id="3" w:name="m"/><w:p><w:r><w:t>甲</w:t></w:r></w:p><w:bookmarkEnd w:id="3"/>"# + table + "<w:p/>"
        let kept = table.replacingOccurrences(of: "w:", with: "ns0:").replacingOccurrences(of: "ns0:ns0:", with: "ns0:")
            .replacingOccurrences(of: " ns0:ns0=", with: " ns0:w=")

        var edited = try read(prefix: "ns0", content: body)
        try edited.applyStyle(at: 0, style: "Title")
        let xml = try BodyFixture.savedDocumentXML(edited)
        XCTAssertTrue(xml.contains(kept), "an untouched block keeps its bytes: \(xml)")
        XCTAssertTrue(xml.contains(#"<ns0:bookmarkEnd ns0:id="3"/>"#), xml)

        edited.resyncBodyFromDocumentTree()
        XCTAssertEqual(edited.body.children.count, 5)

        var accepted = try read(prefix: "ns0", content: body)
        XCTAssertEqual(accepted.revisionMarkupCounts(), ["tblGridChange": 1])
        try accepted.tryAcceptAllRevisions()
        XCTAssertFalse(try BodyFixture.savedDocumentXML(accepted).contains("tblGridChange"))
    }

    /// A content control an operation changed is read again, and written from
    /// the typed model by a later edit: its other paragraphs kept only text.
    func testAContentControlReadAgainAfterAnOperationKeepsItsFormatting() throws {
        let body = #"<w:p/><w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p w14:paraId="00000001"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="36"/></w:rPr><w:t>甲</w:t></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>乙</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p/>"#
        for prefix in ["w", "ns0"] {
            var document = try read(prefix: prefix, content: body)
            try document.setParagraphText(id: ElementID(rawString: "w14:paraId=00000002"), "新乙")
            try document.applyStyle(at: 0, style: "Title")
            let xml = try BodyFixture.savedDocumentXML(document)
            for kept in ["新乙", "w:val=\"center\"", "<w:sz w:val=\"36\"/>"] {
                XCTAssertTrue(xml.contains(kept), "\(prefix): \(kept) in \(xml)")
            }
        }
    }

    /// `w` bound to something else: nothing is renamed.
    func testAPartThatBindsWToSomethingElseStillReads() throws {
        let url = try BodyFixture.makeDocx(body: "")
        addTeardownBlock { try? FileManager.default.removeItem(at: url) }
        try replacePart("word/document.xml", with: """
        <?xml version="1.0" encoding="UTF-8"?><x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" \
        xmlns:w="urn:w"><x:body><x:p><x:r><x:t>甲</x:t></x:r><w:a/></x:p></x:body></x:document>
        """, in: url)
        let document = try readAutoClosing(from: url)
        XCTAssertEqual(document.body.children.count, 1)
    }
}
