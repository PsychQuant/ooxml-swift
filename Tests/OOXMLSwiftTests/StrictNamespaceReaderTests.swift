import Foundation
import XCTest
@testable import OOXMLSwift

/// A Strict document (ISO/IEC 29500-1) binds `w:` to another URI than a
/// Transitional one. The reader looks up runs and table properties by
/// namespace, so it has to accept both; when it knew only the Transitional URI
/// a Strict document read as empty paragraphs, without an error.
final class StrictNamespaceReaderTests: XCTestCase {
    private let transitional = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    private let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main"

    private let runs = """
        <w:p><w:r><w:rPr><w:b/><w:i w:val="0"/><w:strike w:val="false"/><w:noProof/>\
        <w:color w:val="FF0000"/><w:sz w:val="28"/></w:rPr><w:t>hello strict</w:t></w:r></w:p>\
        <w:p><w:r><w:t xml:space="preserve">second </w:t></w:r><w:r><w:t>part</w:t></w:r></w:p>
        """

    private let table = """
        <w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:jc w:val="center"/>\
        <w:tblInd w:w="720" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCaption w:val="kept"/>\
        <w:tblStylePr w:type="firstRow"><w:rPr><w:b w:val="0"/><w:i/></w:rPr></w:tblStylePr></w:tblPr>\
        <w:tr><w:trPr><w:cantSplit/><w:gridBefore w:val="1"/></w:trPr>\
        <w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>
        """

    // MARK: - Runs

    func testStrictRunsReadLikeTransitionalOnes() throws {
        let expected = try read(body: runs, namespace: transitional) { $0.getParagraphs().map(\.runs) }
        let actual = try read(body: runs, namespace: strict) { $0.getParagraphs().map(\.runs) }

        XCTAssertEqual(actual.map { $0.map(\.text) }, [["hello strict"], ["second ", "part"]])
        XCTAssertEqual(actual.map { $0.map(\.properties) }, expected.map { $0.map(\.properties) })

        // The comparison alone would also pass if neither side read anything.
        let first = try XCTUnwrap(actual.first?.first?.properties)
        XCTAssertEqual(first.specifiedBold, true)
        // An off value sits in an attribute, which has its own namespace test:
        // missing it would turn `w:val="0"` into on.
        XCTAssertEqual(first.specifiedItalic, false)
        XCTAssertEqual(first.specifiedStrikethrough, false)
        XCTAssertEqual(first.specifiedNoProof, true)
        XCTAssertEqual(first.color, "FF0000")
    }

    func testStrictNamespaceBoundToAnotherPrefix() throws {
        let element = try XCTUnwrap(XMLDocument(xmlString: """
            <x:r xmlns:x="\(strict)"><x:rPr><x:b/><x:i x:val="off"/></x:rPr><x:t>text</x:t></x:r>
            """).rootElement())
        let run = try DocxReader.parseRun(from: element, relationships: RelationshipsCollection())

        XCTAssertEqual(run.text, "text")
        XCTAssertEqual(run.properties.specifiedBold, true)
        XCTAssertEqual(run.properties.specifiedItalic, false)
    }

    /// Accepting a second URI must not turn into accepting any URI.
    func testForeignNamespaceIsStillNotReadAsWordprocessingML() throws {
        let element = try XCTUnwrap(XMLDocument(xmlString: """
            <w:r xmlns:w="\(strict)" xmlns:x="urn:example:foreign">\
            <x:rPr><w:b/></x:rPr><x:t>foreign</x:t><w:t>own</w:t></w:r>
            """).rootElement())
        let run = try DocxReader.parseRun(from: element, relationships: RelationshipsCollection())

        XCTAssertEqual(run.text, "own")
        XCTAssertNil(run.properties.specifiedBold)
    }

    func testEditingAStrictDocumentKeepsItsTextAndNamespace() throws {
        let xml = try edit(body: runs) { document in
            XCTAssertEqual(try document.replaceText(find: "hello", with: "HELLO"), 1)
        }

        XCTAssertTrue(xml.contains("HELLO strict"), xml)
        XCTAssertTrue(xml.contains("second "), xml)
        XCTAssertTrue(xml.contains("xmlns:w=\"\(strict)\""), xml)
        XCTAssertFalse(xml.contains(transitional), xml)
    }

    // MARK: - Tables

    func testStrictTablePropertiesReadLikeTransitionalOnes() throws {
        let expected = try read(body: table, namespace: transitional) { try XCTUnwrap($0.getTables().first) }
        let actual = try read(body: table, namespace: strict) { try XCTUnwrap($0.getTables().first) }

        XCTAssertEqual(actual.properties.width, 5000)
        XCTAssertEqual(actual.properties.widthType, .dxa)
        XCTAssertEqual(actual.properties.alignment, .center)
        XCTAssertEqual(actual.properties.layout, .fixed)
        XCTAssertEqual(actual.tableIndent, 720)
        XCTAssertEqual(actual.explicitLayout, .fixed)
        XCTAssertEqual(actual.conditionalStyles, expected.conditionalStyles)
        XCTAssertEqual(actual.conditionalStyles.first?.properties.bold, false)
        XCTAssertEqual(actual.conditionalStyles.first?.properties.italic, true)

        let row = try XCTUnwrap(actual.rows.first)
        XCTAssertEqual(row.cells.first?.getText(), "cell")
        XCTAssertTrue(row.properties.cantSplit)
        XCTAssertEqual(row.properties.rawChildren.map(\.name), ["gridBefore"])
    }

    /// The writer replaces the preserved source element of a property that was
    /// edited. It finds that element by namespace too, so a miss would leave
    /// the old value next to the new one.
    func testEditingAStrictTablePropertyReplacesTheSourceElement() throws {
        let xml = try edit(body: table) { document in
            try document.setTableIndent(tableIndex: 0, value: 360)
        }

        XCTAssertEqual(xml.components(separatedBy: "<w:tblInd ").count - 1, 1, xml)
        XCTAssertTrue(xml.contains(#"w:w="360""#), xml)
        XCTAssertFalse(xml.contains(#"w:w="720""#), xml)
        for kept in ["<w:tblW ", "<w:jc ", "<w:tblLayout ", "<w:tblCaption ", "<w:tblStylePr ", "<w:gridBefore "] {
            XCTAssertEqual(xml.components(separatedBy: kept).count - 1, 1, "\(kept) in \(xml)")
        }
        XCTAssertTrue(xml.contains("xmlns:w=\"\(strict)\""), xml)
        XCTAssertFalse(xml.contains(transitional), xml)
    }

    /// Same edit when the old elements sit in an mc:AlternateContent wrapper.
    /// Looking inside the wrapper has two namespace tests of its own.
    func testEditingAStrictTablePropertyInsideAlternateContent() {
        let markupCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006"
        let content = """
            <w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0"/>\
            <w:tblStylePr w:type="firstRow"><w:rPr><w:b w:val="0"/></w:rPr></w:tblStylePr>\
            <w:tblStylePr w:type="lastRow"><w:rPr><w:i/></w:rPr></w:tblStylePr>
            """
        var properties = TableProperties()
        properties.rawChildren = [PreservedTableProperty(
            qualifiedName: "mc:AlternateContent",
            localName: "AlternateContent",
            namespaceURI: markupCompatibility,
            styleProjectionIndex: nil,
            representedStyleTypes: ["firstRow", "lastRow"],
            slotPosition: 130,
            sourceOrder: 0,
            representedWMLNames: ["tblLayout", "tblLook", "tblStylePr"],
            namespaceBindings: ["mc": markupCompatibility, "w": strict],
            xml: """
                <mc:AlternateContent><mc:Choice Requires="w15">\(content)</mc:Choice>\
                <mc:Fallback>\(content)</mc:Fallback></mc:AlternateContent>
                """)]
        let lastRow = TableConditionalStyle(type: .lastRow, properties: .init(italic: true))
        var table = Table(rows: [TableRow(cells: [TableCell(text: "A")])], properties: properties)
        table.sourcePropertyProjection = TableSourcePropertyProjection(
            tableIndent: nil,
            explicitLayout: .fixed,
            conditionalStyles: [
                TableConditionalStyle(type: .firstRow, properties: .init(bold: false)), lastRow,
            ])
        table.explicitLayout = .autofit
        table.conditionalStyles = [
            TableConditionalStyle(type: .firstRow, properties: .init(bold: true)), lastRow,
        ]

        let output = table.extendedTablePropertiesXML()
        func count(_ text: String) -> Int { output.components(separatedBy: text).count - 1 }
        XCTAssertEqual(count("<w:tblLayout "), 1, output)
        XCTAssertTrue(output.contains(#"w:type="autofit""#), output)
        XCTAssertEqual(count(#"w:type="firstRow""#), 1, output)
        XCTAssertFalse(output.contains(#"<w:b w:val="0"/>"#), output)
        XCTAssertEqual(count(#"w:type="lastRow""#), 2, output)
        XCTAssertEqual(count("<w:tblLook "), 2, output)
    }

    // MARK: - Fixtures

    private func read<T>(
        body: String, namespace: String, _ inspect: (WordDocument) throws -> T
    ) throws -> T {
        let source = try fixture(body: body, namespace: namespace)
        defer { try? FileManager.default.removeItem(at: source) }
        var document = try DocxReader.read(from: source)
        defer { document.close() }
        return try inspect(document)
    }

    /// Reads a Strict document, edits it, saves it, and returns `word/document.xml`.
    private func edit(body: String, _ change: (inout WordDocument) throws -> Void) throws -> String {
        let source = try fixture(body: body, namespace: strict)
        let output = temporaryURL()
        defer {
            try? FileManager.default.removeItem(at: source)
            try? FileManager.default.removeItem(at: output)
        }
        var document = try DocxReader.read(from: source)
        defer { document.close() }
        try change(&document)
        try DocxWriter.write(document, to: output)
        let package = try ZipHelper.unzip(output)
        defer { ZipHelper.cleanup(package) }
        return try String(contentsOf: package.appendingPathComponent("word/document.xml"), encoding: .utf8)
    }

    private func fixture(body: String, namespace: String) throws -> URL {
        let seed = temporaryURL()
        defer { try? FileManager.default.removeItem(at: seed) }
        try DocxWriter.write(WordDocument(), to: seed)
        let package = try ZipHelper.unzip(seed)
        defer { ZipHelper.cleanup(package) }
        try """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <w:document xmlns:w="\(namespace)"><w:body>\(body)</w:body></w:document>
            """.write(
                to: package.appendingPathComponent("word/document.xml"), atomically: true, encoding: .utf8)
        let url = temporaryURL()
        try ZipHelper.zip(package, to: url)
        return url
    }

    private func temporaryURL() -> URL {
        FileManager.default.temporaryDirectory
            .appendingPathComponent("strict-namespace-\(UUID().uuidString).docx")
    }
}
