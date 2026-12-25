import XCTest
@testable import OOXMLSwift

/// Regression coverage for PsychQuant/ooxml-swift#19.
///
/// `parseRun` looks up `rPr` by namespace URI, while its raw-child skip list
/// matches by `localName` only. This pins the documented malformed-input
/// policy: a foreign-namespace `<x:rPr>` lookalike is silently dropped, not
/// parsed as WordprocessingML run properties and not preserved as raw XML.
/// Another prefix bound to the WordprocessingML namespace is not a lookalike;
/// `RunPropertyOnOffTests` covers that case for the on/off properties, the only
/// typed ones read under another prefix (see the #19 note in `parseRun`).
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
}
