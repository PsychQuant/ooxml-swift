import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#94: the byte-mismatch locator used to quote 24
/// bytes of the source and of the rebuilt document on each side of the first
/// difference. That text went into `FormGap.xmlPath` and test failure
/// messages. The locator now reports structure only.
final class Issue94ByteMismatchLocatorPrivacyTests: XCTestCase {

    private let sentinel = "SENTINEL機密內容7f3a"
    private let prolog = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"# + "\n"
    private let rootOpen = #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#

    private func data(_ body: String) -> Data {
        Data((prolog + rootOpen + "<w:body>" + body + "</w:body></w:document>").utf8)
    }

    private func parts(documentXML: Data) -> [String: Data] {
        ["word/document.xml": documentXML]
    }

    // MARK: - No content in the diagnostic

    /// The full path a caller sees: `reverse` → `FormGap.xmlPath`. The
    /// sentinel sits in the text right next to the divergence (attribute
    /// order on the same paragraph) and in an attribute value before it.
    func testFormGapForByteMismatchCarriesNoSourceText() throws {
        let xml = data(
            "<w:p w:rsidP=\"\(sentinel)\" w14:paraId=\"P1\"><w:r><w:t>\(sentinel)</w:t></w:r></w:p>")
        let result = try ReverseExtractor.reverse(parts: parts(documentXML: xml))
        let gap = try XCTUnwrap(result.formGaps.first)
        XCTAssertEqual(gap.contentClass, "byte-mismatch", gap.xmlPath)
        XCTAssertFalse(gap.xmlPath.contains(sentinel), gap.xmlPath)
        XCTAssertFalse(gap.xmlPath.contains("機密"), gap.xmlPath)
        XCTAssertTrue(gap.xmlPath.hasPrefix("byte@"), gap.xmlPath)
        for reason in result.rawReasons.values {
            XCTAssertFalse(reason.contains(sentinel), reason)
        }
    }

    func testDivergenceInsideTextQuotesNeitherSide() {
        let source = data("<w:p><w:r><w:t>前文 \(sentinel) 甲 後文</w:t></w:r></w:p>")
        let rebuilt = data("<w:p><w:r><w:t>前文 \(sentinel) 乙 後文</w:t></w:r></w:p>")
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertFalse(locator.contains(sentinel), locator)
        for fragment in ["前文", "後文", "甲", "乙"] {
            XCTAssertFalse(locator.contains(fragment), "\(fragment) leaked: \(locator)")
        }
        XCTAssertTrue(locator.contains("/w:document[1]/w:body[1]/w:p[1]/w:r[1]/w:t[1] (text)"), locator)
    }

    func testDivergenceInsideAttributeValueNamesTheAttributeOnly() {
        let source = data("<w:p><w:pPr><w:pStyle w:val=\"\(sentinel)A\"/></w:pPr></w:p>")
        let rebuilt = data("<w:p><w:pPr><w:pStyle w:val=\"\(sentinel)B\"/></w:pPr></w:p>")
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertFalse(locator.contains(sentinel), locator)
        XCTAssertTrue(
            locator.contains("/w:document[1]/w:body[1]/w:p[1]/w:pPr[1]/w:pStyle[1]/@w:val (attribute-value)"),
            locator)
    }

    /// A DOCTYPE with an internal subset is accepted by the tree reader, so
    /// such a source reaches the locator. A `>` and a quote inside an entity
    /// value must not end the declaration early: the scan would then sit
    /// inside the entity value, lose track of quotes, and read a later
    /// attribute value as an attribute name.
    func testDoctypeInternalSubsetDoesNotExposeAttributeValues() {
        func document(_ text: String) -> Data {
            Data((#"<?xml version="1.0"?><!DOCTYPE d [<!ENTITY a "x>y<z">]>"#
                + #"<w:document xmlns:w="u"><w:body><w:p><w:pPr><w:pStyle w:val="SecretStyle"/></w:pPr>"#
                + "<w:r><w:t>\(text)</w:t></w:r></w:p></w:body></w:document>").utf8)
        }
        let locator = ReverseExtractor.byteMismatchLocator(source: document("A"), rebuilt: document("B"))
        XCTAssertFalse(locator.contains("SecretStyle"), locator)
        XCTAssertTrue(locator.contains("/w:document[1]/w:body[1]/w:p[1]/w:r[1]/w:t[1] (text)"), locator)
    }

    /// A mismatch inside the DOCTYPE itself, and a DOCTYPE cut off by the end
    /// of input, are reported as a declaration at the top level.
    func testMismatchInsideADoctypeIsADeclaration() {
        let source = Data(#"<!DOCTYPE d [<!ENTITY a "secret>one">]><d/>"#.utf8)
        let rebuilt = Data(#"<!DOCTYPE d [<!ENTITY a "secret>two">]><d/>"#.utf8)
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertFalse(locator.contains("secret"), locator)
        XCTAssertTrue(locator.contains("src=/ (declaration)"), locator)
        XCTAssertTrue(locator.contains("out=/ (declaration)"), locator)
    }

    func testCommentCDataAndProcessingInstructionContentIsNotQuoted() {
        for (open, close, context) in [("<!--", "-->", "comment"),
                                       ("<![CDATA[", "]]>", "cdata"),
                                       ("<?pi ", "?>", "processing-instruction")] {
            let source = data("<w:p>\(open)\(sentinel) 1\(close)</w:p>")
            let rebuilt = data("<w:p>\(open)\(sentinel) 2\(close)</w:p>")
            let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
            XCTAssertFalse(locator.contains(sentinel), locator)
            XCTAssertTrue(locator.contains("/w:document[1]/w:body[1]/w:p[1] (\(context))"), locator)
        }
    }

    /// A name that is not plain ASCII name characters is not copied either.
    func testUnusualNamesAreMasked() {
        let source = data("<w:p><機密:標籤 屬性=\"1\"/></w:p>")
        let rebuilt = data("<w:p><機密:標籤 屬性=\"2\"/></w:p>")
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertFalse(locator.contains("機密"), locator)
        XCTAssertFalse(locator.contains("屬性"), locator)
        XCTAssertTrue(locator.contains("/w:p[1]/?[1]/@? (attribute-value)"), locator)
    }

    // MARK: - Still locates the difference

    /// The case `FormGapReportTests` pins: attribute order differs. Both
    /// sides are located, so the differing form is identifiable from names.
    func testAttributeOrderDifferenceNamesBothAttributes() {
        let source = data("<w:p w:rsidP=\"00F32D54\" w14:paraId=\"P1\"><w:r><w:t>hi</w:t></w:r></w:p>")
        let rebuilt = data("<w:p w14:paraId=\"P1\" w:rsidP=\"00F32D54\"><w:r><w:t>hi</w:t></w:r></w:p>")
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertTrue(locator.contains("src=/w:document[1]/w:body[1]/w:p[1]/@w:rsidP (start-tag)"), locator)
        XCTAssertTrue(locator.contains("out=/w:document[1]/w:body[1]/w:p[1]/@w14:paraId (start-tag)"), locator)
        XCTAssertTrue(locator.contains("src-len=\(source.count) out-len=\(rebuilt.count)"), locator)
    }

    func testSiblingIndexCountsSameNameSiblings() {
        let source = data("<w:p><w:r><w:t>a</w:t></w:r></w:p><w:tbl/><w:p><w:r/><w:r><w:t>b</w:t></w:r></w:p>")
        let rebuilt = data("<w:p><w:r><w:t>a</w:t></w:r></w:p><w:tbl/><w:p><w:r/><w:r><w:t>c</w:t></w:r></w:p>")
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertTrue(locator.contains("src=/w:document[1]/w:body[1]/w:p[2]/w:r[2]/w:t[1] (text)"), locator)
    }

    func testOneSideIsAPrefixOfTheOther() {
        let source = data("<w:p/>")
        let rebuilt = source + Data("\n".utf8)
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertTrue(locator.hasPrefix("byte@\(source.count) "), locator)
        XCTAssertTrue(locator.contains("src=/ (end-of-data)"), locator)
        XCTAssertTrue(locator.contains("out=/ (text)"), locator)
    }

    func testDivergenceAtTheStartOfATag() {
        let source = data("<w:p/><w:tbl/>")
        let rebuilt = data("<w:p/>text")
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertTrue(locator.contains("src=/w:document[1]/w:body[1] (markup-boundary)"), locator)
        XCTAssertTrue(locator.contains("out=/w:document[1]/w:body[1] (text)"), locator)
    }

    func testTruncatedInputDoesNotCrash() {
        let source = Data("<w:document><w:body><w:p w:val=\"abc".utf8)
        let rebuilt = Data("<w:document><w:body><w:p w:val=\"abd".utf8)
        let locator = ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt)
        XCTAssertTrue(locator.contains("/w:document[1]/w:body[1]/w:p[1]/@w:val (attribute-value)"), locator)
        XCTAssertFalse(ReverseExtractor.byteMismatchLocator(source: Data(), rebuilt: Data()).isEmpty)
    }
}
