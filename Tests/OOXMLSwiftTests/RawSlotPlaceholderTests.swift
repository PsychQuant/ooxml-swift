import XCTest
@testable import OOXMLSwift

/// Formatting of labels and underlined blanks in raw form paragraphs (macdoc#343).
final class RawSlotPlaceholderTests: XCTestCase {
    private let underline = #"<w:rPr><w:u w:val="single"/><w:sz w:val="20"/></w:rPr>"#
    private let other = #"<w:rPr><w:u w:val="double"/></w:rPr>"#
    private let label = "<w:rPr><w:b/></w:rPr>"
    private let indent = "<w:pPr><w:jc w:val=\"left\"/><w:rPr><w:i/></w:rPr></w:pPr>"

    private func run(_ text: String, _ properties: String = "") -> String {
        "<w:r>\(properties)<w:t xml:space=\"preserve\">\(text)</w:t></w:r>"
    }

    private var contact: String {
        run("手機：") + run(String(repeating: " ", count: 29), underline)
            + run("電子郵件：", label) + run(String(repeating: " ", count: 15), other)
    }

    private func document(_ body: String) -> String {
        """
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
        <w:body><w:p w14:paraId="A0000001">\(indent)\(body)</w:p><w:p/></w:body></w:document>
        """
    }

    private func render(_ body: String, value: String) throws -> String {
        var log = OperationLog()
        log.append(.carryPart(partPath: "word/document.xml", xml: document(body)), source: .swift)
        let result = try RawChannelSlotSurgery.apply(
            log, rawSlots: [RawSlot(name: "field", paraId: "A0000001", extent: .paragraph)],
            bindings: ["field": .text(value)])
        return try XCTUnwrap(RawChannelSlotSurgery.documentCarryXML(log: result))
    }

    func testCompleteValueUsesLongestLabel() throws {
        let value = "手機：0912 電子郵件：x"
        XCTAssertEqual(try render(contact, value: value), document(run(value, label)))
    }

    func testOnlyTheRemainingBlankUsesTheLongestUnderlinedStyle() throws {
        let spaces = String(repeating: " ", count: 11)
        let value = "手機：0912" + spaces + "電子郵件：x"
        let expected = run("手機：0912", label) + run(spaces, underline) + run("電子郵件：x", label)
        XCTAssertEqual(try render(contact, value: value), document(expected))
    }

    func testLeadingAndShortSpacesAndNonASCIISpacesStayInText() throws {
        for value in ["   縮排", "      ", "A  B", "A　　　B", "A\u{a0}\u{a0}\u{a0}B", ""] {
            XCTAssertEqual(try render(contact, value: value), document(run(value, label)))
        }
    }

    func testThresholdTrailingBlankAndEscapedText() throws {
        let expected = run("   A&amp;", label) + run("   ", underline)
            + run("&lt;B&gt;", label) + run("    ", underline)
        XCTAssertEqual(try render(contact, value: "   A&   <B>    "), document(expected))
    }

    func testOnlyWhitespaceKeepsLegacyLongestRun() throws {
        let body = run("  ", other) + run("　　　", underline)
        XCTAssertEqual(try render(body, value: "姓名"), document(run("姓名", underline)))
        XCTAssertEqual(try render(body, value: "姓   名"), document(run("姓   名", underline)))
    }

    func testNoActiveDirectUnderlineKeepsASingleRun() throws {
        for properties in [
            "",
            #"<w:rPr><w:u w:val="none"/></w:rPr>"#,
            #"<w:rPr><w:rPrChange w:id="3"><w:rPr><w:u w:val="single"/></w:rPr></w:rPrChange></w:rPr>"#,
            #"<w:rPr><!-- <w:u w:val="single"/> --></w:rPr>"#
        ] {
            let body = run("A", label) + run("      ", properties) + run("", underline)
            XCTAssertEqual(try render(body, value: "X           Y"), document(run("X           Y", label)))
        }
    }

    func testUnderscoresAreNeitherLabelsNorBlankStyleDonors() throws {
        let body = run("級") + run("＿", label) + run("__　_  _", underline)
        XCTAssertEqual(try render(body, value: "第   級"), document(run("第   級")))
    }

    func testTiesUseFirstRunEvenInsideHyperlink() throws {
        let body = "<w:hyperlink>" + run("Aa", label) + "</w:hyperlink>"
            + run("Bb", other) + run("    ", underline) + run("    ", other)
        let expected = run("X", label) + run("   ", underline) + run("Y", label)
        XCTAssertEqual(try render(body, value: "X   Y"), document(expected))
    }

    func testUnformattedVisibleLabelDoesNotInheritTheParagraphMark() throws {
        let body = run("Name") + run("          ", underline)
        XCTAssertEqual(try render(body, value: "Name: X"), document(run("Name: X")))
    }

    func testNoRunsStillUsesTheParagraphMark() throws {
        XCTAssertEqual(try render("", value: "X   Y"), document(run("X   Y", "<w:rPr><w:i/></w:rPr>")))
    }

    func testSingleQuotedUnderlineAndNumericNonBreakingSpaceAreRecognized() throws {
        let blank = "<w:rPr><w:sz w:val='20'/><w:u w:val='single'/></w:rPr>"
        let body = run("A") + run("&#160;&#x3000;", blank)
        XCTAssertEqual(try render(body, value: "A   "), document(run("A") + run("   ", blank)))
    }

    func testSelectingASubrangeExcludesEarlierLabelsAndBlanks() throws {
        let prefix = run("First long label", label) + run("            ", other)
        let body = prefix + run("B") + run("   ", underline)
        let runs = RawChannelSlotSurgery.textRuns(in: String(body.dropFirst(prefix.count)))
        let styles = try XCTUnwrap(RawChannelSlotSurgery.RunFormat(runs))
        XCTAssertEqual(styles.text, "")
        XCTAssertEqual(styles.blank, underline)
    }

    func testDefaultValueLeavesEveryByteUntouched() throws {
        let value = "手機：" + String(repeating: " ", count: 29) + "電子郵件：" + String(repeating: " ", count: 15)
        XCTAssertEqual(Array(try render(contact, value: value).utf8), Array(document(contact).utf8))
    }
}
