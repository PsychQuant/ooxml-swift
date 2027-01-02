import XCTest
@testable import OOXMLSwift

/// PsychQuant/macdoc#343: an official form marks the place to fill in with a
/// long run of underlined spaces beside its label. The value of a
/// `// @slot-raw` slot used to take the format of that run, so the label came
/// out underlined too.
final class MacdocIssue343BlankRunTests: XCTestCase {

    private static let underline = #"<w:rPr><w:u w:val="single"/></w:rPr>"#
    private static let label = #"<w:rPr><w:b/></w:rPr>"#

    private static func run(_ text: String, _ rPr: String = "") -> String {
        "<w:r>\(rPr)<w:t xml:space=\"preserve\">\(text)</w:t></w:r>"
    }

    private static func spaces(_ n: Int) -> String { String(repeating: " ", count: n) }

    /// 「手機：」, 29 underlined spaces, 「電子郵件：」, 15 underlined spaces.
    private static let contact = run("手機：", label) + run(spaces(29), underline)
        + run("電子郵件：", label) + run(spaces(15), underline)

    private func substitute(_ content: String, with value: String) throws -> String {
        let xml = "<w:p w14:paraId=\"AAAA1111\">\(content)</w:p>"
        guard case .unique(let span) = RawChannelSlotSurgery.locate(paraId: "AAAA1111", in: xml) else {
            XCTFail("paragraph not found"); return ""
        }
        let out = try RawChannelSlotSurgery.substituted(
            span: span, xml: xml, value: value, slotName: "contact")
        return String(out.dropFirst("<w:p w14:paraId=\"AAAA1111\">".count).dropLast("</w:p>".count))
    }

    private func assertContent(_ content: String, with value: String, becomes expected: String,
                               _ message: String = "",
                               file: StaticString = #filePath, line: UInt = #line) throws {
        XCTAssertEqual(try substitute(content, with: value), expected, message, file: file, line: line)
    }

    func testTheValueTakesTheLabelsFormatNotTheBlanks() throws {
        let value = "手機：0912 電子郵件：x"
        try assertContent(Self.contact, with: value, becomes: Self.run(value, Self.label))
    }

    func testABlankLeftInsideTheValueStaysUnderlined() throws {
        try assertContent(
            Self.contact, with: "手機：0912\(Self.spaces(11))電子郵件：x",
            becomes: Self.run("手機：0912", Self.label)
                + Self.run(Self.spaces(11), Self.underline)
                + Self.run("電子郵件：x", Self.label))
    }

    func testABlankAtTheEndOfTheValueStaysUnderlined() throws {
        try assertContent(
            Self.contact, with: "手機：0912 電子郵件：   ",
            becomes: Self.run("手機：0912 電子郵件：", Self.label) + Self.run("   ", Self.underline))
    }

    func testSpacesAtTheStartAreAnIndent() throws {
        try assertContent(Self.contact, with: "   手機：0912",
                          becomes: Self.run("   手機：0912", Self.label))
        try assertContent(Self.contact, with: "     ", becomes: Self.run("     ", Self.label),
                          "a value of spaces alone starts with them")
        try assertContent(
            Self.contact, with: "   手機：    x",
            becomes: Self.run("   手機：", Self.label) + Self.run("    ", Self.underline)
                + Self.run("x", Self.label))
    }

    func testTwoSpacesAreNotABlank() throws {
        try assertContent(Self.contact, with: "手機：  0912", becomes: Self.run("手機：  0912", Self.label))
    }

    func testOnlyHalfWidthSpacesAreABlank() throws {
        try assertContent(Self.contact, with: "手機：\u{3000}\u{3000}\u{3000}0912",
                          becomes: Self.run("手機：\u{3000}\u{3000}\u{3000}0912", Self.label))
    }

    func testAParagraphOfBlanksOnlyKeepsTheLongestRunsFormat() throws {
        let big = #"<w:rPr><w:sz w:val="28"/><w:u w:val="single"/></w:rPr>"#
        let content = Self.run(Self.spaces(4), Self.underline) + Self.run(Self.spaces(9), big)
        try assertContent(content, with: "甲    乙", becomes: Self.run("甲    乙", big))
    }

    func testUnderscoresAreABlankToo() throws {
        for blank in ["____", "＿＿＿＿"] {
            let content = Self.run("第", Self.label) + Self.run(blank, #"<w:rPr><w:sz w:val="28"/></w:rPr>"#)
                + Self.run("級", Self.label)
            try assertContent(content, with: "第3級", becomes: Self.run("第3級", Self.label))
        }
    }

    /// A template whose blank is not underlined gives the value's spaces
    /// nothing to look like.
    func testNothingIsSplitWithoutAnUnderlinedBlank() throws {
        let formerly = "<w:rPr><w:rPrChange w:id=\"1\"><w:rPr><w:u w:val=\"single\"/></w:rPr></w:rPrChange></w:rPr>"
        for blank in ["", #"<w:rPr><w:u w:val="none"/></w:rPr>"#, "<w:rPr><w:u/></w:rPr>", formerly] {
            let content = Self.run("手機：", Self.label) + Self.run(Self.spaces(29), blank)
            try assertContent(content, with: "手機：    x", becomes: Self.run("手機：    x", Self.label), blank)
        }
        // An underlined label is not a blank.
        let content = Self.run("手機：", Self.underline) + Self.run(Self.spaces(29))
        try assertContent(content, with: "手機：    x", becomes: Self.run("手機：    x", Self.underline))
    }

    func testTheLongestUnderlinedBlankGivesTheFormat() throws {
        let big = #"<w:rPr><w:sz w:val="28"/><w:u w:val="dotted"/></w:rPr>"#
        let content = Self.run("手機：", Self.label) + Self.run(Self.spaces(5), Self.underline)
            + Self.run(Self.spaces(9), big) + Self.run(Self.spaces(9), Self.underline)
        try assertContent(content, with: "手機：   x",
                          becomes: Self.run("手機：", Self.label) + Self.run("   ", big)
                              + Self.run("x", Self.label))
    }

    func testAnEmptyValueKeepsOneRunWithTheLabelsFormat() throws {
        try assertContent(Self.contact, with: "", becomes: Self.run("", Self.label))
    }

    func testEveryPieceIsEscaped() throws {
        try assertContent(Self.contact, with: "a&b    <c>",
                          becomes: Self.run("a&amp;b", Self.label) + Self.run("    ", Self.underline)
                              + Self.run("&lt;c&gt;", Self.label))
    }
}
