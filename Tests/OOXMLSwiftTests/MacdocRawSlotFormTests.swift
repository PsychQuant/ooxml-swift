import XCTest
@testable import OOXMLSwift

/// The raw-channel slots that are not "the whole paragraph": the text after a
/// label (PsychQuant/macdoc#326) and a list of paragraphs (macdoc#327), and a
/// script that refers to its template instead of carrying it (macdoc#329).
final class MacdocRawSlotFormTests: XCTestCase {

    // MARK: - Fixtures

    private static func run(_ text: String, _ rPr: String = "") -> String {
        "<w:r>\(rPr)<w:t xml:space=\"preserve\">\(text)</w:t></w:r>"
    }
    private static let bold = "<w:rPr><w:b/></w:rPr>"
    private static let red = #"<w:rPr><w:color w:val="FF0000"/></w:rPr>"#
    private static let tab = "<w:r><w:tab/></w:r>"

    /// A document that rides the raw channel (it has a table).
    private static func document(_ body: String, cell: String = "<w:p w14:paraId=\"CCCC3333\"/>") -> String {
        """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>\(body)<w:tbl><w:tblPr/><w:tr><w:tc>\(cell)</w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>
        """
    }

    private static func paragraph(_ content: String, id: String = "AAAA1111") -> String {
        "<w:p w14:paraId=\"\(id)\">\(content)</w:p>"
    }

    private func log(_ xml: String) -> OperationLog {
        var log = OperationLog()
        log.append(.carryPart(partPath: "word/document.xml", xml: xml), source: .swift)
        return log
    }

    /// Exports `xml` with `slot`, imports it with `values` and returns the
    /// resulting document.xml.
    private func fill(_ xml: String, _ slots: [SlotDesignation],
                      _ values: [String: SlotValue] = [:]) throws -> String {
        let script = try ScriptExporter.exportSwift(log: log(xml), slots: slots)
        let filled = try ScriptImporter.parse(source: script, slotValues: values)
        return try XCTUnwrap(RawChannelSlotSurgery.documentCarryXML(log: filled))
    }

    private func reason(_ body: () throws -> Void, file: StaticString = #filePath, line: UInt = #line) -> String {
        do { try body(); XCTFail("expected an error", file: file, line: line); return "" } catch { return "\(error)" }
    }

    // MARK: - After a label (#326)

    private func after(_ label: String, id: String = "AAAA1111") -> [SlotDesignation] {
        [SlotDesignation(name: "field", paraId: id, after: label)]
    }

    private func assertAfter(_ label: String, in content: String, value: String, becomes expected: String,
                             file: StaticString = #filePath, line: UInt = #line) throws {
        let xml = Self.document(Self.paragraph(content))
        XCTAssertEqual(try fill(xml, after(label)), xml, "the default changes nothing", file: file, line: line)
        let filled = try fill(xml, after(label), ["field": .text(value)])
        XCTAssertEqual(filled, Self.document(Self.paragraph(expected)), file: file, line: line)
        XCTAssertEqual(Data(filled.utf8), Data(Self.document(Self.paragraph(expected)).utf8), file: file, line: line)
    }

    func testEverythingUpToTheLabelKeepsItsBytes() throws {
        let kept = "<w:pPr><w:jc w:val=\"both\"/></w:pPr>" + Self.run("標題", Self.bold) + Self.tab
            + #"<w:r><w:sym w:font="Wingdings" w:char="F06F"/></w:r>"# + Self.run("：", Self.bold)
        try assertAfter("：", in: kept + Self.run("舊", Self.red) + Self.run("值舊值", Self.bold) + Self.tab,
                        value: "新值", becomes: kept + Self.run("新值", Self.bold))
    }

    func testTheDirectiveAndDefaultAreWritten() throws {
        let xml = Self.document(Self.paragraph(Self.run("名稱=\"甲\"：舊")))
        let script = try ScriptExporter.exportSwift(log: log(xml), slots: after("=\"甲\"："))
        XCTAssertTrue(script.contains("\n// @slot-raw-after field AAAA1111 \"=\\\"甲\\\"：\"\n"), script)
        XCTAssertTrue(script.contains("\n    field: \"舊\"\n"), script)
    }

    func testALabelThatEndsInsideARunDividesIt() throws {
        try assertAfter("中文：", in: Self.run("中文：舊", Self.bold), value: "新",
                        becomes: Self.run("中文：", Self.bold) + Self.run("新", Self.bold))
        // A text without the attribute gets it when a space ends up last.
        try assertAfter("中文： ", in: "<w:r><w:t>中文： 舊</w:t></w:r>", value: "新",
                        becomes: Self.run("中文： ") + Self.run("新"))
        // What follows the label in its own run goes with the old value.
        try assertAfter("中文：", in: "<w:r><w:t>中文：</w:t><w:tab/><w:t>舊</w:t></w:r>", value: "新",
                        becomes: "<w:r><w:t>中文：</w:t></w:r>" + Self.run("新"))
        // Character references count as the character they stand for.
        try assertAfter("A&B:", in: "<w:r><w:t>&#65;&amp;B:舊</w:t></w:r>", value: "<新>",
                        becomes: "<w:r><w:t>&#65;&amp;B:</w:t></w:r>" + Self.run("&lt;新&gt;"))
    }

    func testALabelMaySpanRuns() throws {
        let label = Self.run("中") + Self.run("文", Self.bold)
        try assertAfter("中文：", in: label + Self.run("：舊", Self.red), value: "新",
                        becomes: label + Self.run("：", Self.red) + Self.run("新", Self.red))
    }

    func testWithNothingAfterTheLabelTheValueTakesItsFormat() throws {
        let label = Self.run("中文：", Self.bold)
        try assertAfter("中文：", in: label, value: "新", becomes: label + Self.run("新", Self.bold))
    }

    func testTheFormatRulesOfTheWholeParagraphApplyToWhatIsReplaced() throws {
        let underline = #"<w:rPr><w:u w:val="single"/></w:rPr>"#
        let label = Self.run("手機：", Self.bold)
        // Only a blank follows: the value goes on its line.
        try assertAfter("手機：", in: label + Self.run("        ", underline), value: "0912",
                        becomes: label + Self.run("0912", underline))
        // A blank and a second label: the blank left in the value stays one.
        try assertAfter("手機：", in: label + Self.run("        ", underline) + Self.run("分機：", Self.red),
                        value: "0912分機：    ",
                        becomes: label + Self.run("0912分機：", Self.red) + Self.run("    ", underline))
    }

    /// After a label the value does not start the paragraph, so spaces at its
    /// start are a blank and not an indent.
    func testABlankRightAfterTheLabelStaysUnderlined() throws {
        let underline = #"<w:rPr><w:u w:val="single"/></w:rPr>"#
        let blank = "            "
        try assertAfter("手機：", in: Self.run("手機：", Self.bold) + Self.run(blank, underline)
                            + Self.run("電郵：", Self.bold) + Self.run("      ", underline),
                        value: blank + "電郵：x",
                        becomes: Self.run("手機：", Self.bold) + Self.run(blank, underline)
                            + Self.run("電郵：x", Self.bold))
    }

    func testACommentReferenceBesideReplacedTextSurvives() throws {
        let reference = #"<w:commentReference w:id="2"/>"#
        let range = #"<w:commentRangeEnd w:id="2"/>"#
        let label = #"<w:commentRangeStart w:id="2"/>"# + Self.run("中文：")
        try assertAfter("中文：", in: label + range + "<w:r><w:t>舊</w:t>\(reference)</w:r>", value: "新",
                        becomes: label + Self.run("新") + range + "<w:r>\(reference)</w:r>")
        try assertAfter("中文：", in: "<w:r><w:t>中文：</w:t>\(reference)</w:r>", value: "新",
                        becomes: "<w:r><w:t>中文：</w:t></w:r>" + Self.run("新") + "<w:r>\(reference)</w:r>")
    }

    func testRangeMarkersAndCommentReferencesSurvive() throws {
        let start = #"<w:bookmarkStart w:id="1" w:name="b"/><w:commentRangeStart w:id="2"/>"#
        let end = #"<w:bookmarkEnd w:id="1"/>"#
        let comment = #"<w:commentRangeEnd w:id="2"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="2"/></w:r>"#
        try assertAfter("：", in: start + Self.run("標題：", Self.bold)
                            + #"<w:hyperlink r:id="rId1">"# + Self.run("舊", Self.red) + end + "</w:hyperlink>" + comment,
                        value: "新",
                        becomes: start + Self.run("標題：", Self.bold) + Self.run("新", Self.red) + end + comment)
    }

    func testASpaceAtTheEndOfTheLabelIsKept() throws {
        for tag in ["<w:t>", #"<w:t xml:space="default">"#] {
            try assertAfter("名 ", in: "<w:r>\(tag)名 舊</w:t></w:r>", value: "新",
                            becomes: #"<w:r><w:t xml:space="preserve">名 </w:t></w:r>"# + Self.run("新"))
        }
    }

    /// A quote in a comment is not the start of an attribute value.
    func testMarkersBehindACommentSurvive() throws {
        let start = #"<w:bookmarkStart w:id="1" w:name="b"/>"#, end = #"<w:bookmarkEnd w:id="1"/>"#
        try assertAfter("：", in: start + Self.run("標題：") + "<!-- don't <w:bookmarkEnd/> -->" + end,
                        value: "新", becomes: start + Self.run("標題：") + Self.run("新") + end)
    }

    func testALabelThatDoesNotSayWhereToCutIsRefused() throws {
        let begin = #"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>REF x</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#
        let end = #"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        for (content, label, mention) in [
            (Self.run("中文：舊"), "英文：", "has no text"),
            (Self.run("中文：舊"), "", "empty"),
            (Self.run("甲：乙：舊"), "：", "2 times"),
            (Self.run("ＡＡＡ"), "ＡＡ", "2 times"),
            ("", "：", "has no text"),
            (#"<w:hyperlink r:id="rId1">"# + Self.run("中文：") + "</w:hyperlink>" + Self.run("舊"), "中文：", "hyperlink"),
            (#"<w:ins w:id="1" w:author="a">"# + Self.run("中文：") + "</w:ins>" + Self.run("舊"), "中文：", "tracked change"),
            ("<w:r><w:pict><w:txbxContent><w:p><w:r><w:t>中文：</w:t></w:r></w:p></w:txbxContent></w:pict></w:r>", "中文：", "text box"),
            (begin + Self.run("中文：舊") + end, "中文：", "inside a field"),
            // The other half of the field is in another paragraph.
            (Self.run("中文：舊") + end, "中文：", "inside a field"),
            (Self.run("中文：舊") + begin, "中文：", "into another paragraph"),
            (Self.run("中文：舊") + #"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#, "中文：", "into another paragraph"),
            ("<w:r><w:t><![CDATA[中文：舊]]></w:t></w:r>", "中文：", "CDATA"),
        ] {
            let message = reason {
                _ = try ScriptExporter.exportSwift(log: log(Self.document(Self.paragraph(content))), slots: after(label))
            }
            XCTAssertTrue(message.contains("slotDesignationFailure") && message.contains(mention),
                          "\(content): \(message)")
        }
        // So is one after the end of a field from an earlier paragraph.
        try assertAfter("：", in: end + Self.run("：舊"), value: "新",
                        becomes: end + Self.run("：") + Self.run("新"))
        // Before or after a whole field is fine.
        let field = begin + Self.run("1") + end
        try assertAfter("：", in: field + Self.run("：舊"), value: "新",
                        becomes: field + Self.run("：") + Self.run("新"))
    }

    /// #295: the whole text of a paragraph that holds one part of a field from
    /// or into another paragraph. The part would go and the rest stay.
    func testAParagraphWithPartOfAFieldIsNotReplacedWhole() throws {
        func mark(_ type: String) -> String { #"<w:r><w:fldChar w:fldCharType="\#(type)"/></w:r>"# }
        let text = Self.run("舊")
        let forms = [SlotDesignation(name: "s", paraId: "AAAA1111"),
                     SlotDesignation(name: "s", paraId: "AAAA1111", isList: true)]
        for content in [mark("begin") + text, mark("begin") + mark("separate") + text, mark("separate") + text,
                        text + mark("end"), mark("end") + mark("begin") + text,
                        "<w:r><w:instrText>PAGE</w:instrText></w:r>" + text] {
            for slot in forms {
                let message = reason {
                    _ = try ScriptExporter.exportSwift(log: log(Self.document(Self.paragraph(content))), slots: [slot])
                }
                XCTAssertTrue(message.contains("slotDesignationFailure") && message.contains("part of a field"),
                              "\(content): \(message)")
            }
        }
        // A whole field goes with the text, and a paragraph inside the result
        // of a field has no part of it.
        for content in [mark("begin") + mark("separate") + text + mark("end"), text] {
            for slot in forms {
                let value: SlotValue = slot.isList ? ["新"] : "新"
                let filled = try fill(Self.document(Self.paragraph(content)), [slot], ["s": value])
                XCTAssertTrue(filled.contains("新") && !filled.contains("fldChar"), filled)
            }
        }
    }

    /// A script written before the check carries such a paragraph too.
    func testImportRefusesPartOfAFieldUnlessTheTextStays() throws {
        let slot = [SlotDesignation(name: "s", paraId: "AAAA1111")]
        let script = try ScriptExporter.exportSwift(log: log(Self.document(Self.paragraph(Self.run("舊")))), slots: slot)
        let old = "舊</w:t></w:r>"
        let escaped = old.replacingOccurrences(of: "/", with: "\\/")
        let part = #"<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"#
        let cut = script.replacingOccurrences(of: old, with: old + part)
            .replacingOccurrences(of: escaped, with: escaped + part)
        XCTAssertNotEqual(cut, script)
        XCTAssertNoThrow(try ScriptImporter.parse(source: cut))
        let message = reason { _ = try ScriptImporter.parse(source: cut, slotValues: ["s": "新"]) }
        XCTAssertTrue(message.contains("rawSlotExecutionFailure") && message.contains("part of a field"), message)
    }

    /// A list whose first element is the text that is there leaves the
    /// paragraph alone, and its other elements would end up inside the field.
    func testAListDoesNotGrowInsideAField() throws {
        let list = [SlotDesignation(name: "s", paraId: "AAAA1111", isList: true)]
        let script = try ScriptExporter.exportSwift(log: log(Self.document(Self.paragraph(Self.run("舊")))), slots: list)
        let old = "舊</w:t></w:r>"
        let part = #"<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"#
        let cut = script.replacingOccurrences(of: old, with: old + part)
            .replacingOccurrences(of: "舊<\\/w:t><\\/w:r>", with: "舊<\\/w:t><\\/w:r>" + part)
        XCTAssertNotEqual(cut, script)
        XCTAssertNoThrow(try ScriptImporter.parse(source: cut, slotValues: ["s": ["舊"]]))
        let message = reason { _ = try ScriptImporter.parse(source: cut, slotValues: ["s": ["舊", "新"]]) }
        XCTAssertTrue(message.contains("rawSlotExecutionFailure") && message.contains("part of a field"), message)
    }

    func testALineEndAfterTheNameOfATag() throws {
        for lineEnd in ["\n", "\r\n", "\t"] {
            let run = "<w:r\(lineEnd)w:rsidR=\"00000001\">\(Self.bold)<w:t\(lineEnd)xml:space=\"preserve\">舊</w:t></w:r>"
            let slot = [SlotDesignation(name: "s", paraId: "AAAA1111")]
            let xml = Self.document(Self.paragraph(run))
            XCTAssertTrue(try ScriptExporter.exportSwift(log: log(xml), slots: slot).contains("s: \"舊\""))
            XCTAssertEqual(try fill(xml, slot, ["s": "新"]), Self.document(Self.paragraph(Self.run("新", Self.bold))))
        }
    }

    func testAValueAfterALabelIsOneLine() throws {
        let xml = Self.document(Self.paragraph(Self.run("標題：舊")))
        for value in ["a\tb", "a\nb", "a\u{1}"] {
            let message = reason { _ = try fill(xml, after("："), ["field": .text(value)]) }
            XCTAssertTrue(message.contains("field"), message)
        }
    }

    /// CR LF is one Character (#163): the properties behind it were dropped.
    func testPropertiesBehindALineEndStay() throws {
        let properties = #"<w:pPr><w:jc w:val="center"/></w:pPr>"#
        for lineEnd in ["\n", "\r\n", "\r\n  "] {
            let filled = try fill(Self.document(Self.paragraph(lineEnd + properties + Self.run("舊"))),
                                  [SlotDesignation(name: "s", paraId: "AAAA1111")], ["s": "新"])
            XCTAssertTrue(filled.contains(properties), filled)
        }
    }

    /// A closing tag may have whitespace before its `>` (#163): its element
    /// used to have no end, which dropped the paragraph's and the runs'
    /// properties and read the markup up to the next `</w:t>` as text.
    func testWhitespaceInClosingTags() throws {
        for space in [" ", "\n", "\r\n"] {
            let sectPr = "<w:sectPr\(space)><w:pgSz w:w=\"1\"/></w:sectPr\(space)>"
            let center = #"<w:jc w:val="center"/>"#
            func run(_ text: String, _ rPr: String = "") -> String {
                "<w:r\(space)>\(rPr)<w:t>\(text)</w:t\(space)></w:r\(space)>"
            }
            func document(_ content: String) -> String {
                Self.document("<w:p w14:paraId=\"AAAA1111\">\(content)</w:p\(space)>")
            }
            let whole = [SlotDesignation(name: "s", paraId: "AAAA1111")]
            let pPr = "<w:pPr\(space)>\(center)</w:pPr\(space)>"
            let xml = document(pPr + run("甲", Self.bold) + run("乙"))
            XCTAssertTrue(try ScriptExporter.exportSwift(log: log(xml), slots: whole).contains("s: \"甲乙\""))
            XCTAssertEqual(try fill(xml, whole), xml)
            XCTAssertEqual(try fill(xml, whole, ["s": "新"]),
                           Self.document(Self.paragraph(pPr + Self.run("新", Self.bold))))

            XCTAssertEqual(try fill(document(run("甲：") + run("乙", Self.bold)), after("："), ["field": "新"]),
                           Self.document(Self.paragraph(run("甲：") + Self.run("新", Self.bold))))

            let grown = try fill(document("<w:pPr>\(center)\(sectPr)</w:pPr\(space)>"),
                                 [SlotDesignation(name: "s", paraId: "AAAA1111", isList: true)], ["s": ["一", "二"]])
            XCTAssertTrue(XMLParser(data: Data(grown.utf8)).parse(), grown)
            XCTAssertEqual(grown.components(separatedBy: center).count, 3, grown)
            XCTAssertTrue(grown.contains("\(center)\(sectPr)</w:pPr\(space)>\(Self.run("二"))</w:p>"), grown)
        }
    }

    /// The label is looked for again on import: the script may be older than
    /// the part it carries.
    func testImportChecksTheLabelAgain() throws {
        let script = try ScriptExporter.exportSwift(
            log: log(Self.document(Self.paragraph(Self.run("中文：舊")))), slots: after("中文："))
        let stale = script.replacingOccurrences(of: "\"中文：\"", with: "\"英文：\"")
        XCTAssertTrue(reason { _ = try ScriptImporter.parse(source: stale) }.contains("has no text"))
        let unquoted = script.replacingOccurrences(of: "\"中文：\"", with: "中文：")
        XCTAssertTrue(reason { _ = try ScriptImporter.parse(source: unquoted) }.contains("malformed"))
    }

    func testBothFormsNeedACarriedDocument() throws {
        var log = OperationLog()
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "中文：舊", paraId: "P1")), source: .swift)
        for slot in [SlotDesignation(name: "a", paraId: "P1", after: "中文："),
                     SlotDesignation(name: "a", paraId: "P1", isList: true)] {
            XCTAssertTrue(reason { _ = try ScriptExporter.exportSwift(log: log, slots: [slot]) }
                .contains("written as operations"))
        }
        let both = SlotDesignation(name: "a", paraId: "AAAA1111", after: "：", isList: true)
        XCTAssertTrue(reason {
            _ = try ScriptExporter.exportSwift(log: self.log(Self.document(Self.paragraph(Self.run("：")))), slots: [both])
        }.contains("cannot be a list"))
    }

    // MARK: - Lists (#327)

    private let list = [SlotDesignation(name: "body", paraId: "AAAA1111", isList: true)]
    private static let blankPPr = #"<w:pPr><w:ind w:firstLine="480"/><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr></w:pPr>"#

    private func ids(in xml: String) -> [String] {
        xml.components(separatedBy: "w14:paraId=\"").dropFirst().map { String($0.prefix { $0 != "\"" }) }
    }

    func testAListOfNothingChangesNothing() throws {
        let xml = Self.document(Self.paragraph(Self.blankPPr))
        let script = try ScriptExporter.exportSwift(log: log(xml), slots: list)
        XCTAssertTrue(script.contains("\n// @slot-raw-list body AAAA1111\n"), script)
        XCTAssertTrue(script.contains("\n    body: [String]\n"), script)
        XCTAssertTrue(script.contains("\n    body: [\"\"]\n"), script)
        for spelling in [#"[""]"#, "[]", "[ ]"] {
            let edited = script.replacingOccurrences(of: "    body: [\"\"]", with: "    body: \(spelling)")
            XCTAssertEqual(try ScriptImporter.parse(source: edited).entries.map(\.op), log(xml).entries.map(\.op), spelling)
        }
        // A paragraph with text of its own is a list of that text.
        let full = Self.document(Self.paragraph(Self.run("甲") + Self.run("乙", Self.bold)))
        XCTAssertEqual(try fill(full, list), full)
        XCTAssertEqual(try fill(full, list, ["body": ["甲乙"]]), full)
    }

    func testEachElementBecomesAParagraphThatLooksLikeTheFirst() throws {
        let rPr = #"<w:rPr><w:rFonts w:ascii="Arial"/></w:rPr>"#
        let xml = Self.document(Self.paragraph(Self.blankPPr))
        let filled = try fill(xml, list, ["body": ["第一段", "", "a, \"b\" & c"]])
        let ids = self.ids(in: filled)
        XCTAssertEqual(ids.count, 4)
        XCTAssertEqual(ids.first, "AAAA1111")
        XCTAssertEqual(Set(ids).count, 4, "\(ids)")
        for id in ids[1...2] {
            XCTAssertEqual(id.count, 8)
            let number = try XCTUnwrap(UInt32(id, radix: 16))
            XCTAssertTrue(number > 0 && number < 0x8000_0000, id)
        }
        XCTAssertEqual(filled, Self.document(
            Self.paragraph(Self.blankPPr + Self.run("第一段", rPr))
                + Self.paragraph(Self.blankPPr, id: ids[1])
                + Self.paragraph(Self.blankPPr + Self.run("a, \"b\" &amp; c", rPr), id: ids[2])))
        XCTAssertEqual(try fill(xml, list, ["body": ["第一段", "", "a, \"b\" & c"]]), filled,
                       "the same script writes the same ids")
    }

    func testTheCallSiteTakesAOneLineArray() throws {
        let xml = Self.document(Self.paragraph(""))
        let script = try ScriptExporter.exportSwift(log: log(xml), slots: list)
        let edited = script.replacingOccurrences(
            of: "    body: [\"\"]", with: #"    body: ["a, \"b\"]","c" , "d\\"]"#)
        let filled = try XCTUnwrap(RawChannelSlotSurgery.documentCarryXML(log: ScriptImporter.parse(source: edited)))
        XCTAssertEqual(RawChannelSlotSurgery.textRuns(in: filled).map(\.text), ["a, \"b\"]", "c", "d\\"])
        for bad in ["[\"a\"", "[\"a\" \"b\"]", "[a]", "[\"a\",]"] {
            let broken = script.replacingOccurrences(of: "    body: [\"\"]", with: "    body: \(bad)")
            XCTAssertTrue(reason { _ = try ScriptImporter.parse(source: broken) }.contains("call site accepts only"), bad)
        }
    }

    func testOneOffStructureIsNotCopied() throws {
        let numbering = #"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"#
        let sect = #"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#
        let mark = #"<w:rPr><w:ins w:id="5" w:author="a"/><w:b/></w:rPr>"#
        let change = #"<w:pPrChange w:id="6" w:author="a"><w:pPr/></w:pPrChange>"#
        let jc = #"<w:jc w:val="both"/>"#
        let old = "<w:pPr><w:pageBreakBefore/>" + numbering + jc + mark + sect + change + "</w:pPr>"
        let runRPr = #"<w:rPr><w:i/><w:rPrChange w:id="7" w:author="a"><w:rPr/></w:rPrChange></w:rPr>"#
        let xml = Self.document(Self.paragraph(old + Self.run("甲", runRPr)))
        let filled = try fill(xml, list, ["body": ["甲", "乙", "丙"]])
        let ids = self.ids(in: filled)
        let copy = "<w:pPr>" + jc + Self.bold
        let italic = "<w:rPr><w:i/></w:rPr>"
        XCTAssertEqual(filled, Self.document(
            Self.paragraph("<w:pPr><w:pageBreakBefore/>" + numbering + jc + mark + change + "</w:pPr>" + Self.run("甲", runRPr))
                + Self.paragraph(copy + "</w:pPr>" + Self.run("乙", italic), id: ids[1])
                + Self.paragraph(copy + sect + "</w:pPr>" + Self.run("丙", italic), id: ids[2])))
        // With one element the break has nowhere to go.
        XCTAssertTrue(try fill(xml, list, ["body": ["丁"]]).contains(mark + sect + change))
    }

    func testAListInATableCellStaysInTheCellAndListsDoNotMix() throws {
        let xml = Self.document(Self.paragraph(""), cell: "<w:p w14:paraId=\"CCCC3333\"/>")
        let filled = try fill(xml, list + [SlotDesignation(name: "cell", paraId: "CCCC3333", isList: true)],
                              ["body": ["一", "二"], "cell": ["甲", "乙", "丙"]])
        let ids = self.ids(in: filled)
        XCTAssertEqual(Set(ids).count, 5, "\(ids)")
        XCTAssertEqual(filled, Self.document(
            Self.paragraph(Self.run("一")) + Self.paragraph(Self.run("二"), id: ids[1]),
            cell: Self.paragraph(Self.run("甲"), id: "CCCC3333") + Self.paragraph(Self.run("乙"), id: ids[3])
                + Self.paragraph(Self.run("丙"), id: ids[4])))
    }

    func testGeneratedIdsAvoidTheOnesInEveryPart() throws {
        var empty = RawChannelSlotSurgery.GeneratedParaIds(log: OperationLog())
        let id = empty.next(after: "AAAA1111", offset: 1)
        var other = log(Self.document(Self.paragraph("")))
        other.append(.carryPart(partPath: "word/header1.xml", xml: "<w:hdr><w:p w14:paraId='\(id.lowercased())'/></w:hdr>"),
                     source: .swift)
        var taken = RawChannelSlotSurgery.GeneratedParaIds(log: other)
        let next = taken.next(after: "AAAA1111", offset: 1)
        XCTAssertEqual(try XCTUnwrap(UInt32(next, radix: 16)), try XCTUnwrap(UInt32(id, radix: 16)) + 1)
    }

    func testAListAndAStringAreNotInterchangeable() throws {
        let xml = Self.document(Self.paragraph(Self.run("甲")))
        for (slots, value) in [(list, SlotValue.text("x")),
                               ([SlotDesignation(name: "body", paraId: "AAAA1111")], .list(["x"]))] {
            XCTAssertTrue(reason { _ = try fill(xml, slots, ["body": value]) }.contains("wrongSlotValueType"))
        }
        let script = try ScriptExporter.exportSwift(log: log(xml), slots: list)
        for (old, new, mention) in [("    body: [\"甲\"]", "    body: \"甲\"", "must be a list"),
                                    ("body: [String]", "body: String", "must be one string"),
                                    ("@slot-raw-list", "@slot-raw", "declares as `[String]`")] {
            let edited = script.replacingOccurrences(of: old, with: new)
            XCTAssertNotEqual(edited, script)
            XCTAssertTrue(reason { _ = try ScriptImporter.parse(source: edited) }.contains(mention), new)
        }
    }

    func testEveryElementIsOneLine() throws {
        let xml = Self.document(Self.paragraph(""))
        XCTAssertTrue(reason { _ = try fill(xml, list, ["body": ["a", "b\nc"]]) }.contains("line break"))
        XCTAssertTrue(reason { _ = try fill(xml, list, ["body": ["a\tb"]]) }.contains("tab"))
    }

    // MARK: - Referring to the template (#329)

    /// A folder with a template `docs/範本 1.docx` that has a table and an
    /// image, and `form.mdocx.swift` beside `docs`.
    private struct Workspace {
        let dir: URL
        var template: URL { dir.appendingPathComponent(MacdocRawSlotFormTests.templatePath) }
        var script: URL { dir.appendingPathComponent("form.mdocx.swift") }
        var output: URL { dir.appendingPathComponent("out.docx") }
    }
    private static let templatePath = "docs/範本 1.docx"

    private func makeWorkspace(slots: [SlotDesignation] = []) throws -> (Workspace, parts: [String: Data], script: String) {
        let dir = FileManager.default.temporaryDirectory.appendingPathComponent("template-ref-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: dir.appendingPathComponent("docs"), withIntermediateDirectories: true)
        addTeardownBlock { try? FileManager.default.removeItem(at: dir) }
        let space = Workspace(dir: dir)
        var document = WordDocument.emptyAuthoringDocument()
        try document.apply(operations: [
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "seed", paraId: "00000001")),
        ])
        let seed = dir.appendingPathComponent("seed.docx")
        try document.writeAuthoringPackage(to: seed)
        var parts = try RawPartChannel.readAllParts(from: seed)
        parts["word/document.xml"] = Data(Self.document(Self.paragraph(Self.run("中文：舊"))).utf8)
        parts["word/media/image1.png"] = Data([0x89, 0x50, 0x4E, 0x47, 0xFF, 0x00])
        // Written through the pipeline, so the package is a real one.
        let whole = dir.appendingPathComponent("whole.mdocx.swift")
        var log = OperationLog()
        for operation in RawPartChannel.carriedPartOps(from: parts) { log.append(operation, source: .swift) }
        try ScriptExporter.exportSwift(log: log).write(to: whole, atomically: true, encoding: .utf8)
        _ = try scriptPipelineExecute(scriptPath: whole.path, outputPath: space.template.path)
        let script = try ScriptExporter.exportTemplateReference(
            template: Data(contentsOf: space.template), templatePath: Self.templatePath, slots: slots)
        try script.write(to: space.script, atomically: true, encoding: .utf8)
        return (space, try RawPartChannel.readAllParts(from: space.template), script)
    }

    func testAScriptThatRefersToItsTemplateRebuildsEveryPart() throws {
        let slots = [SlotDesignation(name: "title", paraId: "AAAA1111", after: "中文：")]
        for slots in [[], slots] {
            let (space, parts, script) = try makeWorkspace(slots: slots)
            XCTAssertFalse(script.contains("// @op"), script)
            XCTAssertEqual(script.components(separatedBy: "// @template \(Self.templatePath) sha256=").count, 2, script)
            XCTAssertNotNil(parts["word/media/image1.png"])
            let result = try scriptPipelineExecute(scriptPath: space.script.path, outputPath: space.output.path,
                                                   verifyAgainst: space.template.path)
            XCTAssertEqual(result.verified, true, "\(result.brokenParts)")
        }
    }

    func testFillingItGivesWhatTheWholeScriptGives() throws {
        let slots = [SlotDesignation(name: "title", paraId: "AAAA1111", after: "中文：")]
        let (space, parts, _) = try makeWorkspace(slots: slots)
        var log = OperationLog()
        for operation in RawPartChannel.carriedPartOps(from: parts) { log.append(operation, source: .swift) }
        let whole = space.dir.appendingPathComponent("whole2.mdocx.swift")
        try ScriptExporter.exportSwift(log: log, slots: slots).write(to: whole, atomically: true, encoding: .utf8)
        // Moved together, and run from any working directory.
        let moved = space.dir.appendingPathComponent("moved")
        try FileManager.default.createDirectory(at: moved, withIntermediateDirectories: true)
        for name in ["docs", "form.mdocx.swift"] {
            try FileManager.default.moveItem(at: space.dir.appendingPathComponent(name),
                                             to: moved.appendingPathComponent(name))
        }
        let other = space.dir.appendingPathComponent("other.docx")
        _ = try scriptPipelineExecute(scriptPath: moved.appendingPathComponent("form.mdocx.swift").path,
                                      outputPath: space.output.path, slotValues: ["title": "新"])
        _ = try scriptPipelineExecute(scriptPath: whole.path, outputPath: other.path, slotValues: ["title": "新"])
        let filled = try RawPartChannel.readAllParts(from: space.output)
        XCTAssertEqual(filled, try RawPartChannel.readAllParts(from: other))
        XCTAssertNotEqual(filled["word/document.xml"], parts["word/document.xml"])
    }

    func testAChangedOrMissingTemplateIsRefused() throws {
        let (space, _, _) = try makeWorkspace()
        var bytes = try Data(contentsOf: space.template)
        bytes[bytes.count - 1] ^= 1
        try bytes.write(to: space.template)
        XCTAssertThrowsError(try scriptPipelineExecute(scriptPath: space.script.path, outputPath: space.output.path)) {
            guard case ScriptPipelineError.templateChanged(_, let expected, let actual) = $0 else { return XCTFail("\($0)") }
            XCTAssertEqual(actual, SidecarStore.sha256Hex(of: bytes))
            XCTAssertNotEqual(actual, expected)
        }
        try FileManager.default.removeItem(at: space.template)
        XCTAssertThrowsError(try scriptPipelineExecute(scriptPath: space.script.path, outputPath: space.output.path)) {
            guard case ScriptPipelineError.fileNotFound = $0 else { return XCTFail("\($0)") }
        }
        XCTAssertFalse(FileManager.default.fileExists(atPath: space.output.path))
    }

    /// The path is the script's text, so it must not reach a file outside the
    /// script's folder, nor tell whether there is one.
    func testAScriptCannotNameAFileOutsideItsFolder() throws {
        let (space, _, script) = try makeWorkspace()
        let inner = space.dir.appendingPathComponent("inner")
        try FileManager.default.createDirectory(at: inner, withIntermediateDirectories: true)
        let moved = inner.appendingPathComponent("form.mdocx.swift")
        for path in ["../\(Self.templatePath)", "../docs/absent.docx"] {
            try script.replacingOccurrences(of: "// @template \(Self.templatePath) ", with: "// @template \(path) ")
                .write(to: moved, atomically: true, encoding: .utf8)
            XCTAssertThrowsError(try scriptPipelineExecute(scriptPath: moved.path, outputPath: space.output.path)) {
                guard case TranscodeError.unsupportedSyntax = $0 else { return XCTFail("\($0)") }
            }
        }
        // Two dots inside a name are not a step up.
        let dotted = space.dir.appendingPathComponent("docs/a..b.docx")
        try FileManager.default.copyItem(at: space.template, to: dotted)
        try script.replacingOccurrences(of: "// @template \(Self.templatePath) ", with: "// @template docs/a..b.docx ")
            .write(to: space.script, atomically: true, encoding: .utf8)
        _ = try scriptPipelineExecute(scriptPath: space.script.path, outputPath: space.output.path)
    }

    func testTheOutputCannotBeTheTemplate() throws {
        let (space, _, _) = try makeWorkspace()
        let before = try Data(contentsOf: space.template)
        let link = space.dir.appendingPathComponent("link.docx")
        try FileManager.default.createSymbolicLink(at: link, withDestinationURL: space.template)
        for path in [space.template.path, link.path, space.dir.path + "/docs/../" + Self.templatePath] {
            XCTAssertThrowsError(try scriptPipelineExecute(scriptPath: space.script.path, outputPath: path, overwrite: true), path) {
                guard case ScriptPipelineError.outputIsTemplate = $0 else { return XCTFail("\($0)") }
            }
        }
        XCTAssertEqual(try Data(contentsOf: space.template), before)
    }

    func testABadTemplateLineIsRefusedByLine() throws {
        let (space, parts, script) = try makeWorkspace()
        let line = try XCTUnwrap(script.components(separatedBy: "\n").first { $0.hasPrefix("// @template") })
        let digest = line.suffix(64)
        var own = OperationLog()
        own.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "x", indentFirstLineChars: 100)), source: .swift)
        let op = try XCTUnwrap(ScriptExporter.exportSwift(log: own).components(separatedBy: "\n")
            .first { $0.contains("// @op ") })
        for (new, mention) in [("\(line)\n\(line)", "one template"),
                               ("// @template a.docx", "malformed"),
                               ("// @template a.docx sha256=\(digest.dropLast())", "malformed"),
                               ("// @template a.docx sha256=\(digest.dropLast())G", "malformed"),
                               ("// @template /a.docx sha256=\(digest)", "malformed"),
                               ("// @template ../a.docx sha256=\(digest)", "malformed"),
                               ("// @template docs/../../a.docx sha256=\(digest)", "malformed"),
                               ("//@template a.docx sha256=\(digest)", "exactly one space"),
                               ("\(line)\n\(op)", "of its own"), ("\(op)\n\(line)", "of its own")] {
            let edited = script.replacingOccurrences(of: line, with: new)
            let message = reason {
                _ = try ScriptImporter.parse(source: edited, slotValues: [:], templateLoader: { _, _ in parts })
            }
            XCTAssertTrue(message.contains(mention) && message.contains("line: "), "\(new): \(message)")
        }
        XCTAssertTrue(reason { _ = try ScriptImporter.parse(source: script) }.contains("template file"))
        for path in ["/a.docx", " a.docx", "a.docx ", "a\nb.docx", "", "../a.docx", "docs/../a.docx"] {
            XCTAssertTrue(reason {
                _ = try ScriptExporter.exportTemplateReference(template: Data(contentsOf: space.template), templatePath: path)
            }.contains("template path"), path.debugDescription)
        }
    }

    // MARK: - ooxml-swift #285

    /// The same in a carried part, where a mark can also follow the `>` of a
    /// tag and what is escaped.
    func testCombiningMarksInACarriedPart() throws {
        let marks = "\u{301}x&\u{301}<\u{301}>\u{301}"
        let escaped = "\u{301}x&amp;\u{301}&lt;\u{301}&gt;\u{301}"
        let xml = Self.document(Self.paragraph(Self.run(escaped)))
        for slot in [SlotDesignation(name: "a", paraId: "AAAA1111"),
                     SlotDesignation(name: "a", paraId: "AAAA1111", isList: true)] {
            XCTAssertEqual(try fill(xml, [slot]), xml)
        }
        XCTAssertEqual(try fill(Self.document(Self.paragraph(Self.run("甲"))),
                                [SlotDesignation(name: "a", paraId: "AAAA1111")], ["a": .text(marks)]), xml)
        try assertAfter("\u{301}中文：", in: Self.run("\u{301}中文：\u{301}舊"), value: "新",
                        becomes: Self.run("\u{301}中文：") + Self.run("新"))
        // Canonically equivalent is not the same text.
        try assertAfter("：", in: Self.run("：\u{F90A}"), value: "\u{91D1}",
                        becomes: Self.run("：") + Self.run("\u{91D1}"))
    }

    func testAVeryLongArgumentIsRead() throws {
        let text = String(repeating: "字\\", count: 200_000)
        let xml = Self.document(Self.paragraph(Self.run("甲")))
        for slot in [SlotDesignation(name: "a", paraId: "AAAA1111"),
                     SlotDesignation(name: "a", paraId: "AAAA1111", isList: true)] {
            let script = try ScriptExporter.exportSwift(log: log(xml), slots: [slot])
                .replacingOccurrences(of: "\"甲\"", with: ScriptExporter.quote(text))
            let filled = try XCTUnwrap(RawChannelSlotSurgery.documentCarryXML(log: ScriptImporter.parse(source: script)))
            XCTAssertTrue(filled.contains(text))
        }
    }

    func testEveryStringSurvivesExportAndImport() throws {
        for text in ["\n\u{301}x", "\t\u{200D}", "\u{0600}\"q", "\u{0600}\\", "\\\u{301}", "\"\u{FE0F}", "e\u{301}\r\n", "👩‍👩‍👧",
                     "\u{301}x", "\u{FF9E}", "\u{FE0F}a", "\u{200D}", "\u{0E33}", "\u{0903}", "x\u{0600}"] {
            var log = OperationLog()
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: text, paraId: "P1")), source: .swift)
            for script in [ScriptExporter.exportSwift(log: log),
                           try ScriptExporter.exportSwift(log: log, slots: [SlotDesignation(name: "a", paraId: "P1")])] {
                guard case .appendParagraph(_, let payload)? = try ScriptImporter.parse(source: script).entries.first?.op else {
                    XCTFail("no paragraph"); continue
                }
                XCTAssertEqual(Array(payload.text.unicodeScalars), Array(text.unicodeScalars), text.debugDescription)
            }
        }
    }
}
