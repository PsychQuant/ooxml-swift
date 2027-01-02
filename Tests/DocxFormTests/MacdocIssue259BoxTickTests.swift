// MacdocIssue259BoxTickTests.swift — ticking a box inside a paragraph in
// place (macdoc#259) and the Wingdings box symbols (macdoc#330).

import XCTest
@testable import DocxForm

final class MacdocIssue259BoxTickTests: XCTestCase {
    private let id = "0000A001"

    private func tick(_ content: String, _ ticks: [BoxTick]) throws -> String {
        let body = TestXML.paragraph(id, content) + TestXML.paragraph("0000A002", TestXML.run("□ 別段"))
        return TestXML.string(try FormPlan(boxTicks: ticks).apply(toDocumentXML: TestXML.document(body)).documentXML)
    }

    /// The document `tick` builds, with `content` as the paragraph.
    private func document(_ content: String) -> String {
        TestXML.string(TestXML.document(TestXML.paragraph(id, content) + TestXML.paragraph("0000A002", TestXML.run("□ 別段"))))
    }

    private func assertRefused(_ content: String, _ ordinal: Int?, _ problem: BoxTick.Problem,
                               file: StaticString = #filePath, line: UInt = #line) {
        XCTAssertThrowsError(try tick(content, [BoxTick(paragraphId: id, ordinal: ordinal)]), file: file, line: line) {
            XCTAssertEqual($0 as? FormError, .cannotTickBox(self.id, problem), file: file, line: line)
        }
    }

    private func sized(_ text: String, _ size: Int) -> String {
        TestXML.run(text, rPr: "<w:rPr><w:rFonts w:eastAsia=\"標楷體\"/><w:sz w:val=\"\(size)\"/></w:rPr>")
    }

    private func sym(_ char: String, font: String = "Wingdings", rPr: String = "") -> String {
        "<w:r>\(rPr)<w:sym w:font=\"\(font)\" w:char=\"\(char)\"/></w:r>"
    }

    // MARK: Glyphs

    /// The issue's case: box and label differ in size, and only the box's character changes.
    func testOnlyTheOneCharacterChanges() throws {
        let out = try tick(sized("□", 32) + sized("否", 22), [BoxTick(paragraphId: id)])
        XCTAssertEqual(out, document(sized("■", 32) + sized("否", 22)))
    }

    func testBallotBoxBecomesCheckedBallotBox() throws {
        XCTAssertEqual(try tick(TestXML.run("☐ 同意"), [BoxTick(paragraphId: id)]), document(TestXML.run("☑ 同意")))
    }

    func testOrdinalCountsTickedBoxesToo() throws {
        let content = TestXML.run("■ 是　□ 否")
        XCTAssertEqual(try tick(content, [BoxTick(paragraphId: id)]), document(TestXML.run("■ 是　■ 否")))
        XCTAssertEqual(try tick(content, [BoxTick(paragraphId: id, ordinal: 2)]), document(TestXML.run("■ 是　■ 否")))
        assertRefused(content, 1, .alreadyTicked(ordinal: 1))
    }

    func testSeveralUntickedBoxesNeedAnOrdinal() throws {
        let content = TestXML.run("□ 是　□ 否　☒ 其他")
        assertRefused(content, nil, .ambiguous(boxes: 3, unticked: 2))
        XCTAssertEqual(try tick(content, [BoxTick(paragraphId: id, ordinal: 2)]), document(TestXML.run("□ 是　■ 否　☒ 其他")))
    }

    func testRefusals() {
        assertRefused(TestXML.run("沒有方框"), nil, .noBox)
        assertRefused(TestXML.run("沒有方框"), 1, .noBox)
        assertRefused(TestXML.run("■ 是"), nil, .allTicked(boxes: 1))
        for ordinal in [Int.min, -1, 0, 3, Int.max] {
            assertRefused(TestXML.run("□ 是　□ 否"), ordinal, .outOfRange(ordinal: ordinal, boxes: 2))
        }
        XCTAssertThrowsError(try tick(TestXML.run("□"), [BoxTick(paragraphId: "0000FFFF")])) {
            XCTAssertEqual($0 as? FormError, .paragraphNotFound("0000FFFF"))
        }
    }

    /// The library describes the problem; option names belong to the caller.
    func testMessagesNameTheParagraphButNoOption() {
        let problems: [BoxTick.Problem] = [
            .noBox, .ambiguous(boxes: 3, unticked: 2), .allTicked(boxes: 1), .outOfRange(ordinal: 4, boxes: 3),
            .alreadyTicked(ordinal: 1), .insideCheckboxControl(ordinal: 1), .insideAlternateContent(ordinal: 1),
        ]
        for problem in problems {
            let message = FormError.cannotTickBox(id, problem).description
            XCTAssertTrue(message.contains(id), message)
            XCTAssertFalse(message.contains("--"), message)
        }
        XCTAssertTrue(FormError.cannotTickBox(id, .ambiguous(boxes: 3, unticked: 2)).description.contains("3 個方框"))
    }

    /// Entities, comments and CDATA shift the decoded positions; the right box
    /// is still ticked and everything around it stays as written.
    func testTextNotWrittenPlainly() throws {
        let cases: [(String, String)] = [
            ("&#9633; 是 &amp; □ 否", "&#9633; 是 &amp; ■ 否"),
            ("□ 是<!-- □ --> □ 否", "□ 是<!-- □ --> ■ 否"),
            ("<![CDATA[□ <是> &#9633;]]><?x □?> &#x25A1;&#13; 否", "<![CDATA[□ <是> &#9633;]]><?x □?> ■&#13; 否"),
            ("<![CDATA[□ & □]]>", "<![CDATA[□ & ■]]>"),
            ("a &#13;□ &amp; é𝒳 &#9633;", "a &#13;□ &amp; é𝒳 ■"),
        ]
        for (source, expected) in cases {
            let content = "<w:r><w:t>\(source)</w:t></w:r>"
            let index = try XMLTagIndex(content)
            XCTAssertEqual(String(String.UnicodeScalarView(index.scalars(of: 1).map(\.scalar))), index.text(of: 1), source)
            var editor = try XMLEditor(Array("<w:p w14:paraId=\"\(id)\">\(content)</w:p>".utf8))
            try FormOperations.tickBoxes([.init(paragraphId: id, ordinal: 2)], editor: &editor)
            XCTAssertEqual(TestXML.string(editor.bytes), "<w:p w14:paraId=\"\(id)\"><w:r><w:t>\(expected)</w:t></w:r></w:p>")
        }
    }

    /// Text the package itself never writes: `&` that starts no reference. The
    /// scalars are those of `text(of:)`, and the `;` is not looked for again
    /// at every `&`, which took a minute for 40,000 of them.
    func testAmpersandsThatStartNoReference() throws {
        for source in ["& &#9633; □", "&&#9633;; □", "&nbsp;&#9633;□", "a & b □", "&", ";&;"] {
            let index = try XMLTagIndex("<w:t>\(source)</w:t>")
            let scalars = index.scalars(of: 0)
            XCTAssertEqual(String(String.UnicodeScalarView(scalars.map(\.scalar))), index.text(of: 0), source)
            XCTAssertEqual(scalars.last?.range.upperBound, index.contentRange(0).upperBound, source)
        }
        let start = Date()
        for end in ["", ";"] {
            let index = try XMLTagIndex("<w:t>" + String(repeating: "&", count: 40_000) + end + "</w:t>")
            XCTAssertEqual(index.scalars(of: 0).count, 40_000 + end.count)
        }
        XCTAssertLessThan(Date().timeIntervalSince(start), 10)
    }

    /// A box that a tracked change deleted or moved away is not the paragraph's any more.
    func testBoxesDeletedByATrackedChangeDoNotCount() throws {
        for gone in ["<w:del w:id=\"1\">\(sym("F06F"))</w:del>", "<w:moveFrom w:id=\"1\">\(TestXML.run("□ a"))</w:moveFrom>"] {
            let alone = TestXML.document(TestXML.paragraph(id, gone + TestXML.run("x")))
            XCTAssertEqual(try FormClassifier.classify(documentXML: alone, numberingXML: nil).map(\.kind), [.body], gone)
            assertRefused(gone + TestXML.run("x"), nil, .noBox)
            let live = "<w:ins w:id=\"2\">\(sym("F06F"))</w:ins>"
            XCTAssertEqual(try tick(gone + live, [BoxTick(paragraphId: id, ordinal: 1)]),
                           document(gone + live.replacingOccurrences(of: "F06F", with: "F0FE")), gone)
        }
    }

    func testSeveralTicksInOneParagraphAreOneBatch() throws {
        let ticks = [3, 1, 3].map { BoxTick(paragraphId: id, ordinal: $0) }
        XCTAssertEqual(try tick(TestXML.run("□a □b □c"), ticks), document(TestXML.run("■a □b ■c")))
        XCTAssertEqual(try tick("<w:r><w:t>&#9633;a □b □c</w:t></w:r>", ticks), document("<w:r><w:t>■a □b ■c</w:t></w:r>"))
        // No ordinal and the number of the only box left mean the same box.
        XCTAssertEqual(try tick(TestXML.run("□a"), [BoxTick(paragraphId: id), BoxTick(paragraphId: id, ordinal: 1)]),
                       document(TestXML.run("■a")))
    }

    func testBoxesOfATextBoxParagraphAreItsOwn() throws {
        let inner = "<w:r><w:pict><w:txbxContent>" + TestXML.paragraph("0000A003", TestXML.run("□ 內")) + "</w:txbxContent></w:pict></w:r>"
        XCTAssertEqual(try tick(inner + TestXML.run("□ 外"), [BoxTick(paragraphId: id)]), document(inner + TestXML.run("■ 外")))
        assertRefused(inner, nil, .noBox)
    }

    func testBoxesWordKeepsItsOwnStateForAreRefused() {
        let control = "<w:sdt><w:sdtPr><w14:checkbox><w14:checked w14:val=\"0\"/></w14:checkbox></w:sdtPr>"
            + "<w:sdtContent>" + TestXML.run("☐") + "</w:sdtContent></w:sdt>"
        assertRefused(control + TestXML.run(" 同意"), nil, .insideCheckboxControl(ordinal: 1))
        let alternate = "<w:r><mc:AlternateContent xmlns:mc=\"m\"><mc:Choice Requires=\"w14\"><w:t>□</w:t></mc:Choice>"
            + "<mc:Fallback><w:t>□</w:t></mc:Fallback></mc:AlternateContent></w:r>"
        assertRefused(alternate, 2, .insideAlternateContent(ordinal: 2))
    }

    // MARK: With other operations

    func testATickedBoxTakesTheCheckboxFont() throws {
        let body = TestXML.paragraph(id, TestXML.run("□否"))
        let out = try FormPlan(checkboxFont: "標楷體", boxTicks: [BoxTick(paragraphId: id)])
            .apply(toDocumentXML: TestXML.document(body)).documentXML
        let paragraph = try TestXML.paragraphXML(id, in: out)
        XCTAssertTrue(paragraph.contains("w:cs=\"標楷體\"/></w:rPr><w:t>■</w:t></w:r><w:r><w:t>否"), paragraph)
    }

    /// Ordinals count the boxes of the original part, not the ■ that ticking the bullet adds.
    func testTickingTheBulletDoesNotShiftTheCount() throws {
        let body = TestXML.paragraph(id, pPr: TestXML.numbered, TestXML.run("□ 甲　□ 乙"))
        let out = try FormPlan(tickList: [id], boxTicks: [BoxTick(paragraphId: id, ordinal: 1)])
            .apply(toDocumentXML: TestXML.document(body)).documentXML
        XCTAssertEqual(try TestXML.text(id, in: out), "■■ 甲　□ 乙")
    }

    func testATickInsideDeletedContentIsRefused() throws {
        let kept = TestXML.paragraph("0000B001", TestXML.run("留"))
        let table = TestXML.table([TestXML.cell(TestXML.paragraph(id, TestXML.run("□ 是")) + TestXML.paragraph("0000A002"))])
        let input = TestXML.document(kept + table + TestXML.paragraph("0000B002", TestXML.run("□ 尾")))
        let ticks = [BoxTick(paragraphId: id)]
        for plan in [FormPlan(removals: [id], boxTicks: ticks), FormPlan(removedTables: ["0000A002"], boxTicks: ticks),
                     FormPlan(truncateFrom: "0000B002", boxTicks: [BoxTick(paragraphId: "0000B002")])] {
            XCTAssertThrowsError(try plan.apply(toDocumentXML: input)) {
                guard case .conflictingOperations = $0 as? FormError else { return XCTFail("\($0)") }
            }
        }
    }

    /// A plan with only ticks has work to do.
    func testATickIsAnOperation() {
        XCTAssertFalse(FormPlan().hasOperations)
        XCTAssertTrue(FormPlan(boxTicks: [BoxTick(paragraphId: id)]).hasOperations)
    }

    // MARK: Wingdings symbols

    func testOnlyTheTwoWingdingsBoxesClassifyAsBoxes() throws {
        func kinds(_ content: String) throws -> [ParagraphKind] {
            let body = TestXML.table([TestXML.cell(TestXML.paragraph("00000001", content))]) + TestXML.paragraph("00000002", content)
            return try FormClassifier.classify(documentXML: TestXML.document(body), numberingXML: nil).map(\.kind)
        }
        for char in ["F06F", "F0FE", "f06f"] {
            XCTAssertEqual(try kinds(sym(char) + TestXML.run("是")), [.checkboxLine, .checkboxLine], char)
        }
        XCTAssertEqual(try kinds(sym("F06F", font: "wingdings")), [.checkboxLine, .checkboxLine])
        for other in [sym("F0E0"), sym("F0A8"), sym("F06F", font: "Symbol"), sym("F06F", font: "Wingdings 2")] {
            XCTAssertEqual(try kinds(other + TestXML.run("是")), [.tableField, .body], other)
        }
        let inTextBox = "<w:r><w:pict><w:txbxContent><w:p>\(sym("F06F"))</w:p></w:txbxContent></w:pict></w:r>"
        XCTAssertEqual(try kinds(inTextBox), [.tableField, .body])
    }

    func testOnlyTheCodePointOfASymbolChanges() throws {
        let highlighted = "<w:rPr><w:highlight w:val=\"black\"/></w:rPr>"
        XCTAssertEqual(try tick(sym("F06F", rPr: highlighted) + TestXML.run("是"), [BoxTick(paragraphId: id)]),
                       document(sym("F0FE", rPr: highlighted) + TestXML.run("是")))
        XCTAssertEqual(try tick("<w:r><w:sym w:char='f06f' w:font='Wingdings'/></w:r>", [BoxTick(paragraphId: id)]),
                       document("<w:r><w:sym w:char='F0FE' w:font='Wingdings'/></w:r>"))
        assertRefused(sym("F0FE"), 1, .alreadyTicked(ordinal: 1))
    }

    func testSymbolsAndGlyphsAreNumberedTogether() throws {
        let content = { (a: String, b: String, c: String) in TestXML.run(a) + self.sym(b) + TestXML.run("乙 \(c)") }
        XCTAssertEqual(try tick(content("□", "F06F", "□"), [2, 3].map { BoxTick(paragraphId: id, ordinal: $0) }),
                       document(content("□", "F0FE", "■")))
    }

    func testCheckboxFontLeavesSymbolsAlone() throws {
        let input = TestXML.document(TestXML.paragraph(id, sym("F06F") + TestXML.run("是")))
        let result = try FormPlan(checkboxFont: "標楷體").apply(toDocumentXML: input)
        XCTAssertEqual(result.documentXML, input)
        XCTAssertEqual(result.skippedCheckboxRuns, 0)
    }
}
