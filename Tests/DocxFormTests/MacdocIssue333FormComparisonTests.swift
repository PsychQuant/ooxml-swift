// MacdocIssue333FormComparisonTests.swift — two filled copies of one form:
// what only one copy has is reported, what both have is not (macdoc#333).

import XCTest
@testable import DocxForm

final class MacdocIssue333FormComparisonTests: XCTestCase {

    // MARK: builders

    private func tc(_ content: String, vMerge: String? = nil, span: Int = 1) -> String {
        let merge = vMerge.map { $0.isEmpty ? "<w:vMerge/>" : "<w:vMerge w:val=\"\($0)\"/>" } ?? ""
        return TestXML.cell(content, tcPr: "<w:tcPr><w:gridSpan w:val=\"\(span)\"/>\(merge)</w:tcPr>")
    }

    private func p(_ runs: String...) -> String { TestXML.paragraph(nil, runs.joined()) }

    private func text(_ value: String, _ rPr: String = "") -> String {
        TestXML.run(value, rPr: rPr.isEmpty ? "" : "<w:rPr>\(rPr)</w:rPr>")
    }

    private func tbl(_ rows: [String]...) -> String {
        "<w:tbl><w:tblPr/><w:tblGrid/>\(rows.map { "<w:tr>\($0.joined())</w:tr>" }.joined())</w:tbl>"
    }

    private func form(_ body: String, core: String? = nil, numbering: [UInt8]? = nil) -> FormComparisonInput {
        FormComparisonInput(documentXML: TestXML.document(body + TestXML.bodySection),
                            corePropertiesXML: core.map { Array($0.utf8) }, numberingXML: numbering)
    }

    private func compare(_ a: String, _ b: String) throws -> [FormDifference] {
        try FormComparison.compare(form(a), form(b))
    }

    /// Differences in the only cell of a one-cell table.
    private func compareCells(_ a: String, _ b: String) throws -> [FormDifference] {
        try compare(tbl([tc(a)]), tbl([tc(b)]))
    }

    private let r1c1 = CellPosition.cell(table: 1, rows: 1...1, columns: 1...1)
    private let black = "<w:highlight w:val=\"black\"/>"

    // MARK: cells

    func testSameFormHasNoDifferences() throws {
        let table = tbl([tc(p(text("Name", black))), tc(p(text("A")), vMerge: "restart")],
                        [tc(p(text("Unit"))), tc(p(text("hidden")), vMerge: "")])
        XCTAssertEqual(try compare(table, table), [])
    }

    func testTextIsReportedAtItsCell() throws {
        XCTAssertEqual(
            try compare(tbl([tc(p(text("Name"))), tc(p(text("A")) + p(text("B")))]),
                        tbl([tc(p(text("Name"))), tc(p(text("A")))])),
            [.text(.cell(table: 1, rows: 1...1, columns: 2...2), first: "A\nB", second: "A")])
    }

    func testRunSplitsAreNotADifference() throws {
        XCTAssertEqual(try compareCells(p(text("ab", black)), p(text("a", black), text("b", black))), [])
    }

    func testSymbolCharactersCountAsText() throws {
        func box(_ code: String) -> String { p("<w:r><w:sym w:font=\"Wingdings\" w:char=\"\(code)\"/></w:r>") }
        XCTAssertEqual(try compareCells(box("F0A8"), box("F0FE")),
                       [.text(r1c1, first: "\u{F0A8}", second: "\u{F0FE}")])
    }

    func testParagraphsOutsideTablesAreNotCompared() throws {
        XCTAssertEqual(try compare(p(text("x")), p(text("y"))), [])
    }

    func testNestedTableIsItsOwnTable() throws {
        func nested(_ value: String) -> String { tbl([tc(tbl([tc(p(text(value)))]) + p())]) }
        XCTAssertEqual(try compare(nested("x"), nested("y")),
                       [.text(.cell(table: 2, rows: 1...1, columns: 1...1), first: "x", second: "y")])
    }

    // MARK: highlight and shading

    func testMarksOnAFieldBothCopiesHaveAreNotReported() throws {
        let marks = [black, "<w:highlight w:val=\"yellow\"/>", "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"D9D9D9\"/>"]
        // Different, blank, longer, shorter and partly equal values.
        let values = [("AB", "CD"), ("____", "CD"), ("A", "XYZ"), ("AC", "ABC"), ("AB", "ABC"), ("BC", "ABC"), ("AXC", "AYZC")]
        for mark in marks {
            for (first, second) in values {
                func field(_ value: String, _ after: String) -> String { p(text("Name: "), text(value, mark), text(after)) }
                for after in [("", ""), (" end", " end"), ("mr", "ms"), ("1", "2")] {
                    let a = field(first, after.0), b = field(second, after.1)
                    XCTAssertEqual(try compareCells(a, b).count, 1, "\(first) \(second) \(after)")
                    XCTAssertEqual(try compareCells(b, a).count, 1, "\(second) \(first) \(after)")
                }
            }
        }
    }

    func testMarksOnlyOneCopyHasAreReportedWhereTheTextDiffers() throws {
        let box = [FormattedText(value: "black", text: "□")]
        // On other text than the shared mark, in another colour, or added beside an unmarked neighbour.
        XCTAssertEqual(try compareCells(p(text("A"), text("□", black), text("x")), p(text("B□y"))).last,
                       .highlight(r1c1, first: box, second: []))
        XCTAssertEqual(try compareCells(p(text("A", black)), p(text("B", "<w:highlight w:val=\"yellow\"/>"))).last,
                       .highlight(r1c1, first: [FormattedText(value: "black", text: "A")],
                                  second: [FormattedText(value: "yellow", text: "B")]))
        XCTAssertEqual(try compareCells(p(text("A")), p(text("A"), text("□", black))).last,
                       .highlight(r1c1, first: [], second: box))
        XCTAssertEqual(try compareCells(p(), p(text("□", black))).last, .highlight(r1c1, first: [], second: box))
        XCTAssertEqual(try compareCells(p(text("ab"), text("c", black)), p(text("x", black), text("yz"))).last,
                       .highlight(r1c1, first: [FormattedText(value: "black", text: "c")],
                                  second: [FormattedText(value: "black", text: "x")]))
    }

    func testHighlightOnOneSide() throws {
        XCTAssertEqual(try compareCells(p(text("□", black), text("yes")), p(text("□yes"))),
                       [.highlight(r1c1, first: [FormattedText(value: "black", text: "□")], second: [])])
        XCTAssertEqual(try compareCells(p(text("x", "<w:highlight w:val=\"none\"/>")), p(text("x"))), [])
    }

    func testSameMarkOnAnotherBoxIsADifference() throws {
        let mark = [FormattedText(value: "black", text: "□")]
        XCTAssertEqual(
            try compareCells(p(text("□", black), text("A"), text("□"), text("B")),
                             p(text("□"), text("A"), text("□", black), text("B"))),
            [.highlight(r1c1, first: mark, second: mark)])
    }

    func testSharedHighlightAfterDifferentTextIsNotListed() throws {
        XCTAssertEqual(try compareCells(p(text("long"), text("□", black)), p(text("x"), text("□", black))),
                       [.text(r1c1, first: "long□", second: "x□")])
    }

    func testMarksOnDifferentBoxesAreReportedWhenTheTextDiffersToo() throws {
        let mark = [FormattedText(value: "black", text: "□")]
        XCTAssertEqual(
            try compareCells(p(text("□", black), text("A □B Name: Wang")),
                             p(text("□A "), text("□", black), text("B Name: Li"))),
            [.text(r1c1, first: "□A □B Name: Wang", second: "□A □B Name: Li"),
             .highlight(r1c1, first: mark, second: mark)])
        // Text changed on both sides of an unchanged marked box.
        XCTAssertEqual(try compareCells(p(text("1 yes"), text("□", black), text(" x 2")),
                                        p(text("3 yes"), text("□", black), text(" x 4"))),
                       [.text(r1c1, first: "1 yes□ x 2", second: "3 yes□ x 4")])
    }

    func testOnlyThePartWithoutCounterpartIsListed() throws {
        XCTAssertEqual(try compareCells(p(text("AB", black)), p(text("A", black), text("B"))),
                       [.highlight(r1c1, first: [FormattedText(value: "black", text: "B")], second: [])])
    }

    func testMarksInVeryLongDifferentTextsAreReportedNotDropped() throws {
        let long = String(repeating: "甲", count: 1500), other = String(repeating: "乙", count: 1500)
        XCTAssertEqual(try compareCells(p(text(long), text("□", black), text("1")), p(text(other + "□2"))).last,
                       .highlight(r1c1, first: [FormattedText(value: "black", text: "□")], second: []))
        XCTAssertEqual(try compareCells(p(text(long, black), text("1")), p(text(other, black), text("2"))).last,
                       .highlight(r1c1, first: [FormattedText(value: "black", text: long)],
                                  second: [FormattedText(value: "black", text: other)]))
        // The same marks in the same order, on different boxes.
        let half = String(long.prefix(505)), box = [FormattedText(value: "black", text: "□")]
        XCTAssertEqual(try compareCells(p(text("1" + half), text("□", black), text("是□否" + half + "2")),
                                        p(text("3" + half + "□是"), text("□", black), text("否" + half + "4"))).last,
                       .highlight(r1c1, first: box, second: box))
    }

    func testShadingThatDrawsWithThePatternColour() throws {
        func solid(_ color: String) -> String { p(text("x", "<w:shd w:val=\"solid\" \(color) w:fill=\"auto\"/>")) }
        XCTAssertEqual(try compareCells(solid("w:color=\"000000\""), solid("w:color=\"ffff00\"")),
                       [.shading(r1c1, first: [FormattedText(value: "solid/auto/000000", text: "x")],
                                 second: [FormattedText(value: "solid/auto/FFFF00", text: "x")])])
        func theme(_ extra: String) -> String {
            p(text("x", "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"DDDDDD\" w:themeFill=\"accent1\" \(extra)/>"))
        }
        XCTAssertEqual(try compareCells(theme(""), theme("w:themeFillTint=\"33\"")),
                       [.shading(r1c1, first: [FormattedText(value: "clear/accent1", text: "x")],
                                 second: [FormattedText(value: "clear/accent1+tint33", text: "x")])])
    }

    func testSameCodeInAnotherSymbolFont() throws {
        func symbol(_ font: String) -> String { p("<w:r><w:sym w:font=\"\(font)\" w:char=\"F052\"/></w:r>") }
        XCTAssertEqual(try compareCells(symbol("Wingdings"), symbol("Wingdings 2")),
                       [.symbolFont(r1c1, first: [FormattedText(value: "Wingdings", text: "\u{F052}")],
                                    second: [FormattedText(value: "Wingdings 2", text: "\u{F052}")])])
    }

    func testLegacyFormFields() throws {
        func field(_ data: String) -> String {
            p("<w:r><w:fldChar w:fldCharType=\"begin\"><w:ffData>\(data)</w:ffData></w:fldChar></w:r>"
                + "<w:r><w:instrText> FORM </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r>")
        }
        func box(_ state: String) -> String { field("<w:checkBox><w:default w:val=\"0\"/>\(state)</w:checkBox>") }
        XCTAssertEqual(try compareCells(box("<w:checked/>"), box("")), [.text(r1c1, first: "☒", second: "☐")])
        XCTAssertEqual(try compareCells(box("<w:checked w:val=\"0\"/>"), box("")), [])
        func list(_ choice: String) -> String {
            field("<w:ddList>\(choice)<w:listEntry w:val=\"A\"/><w:listEntry w:val=\"B\"/></w:ddList>")
        }
        XCTAssertEqual(try compareCells(list("<w:result w:val=\"1\"/>"), list("")), [.text(r1c1, first: "B", second: "A")])
    }

    func testTextInAFallbackCountsOnce() throws {
        let choice = "<mc:Choice Requires=\"w16se\"><w16se:symEx w16se:char=\"2611\"/></mc:Choice>"
        XCTAssertEqual(
            try compareCells(p("<w:r><mc:AlternateContent>\(choice)<mc:Fallback><w:t>☑</w:t></mc:Fallback></mc:AlternateContent></w:r>"), p()),
            [.text(r1c1, first: "☑", second: "")])
        let twice = "<mc:AlternateContent><mc:Choice Requires=\"x\">\(text("a"))</mc:Choice><mc:Fallback>\(text("a"))</mc:Fallback></mc:AlternateContent>"
        XCTAssertEqual(try compareCells(p(twice), p(text("a"))), [])
    }

    func testDeletedAndMovedAwayTextDoesNotCount() throws {
        let deleted = "<w:del w:id=\"1\"><w:r><w:sym w:font=\"Wingdings\" w:char=\"F0FE\"/><w:delText>x</w:delText></w:r></w:del>"
        XCTAssertEqual(try compareCells(p(deleted, text("a")), p(text("a"))), [])
        XCTAssertEqual(try compareCells(p("<w:moveFrom w:id=\"1\">\(text("a"))</w:moveFrom>", "<w:moveTo w:id=\"2\">\(text("a"))</w:moveTo>"),
                                        p(text("a"))), [])
        func gone(_ content: String) -> String { TestXML.paragraph(nil, pPr: "<w:pPr><w:rPr><w:del w:id=\"3\"/></w:rPr></w:pPr>", content) }
        XCTAssertEqual(try compareCells(p(text("a")) + gone(deleted), p(text("a"))), [])
        XCTAssertEqual(try compareCells(gone(text("a")) + p(text("b")), p(text("ab"))), [])
    }

    func testListBullets() throws {
        func copy(_ glyph: String) -> FormComparisonInput {
            form(tbl([tc(TestXML.paragraph(nil, pPr: TestXML.numbered, text("A")))]), numbering: TestXML.numbering(boxLevelText: glyph))
        }
        XCTAssertEqual(try FormComparison.compare(copy("□"), copy("■")), [.text(r1c1, first: "□A", second: "■A")])
        XCTAssertEqual(try FormComparison.compare(copy("%1."), copy("%1)")), [])
        let gone = TestXML.numbered.replacingOccurrences(of: "</w:pPr>", with: "<w:rPr><w:del w:id=\"3\"/></w:rPr></w:pPr>")
        func items(_ content: String) -> FormComparisonInput { form(tbl([tc(content)]), numbering: TestXML.numbering()) }
        XCTAssertEqual(try FormComparison.compare(
            items(TestXML.paragraph(nil, pPr: gone, text("a")) + TestXML.paragraph(nil, pPr: TestXML.numbered, text("b"))),
            items(TestXML.paragraph(nil, pPr: TestXML.numbered, text("ab")))), [])
        let body = tbl([tc(TestXML.paragraph(nil, pPr: TestXML.numbered, text("A")))])
        XCTAssertEqual(try FormComparison.compare(copy("□"), form(body)), [])
        let marked = TestXML.numbered.replacingOccurrences(of: "</w:pPr>", with: "<w:rPr>\(black)</w:rPr></w:pPr>")
        XCTAssertEqual(try FormComparison.compare(form(tbl([tc(TestXML.paragraph(nil, pPr: marked, text("A")))]), numbering: TestXML.numbering()), copy("□")),
                       [.highlight(r1c1, first: [FormattedText(value: "black", text: "□")], second: [])])
    }

    func testShading() throws {
        let yellow = "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"ffff00\"/>"
        XCTAssertEqual(try compareCells(p(text("x")), p(text("x", yellow))),
                       [.shading(r1c1, first: [], second: [FormattedText(value: "clear/FFFF00", text: "x")])])
        let plain = "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"auto\"/>"
        XCTAssertEqual(try compareCells(p(text("x")), p(text("x", plain))), [])
    }

    // MARK: structure

    func testTextInAContinuationCell() throws {
        func table(_ hidden: String) -> String {
            tbl([tc(p(text("A")), vMerge: "restart"), tc(p())], [tc(hidden, vMerge: ""), tc(p())])
        }
        XCTAssertEqual(try compare(table(p(text("left over"))), table(p())),
                       [.hiddenText(.cell(table: 1, rows: 2...2, columns: 1...1), first: "left over", second: "")])
    }

    func testTablesThatDoNotLineUpAreReportedOnce() throws {
        func row(_ count: Int, _ value: String) -> [String] { (0..<count).map { tc(p(text("\(value)\($0)"))) } }
        XCTAssertEqual(try compare(tbl(row(2, "a")), tbl(row(5, "b"))),
                       [.table(1, .size(firstRows: 1, firstColumns: 2, secondRows: 1, secondColumns: 5))])
        XCTAssertEqual(try compare(tbl([tc(p()), tc(p(), span: 2)]), tbl([tc(p(), span: 2), tc(p())])),
                       [.table(1, .mergedCells(first: ["r1c1", "r1c2-3"], second: ["r1c1-2", "r1c3"]))])
        XCTAssertEqual(try compare(tbl(row(1, "a")), tbl(row(1, "a")) + p() + tbl(row(1, "b"))),
                       [.table(2, .onlyInSecond)])
    }

    func testAnExtraTableDoesNotShiftTheOthers() throws {
        func field(_ label: String, _ value: String) -> String { tbl([tc(p(text(label))), tc(p(text(value)))]) }
        let shared = field("Name", "") + p() + field("Unit", "")
        XCTAssertEqual(try compare(shared, field("Note", "x") + p() + shared), [.table(1, .onlyInSecond)])
        XCTAssertEqual(try compare(field("Note", "x") + p() + field("Name", "a") + p() + field("Unit", ""), shared),
                       [.table(1, .onlyInFirst), .text(.cell(table: 2, rows: 1...1, columns: 2...2), first: "a", second: "")])
        // A table added inside a cell stays inside that cell.
        func outer(_ inner: String) -> String { tbl([tc(p(text("Outer")) + inner + p())]) + p() + shared }
        XCTAssertEqual(try compare(outer(field("Note", "x")), outer("")), [.table(2, .onlyInFirst)])
    }

    func testEachCopyWithItsOwnExtraTable() throws {
        func field(_ label: String) -> String { tbl([tc(p(text(label))), tc(p())]) + p() }
        XCTAssertEqual(try compare(field("Note") + field("Name") + field("Unit"), field("Name") + field("Unit") + field("Remark")),
                       [.table(1, .onlyInFirst), .table(3, .onlyInSecond)])
    }

    func testBlocksKeepTheirOrderWhenPairingAcrossGainsNoTable() throws {
        func block(_ a: String, _ b: String) -> String { tbl([tc(p(text(a))), tc(p(text(b)))]) + p() }
        func cell(_ table: Int, _ column: Int) -> CellPosition { .cell(table: table, rows: 1...1, columns: column...column) }
        // The first copy's second block equals the second copy's first, but
        // either way only one pair of tables has anything in common.
        XCTAssertEqual(try compare(block("K", "1") + block("L", "2"), block("L", "2") + block("L", "3")),
                       [.text(cell(1, 1), first: "K", second: "L"), .text(cell(1, 2), first: "1", second: "2"),
                        .text(cell(2, 2), first: "2", second: "3")])
    }

    func testRepeatedBlocksKeepTheirOrder() throws {
        func member(_ a: String, _ b: String) -> String { tbl([tc(p(text("Name"))), tc(p(text(a))), tc(p(text(b)))]) + p() }
        func cell(_ table: Int, _ column: Int) -> CellPosition { .cell(table: table, rows: 1...1, columns: column...column) }
        XCTAssertEqual(try compare(member("W", "1") + member("L", "2"), member("L", "2") + member("C", "3")),
                       [.text(cell(1, 2), first: "W", second: "L"), .text(cell(1, 3), first: "1", second: "2"),
                        .text(cell(2, 2), first: "L", second: "C"), .text(cell(2, 3), first: "2", second: "3")])
    }

    func testAddedRowsDoNotPairUnrelatedTables() throws {
        func table(_ label: String, rows: Int) -> String {
            "<w:tbl><w:tblPr/><w:tblGrid/>" + (1...rows).map { "<w:tr>\(tc(p(text("\(label)\($0)"))))</w:tr>" }.joined() + "</w:tbl>" + p()
        }
        let sizes: [FormDifference] = [
            .table(1, .size(firstRows: 2, firstColumns: 1, secondRows: 3, secondColumns: 1)),
            .table(2, .size(firstRows: 3, firstColumns: 1, secondRows: 4, secondColumns: 1)),
        ]
        let first = table("P", rows: 2) + table("Q", rows: 3), second = table("P", rows: 3) + table("Q", rows: 4)
        XCTAssertEqual(try compare(first, second), sizes)
        XCTAssertEqual(try compare(first, second + table("N", rows: 1)), sizes + [.table(3, .onlyInSecond)])
    }

    func testLayoutAndUnreadableTablesFindTheirCounterpart() throws {
        let note = tbl([tc(p(text("Note"))), tc(p()), tc(p())]) + p()
        func layout(_ value: String) -> String { tbl([tc(tbl([tc(p(text("Name"))), tc(p(text(value)))]) + p())]) + p() }
        XCTAssertEqual(try compare(note + layout("a"), layout("")),
                       [.table(1, .onlyInFirst), .text(.cell(table: 3, rows: 1...1, columns: 2...2), first: "a", second: "")])
        let unreadable = tbl([tc(p(text("x")), vMerge: "")]) + p()
        let found = try compare(unreadable, unreadable + note)
        guard found.count == 2, case .table(1, .unreadable) = found[0] else { return XCTFail("\(found)") }
        XCTAssertEqual(found[1], .table(2, .onlyInSecond))
    }

    func testTablesInTextBoxesAreNotCompared() throws {
        func box(_ value: String) -> String {
            let content = "<w:txbxContent>\(tbl([tc(p(text(value)))]))</w:txbxContent>"
            return p("<w:r><mc:AlternateContent><mc:Choice Requires=\"wps\">\(content)</mc:Choice><mc:Fallback>\(content)</mc:Fallback></mc:AlternateContent></w:r>")
        }
        XCTAssertEqual(try compare(box("x") + tbl([tc(p(text("a")))]), box("y") + tbl([tc(p(text("b")))])),
                       [.text(.cell(table: 3, rows: 1...1, columns: 1...1), first: "a", second: "b")])
    }

    func testTablesNestedInTablesThatDoNotLineUpAreStillCompared() throws {
        func nested(_ value: String, extra: Int) -> String {
            tbl([tc(tbl([tc(p(text(value)))]) + p())] + (0..<extra).map { _ in tc(p()) })
        }
        XCTAssertEqual(try compare(nested("x", extra: 0), nested("y", extra: 1)),
                       [.table(1, .size(firstRows: 1, firstColumns: 1, secondRows: 1, secondColumns: 2)),
                        .text(.cell(table: 2, rows: 1...1, columns: 1...1), first: "x", second: "y")])
    }

    func testAnotherRootIsAnErrorNotAnEmptyResult() throws {
        let other = FormComparisonInput(documentXML: Array("<ns0:document><ns0:body/></ns0:document>".utf8),
                                        corePropertiesXML: nil, numberingXML: nil)
        XCTAssertThrowsError(try FormComparison.compare(other, form(""))) {
            XCTAssertEqual($0 as? FormComparisonError, .notAWordDocument(root: "ns0:document"))
        }
    }

    func testUnreadableGridIsReportedEvenWhenBothSidesHaveIt() throws {
        let table = tbl([tc(p(text("x")), vMerge: "")])
        guard case .table(1, .unreadable(let first?, let second?))? = try compare(table, table).first else {
            return XCTFail("expected an unreadable table")
        }
        XCTAssertEqual(first, second)
    }

    // MARK: properties

    func testCoreProperties() throws {
        func core(_ creator: String, _ editor: String) -> String {
            "<cp:coreProperties xmlns:cp=\"c\" xmlns:dc=\"d\"><dc:creator>\(creator)</dc:creator>"
                + "<cp:lastModifiedBy>\(editor)</cp:lastModifiedBy></cp:coreProperties>"
        }
        XCTAssertEqual(try FormComparison.compare(form("", core: core("A", "B")), form("", core: core("A", "C"))),
                       [.lastModifiedBy(first: "B", second: "C")])
        XCTAssertEqual(try FormComparison.compare(form("", core: core("A", "")), form("")),
                       [.creator(first: "A", second: "")])
        XCTAssertThrowsError(try FormComparison.compare(form("", core: "<a>"), form("")))
    }
}
