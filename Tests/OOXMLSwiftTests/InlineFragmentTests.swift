import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// `Paragraph.inlineFragments()` (PsychQuant/ooxml-swift#290).
///
/// Every fixture is synthetic. `read` checks each one twice, through the
/// typed model and through the tree-backed view of the same file, and the
/// two have to agree.
final class InlineFragmentTests: XCTestCase {

    // MARK: - Order inside a run

    func testBreakKeepsItsPlaceInTheText() throws {
        XCTAssertEqual(try outline("<w:r><w:t>a</w:t><w:br/><w:t>bc</w:t></w:r>"), ["a", "<br>", "bc"])
        XCTAssertEqual(try outline("<w:r><w:t>ab</w:t><w:br/><w:t>c</w:t></w:r>"), ["ab", "<br>", "c"])
    }

    func testTabKeepsItsPlaceInTheText() throws {
        XCTAssertEqual(try outline("<w:r><w:t>a</w:t><w:tab/><w:t>bc</w:t></w:r>"), ["a", "<tab>", "bc"])
        XCTAssertEqual(try outline("<w:r><w:t>ab</w:t><w:tab/><w:t>c</w:t></w:r>"), ["ab", "<tab>", "c"])
    }

    func testElementsBeforeAndAfterTheText() throws {
        XCTAssertEqual(try outline("<w:r><w:tab/><w:t>a</w:t><w:cr/></w:r>"), ["<tab>", "a", "<br>"])
        XCTAssertEqual(try outline("<w:r><w:t>a</w:t><w:br/><w:br/></w:r>"), ["a", "<br>", "<br>"])
    }

    func testBreakKinds() throws {
        XCTAssertEqual(
            try outline(#"<w:r><w:t>a</w:t><w:br w:type="page"/><w:t>b</w:t><w:br w:type="column"/><w:t>c</w:t><w:br w:type="textWrapping" w:clear="all"/></w:r>"#),
            ["a", "<page>", "b", "<column>", "c", "<br>"])
    }

    func testHyphensAreTextAndRenderedPageBreakIsNotContent() throws {
        XCTAssertEqual(
            try outline("<w:r><w:t>a</w:t><w:noBreakHyphen/><w:t>b</w:t><w:softHyphen/><w:lastRenderedPageBreak/><w:t>c</w:t></w:r>"),
            ["a\u{2011}b\u{00AD}c"])
    }

    func testSymbolAndReferences() throws {
        XCTAssertEqual(
            try outline(#"<w:r><w:t>a</w:t><w:sym w:font="Wingdings" w:char="F0FE"/><w:t>b</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="3"/></w:r><w:r><w:commentReference w:id="4"/></w:r>"#),
            ["a", "<sym Wingdings F0FE>", "b", "<footnote 2>", "<endnote 3>", "<comment 4>"])
    }

    func testFormattingOfTheRunIsOnEveryPiece() throws {
        let fragments = try read("<w:r><w:rPr><w:b/></w:rPr><w:t>a</w:t><w:br/><w:t>b</w:t></w:r><w:r><w:t>c</w:t></w:r>")
        XCTAssertEqual(fragments.map { $0.formatting?.bold }, [true, true, true, false])
    }

    func testAdjacentRunsStaySeparate() throws {
        XCTAssertEqual(
            try outline("<w:r><w:t>a</w:t><w:t>b</w:t></w:r><w:r><w:t>c</w:t></w:r>"), ["ab", "c"])
    }

    // MARK: - Tracked changes

    /// The four paragraphs of PsychQuant/macdoc#239.
    func testRevisionViews() throws {
        let paragraphs = [
            #"<w:r><w:t xml:space="preserve">Base text. </w:t></w:r><w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t xml:space="preserve">Inserted by A. </w:t></w:r></w:ins><w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve">Deleted by A. </w:delText></w:r></w:del><w:r><w:t>End.</w:t></w:r>"#,
            #"<w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t xml:space="preserve">Alpha </w:t></w:r><w:del w:id="4" w:author="B" w:date="2026-01-02T00:00:00Z"><w:r><w:delText xml:space="preserve">beta </w:delText></w:r></w:del><w:r><w:t>gamma.</w:t></w:r></w:ins>"#,
            #"<w:pPr><w:rPr><w:del w:id="5" w:author="B" w:date="2026-01-02T00:00:00Z"/></w:rPr></w:pPr><w:del w:id="6" w:author="B" w:date="2026-01-02T00:00:00Z"><w:r><w:delText>Whole paragraph deleted.</w:delText></w:r></w:del>"#,
            #"<w:r><w:t xml:space="preserve">Four conditions were </w:t></w:r><w:del w:id="7" w:author="B" w:date="2026-01-02T00:00:00Z"><w:r><w:delText xml:space="preserve">not </w:delText></w:r></w:del><w:r><w:t>ambiguous.</w:t></w:r>"#,
        ]
        let accepted = try paragraphs.map { try text(of: $0, showing: .accepted) }
        XCTAssertEqual(accepted, ["Base text. Inserted by A. End.", "Alpha gamma.", "", "Four conditions were ambiguous."])
        let original = try paragraphs.map { try text(of: $0, showing: .original) }
        XCTAssertEqual(original, ["Base text. Deleted by A. End.", "", "Whole paragraph deleted.", "Four conditions were not ambiguous."])
        let all = try paragraphs.map { try text(of: $0, showing: .all) }
        XCTAssertEqual(all[1], "Alpha beta gamma.")
    }

    func testNestedRevisionsAreListedOutermostFirst() throws {
        let fragments = try read(#"<w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>x</w:t></w:r><w:del w:id="4" w:author="B" w:date="2026-01-02T00:00:00Z"><w:r><w:rPr><w:i/></w:rPr><w:delText>y</w:delText></w:r></w:del></w:ins>"#)
        let day = 86_400.0
        let first = Date(timeIntervalSince1970: 1_767_225_600)
        let insertion = InlineRevision(type: .insertion, author: "A", date: first, id: 3)
        XCTAssertEqual(fragments.map(\.revisions), [
            [insertion],
            [insertion, InlineRevision(type: .deletion, author: "B", date: first + day, id: 4)],
        ])
        XCTAssertEqual(fragments[1].formatting?.italic, true)
    }

    func testMovedTextShowsOnceInEachView() throws {
        let xml = #"<w:moveFromRangeStart w:id="1" w:name="m"/><w:moveFrom w:id="2" w:author="A"><w:r><w:t>moved</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="1"/><w:r><w:t>-</w:t></w:r><w:moveToRangeStart w:id="3" w:name="m"/><w:moveTo w:id="4" w:author="A"><w:r><w:t>moved</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="3"/>"#
        XCTAssertEqual(try text(of: xml, showing: .accepted), "-moved")
        XCTAssertEqual(try text(of: xml, showing: .original), "moved-")
    }

    func testRevisionInsideHyperlinkAndHyperlinkInsideRevision() throws {
        let fragments = try read(#"<w:hyperlink w:anchor="here"><w:r><w:t>a</w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>b</w:t></w:r></w:ins><w:r><w:t>c</w:t></w:r></w:hyperlink><w:ins w:id="2" w:author="A"><w:hyperlink r:id="rId7"><w:r><w:t>d</w:t></w:r></w:hyperlink></w:ins>"#)
        XCTAssertEqual(fragments.map(describe), ["a", "b", "c", "d"])
        XCTAssertEqual(fragments.map { $0.revisions.compactMap(\.id) }, [[], [1], [], [2]])
        XCTAssertEqual(Set(fragments[0...2].map { $0.containers.map(\.index) }).count, 1)
        XCTAssertEqual(fragments[1].containers.map(\.kind),
                       [.hyperlink(relationshipId: nil, anchor: "here", url: nil, tooltip: nil)])
        guard case .hyperlink(relationshipId: "rId7", anchor: nil, url: _, tooltip: nil)? = fragments[3].containers.first?.kind
        else { return XCTFail("\(fragments[3].containers)") }
    }

    func testTargetOfAHyperlinkInsideARevision() throws {
        let document = try XMLDocument(xmlString: #"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:ins w:id="2" w:author="A"><w:hyperlink r:id="rId7"><w:r><w:t>d</w:t></w:r></w:hyperlink></w:ins></w:p>"#)
        var relationships = RelationshipsCollection()
        relationships.relationships = [Relationship(id: "rId7", type: .hyperlink, target: "https://example.com/")]
        let paragraph = try DocxReader.parseParagraph(
            from: try XCTUnwrap(document.rootElement()), relationships: relationships,
            styles: [], numbering: Numbering())
        XCTAssertEqual(paragraph.inlineFragments().first?.containers.map(\.kind),
                       [.hyperlink(relationshipId: "rId7", anchor: nil, url: "https://example.com/", tooltip: nil)])
    }

    func testParagraphMark() throws {
        func mark(_ revision: String) throws -> Paragraph {
            try paragraph("<w:pPr><w:rPr>\(revision)</w:rPr></w:pPr><w:r><w:t>a</w:t></w:r>")
        }
        let deleted = try mark(#"<w:del w:id="5" w:author="B"/>"#)
        XCTAssertEqual(deleted.markRevisions, [InlineRevision(type: .deletion, author: "B", id: 5)])
        XCTAssertFalse(deleted.isMarkVisible(in: .accepted))
        XCTAssertTrue(deleted.isMarkVisible(in: .original))

        let inserted = try mark(#"<w:ins w:id="6" w:author="B" w:date="2026-01-01T00:00:00Z"/>"#)
        XCTAssertEqual(inserted.markRevisions.map(\.type), [.insertion])
        XCTAssertTrue(inserted.isMarkVisible(in: .accepted))
        XCTAssertFalse(inserted.isMarkVisible(in: .original))

        let plain = try mark("<w:b/>")
        XCTAssertEqual(plain.markRevisions, [])
        XCTAssertTrue(plain.isMarkVisible(in: .accepted))
    }

    // MARK: - Containers

    func testContainersInSourceOrder() throws {
        let fragments = try read("""
            <w:r><w:t>1</w:t></w:r>\
            <w:hyperlink w:anchor="x" w:tooltip="tip"><w:r><w:t>2</w:t></w:r></w:hyperlink>\
            <w:fldSimple w:instr=" SEQ Table "><w:r><w:t>3</w:t></w:r></w:fldSimple>\
            <w:sdt><w:sdtPr><w:alias w:val="Name"/><w:tag w:val="t"/><w:id w:val="9"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>4</w:t><w:br/></w:r></w:sdtContent></w:sdt>\
            <m:oMath><m:r><m:t>5</m:t></m:r></m:oMath>\
            <w:smartTag w:uri="u" w:element="e"><w:smartTagPr/><w:r><w:t>6</w:t></w:r></w:smartTag>\
            <w:customXml w:element="e"><w:r><w:t>7</w:t></w:r></w:customXml>\
            <w:bdo w:val="rtl"><w:r><w:t>8</w:t></w:r></w:bdo>\
            <w:r><w:t>9</w:t></w:r>
            """)
        XCTAssertEqual(fragments.map(describe), ["1", "2", "3", "4", "<br>", "<math>", "6", "7", "8", "9"])
        XCTAssertEqual(fragments[1].containers.map(\.kind),
                       [.hyperlink(relationshipId: nil, anchor: "x", url: nil, tooltip: "tip")])
        XCTAssertEqual(fragments[2].containers.map(\.kind), [.field(instruction: " SEQ Table ", part: .result)])
        XCTAssertEqual(fragments[3].containers.map(\.kind),
                       [.contentControl(id: 9, tag: "t", alias: "Name", type: .plainText)])
        XCTAssertEqual(fragments.filter { $0.containers.isEmpty }.count, 6)
    }

    func testNestedContentControlKeepsItsPlace() throws {
        XCTAssertEqual(
            try outline("<w:sdt><w:sdtContent><w:r><w:t>a</w:t></w:r><w:sdt><w:sdtContent><w:r><w:t>b</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t>c</w:t></w:r></w:sdtContent></w:sdt>"),
            ["a", "b", "c"])
    }

    func testRevisionInsideSimpleField() throws {
        let xml = #"<w:fldSimple w:instr="REF x"><w:r><w:t>a</w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>b</w:t></w:r></w:ins><w:r><w:t>c</w:t></w:r></w:fldSimple>"#
        XCTAssertEqual(try outline(xml), ["a", "b", "c"])
    }

    func testComplexField() throws {
        let fragments = try read(#"<w:r><w:t>see </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF </w:instrText></w:r><w:r><w:instrText xml:space="preserve">x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Table 1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>.</w:t></w:r>"#)
        XCTAssertEqual(fragments.filter { !$0.isFieldCode }.map(describe), ["see ", "Table 1", "."])
        XCTAssertEqual(fragments[3].containers.map(\.kind), [.field(instruction: " REF x ", part: .result)])
        XCTAssertEqual(fragments[1].containers.map(\.kind), [.field(instruction: " REF x ", part: .instruction)])
        XCTAssertEqual(fragments[4].containers, [])
    }

    func testFieldNestedInAnInstructionIsNotDisplayed() throws {
        let begin = #"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#
        let separate = #"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#
        let end = #"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        let fragments = try read(begin + "<w:r><w:instrText>IF </w:instrText></w:r>"
            + begin + "<w:r><w:instrText>PAGE</w:instrText></w:r>" + separate + "<w:r><w:t>1</w:t></w:r>" + end
            + "<w:r><w:instrText> = 1</w:instrText></w:r>" + separate + "<w:r><w:t>yes</w:t></w:r>" + end)
        XCTAssertEqual(fragments.filter { !$0.isFieldCode }.map(describe), ["yes"])
        XCTAssertEqual(fragments.last?.containers.map(\.kind), [.field(instruction: "IF  = 1", part: .result)])
    }

    func testInstructionInEachView() throws {
        func char(_ type: String) -> String { #"<w:r><w:fldChar w:fldCharType="\#(type)"/></w:r>"# }
        let field = char("begin")
            + #"<w:del w:id="1" w:author="A"><w:r><w:delInstrText>OLD</w:delInstrText></w:r></w:del>"#
            + #"<w:ins w:id="2" w:author="A"><w:r><w:instrText>NEW</w:instrText></w:r></w:ins>"#
            + char("separate") + "<w:r><w:t>a</w:t></w:r>" + char("end")
        for treeBacked in [false, true] {
            let paragraph = try paragraph(field, treeBacked: treeBacked)
            let instructions = [RevisionView.accepted, .original, .all].map { view -> String? in
                guard case .field(let instruction, _)? = paragraph.inlineFragments(showing: view).last?.containers.first?.kind
                else { return nil }
                return instruction
            }
            XCTAssertEqual(instructions, ["NEW", "OLD", "OLDNEW"])
        }
    }

    func testFieldsLeftOpenAreLimited() throws {
        let begin = #"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#
        let end = #"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        let text = "<w:r><w:t>a</w:t></w:r>"
        let open = try read(String(repeating: begin, count: 100) + text)
        XCTAssertEqual(open.count, 100 - 64 + 1)
        XCTAssertEqual(describe(open[0]), "<unsupported fldChar>")
        XCTAssertEqual(open.last?.containers.count, 64)
        // Each end closes the field it belongs to, read or not.
        let closed = try read(String(repeating: begin, count: 100) + String(repeating: end, count: 99) + text + end + text)
        XCTAssertEqual(closed.suffix(2).map(\.containers.count), [1, 0])
    }

    func testFieldThatStartsInAnEarlierParagraph() throws {
        XCTAssertEqual(
            try outline(#"<w:r><w:t>result</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>after</w:t></w:r>"#),
            ["result", "after"])
    }

    func testRuby() throws {
        let fragments = try read("<w:r><w:ruby><w:rubyPr/><w:rt><w:r><w:t>kan</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>漢</w:t></w:r></w:rubyBase></w:ruby></w:r>")
        XCTAssertEqual(fragments.map(describe), ["漢"])
        XCTAssertEqual(fragments[0].containers.map(\.kind), [.ruby(annotation: "kan")])
    }

    // MARK: - Formulas, pictures, alternate content

    func testFormulas() throws {
        let inline = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"
        let fragments = try read("<w:r><w:t>a</w:t></w:r>\(inline)<w:r><w:t>b</w:t></w:r><m:oMathPara>\(inline)</m:oMathPara><w:r><w:t>c</w:t>\(inline)<w:t>d</w:t></w:r>")
        XCTAssertEqual(fragments.map(describe), ["a", "<math>", "b", "<display math>", "c", "<math>", "d"])
        guard case .formula(let xml, _) = fragments[1].content else { return XCTFail("not a formula") }
        XCTAssertEqual(OMMLParser.parse(xml: xml).visibleText, "x")
    }

    func testPictureAndUnreadableDrawing() throws {
        let picture = #"<w:drawing><wp:inline><wp:extent cx="10" cy="20"/><wp:docPr id="1" name="P" descr="alt"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId8"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#
        let chart = #"<w:drawing><wp:inline><wp:extent cx="10" cy="20"/><wp:docPr id="1" name="C"/><a:graphic><a:graphicData/></a:graphic></wp:inline></w:drawing>"#
        XCTAssertEqual(
            try outline("<w:r><w:t>a</w:t>\(picture)<w:t>b</w:t></w:r><w:r>\(chart)<w:t>c</w:t></w:r>"),
            ["a", "<picture rId8>", "b", "<unsupported drawing>", "c"])
    }

    func testDrawingWithMoreThanAPictureIsNotAPicture() throws {
        func drawing(_ data: String) -> String {
            #"<w:drawing><wp:inline><wp:extent cx="10" cy="20"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData>\#(data)</a:graphicData></a:graphic></wp:inline></w:drawing>"#
        }
        let picture = #"<pic:pic><pic:blipFill><a:blip r:embed="rId8"/></pic:blipFill></pic:pic>"#
        let box = drawing("<v:box><w:txbxContent><w:p><w:r>\(drawing(picture))</w:r></w:p><w:p><w:r><w:t>caption</w:t></w:r></w:p></w:txbxContent></v:box>")
        XCTAssertEqual(try outline("<w:r><w:t>a</w:t>\(box)<w:t>b</w:t></w:r>"), ["a", "<unsupported drawing>", "b"])
        XCTAssertEqual(try outline("<w:r>\(box)</w:r>"), ["<unsupported drawing>"])
        XCTAssertEqual(try outline("<w:r>\(drawing("<v:group>\(picture)\(picture)</v:group>"))</w:r>"), ["<unsupported drawing>"])
        XCTAssertEqual(
            try outline(#"<w:r><mc:AlternateContent><mc:Choice Requires="wps">\#(box)</mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent></w:r>"#),
            ["<unsupported AlternateContent>"])
    }

    func testAlternateContentListsOneBranch() throws {
        let math = "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>"
        XCTAssertEqual(
            try outline(#"<mc:AlternateContent><mc:Choice Requires="wps">\#(math)</mc:Choice><mc:Fallback><w:r><w:t>x</w:t></w:r></mc:Fallback></mc:AlternateContent>"#),
            ["<math>"])
        XCTAssertEqual(
            try outline(#"<mc:AlternateContent><mc:Choice Requires="x"><w:r><w:object/></w:r></mc:Choice><mc:Fallback><w:r><w:t>text</w:t></w:r></mc:Fallback></mc:AlternateContent>"#),
            ["text"])
        XCTAssertEqual(
            try outline(#"<w:r><w:t>a</w:t><mc:AlternateContent><mc:Choice Requires="x"><w:object/></mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent><w:t>b</w:t></w:r>"#),
            ["a", "<unsupported AlternateContent>", "b"])
    }

    func testUnreadableBranchLeavesNoTrace() throws {
        XCTAssertEqual(
            try outline(#"<w:r><w:t>a</w:t><mc:AlternateContent><mc:Choice Requires="x"><w:t>lost</w:t><w:object/></mc:Choice><mc:Fallback><w:t>b</w:t></mc:Fallback></mc:AlternateContent></w:r>"#).joined(),
            "ab")
        let begin = #"<w:fldChar w:fldCharType="begin"/><w:instrText>X</w:instrText>"#
        let fragments = try read(#"<w:r><w:t>a</w:t><mc:AlternateContent><mc:Choice Requires="x">\#(begin)<w:object/></mc:Choice><mc:Fallback><w:t>b</w:t></mc:Fallback></mc:AlternateContent><w:t>c</w:t></w:r><w:hyperlink w:anchor="x"><w:r><w:t>d</w:t></w:r></w:hyperlink>"#)
        XCTAssertEqual(fragments.map(describe).joined(separator: "|").replacingOccurrences(of: "b|c", with: "bc"), "a|bc|d")
        XCTAssertEqual(fragments.map { $0.containers.map(\.index) }.last, [0])
        XCTAssertFalse(fragments.contains(where: \.isFieldCode))
    }

    func testUnknownElementsAreListed() throws {
        XCTAssertEqual(
            try outline(#"<w:r><w:t>a</w:t><w:object/><w:t>b</w:t></w:r><w:contentPart r:id="rId9"/><v:thing/><w:bookmarkStart w:id="0" w:name="n"/><w:bookmarkEnd w:id="0"/><w:proofErr w:type="spellStart"/>"#),
            ["a", "<unsupported object>", "b", "<unsupported contentPart>", "<unsupported thing>"])
    }

    // MARK: - Whitespace

    func testWhitespaceOnlyTextInRawParts() throws {
        let space = #"<w:r><w:t xml:space="preserve"> </w:t></w:r>"#
        let link = #"<w:hyperlink w:anchor="x"><w:r><w:t>link</w:t></w:r></w:hyperlink>"#
        XCTAssertEqual(
            try outline(#"<w:r><w:t>a</w:t></w:r>\#(space)<w:ins w:id="1" w:author="A">\#(link)\#(space)<w:r><w:t>b</w:t></w:r></w:ins>\#(space)<w:r><w:t>c</w:t></w:r>"#),
            ["a", " ", "link", " ", "b", " ", "c"])
        XCTAssertEqual(
            try outline(#"<w:sdt><w:sdtContent><w:r><w:t>a</w:t></w:r>\#(space)<w:r><w:t>b</w:t></w:r></w:sdtContent></w:sdt>"#),
            ["a", " ", "b"])
        XCTAssertEqual(
            try outline(#"<w:del w:id="2" w:author="A"><w:r><w:delText>a</w:delText></w:r><w:r><w:delText xml:space="preserve"> </w:delText><w:tab/><w:delText xml:space="preserve">  </w:delText></w:r></w:del>"#),
            ["a", " ", "<tab>", "  "])
    }

    /// Foundation on macOS drops whitespace-only text, and the reader looks it
    /// up by counting `<w:t>`; text kept as raw XML has to be counted too.
    func testWhitespaceOnlyTextAfterRawParts() throws {
        let space = #"<w:r><w:t xml:space="preserve"> </w:t></w:r>"#
        func run(_ text: String) -> String { "<w:r><w:t>\(text)</w:t></w:r>" }
        func control(_ content: String) -> String { "<w:sdt><w:sdtContent>\(content)</w:sdtContent></w:sdt>" }
        XCTAssertEqual(
            try outline(control(run("a")) + space + run("b") + space + run("c")),
            ["a", " ", "b", " ", "c"])
        XCTAssertEqual(
            try outline(control(run("a") + space + control(run("b") + space + run("c")) + run("d")) + space + run("e")),
            ["a", " ", "b", " ", "c", "d", " ", "e"])
        XCTAssertEqual(
            try outline(#"<mc:AlternateContent><mc:Choice Requires="wps">\#(run("a"))\#(space)\#(run("b"))</mc:Choice><mc:Fallback>\#(run("z"))</mc:Fallback></mc:AlternateContent>\#(space)\#(run("c"))"#),
            ["a", " ", "b", " ", "c"])
        XCTAssertEqual(
            try outline(#"<w:fldSimple w:instr="X"><w:hyperlink w:anchor="x">\#(run("a"))\#(space)</w:hyperlink></w:fldSimple>\#(run("b"))\#(space)\#(run("c"))"#),
            ["a", " ", "b", " ", "c"])
    }

    // MARK: - Blocks

    func testParagraphWithoutAVisibleMarkIsJoinedWithTheNext() throws {
        func link(_ text: String) -> String { #"<w:hyperlink w:anchor="x"><w:r><w:t>\#(text)</w:t></w:r></w:hyperlink>"# }
        let deleted = #"<w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr>"#
        let children: [BodyChild] = try [
            .paragraph(paragraph(deleted + link("a"))), .paragraph(paragraph(deleted + link("b"))),
            .paragraph(paragraph(link("c"))), .paragraph(paragraph(link("d"))),
        ]
        let accepted = children.blocks(showing: .accepted)
        XCTAssertEqual(accepted.map(\.index), [2, 3])
        XCTAssertEqual(accepted.map { $0.inlineFragments().map(describe) }, [["a", "b", "c"], ["d"]])
        XCTAssertEqual(accepted[0].inlineFragments().flatMap { $0.containers.map(\.index) }, [0, 1, 2])
        XCTAssertEqual(accepted[0].child, children[2])
        XCTAssertEqual(children.blocks(showing: .original).map(\.index), [0, 1, 2, 3])
        XCTAssertEqual(children.blocks(showing: .all).map(\.index), [0, 1, 2, 3])
    }

    func testInsertedMarkIsJoinedInTheOriginalView() throws {
        let inserted = #"<w:pPr><w:rPr><w:ins w:id="1" w:author="A"/></w:rPr></w:pPr>"#
        let children: [BodyChild] = try [
            .paragraph(paragraph(inserted + "<w:r><w:t>a</w:t></w:r>")), .paragraph(paragraph("<w:r><w:t>b</w:t></w:r>")),
        ]
        XCTAssertEqual(children.blocks(showing: .original).map { $0.inlineFragments().map(describe) }, [["a", "b"]])
        XCTAssertEqual(children.blocks(showing: .accepted).map(\.index), [0, 1])
    }

    func testMarkersDoNotSeparateJoinedParagraphs() throws {
        let deleted = #"<w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr>"#
        let url = try makeDocx(body: "<w:p>\(deleted)<w:r><w:t>a</w:t></w:r></w:p>"
            + #"<w:bookmarkEnd w:id="0"/><w:commentRangeEnd w:id="0"/>"#
            + "<w:p>\(deleted)<w:r><w:t>b</w:t></w:r></w:p><w:p><w:r><w:t>c</w:t></w:r></w:p>"
            + "<w:p>\(deleted)<w:r><w:t>d</w:t></w:r></w:p><w:altChunk/><w:p><w:r><w:t>e</w:t></w:r></w:p>")
        defer { try? FileManager.default.removeItem(at: url) }
        var document = try DocxReader.read(from: url)
        defer { document.close() }
        let blocks = document.body.children.blocks(showing: .accepted)
        XCTAssertEqual(blocks.map(\.index), [1, 2, 4, 5, 6, 7])
        XCTAssertEqual(blocks.map { $0.inlineFragments().map(describe) }, [[], [], ["a", "b", "c"], ["d"], [], ["e"]])
    }

    func testDeletedMarkWithoutAParagraphToJoin() throws {
        let deleted = #"<w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr>"#
        let gone = #"<w:del w:id="2" w:author="A"><w:r><w:delText>a</w:delText></w:r></w:del>"#
        let table = BodyChild.table(Table(rows: []))
        let children: [BodyChild] = try [
            .paragraph(paragraph(deleted + gone)), table,
            .paragraph(paragraph(deleted + "<w:r><w:t>b</w:t></w:r>")), table,
            .paragraph(paragraph(deleted + gone)),
        ]
        XCTAssertEqual(children.blocks(showing: .accepted).map(\.index), [1, 2, 3])
        XCTAssertEqual(children.blocks(showing: .original).map(\.index), [0, 1, 2, 3, 4])
    }

    // MARK: - Edited and API-built paragraphs

    func testEditMakesTheRecordedOrderVoid() throws {
        var paragraph = try paragraph("<w:r><w:t>a</w:t><w:br/><w:t>bc</w:t></w:r>")
        paragraph.runs[0].properties.bold = true
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["a", "<br>", "bc"])
        paragraph.runs[0].text = "new"
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["new", "<br>"])
    }

    func testEditedRawElement() throws {
        var paragraph = try paragraph("<w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r>")
        paragraph.runs[0].rawElements = [RawElement(name: "tab", xml: "<w:tab/>")]
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["ab", "<tab>"])
        paragraph.runs[0].rawElements = nil
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["ab"])
    }

    func testEditedDrawing() throws {
        let picture = #"<pic:pic><pic:blipFill><a:blip r:embed="rId8"/></pic:blipFill></pic:pic>"#
        var paragraph = try paragraph(#"<w:r><w:drawing><wp:inline><wp:extent cx="10" cy="20"/><wp:docPr id="1" name="P"/><a:graphic><a:graphicData><v:group>\#(picture)</v:group></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#)
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["<unsupported drawing>"])
        // The writer writes the edited picture, not the group.
        paragraph.runs[0].drawing?.width = 30
        XCTAssertEqual(paragraph.inlineFragments().map(\.content), [.drawing(try XCTUnwrap(paragraph.runs[0].drawing))])
    }

    func testEditedSimpleField() throws {
        var paragraph = try paragraph(#"<w:fldSimple w:instr="X"><w:r><w:t>a</w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>b</w:t></w:r></w:ins></w:fldSimple>"#)
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["a", "b"])
        paragraph.fieldSimples[0].runs = [Run(text: "new")]
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["new"])
    }

    func testEditedContentControl() throws {
        var paragraph = try paragraph("<w:sdt><w:sdtContent><w:r><w:t>a</w:t></w:r><w:sdt><w:sdtContent><w:r><w:t>b</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t>c</w:t></w:r></w:sdtContent></w:sdt>")
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["a", "b", "c"])
        paragraph.contentControls[0].content = "<w:r><w:t>new</w:t></w:r>"
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["new", "b"])
        paragraph.contentControls[0].children = []
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["new"])
    }

    func testEditedHyperlink() throws {
        var paragraph = try paragraph(#"<w:hyperlink w:anchor="x"><w:r><w:t>a</w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>b</w:t></w:r></w:ins><w:r><w:t>c</w:t></w:r></w:hyperlink>"#)
        paragraph.hyperlinks[0].runs = [Run(text: "new")]
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["new", "b"])
    }

    func testAPIBuiltParagraph() {
        var paragraph = Paragraph(text: "a")
        paragraph.hasPageBreak = true
        paragraph.hyperlinks = [.external(id: "h", text: "link", url: "https://example.com/", relationshipId: "rId1")]
        paragraph.contentControls = [.plainText(tag: "t", alias: "n", content: "x < y")]
        paragraph.footnoteIds = [1]
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["<page>", "a", "x < y", "link", "<footnote 1>"])
    }

    func testAnnotationOfTheRunIsOnItsText() throws {
        var code = Run(text: "x")
        code.semantic = SemanticAnnotation(type: .codeBlock)
        let fragments = Paragraph(runs: [Run(text: "a"), code, Run(text: "b")]).inlineFragments()
        XCTAssertEqual(fragments.map { $0.semantic?.type }, [nil, .codeBlock, nil])
        // `DocxReader` marks this run as a formula; its text is not one.
        let mixed = try read("<w:r><w:t>a</w:t><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:r>")
        XCTAssertEqual(mixed.map(\.semantic), [nil, nil])
    }

    func testRawContentThatIsNotMarkupIsReported() {
        var paragraph = Paragraph(text: "a")
        paragraph.unrecognizedChildren = [UnrecognizedChild(name: "broken", rawXML: "loose text")]
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["a", "<unsupported broken>"])
        #if canImport(Darwin)
        // Foundation on Linux repairs malformed XML instead of refusing it.
        paragraph.unrecognizedChildren = [UnrecognizedChild(name: "broken", rawXML: "<w:r><w:t>b</w:r>")]
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["a", "<unsupported broken>"])
        #endif
    }

    func testDeepNestingIsReportedInsteadOfRead() {
        let depth = 100
        var paragraph = Paragraph()
        let open = String(repeating: "<w:smartTag>", count: depth)
        let close = String(repeating: "</w:smartTag>", count: depth)
        paragraph.smartTags = [SmartTagBlock(rawXML: "\(open)<w:r><w:t>a</w:t></w:r>\(close)", position: 1)]
        XCTAssertEqual(paragraph.inlineFragments().map(describe), ["<unsupported smartTag>"])
    }

    // MARK: - No effect on the model or on saved files

    func testReadingOrderIsNotPartOfEquality() throws {
        let first = try paragraph("<w:r><w:t>a</w:t><w:br/><w:t>bc</w:t></w:r>")
        let second = try paragraph("<w:r><w:t>ab</w:t><w:br/><w:t>c</w:t></w:r>")
        XCTAssertEqual(first, second)
        // Each is written in its own order (PsychQuant/che-word-mcp#297).
        XCTAssertEqual(first.toXML(), "<w:p><w:r><w:t>a</w:t><w:br/><w:t>bc</w:t></w:r></w:p>")
        XCTAssertEqual(second.toXML(), "<w:p><w:r><w:t>ab</w:t><w:br/><w:t>c</w:t></w:r></w:p>")
    }

    func testFragmentsDoNotChangeWhatIsWritten() throws {
        let body = #"<w:p><w:r><w:t>a</w:t><w:br/><w:t>b</w:t></w:r><w:ins w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>x</w:t></w:r><w:del w:id="4" w:author="B" w:date="2026-01-02T00:00:00Z"><w:r><w:delText>y</w:delText></w:r></w:del></w:ins></w:p>"#
        let source = try makeDocx(body: body)
        let saved = source.deletingLastPathComponent().appendingPathComponent("fragments-out-\(UUID().uuidString).docx")
        defer {
            try? FileManager.default.removeItem(at: source)
            try? FileManager.default.removeItem(at: saved)
        }
        var document = try DocxReader.read(from: source)
        defer { document.close() }
        let before = document.body.children
        for case .paragraph(let paragraph) in document.body.children { _ = paragraph.inlineFragments() }
        XCTAssertEqual(document.body.children, before)
        document.insertParagraph(Paragraph(text: "new"), at: 0)
        try DocxWriter.write(document, to: saved)
        let archive = try Archive(url: saved, accessMode: .read)
        var data = Data()
        _ = try archive.extract(try XCTUnwrap(archive["word/document.xml"])) { data.append($0) }
        XCTAssertTrue(String(decoding: data, as: UTF8.self).contains(body))
    }

    // MARK: - Helpers

    private func describe(_ fragment: InlineFragment) -> String {
        switch fragment.content {
        case .text(let text): return text
        case .lineBreak(.line): return "<br>"
        case .lineBreak(.page): return "<page>"
        case .lineBreak(.column): return "<column>"
        case .tab: return "<tab>"
        case .symbol(let font, let code): return "<sym \(font ?? "-") \(code ?? "-")>"
        case .formula(_, let isDisplay): return isDisplay ? "<display math>" : "<math>"
        case .drawing(let drawing): return "<picture \(drawing.imageId)>"
        case .reference(let kind, let id): return "<\(kind) \(id.map(String.init) ?? "-")>"
        case .fieldCode(let code): return "{\(code)}"
        case .unsupported(let name, _): return "<unsupported \(name)>"
        }
    }

    private func outline(_ inner: String, file: StaticString = #filePath, line: UInt = #line) throws -> [String] {
        try read(inner, file: file, line: line).map(describe)
    }

    private func text(of inner: String, showing view: RevisionView) throws -> String {
        try paragraph(inner).inlineFragments(showing: view).map(describe).joined()
    }

    private func read(
        _ inner: String, file: StaticString = #filePath, line: UInt = #line
    ) throws -> [InlineFragment] {
        let typed = try paragraph(inner).inlineFragments()
        let treeBacked = try paragraph(inner, treeBacked: true).inlineFragments()
        XCTAssertEqual(typed.map(describe), treeBacked.map(describe), "tree-backed", file: file, line: line)
        XCTAssertEqual(typed.map(\.containers), treeBacked.map(\.containers), "tree-backed", file: file, line: line)
        XCTAssertEqual(typed.map(\.formatting), treeBacked.map(\.formatting), "tree-backed", file: file, line: line)
        XCTAssertEqual(typed.map { $0.revisions.map(\.type) }, treeBacked.map { $0.revisions.map(\.type) },
                       "tree-backed", file: file, line: line)
        return typed
    }

    private func paragraph(_ inner: String, treeBacked: Bool = false) throws -> Paragraph {
        let url = try makeDocx(body: "<w:p>\(inner)</w:p>")
        defer { try? FileManager.default.removeItem(at: url) }
        var document = try DocxReader.read(from: url, wireTreeBackedViews: treeBacked)
        defer { document.close() }
        guard case .paragraph(let paragraph)? = document.body.children.first else {
            throw CocoaError(.fileReadCorruptFile)
        }
        XCTAssertEqual(paragraph.xmlNode != nil, treeBacked)
        return paragraph
    }

    private func makeDocx(body: String) throws -> URL {
        let namespaces = [
            #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
            #"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
            #"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#,
            #"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing""#,
            #"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#,
            #"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#,
            #"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#,
            #"xmlns:v="urn:schemas-microsoft-com:vml""#,
        ].joined(separator: " ")
        let declaration = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#
        let relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        let package = "http://schemas.openxmlformats.org/package/2006"
        let parts: [(String, String)] = [
            ("[Content_Types].xml", #"<Types xmlns="\#(package)/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#),
            ("_rels/.rels", #"<Relationships xmlns="\#(package)/relationships"><Relationship Id="rId1" Type="\#(relationships)/officeDocument" Target="word/document.xml"/></Relationships>"#),
            ("word/document.xml", "<w:document \(namespaces)><w:body>\(body)<w:sectPr/></w:body></w:document>"),
            ("word/_rels/document.xml.rels", #"<Relationships xmlns="\#(package)/relationships"><Relationship Id="rId7" Type="\#(relationships)/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>"#),
        ]
        let archive = try Archive(accessMode: .create)
        for (name, content) in parts {
            let data = Data((declaration + content).utf8)
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count)) { position, size in
                data.subdata(in: Int(position)..<Int(position) + size)
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("fragments-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        return url
    }
}
