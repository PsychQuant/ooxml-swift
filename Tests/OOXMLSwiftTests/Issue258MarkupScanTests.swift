import XCTest
@testable import OOXMLSwift

/// The raw slots read a paragraph's tags by one lexical scan: what only looks
/// like a tag inside a comment, a processing instruction or a CDATA section is
/// not one (#258).
final class Issue258MarkupScanTests: XCTestCase {

    private static let id = "AAAA1111"

    private func document(_ paragraphs: String) -> String {
        #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>\#(paragraphs)<w:sectPr/></w:body></w:document>"#
    }

    private func paragraph(_ content: String, id: String = Issue258MarkupScanTests.id) -> String {
        #"<w:p w14:paraId="\#(id)">\#(content)</w:p>"#
    }

    private func text(_ content: String) throws -> String {
        let xml = paragraph(content)
        guard case .unique(let span) = RawChannelSlotSurgery.locate(paraId: Self.id, in: xml) else {
            XCTFail("not located: \(content)"); return ""
        }
        return RawChannelSlotSurgery.paragraphText(in: span, xml: xml)
    }

    private func fill(_ xml: String, _ value: String, after label: String? = nil) throws -> String {
        var log = OperationLog()
        log.append(.carryPart(partPath: "word/document.xml", xml: xml), source: .swift)
        let slot = label.map { SlotDesignation(name: "s", paraId: Self.id, after: $0) }
            ?? SlotDesignation(name: "s", paraId: Self.id)
        let script = try ScriptExporter.exportSwift(log: log, slots: [slot])
        XCTAssertEqual(
            RawChannelSlotSurgery.documentCarryXML(log: try ScriptImporter.parse(source: script)), xml,
            "the default changes nothing")
        let filled = try ScriptImporter.parse(source: script, slotValues: ["s": .text(value)])
        return try XCTUnwrap(RawChannelSlotSurgery.documentCarryXML(log: filled))
    }

    private func run(_ text: String, _ rPr: String = "") -> String {
        "<w:r>\(rPr)<w:t xml:space=\"preserve\">\(text)</w:t></w:r>"
    }

    func testElementsInCommentsAreNotRead() throws {
        let content = #"<!-- <w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">很長的假文字</w:t></w:r> -->"#
            + #"<w:r><w:rPr><w:b/></w:rPr><!-- <w:t xml:space="preserve">假</w:t> --><w:t>真</w:t></w:r>"#
        XCTAssertEqual(try text(content), "真")
        XCTAssertEqual(try fill(document(paragraph(content)), "新"),
                       document(paragraph(run("新", "<w:rPr><w:b/></w:rPr>"))))
    }

    func testMarkupInsideATextElement() throws {
        XCTAssertEqual(try text("<w:r><w:t>真<!-- </w:t><w:t>假</w:t> --></w:t></w:r>"), "真")
        XCTAssertEqual(try text("<w:r><w:t>甲<?note </w:t>?>乙</w:t></w:r>"), "甲乙")
        // A CDATA section is text, and nothing in it is an entity.
        XCTAssertEqual(try text("<w:r><w:t>甲<![CDATA[&lt;</w:t>]]>&lt;乙</w:t></w:r>"), "甲&lt;</w:t><乙")
        XCTAssertEqual(try text("<w:r><w:t><![CDATA[]]>甲</w:t></w:r>"), "甲")
    }

    func testACommentOpeningInsideAProcessingInstructionIsNotOne() throws {
        XCTAssertEqual(try text("<w:r><w:t>甲</w:t><?note <!--?><w:t>乙</w:t></w:r>"), "甲乙")
    }

    func testPropertiesAfterACommentAreKept() throws {
        let pPr = #"<w:pPr><w:jc w:val="center"/></w:pPr>"#, rPr = "<w:rPr><w:b/></w:rPr>"
        for skipped in ["<!-- <w:pPr/><w:rPr/> -->", "<?note <w:pPr/><w:rPr/>?>", "\r\n<!--x-->\r\n"] {
            let content = skipped + pPr + "<w:r>\(skipped)\(rPr)<w:t>舊</w:t></w:r>"
            XCTAssertEqual(try fill(document(paragraph(content)), "新"),
                           document(paragraph(pPr + run("新", rPr))), skipped)
        }
        // A close in a comment does not end the block, nor an opening deepen it.
        let commented = #"<w:pPr><!-- </w:pPr><w:pPr> --><w:jc w:val="center"/></w:pPr>"#
        XCTAssertEqual(try fill(document(paragraph(commented + run("舊"))), "新"),
                       document(paragraph(commented + run("新"))))
    }

    func testAfterALabelMarkupInCommentsIsNotRead() throws {
        let fake = #"<!-- <w:fldChar w:fldCharType="begin"/><w:bookmarkEnd w:id="1"/> -->"#
        XCTAssertEqual(try fill(document(paragraph(run("標題：") + fake + run("舊"))), "新", after: "標題："),
                       document(paragraph(run("標題：") + run("新"))))
        let inField = #"<?note <w:fldChar w:fldCharType="begin"/>?>"#
        XCTAssertEqual(try fill(document(paragraph(inField + run("舊"))), "新"), document(paragraph(run("新"))))
    }

    /// Markup and the combining mark after it are one `Character`.
    func testCombiningMarksBesideMarkup() throws {
        XCTAssertEqual(try text("<w:r><w:t \u{93E}=\"x\">乙</w:t></w:r>"), "乙")
        XCTAssertEqual(try text("<w:r><w:t x=\"\u{301}>\"/><w:t>B</w:t></w:r>"), "B")
        XCTAssertEqual(try text("<w:r><w:t>甲\u{600}</w:t></w:r>"), "甲\u{600}")

        let next = paragraph(run("後"), id: "BBBB2222")
        for first in ["\u{E34}", "\u{301}"] {
            XCTAssertEqual(try fill(document(paragraph("<w:r><w:t>\(first)</w:t></w:r>") + next), "新"),
                           document(paragraph(run("新")) + next))
        }
        // A quoted value of another attribute that starts with one.
        let xml = "<w:p x=\"\u{301}\" w14:paraId=\"\(Self.id)\"><w:r><w:t>甲</w:t></w:r></w:p>"
        XCTAssertEqual(try fill(document(xml), "新"),
                       document("<w:p x=\"\u{301}\" w14:paraId=\"\(Self.id)\">\(run("新"))</w:p>"))
    }

    /// #257: a `>` in a quoted value does not end a run's tag, `w:tab` is not
    /// `w:t`, and an empty mark `w:rPr` is not copied however it is written.
    func testQuotedEndsSimilarNamesAndEmptyProperties() throws {
        XCTAssertEqual(try fill(document(paragraph(#"<w:r x="a>b"><w:rPr><w:b/></w:rPr><w:t x="/>">舊</w:t></w:r>"#)), "新"),
                       document(paragraph(run("新", "<w:rPr><w:b/></w:rPr>"))))
        XCTAssertEqual(try text("<w:r><w:tab/><w:tab \r\n/><w:t>甲</w:t></w:r>"), "甲")
        for rPr in ["<w:rPr\r\n><w:ins w:id=\"1\"/></w:rPr >", "<w:rPr/>", "<w:rPr></w:rPr>", "<w:rPr> <!--x--></w:rPr>"] {
            XCTAssertEqual(try fill(document(paragraph("<w:pPr>\(rPr)</w:pPr>")), "新"),
                           document(paragraph("<w:pPr>\(rPr)</w:pPr>" + run("新"))), rPr)
        }
    }

    func testManyCommentsAreScannedOnce() throws {
        let many = String(repeating: "<!-- <w:t> -->", count: 50_000)
        XCTAssertEqual(try text(many + "<w:r>\(many)<w:t>甲</w:t></w:r>"), "甲")
    }
}
