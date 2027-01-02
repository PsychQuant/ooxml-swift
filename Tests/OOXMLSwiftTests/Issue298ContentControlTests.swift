import XCTest
@testable import OOXMLSwift

/// The small items of #298 about content controls and formulas.
final class Issue298ContentControlTests: XCTestCase {

    private func table(_ text: String) -> Table {
        Table(rows: [TableRow(cells: [TableCell(text: text)])])
    }

    /// A control with a table and a nested control with another, before a
    /// table of the body.
    private func document() -> WordDocument {
        func control(_ id: Int) -> ContentControl {
            ContentControl(sdt: StructuredDocumentTag(id: id, tag: "t\(id)", type: .richText), content: "")
        }
        var document = WordDocument()
        document.body.children = [
            .contentControl(control(1), children: [
                .table(table("a")), .contentControl(control(2), children: [.table(table("b"))]),
            ]),
            .table(table("c")),
        ]
        document.body.tables = [table("a"), table("b"), table("c")]
        return document
    }

    func testTablesOfAChangedControlAreNoLongerListed() throws {
        let changes: [((inout WordDocument) throws -> Void, [String])] = [
            ({ try $0.replaceContentControlContent(id: 1, contentXML: "<w:p/>") }, ["c"]),
            ({ try $0.replaceContentControlContent(id: 2, contentXML: "新") }, ["a", "c"]),
            ({ try $0.updateContentControl(id: 1, newText: "新") }, ["c"]),
            ({ try $0.deleteContentControl(id: 1, keepContent: false) }, ["c"]),
            ({ try $0.deleteContentControl(id: 2, keepContent: false) }, ["a", "c"]),
            ({ try $0.deleteContentControl(id: 1) }, ["a", "b", "c"]),
        ]
        for (index, (change, left)) in changes.enumerated() {
            var changed = document()
            try change(&changed)
            XCTAssertEqual(changed.body.tables, left.map(table), "change \(index)")
        }
        var untouched = document()
        XCTAssertThrowsError(try untouched.deleteContentControl(id: 9))
        XCTAssertEqual(untouched, document())
    }

    func testABrokenFragmentInADeclaredPrefixIsRefused() throws {
        for fragment in ["<m:oMath><m:r></m:oMath>", " <mc:AlternateContent>", "<m:oMath"] {
            var changed = document()
            XCTAssertThrowsError(try changed.replaceContentControlContent(id: 1, contentXML: fragment), fragment) {
                guard case WordError.parseError = $0 else { return XCTFail("\(fragment): \($0)") }
            }
            XCTAssertEqual(changed, document())
        }
        // A prefix that the document does not declare is none, so this is text.
        for text in ["<mailto:a@b.com>", "<note: a < b>", "a <m:oMath>"] {
            var changed = document()
            XCTAssertNoThrow(try changed.replaceContentControlContent(id: 1, contentXML: text), text)
        }
    }

    /// An operator this library has no case for was read as a sum, and written
    /// back as one.
    func testAnUnknownNaryOperatorIsKeptAsWritten() throws {
        func nary(_ character: String) -> String {
            #"<m:nary><m:naryPr><m:chr m:val="\#(character)"/></m:naryPr><m:sub/><m:sup/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary>"#
        }
        for character in ["∫\u{FE00}", "⋁", "&#x222D;", ""] {
            let parsed = try XCTUnwrap(OMMLParser.parse(xml: nary(character)).first)
            XCTAssertTrue(parsed is UnknownMath, character)
            XCTAssertEqual(parsed.toOMML(), nary(character))
            XCTAssertEqual(parsed.visibleText, "x")
        }
        XCTAssertEqual((OMMLParser.parse(xml: nary("&#x222B;")).first as? MathNary)?.op, .integral)
        XCTAssertEqual((OMMLParser.parse(xml: nary("∑")).first as? MathNary)?.op, .sum)
    }
}
