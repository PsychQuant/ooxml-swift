import XCTest
import Foundation
@testable import WordDSLSwift
import OOXMLSwift

/// #259: text written through the DSL reached `<w:t>` without
/// `xml:space="preserve"`, so Word dropped its leading and trailing spaces and
/// the words on either side of a formatting change ran together
/// ("before " + italic + " after" rendered as "beforeitalicafter").
final class Issue259PreserveSpaceTests: XCTestCase {

    /// Every `<w:t>` in `word/document.xml`, in document order, as
    /// (text, value of `xml:space`).
    private func textElements(_ document: WordDSLSwift.WordDocument) throws -> [(text: String, space: String?)] {
        var materialized = OOXMLSwift.WordDocument.emptyAuthoringDocument()
        let log = try document.buildLog()
        try materialized.apply(operations: log.entries.map(\.op))
        let root = try XCTUnwrap(materialized.xmlTrees["word/document.xml"]?.root)
        var out: [(text: String, space: String?)] = []
        func walk(_ node: XmlNode) {
            if node.kind == .element, node.localName == "t" {
                out.append((node.children.filter { $0.kind == .text }.map(\.textContent).joined(),
                            node.attributeValue(prefix: "xml", localName: "space")))
            }
            for child in node.children { walk(child) }
        }
        walk(root)
        return out
    }

    /// The issue's repro.
    func testMixedFormattingKeepsEdgeSpaces() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") {
                    "before "
                    Run("italic", italics: true)
                    " after"
                }
            }
        }
        let elements = try textElements(document)
        XCTAssertEqual(elements.map { $0.text }, ["before ", "italic", " after"])
        XCTAssertEqual(elements.map { $0.space }, ["preserve", nil, "preserve"])
    }

    func testFormattedRunWithEdgeSpaceIsPreserved() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") {
                    "a"
                    Run(" bold ", bold: true)
                    "b"
                }
            }
        }
        let elements = try textElements(document)
        XCTAssertEqual(elements.map { $0.text }, ["a", " bold ", "b"])
        XCTAssertEqual(elements.map { $0.space }, [nil, "preserve", nil])
    }

    /// A plain-text paragraph is one run; its edge whitespace needs the
    /// attribute too. It takes the one-run setRuns spelling.
    func testPlainParagraphWithEdgeSpaceIsPreserved() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") { "  indented" }
            }
        }
        let log = try document.buildLog()
        guard case .appendParagraph(_, let payload) = log.entries[0].op else {
            return XCTFail("expected appendParagraph")
        }
        XCTAssertEqual(payload.text, "")
        guard case .setRuns(_, let runs) = log.entries[1].op else {
            return XCTFail("expected setRuns")
        }
        XCTAssertEqual(runs, [RunPayload(text: "  indented", preserveSpace: true)])

        let elements = try textElements(document)
        XCTAssertEqual(elements.map { $0.text }, ["  indented"])
        XCTAssertEqual(elements.map { $0.space }, ["preserve"])
    }

    /// Text with no edge whitespace keeps the short appendParagraph spelling
    /// and gets no attribute.
    func testPlainParagraphWithoutEdgeSpaceIsUnchanged() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") { "no edge space" }
            }
        }
        let log = try document.buildLog()
        XCTAssertEqual(log.entries.count, 2, "appendParagraph + final section properties")
        guard case .appendParagraph(_, let payload) = log.entries[0].op else {
            return XCTFail("expected appendParagraph")
        }
        XCTAssertEqual(payload.text, "no edge space")
        let elements = try textElements(document)
        XCTAssertEqual(elements.map { $0.space }, [nil])
    }

    /// Two whitespace characters in a row inside the text also need the
    /// attribute (the typed serializer's rule), in a plain paragraph and in a
    /// formatted run.
    func testInteriorDoubleSpaceIsPreserved() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") {
                    "a  b"
                }
                Paragraph(id: "00000002") {
                    "x"
                    Run("c  d", bold: true)
                }
            }
        }
        let elements = try textElements(document)
        XCTAssertEqual(elements.map { $0.text }, ["a  b", "x", "c  d"])
        XCTAssertEqual(elements.map { $0.space }, ["preserve", nil, "preserve"])
    }

    /// Written to a .docx and read back, the edge spaces are still there.
    func testEdgeSpacesSurviveSaveAndRead() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") {
                    "before "
                    Run("italic", italics: true)
                    " after"
                }
                Paragraph(id: "00000002") {
                    "  indented"
                }
            }
        }
        var materialized = OOXMLSwift.WordDocument.emptyAuthoringDocument()
        try materialized.apply(operations: try document.buildLog().entries.map(\.op))
        let url = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue259-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try DocxWriter.write(materialized, to: url)

        let reread = try DocxReader.read(from: url)
        let texts = reread.getParagraphs().map { $0.runs.map(\.text).joined() }
        XCTAssertEqual(texts, ["before italic after", "  indented"])
    }

    func testStructuredInlineAndHyperlinkTextIsPreserved() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") {
                    "see "
                    Tab()
                    Hyperlink(to: .mailto("hello@example.com")) {
                        " link "
                        Run("x ", bold: true)
                    }
                    "end"
                }
            }
        }
        let elements = try textElements(document)
        XCTAssertEqual(elements.map { $0.text }, ["see ", " link ", "x ", "end"])
        XCTAssertEqual(elements.map { $0.space }, ["preserve", "preserve", "preserve", nil])
    }

    func testTableCellTextIsPreserved() throws {
        let document = WordDocument {
            Section(id: "main") {
                Table(id: "tbl1") {
                    TableRow(id: "tbl1-r0") {
                        TableCell(id: "tbl1-r0-c0") {
                            Paragraph(id: "tbl1-r0-c0-p0") { "A " }
                        }
                        TableCell(id: "tbl1-r0-c1") {
                            Paragraph(id: "tbl1-r0-c1-p0") {
                                "B"
                                Run(" C", italic: true)
                            }
                        }
                    }
                }
            }
        }
        let elements = try textElements(document)
        XCTAssertEqual(elements.map { $0.text }, ["A ", "B", " C"])
        XCTAssertEqual(elements.map { $0.space }, ["preserve", nil, "preserve"])
    }
}
