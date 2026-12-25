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

    /// `<w:t>` texts of `root` as Word shows them: the edge whitespace of an
    /// element without `xml:space="preserve"` is dropped. (`DocxReader` keeps
    /// it, so reading back through it cannot catch #259.)
    private func textsAsWordShowsThem(_ root: XmlNode) -> [String] {
        var out: [String] = []
        func walk(_ node: XmlNode) {
            if node.kind == .element, node.localName == "t" {
                let text = node.children.filter { $0.kind == .text }.map(\.textContent).joined()
                let preserved = node.attributeValue(prefix: "xml", localName: "space") == "preserve"
                out.append(preserved ? text : text.trimmingCharacters(in: .whitespacesAndNewlines))
            }
            for child in node.children { walk(child) }
        }
        walk(root)
        return out
    }

    /// Written to a .docx, `word/document.xml` in the file still carries the
    /// attribute, and the typed reader gets the text back.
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
        let root = try XCTUnwrap(reread.xmlTrees["word/document.xml"]?.root)
        XCTAssertEqual(textsAsWordShowsThem(root), ["before ", "italic", " after", "  indented"])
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

    // MARK: slots on paragraphs that need the attribute

    private func log(_ text: String) throws -> OperationLog {
        try WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") { text }
            }
        }.buildLog()
    }

    private func rendered(_ log: OperationLog) throws -> [String] {
        var document = OOXMLSwift.WordDocument.emptyAuthoringDocument()
        try document.apply(operations: log.entries.map(\.op))
        return textsAsWordShowsThem(try XCTUnwrap(document.xmlTrees["word/document.xml"]?.root))
    }

    /// The paragraph's text sits in setRuns, so the slot must bind to that op;
    /// bound to the empty appendParagraph text, the new value was dropped.
    func testSlotOnPlainParagraphThatNeedsPreserve() throws {
        for (original, replacement) in [("Name: ", "Name: Ada"), ("Date:  2020", "Date: 2021"),
                                        ("  indented", " x "), ("plain", "changed")] {
            let log = try log(original)
            let script = try ScriptExporter.exportSwift(
                log: log, slots: [SlotDesignation(name: "v", paraId: "00000001")])
            XCTAssertTrue(script.contains("    v: \"\(original)\""), script)
            XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                           log.entries.map(\.op), "default binding rebuilds the same ops")

            let filled = script.replacingOccurrences(
                of: "    v: \"\(original)\"", with: "    v: \"\(replacement)\"")
            XCTAssertEqual(try rendered(try ScriptImporter.parse(source: filled)), [replacement])
        }
    }

    /// Same slot after a trip through a .docx (`word reverse --slot`).
    func testSlotOnReversedDocument() throws {
        var document = OOXMLSwift.WordDocument.emptyAuthoringDocument()
        try document.apply(operations: try log("Name: ").entries.map(\.op))
        let url = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue259-slot-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try document.writeAuthoringPackage(to: url)
        let reversed = try ReverseExtractor.reverse(parts: try RawPartChannel.readAllParts(from: url))
        let script = try ScriptExporter.exportSwift(
            log: reversed.log, slots: [SlotDesignation(name: "v", paraId: "00000001")])
        XCTAssertTrue(script.contains("    v: \"Name: \""), script)
    }

    /// A paragraph with formatted runs has its text in setRuns too.
    func testSlotOnMixedFormattingParagraph() throws {
        let log = try WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") {
                    "Name: "
                    Run("nobody", bold: true)
                }
            }
        }.buildLog()
        let script = try ScriptExporter.exportSwift(
            log: log, slots: [SlotDesignation(name: "v", paraId: "00000001")])
        let filled = script.replacingOccurrences(
            of: "    v: \"Name: nobody\"", with: "    v: \"Name: Ada\"")
        XCTAssertEqual(try rendered(try ScriptImporter.parse(source: filled)).joined(), "Name: Ada")
    }

    /// Content written by setParagraphContent (tabs, links, bookmarks) has no
    /// single text to substitute: the designation is refused, not ignored.
    func testSlotOnStructuredInlineParagraphIsRefused() throws {
        let log = try WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") {
                    "Name:"
                    Tab()
                }
            }
        }.buildLog()
        XCTAssertThrowsError(try ScriptExporter.exportSwift(
            log: log, slots: [SlotDesignation(name: "v", paraId: "00000001")])) { error in
            guard case TranscodeError.slotDesignationFailure(name: "v", _) = error else {
                return XCTFail("expected slotDesignationFailure, got \(error)")
            }
        }
    }

    // MARK: paragraphs without an id of their own

    /// setRuns addresses a paragraph by id; a repeated id must not move the
    /// second paragraph's text into the first.
    func testRepeatedParagraphIDKeepsBothTexts() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "00000001") { " first" }
                Paragraph(id: "00000001") { " second" }
            }
        }
        let elements = try textElements(document)
        XCTAssertEqual(elements.map { $0.text }, [" first", " second"])
        XCTAssertEqual(elements.map { $0.space }, ["preserve", nil])
    }

    func testParagraphIDAlreadyUsedInTableCellKeepsBothTexts() throws {
        let document = WordDocument {
            Section(id: "main") {
                Table(id: "tbl1") {
                    TableRow(id: "tbl1-r0") {
                        TableCell(id: "tbl1-r0-c0") {
                            Paragraph(id: "00000001") { "cell" }
                        }
                    }
                }
                Paragraph(id: "00000001") { " body" }
            }
        }
        XCTAssertEqual(try textElements(document).map { $0.text }, ["cell", " body"])
    }

    func testEmptyParagraphIDWithEdgeSpaceStillBuilds() throws {
        let document = WordDocument {
            Section(id: "main") {
                Paragraph(id: "") { " x" }
            }
        }
        XCTAssertEqual(try textElements(document).map { $0.text }, [" x"])
    }
}
