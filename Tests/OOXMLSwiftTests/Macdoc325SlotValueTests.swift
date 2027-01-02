import Foundation
import XCTest
@testable import OOXMLSwift

/// macdoc#325. Every substitution path must reject a new value that would
/// silently turn a Word break or tab into plain text inside a single w:t.
final class Macdoc325SlotValueTests: XCTestCase {
    private enum Form: CaseIterable { case dsl, append, runs, raw }

    private func template(_ form: Form, original: String = "original") throws -> (OperationLog, String) {
        var log = OperationLog()
        switch form {
        case .dsl, .append:
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: original, paraId: "0000ABCD")),
                       source: form == .dsl ? .swift : .word)
        case .runs:
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "0000ABCD")),
                       source: .swift)
            log.append(.setRuns(target: ElementID(rawString: "w14:paraId=0000ABCD"),
                                runs: [RunPayload(text: original, bold: true)]), source: .swift)
        case .raw:
            let xml = """
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>
                <w:p w14:paraId="0000ABCD"><w:r><w:t>\(original)</w:t></w:r></w:p>
                </w:body></w:document>
                """
            log.append(.carryPart(partPath: "word/document.xml", xml: xml), source: .swift)
        }
        let script = try ScriptExporter.exportSwift(log: log, slots: [
            SlotDesignation(name: "answer", paraId: "0000ABCD")
        ])
        return (log, script)
    }

    private func replacing(_ script: String, with value: String, original: String = "original") -> String {
        let argument = "    answer: \(ScriptExporter.quote(original))"
        XCTAssertTrue(script.contains(argument))
        return script.replacingOccurrences(of: argument, with: "    answer: \(ScriptExporter.quote(value))")
    }

    func testEveryChannelRejectsBreaksAndTabsBeforeWriting() throws {
        let dir = FileManager.default.temporaryDirectory.appendingPathComponent(UUID().uuidString)
        try FileManager.default.createDirectory(at: dir, withIntermediateDirectories: true)
        defer { try? FileManager.default.removeItem(at: dir) }
        let input = dir.appendingPathComponent("in.mdocx.swift")
        let output = dir.appendingPathComponent("out.docx")
        for form in Form.allCases {
            let (_, source) = try template(form)
            let reference = form == .dsl ? "answer" : "// @slot answer 0000ABCD"
            for value in ["private\nb", "private\rb", "private\r\nb", "private\tb",
                          "private\n\u{301}b", "private\t\u{200D}b"] {
                let script = replacing(source, with: value)
                try script.write(to: input, atomically: true, encoding: .utf8)
                XCTAssertThrowsError(try scriptPipelineExecute(scriptPath: input.path, outputPath: output.path)) { error in
                    let reason: String
                    switch error {
                    case TranscodeError.rawSlotExecutionFailure(let name, let detail):
                        XCTAssertEqual(form, .raw)
                        XCTAssertEqual(name, "answer")
                        reason = detail
                    case TranscodeError.unsupportedSyntax(let line, _, let detail):
                        XCTAssertNotEqual(form, .raw)
                        XCTAssertEqual(script.components(separatedBy: "\n").firstIndex {
                            $0.trimmingCharacters(in: .whitespaces) == reference
                        }, line - 1)
                        XCTAssertTrue(detail.contains("answer"))
                        reason = detail
                    default:
                        return XCTFail("Unexpected error for \(form): \(error)")
                    }
                    XCTAssertTrue(reason.contains(value.contains("\t") ? "tab" : "line break"), reason)
                    XCTAssertTrue(reason.contains("one line"))
                    XCTAssertFalse(reason.contains("private"))
                }
                XCTAssertFalse(FileManager.default.fileExists(atPath: output.path))
            }
        }
    }

    func testSpacesAndLiteralBackslashSequencesStillWork() throws {
        for form in Form.allCases {
            let (_, source) = try template(form)
            for value in ["a b", #"a\nb\tc\rd"#] {
                let log = try ScriptImporter.parse(source: replacing(source, with: value))
                switch log.entries.last?.op {
                case .appendParagraph(_, let p): XCTAssertEqual(p.text, value)
                case .setRuns(_, let runs): XCTAssertEqual(runs.first?.text, value)
                case .carryPart(_, let xml): XCTAssertTrue(xml.contains(">\(value)</w:t>"))
                default: XCTFail("Missing content for \(form)")
                }
            }
        }
    }

    func testUnchangedDefaultsKeepTheOriginalContentButChangesAreChecked() throws {
        for form in Form.allCases {
            for original in ["a\nb", "a\rb", "a\r\nb", "a\tb", "a\n\u{301}b"] {
                let (reference, source) = try template(form, original: original)
                if form == .dsl { XCTAssertTrue(source.contains("// @slot answer 0000ABCD")) }
                let log = try ScriptImporter.parse(source: source)
                XCTAssertEqual(log.entries.map(\.op), reference.entries.map(\.op))
                if case .carryPart(_, let xml)? = log.entries.first?.op,
                   case .carryPart(_, let expected)? = reference.entries.first?.op {
                    XCTAssertEqual(Data(xml.utf8), Data(expected.utf8))
                }
                XCTAssertThrowsError(try ScriptImporter.parse(
                    source: replacing(source, with: "new\ntext", original: original)))
                XCTAssertNoThrow(try ScriptImporter.parse(source: replacing(source, with: "a b", original: original)))
            }
        }
    }

    /// #285: the escaped letter or backslash can share a grapheme with
    /// another scalar. Compare bytes so normalization cannot hide a change.
    func testOrdinaryParagraphEscapesKeepAdjacentScalars() throws {
        for text in ["\n\u{301}x", "\t\u{200D}", "\u{0600}\"q", "\u{0600}\\"] {
            var log = OperationLog()
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: text, paraId: "0000ABCD")),
                       source: .swift)
            let parsed = try ScriptImporter.parse(source: ScriptExporter.exportSwift(log: log))
            guard case .appendParagraph(_, let p)? = parsed.entries.first?.op else {
                return XCTFail("Expected a paragraph")
            }
            XCTAssertEqual(Data(p.text.utf8), Data(text.utf8))
        }
    }

    func testPipelinePreservesExistingBreaksAndPublishesSingleLineValues() throws {
        let dir = FileManager.default.temporaryDirectory.appendingPathComponent(UUID().uuidString)
        try FileManager.default.createDirectory(at: dir, withIntermediateDirectories: true)
        defer { try? FileManager.default.removeItem(at: dir) }
        for form in Form.allCases {
            let input = dir.appendingPathComponent("\(form).mdocx.swift")
            let reference = dir.appendingPathComponent("\(form)-before.docx")
            let output = dir.appendingPathComponent("\(form)-after.docx")
            let changed = dir.appendingPathComponent("\(form)-changed.docx")
            let original = "a\nb"
            let (log, source) = try template(form, original: original)
            var document = WordDocument.emptyAuthoringDocument()
            try document.apply(operations: log.entries.map(\.op))
            try document.writeAuthoringPackage(to: reference)
            try source.write(to: input, atomically: true, encoding: .utf8)
            let replay = try scriptPipelineExecute(scriptPath: input.path, outputPath: output.path,
                                                   verifyAgainst: reference.path)
            XCTAssertEqual(replay.verified, true, "\(form) \(replay.brokenParts)")
            XCTAssertTrue(FileManager.default.fileExists(atPath: output.path))
            try replacing(source, with: "a b", original: original).write(to: input, atomically: true, encoding: .utf8)
            _ = try scriptPipelineExecute(scriptPath: input.path, outputPath: changed.path)
            let parts = try RawPartChannel.readAllParts(from: changed)
            let xml = try XCTUnwrap(parts["word/document.xml"])
            XCTAssertTrue(String(decoding: xml, as: UTF8.self).contains(">a b</w:t>"), "\(form)")
        }
    }
}
