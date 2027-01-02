import XCTest
@testable import OOXMLSwift

/// Slot values and script errors: PsychQuant/macdoc#325 (a line break or tab
/// in a value was written into `<w:t>` as is), macdoc#328 (values from outside
/// the script) and macdoc#324 (an unknown operation was skipped, and a
/// misleading message for a one-line `Paragraph`).
final class MacdocSlotScriptTests: XCTestCase {

    private static func documentXML(title: String) -> String {
        """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="AAAA1111"><w:r><w:t>\(title)</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tr><w:tc><w:p w14:paraId="CCCC3333"><w:r><w:t>格</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>
        """
    }

    private static func paragraph(_ id: String, _ text: String, indented: Bool = false) -> OOXMLSwift.Operation {
        .appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: text, paraId: id, indentFirstLineChars: indented ? 100 : nil))
    }

    /// A script with one slot, `field`, of each form, and its template text.
    private func scripts(text: String = "原文") throws -> [(form: String, log: OperationLog, script: String)] {
        let target = ElementID(rawString: "w14:paraId=P1")
        let forms: [(String, [OOXMLSwift.Operation], String)] = [
            ("DSL", [Self.paragraph("P1", text)], "P1"),
            ("op-level paragraph", [Self.paragraph("P1", text, indented: true)], "P1"),
            ("op-level runs", [Self.paragraph("P1", "", indented: true),
                               .setRuns(target: target, runs: [RunPayload(text: text, bold: true)])], "P1"),
            ("raw", [.carryPart(partPath: "word/document.xml",
                                xml: Self.documentXML(title: text))], "AAAA1111"),
        ]
        return try forms.map { form, operations, paraId in
            var log = OperationLog()
            for operation in operations { log.append(operation, source: .swift) }
            let script = try ScriptExporter.exportSwift(
                log: log, slots: [SlotDesignation(name: "field", paraId: paraId)])
            XCTAssertTrue(script.contains("\n    field: \(ScriptExporter.quote(text))\n"), script)
            return (form, log, script)
        }
    }

    private func setting(_ value: String, in script: String, was text: String = "原文") -> String {
        script.replacingOccurrences(of: "\n    field: \(ScriptExporter.quote(text))\n",
                                    with: "\n    field: \(ScriptExporter.quote(value))\n")
    }

    /// Runs `script` as `word render` does; returns the document's text and
    /// checks that a failing run wrote nothing.
    private func execute(_ script: String, slotValues: [String: SlotValue] = [:]) throws -> [String] {
        let dir = FileManager.default.temporaryDirectory
            .appendingPathComponent("slot-script-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: dir, withIntermediateDirectories: true)
        defer { try? FileManager.default.removeItem(at: dir) }
        let source = dir.appendingPathComponent("doc.mdocx.swift")
        let output = dir.appendingPathComponent("out.docx")
        try script.write(to: source, atomically: true, encoding: .utf8)
        do {
            _ = try scriptPipelineExecute(scriptPath: source.path, outputPath: output.path,
                                          slotValues: slotValues)
        } catch {
            XCTAssertFalse(FileManager.default.fileExists(atPath: output.path),
                           "a refused script must not write a document")
            throw error
        }
        let xml = String(decoding: try RawPartChannel.readAllParts(from: output)["word/document.xml"] ?? Data(),
                         as: UTF8.self)
        return RawChannelSlotSurgery.textRuns(in: xml).map(\.text)
    }

    // MARK: - #325

    func testAValueWithALineBreakOrTabIsRefused() throws {
        for (form, _, script) in try scripts() {
            for (value, what) in [("a\nb", "line break"), ("a\r\nb", "line break"),
                                  ("a\rb", "line break"), ("a\tb", "tab"), ("a\n", "line break"),
                                  // What a manual line break is in text copied from Word.
                                  ("a\u{0B}b", "U+B"), ("a\u{01}b", "U+1"), ("a\u{FFFE}b", "U+FFFE")] {
                XCTAssertThrowsError(try execute(setting(value, in: script)), "\(form): \(value.debugDescription)") {
                    let message = String(describing: $0)
                    XCTAssertTrue(message.contains("field"), "\(form): \(message)")
                    XCTAssertTrue(message.contains(what), "\(form): \(message)")
                }
            }
            XCTAssertTrue(try execute(setting("a b", in: script)).contains("a b"), form)
        }
    }

    /// A paragraph that has such a character of its own still replays; only a
    /// new value is held to the rule.
    func testTextThatAlreadyHasALineBreakOrTabReplaysUnchanged() throws {
        for text in ["甲\n乙", "甲\t乙"] {
            for (form, log, script) in try scripts(text: text) {
                XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                               log.entries.map(\.op), "\(form): \(text.debugDescription)")
                XCTAssertTrue(try execute(setting("丙", in: script, was: text)).contains("丙"), form)
                XCTAssertThrowsError(try execute(setting("丙\n丁", in: script, was: text)), form)
            }
        }
    }

    // MARK: - #328

    func testSuppliedValuesReplaceTheCallSitesValues() throws {
        var log = OperationLog()
        log.append(Self.paragraph("P1", "甲"), source: .swift)
        log.append(Self.paragraph("P2", "乙"), source: .swift)
        let script = try ScriptExporter.exportSwift(log: log, slots: [
            SlotDesignation(name: "a", paraId: "P1"), SlotDesignation(name: "b", paraId: "P2"),
        ])
        XCTAssertEqual(try execute(script, slotValues: ["a": "新"]), ["新", "乙"])
        XCTAssertEqual(try execute(script, slotValues: ["a": "\"x\\n\" & <y>", "b": ""]).first,
                       "\"x\\n\" & <y>", "a supplied value is text, not source code")
        XCTAssertEqual(try execute(script), ["甲", "乙"])
        XCTAssertEqual(try ScriptImporter.parse(source: script, slotValues: ["b": "丁"]).entries.map(\.op),
                       [Self.paragraph("P1", "甲"), Self.paragraph("P2", "丁")])
    }

    func testSuppliedValuesReachEverySlotForm() throws {
        for (form, _, script) in try scripts() {
            XCTAssertTrue(try execute(script, slotValues: ["field": "新值"]).contains("新值"), form)
            XCTAssertThrowsError(try execute(script, slotValues: ["field": "a\nb"]), form)
        }
    }

    func testNamesTheScriptDoesNotDeclareAreAllListed() throws {
        let slotted = try scripts()[0].script
        var log = OperationLog()
        log.append(Self.paragraph("P1", "甲"), source: .swift)
        for script in [slotted, ScriptExporter.exportSwift(log: log)] {
            XCTAssertThrowsError(try execute(script, slotValues: ["zz": "x", "c": "y"])) {
                guard case ScriptPipelineError.unknownSlotNames(let names) = $0 else {
                    return XCTFail("\($0)")
                }
                XCTAssertEqual(names, ["c", "zz"])
                XCTAssertTrue($0.localizedDescription.contains("c、zz"), $0.localizedDescription)
            }
        }
    }

    // MARK: - #324

    func testAnUnknownOperationIsRefusedByNameAndSurvivesParseAndExport() throws {
        let script = """
            import WordDSLSwift

            let document = WordDocument {
                Section(id: "main") {
                    Paragraph(id: "P1") {
                        "甲"
                    }
                }
            }
            // @op {"op_id":"11111111-1111-4111-8111-111111111111","op_type":"appendImage","payload":{"path":"roc.png"},"source":"swift","timestamp":"2026-12-25T00:00:00Z"}
            // @op {"op_id":"11111111-1111-4111-8111-111111111112","op_type":"appendImage","payload":{"path":"b.png"},"source":"swift","timestamp":"2026-12-25T00:00:00Z"}
            """
        XCTAssertThrowsError(try execute(script)) {
            guard case ScriptPipelineError.unknownOperations(let types) = $0 else {
                return XCTFail("\($0)")
            }
            XCTAssertEqual(types, ["appendImage"])
            XCTAssertTrue($0.localizedDescription.contains("appendImage"), $0.localizedDescription)
        }
        let exported = ScriptExporter.exportSwift(log: try ScriptImporter.parse(source: script))
        XCTAssertTrue(exported.contains("\"appendImage\""), exported)
    }

    func testParagraphErrorsNameTheRealProblem() throws {
        func reason(_ paragraph: String) -> (Int, String)? {
            let source = "import WordDSLSwift\nlet document = WordDocument {\n    Section(id: \"main\") {\n        \(paragraph)\n    }\n}\n"
            do { _ = try ScriptImporter.parse(source: source); return nil } catch
                TranscodeError.unsupportedSyntax(let line, _, let reason) { return (line, reason) } catch {
                XCTFail("\(error)"); return nil
            }
        }
        for paragraph in [#"Paragraph(id: "00000001", style: .heading1) { "Title" }"#,
                          #"Paragraph(id: "00000001") { "a) { b" }"#, #"Paragraph(id: "00000001") {}"#] {
            let (line, message) = try XCTUnwrap(reason(paragraph))
            XCTAssertEqual(line, 4)
            XCTAssertTrue(message.contains("cannot share its line"), message)
        }
        for paragraph in [#"Paragraph(id: "00000001", numbering: .bullet) {"#,
                          #"Paragraph(id: "00000001", numbering: .bullet) { "x" }"#] {
            let (line, message) = try XCTUnwrap(reason(paragraph))
            XCTAssertEqual(line, 4)
            XCTAssertTrue(message.contains("no other argument is accepted"), message)
        }
        XCTAssertTrue(try XCTUnwrap(reason("Paragraph {")).1.contains("explicit `id:`"))
    }
}
