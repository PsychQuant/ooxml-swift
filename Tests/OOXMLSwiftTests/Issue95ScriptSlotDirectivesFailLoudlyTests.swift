import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#95: a malformed `// @slot` directive, a
/// `makeDocument` parameter nothing consumes, a missing or stray call-site
/// argument, a slot bound to a paragraph the script does not contain, and an
/// unknown `// @…` directive were all read as "nothing to do": the import
/// succeeded and the slot was simply not applied. Every one of these now
/// throws `TranscodeError` naming the line.
final class Issue95ScriptSlotDirectivesFailLoudlyTests: XCTestCase {

    private static let carriedDocumentXML = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="AAAA1111"><w:r><w:t>表單標題</w:t></w:r></w:p><w:tbl><w:tblPr/><w:tr><w:tc><w:p w14:paraId="CCCC3333"><w:r><w:t>儲存格</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>
        """

    /// One paragraph per slot form: `P1` is DSL-spellable (script-text
    /// parameter), `P2` is formatted and rides the raw `// @op` escape with
    /// its text in `setRuns` (`// @slot`), `AAAA1111` lives inside a carried
    /// `word/document.xml` (`// @slot-raw`). Parse-level only — the log is
    /// never replayed.
    private func threeFormLog() -> OperationLog {
        var log = OperationLog()
        log.append(.carryPart(partPath: "word/document.xml", xml: Self.carriedDocumentXML),
                   source: .swift)
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "原標題", styleId: "Title", paraId: "P1")), source: .swift)
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "", paraId: "P2", indentFirstLineChars: 100)), source: .swift)
        log.append(.setRuns(target: ElementID(rawString: "w14:paraId=P2"), runs: [
            RunPayload(text: "原見出し", bold: true),
        ]), source: .swift)
        return log
    }

    private let slots = [
        SlotDesignation(name: "title", paraId: "P1"),
        SlotDesignation(name: "heading", paraId: "P2"),
        SlotDesignation(name: "form", paraId: "AAAA1111"),
    ]

    private func exportedScript() throws -> String {
        let script = try ScriptExporter.exportSwift(log: threeFormLog(), slots: slots)
        // Preconditions: the exporter spells the three forms the way these
        // tests edit them.
        XCTAssertTrue(script.contains("\n// @slot heading P2\n"), script)
        XCTAssertTrue(script.contains("\n// @slot-raw form AAAA1111\n"), script)
        XCTAssertTrue(script.contains("\n    heading: String,\n"), script)
        XCTAssertTrue(script.contains("\n    heading: \"原見出し\",\n"), script)
        XCTAssertTrue(script.contains("\n            title\n"), script)
        return script
    }

    /// `script` with `old` replaced by `new`; fails when `old` is absent so an
    /// edit can never be a silent no-op.
    private func edit(_ script: String, _ old: String, _ new: String,
                      file: StaticString = #filePath, line: UInt = #line) -> String {
        XCTAssertTrue(script.contains(old), "script has no `\(old)`", file: file, line: line)
        return script.replacingOccurrences(of: old, with: new)
    }

    /// 1-based number of the first line whose trimmed text is `text`.
    private func lineNumber(of text: String, in script: String,
                            file: StaticString = #filePath, line: UInt = #line) -> Int {
        let lines = script.components(separatedBy: "\n")
        guard let index = lines.firstIndex(where: {
            $0.trimmingCharacters(in: .whitespaces) == text
        }) else {
            XCTFail("script has no line `\(text)`", file: file, line: line)
            return -1
        }
        return index + 1
    }

    /// Asserts the import throws `unsupportedSyntax` on `expectedLine` with a
    /// reason containing every string in `mentions`.
    private func assertRejected(_ script: String, line expectedLine: Int, mentions: [String],
                                file: StaticString = #filePath, line: UInt = #line) {
        XCTAssertThrowsError(try ScriptImporter.parse(source: script), file: file, line: line) { error in
            guard case TranscodeError.unsupportedSyntax(let errorLine, _, let reason) = error else {
                return XCTFail("expected unsupportedSyntax, got \(error)", file: file, line: line)
            }
            XCTAssertEqual(errorLine, expectedLine, "reason: \(reason)", file: file, line: line)
            for mention in mentions {
                XCTAssertTrue(reason.contains(mention),
                              "reason should mention `\(mention)`: \(reason)", file: file, line: line)
            }
        }
    }

    // MARK: - Guard: what the exporter writes keeps parsing

    func testExporterOutputWithAllThreeSlotFormsRoundTrips() throws {
        let log = threeFormLog()
        let script = try exportedScript()
        let parsed = try ScriptImporter.parse(source: script)
        XCTAssertEqual(parsed.entries.map(\.op), log.entries.map(\.op),
                       "default call-site values must reproduce the log")
    }

    func testExporterOutputWithNewValuesAppliesEverySlot() throws {
        var script = try exportedScript()
        script = edit(script, "    title: \"原標題\",", "    title: \"新標題\",")
        script = edit(script, "    heading: \"原見出し\",", "    heading: \"新見出し\",")
        script = edit(script, "    form: \"表單標題\"", "    form: \"新表單\"")
        let ops = try ScriptImporter.parse(source: script).entries.map(\.op)

        XCTAssertTrue(ops.contains(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "新標題", styleId: "Title", paraId: "P1"))), "DSL slot")
        XCTAssertTrue(ops.contains(.setRuns(target: ElementID(rawString: "w14:paraId=P2"), runs: [
            RunPayload(text: "新見出し", bold: true),
        ])), "op-level slot")
        guard case .carryPart(_, let xml)? = ops.first else {
            return XCTFail("carried document.xml expected first")
        }
        XCTAssertTrue(xml.contains("新表單"), "raw-channel slot")
        XCTAssertFalse(xml.contains("表單標題"))
    }

    /// The exporter's slotted output keeps parsing when the designated
    /// paragraph is DSL-spellable but word-sourced: it rides the `// @op`
    /// escape, so its parameter has to be consumed by a `// @slot` directive.
    func testExporterOutputForWordSourcedPlainParagraphRoundTrips() throws {
        var log = OperationLog()
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "Word 寫的", paraId: "W1")), source: .word)
        var script = try ScriptExporter.exportSwift(log: log, slots: [
            SlotDesignation(name: "body", paraId: "W1"),
        ])
        XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                       log.entries.map(\.op))

        script = edit(script, "    body: \"Word 寫的\"", "    body: \"新內容\"")
        XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                       [.appendParagraph(in: nil, paragraph: ParagraphPayload(
                           text: "新內容", paraId: "W1"))])
    }

    /// Such a paragraph with no text has nothing a `// @slot` could
    /// substitute, so the exporter refuses it rather than emit a parameter
    /// nothing consumes.
    func testExporterRefusesWordSourcedPlainParagraphWithoutText() throws {
        var log = OperationLog()
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "", paraId: "W1")), source: .word)
        XCTAssertThrowsError(try ScriptExporter.exportSwift(log: log, slots: [
            SlotDesignation(name: "body", paraId: "W1"),
        ])) { error in
            guard case TranscodeError.slotDesignationFailure(let name, _) = error else {
                return XCTFail("expected slotDesignationFailure, got \(error)")
            }
            XCTAssertEqual(name, "body")
        }
    }

    func testOrdinaryCommentsAreStillIgnored() throws {
        let script = """
            // Hand-written note. An @ later in a comment is not a directive.
            //@not-a-directive (no space after the slashes)
            /// @param doc comment
            import WordDSLSwift

            let document = WordDocument {
                Section(id: "main") {
                    // inside the section
                    Paragraph(id: "P1") {
                        // inside a paragraph body
                        "內文"
                    }
                }
            }
            """
        XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                       [.appendParagraph(in: nil, paragraph: ParagraphPayload(
                           text: "內文", paraId: "P1"))])
    }

    // MARK: - Malformed directive

    func testSlotDirectiveWithoutParaIdThrowsWithLine() throws {
        let original = try exportedScript()
        let script = edit(original, "// @slot heading P2", "// @slot heading")
        assertRejected(script, line: lineNumber(of: "// @slot heading", in: script),
                       mentions: ["@slot", "heading"])
    }

    func testBareSlotDirectiveThrowsWithLine() throws {
        let original = try exportedScript()
        let script = edit(original, "// @slot heading P2", "// @slot")
        assertRejected(script, line: lineNumber(of: "// @slot", in: script),
                       mentions: ["@slot"])
    }

    func testOpDirectiveWithoutPayloadThrowsWithLine() throws {
        let script = """
            import WordDSLSwift

            let document = WordDocument {
                Section(id: "main") {
                    // @op
                }
            }
            """
        XCTAssertThrowsError(try ScriptImporter.parse(source: script)) { error in
            guard case TranscodeError.malformedRawOp(let line, _) = error else {
                return XCTFail("expected malformedRawOp, got \(error)")
            }
            XCTAssertEqual(line, 5)
        }
    }

    // MARK: - Reserved `// @` prefix

    func testUnknownDirectiveThrowsNamingIt() throws {
        let original = try exportedScript()
        let script = edit(original, "// @slot-raw form AAAA1111", "// @slot-future form AAAA1111")
        assertRejected(script, line: lineNumber(of: "// @slot-future form AAAA1111", in: script),
                       mentions: ["slot-future"])
    }

    func testUnknownDirectiveThrowsInAScriptWithoutSlots() throws {
        let script = """
            import WordDSLSwift

            let document = WordDocument {
                Section(id: "main") {
                    // @ops {"op_type":"batchEnd"}
                }
            }
            """
        assertRejected(script, line: 5, mentions: ["ops"])
    }

    // MARK: - Every parameter is consumed

    func testParameterWithoutRawDirectiveThrowsNamingTheParameter() throws {
        let original = try exportedScript()
        let script = edit(original, "// @slot-raw form AAAA1111\n", "")
        assertRejected(script, line: lineNumber(of: "form: String", in: script),
                       mentions: ["`form`"])
    }

    func testParameterWithoutOpLevelDirectiveThrowsNamingTheParameter() throws {
        let original = try exportedScript()
        let script = edit(original, "// @slot heading P2\n", "")
        assertRejected(script, line: lineNumber(of: "heading: String,", in: script),
                       mentions: ["`heading`"])
    }

    // MARK: - Call-site arguments match the signature

    func testOpLevelSlotWithoutCallSiteArgumentThrows() throws {
        let original = try exportedScript()
        let script = edit(original, "    heading: \"原見出し\",\n", "")
        assertRejected(script, line: lineNumber(of: "heading: String,", in: script),
                       mentions: ["`heading`", "call-site"])
    }

    func testCallSiteArgumentWithoutParameterThrows() throws {
        let original = try exportedScript()
        let script = edit(original, "    heading: \"原見出し\",",
                          "    heading: \"原見出し\",\n    extra: \"多的\",")
        assertRejected(script, line: lineNumber(of: "extra: \"多的\",", in: script),
                       mentions: ["`extra`"])
    }

    func testRepeatedCallSiteArgumentThrows() throws {
        let original = try exportedScript()
        let script = edit(original, "    heading: \"原見出し\",",
                          "    heading: \"原見出し\",\n    heading: \"第二次\",")
        assertRejected(script, line: lineNumber(of: "heading: \"第二次\",", in: script),
                       mentions: ["`heading`"])
    }

    func testRepeatedParameterThrows() throws {
        let original = try exportedScript()
        let script = edit(original, "    heading: String,", "    heading: String,\n    heading: String,")
        assertRejected(script, line: lineNumber(of: "heading: String,", in: script) + 1,
                       mentions: ["`heading`"])
    }

    // MARK: - Directives match the signature and the script

    func testDirectiveNamingAnUndeclaredSlotThrows() throws {
        let original = try exportedScript()
        // `heading` still has its parameter and argument; only the directive
        // is misspelled.
        let script = edit(original, "// @slot heading P2", "// @slot headng P2")
        assertRejected(script, line: lineNumber(of: "// @slot headng P2", in: script),
                       mentions: ["`headng`"])
    }

    func testTwoDirectivesForOneParagraphThrow() throws {
        let original = try exportedScript()
        var script = edit(original, "// @slot heading P2", "// @slot heading P2\n// @slot other P2")
        script = edit(script, "    heading: String,", "    heading: String,\n    other: String,")
        script = edit(script, "    heading: \"原見出し\",",
                      "    heading: \"原見出し\",\n    other: \"另一個\",")
        assertRejected(script, line: lineNumber(of: "// @slot other P2", in: script),
                       mentions: ["P2"])
    }

    func testOpLevelAndRawDirectiveForOneParagraphThrow() throws {
        let original = try exportedScript()
        let script = edit(original, "// @slot heading P2", "// @slot heading AAAA1111")
        assertRejected(script, line: lineNumber(of: "// @slot-raw form AAAA1111", in: script),
                       mentions: ["AAAA1111"])
    }

    /// One slot name may be bound to several paragraphs by separate
    /// directives; every one of them takes the call-site value. This worked
    /// before #95 and is not one of the silent failures the issue lists, so
    /// it keeps working.
    func testOneSlotNameOnTwoDirectivesFillsBothParagraphs() throws {
        var log = threeFormLog()
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "", paraId: "P3", indentFirstLineChars: 100)), source: .swift)
        log.append(.setRuns(target: ElementID(rawString: "w14:paraId=P3"), runs: [
            RunPayload(text: "別の見出し", bold: true),
        ]), source: .swift)
        var script = try ScriptExporter.exportSwift(log: log, slots: slots)
        script = edit(script, "// @slot heading P2", "// @slot heading P2\n// @slot heading P3")
        script = edit(script, "    heading: \"原見出し\",", "    heading: \"新見出し\",")
        let ops = try ScriptImporter.parse(source: script).entries.map(\.op)
        for paraId in ["P2", "P3"] {
            XCTAssertTrue(ops.contains(.setRuns(target: ElementID(rawString: "w14:paraId=\(paraId)"), runs: [
                RunPayload(text: "新見出し", bold: true),
            ])), "\(paraId) takes the slot value: \(ops)")
        }
    }

    func testDirectiveForAParagraphTheScriptDoesNotContainThrows() throws {
        let original = try exportedScript()
        let script = edit(original, "// @slot heading P2", "// @slot heading P9")
        assertRejected(script, line: lineNumber(of: "// @slot heading P9", in: script),
                       mentions: ["P9", "`heading`"])
    }
}
