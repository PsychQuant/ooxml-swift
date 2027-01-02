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

    // MARK: - A value that would be lost

    /// A slotted script with the given directives, parameters (name and
    /// call-site value) and body lines.
    private func slottedScript(directives: [String] = [], parameters: [(String, String)],
                               body: [String]) -> String {
        var lines = ["import WordDSLSwift"] + directives + ["func makeDocument("]
        lines += parameters.enumerated().map { index, parameter in
            "    \(parameter.0): String" + (index == parameters.count - 1 ? "" : ",")
        }
        lines += [") -> WordDocument {", "    WordDocument {", "    Section(id: \"main\") {"]
        lines += body
        lines += ["    }", "    }", "}", "let document = makeDocument("]
        lines += parameters.enumerated().map { index, parameter in
            "    \(parameter.0): \"\(parameter.1)\"" + (index == parameters.count - 1 ? "" : ",")
        }
        return (lines + [")", ""]).joined(separator: "\n")
    }

    private func overwriting(_ paraId: String) -> [(name: String, line: String)] {
        let target = "\"target\":\"w14:paraId=\(paraId)\""
        return [
            ("setText", "// @op {\"op_type\":\"setText\",\(target),\"text\":\"final\"}"),
            ("setRuns", "// @op {\"op_type\":\"setRuns\",\(target),\"runs\":[{\"text\":\"final\"}]}"),
            ("setParagraphContent", "// @op {\"op_type\":\"setParagraphContent\",\(target),\"items\":[{\"kind\":\"run\",\"run\":{\"text\":\"final\"}}]}"),
            ("removeParagraph", "// @op {\"op_type\":\"removeParagraph\",\"id\":\"w14:paraId=\(paraId)\"}"),
        ]
    }

    /// The directive's value used to replace the body's, and `AAA` appeared
    /// nowhere.
    func testParagraphFilledByItsBodyAndADirectiveThrows() throws {
        for directive in ["// @slot b P1", "// @slot-raw b P1"] {
            let script = slottedScript(
                directives: [directive], parameters: [("a", "AAA"), ("b", "BBB")],
                body: ["Paragraph(id: \"P1\") {", "a", "}"])
            assertRejected(script, line: 2, mentions: ["P1", "`a`"])
        }
    }

    /// A directive on a paragraph with a literal body replaces that text, as
    /// before.
    func testDirectiveOnAParagraphWithALiteralBodyStillApplies() throws {
        let script = slottedScript(
            directives: ["// @slot b P1"], parameters: [("b", "BBB")],
            body: ["Paragraph(id: \"P1\") {", "\"文字\"", "}"])
        XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                       [.appendParagraph(in: nil, paragraph: ParagraphPayload(
                           text: "BBB", paraId: "P1"))])
    }

    func testDirectiveValueOverwrittenByALaterOpThrows() throws {
        let append = "// @op {\"op_type\":\"appendParagraph\",\"in\":null,\"paragraph\":{\"text\":\"x\",\"paraId\":\"P2\"}}"
        for later in overwriting("P2") where later.name != "setRuns" {
            let script = { (value: String) in
                self.slottedScript(directives: ["// @slot a P2"], parameters: [("a", value)],
                                   body: [append, later.line])
            }
            assertRejected(script("v"), line: 2, mentions: ["`a`", "P2", later.name])
            // Nothing is lost while the slot is left alone.
            XCTAssertEqual(try ScriptImporter.parse(source: script("x")).entries.count, 2, later.name)
        }
        // The last setRuns is where the value goes, so nothing overwrites it.
        let runs = try ScriptImporter.parse(source: slottedScript(
            directives: ["// @slot a P2"], parameters: [("a", "v")],
            body: [append, overwriting("P2")[1].line])).entries.last?.op
        XCTAssertEqual(runs, .setRuns(target: ElementID(rawString: "w14:paraId=P2"),
                                      runs: [RunPayload(text: "v")]))
    }

    /// Appending the id again after the removal makes a new paragraph; it does
    /// not bring back the value that went with the old one.
    func testBodyValueRemovedBeforeItsIDIsAppendedAgainThrows() throws {
        let first = ["Paragraph(id: \"P1\") {", "s", "}"]
        let second = ["Paragraph(id: \"P1\") {", "\"new\"", "}"]
        for removal in [overwriting("P1")[3].line,
                        "// @op {\"op_type\":\"removeNode\",\"target\":\"w14:paraId=P1\"}"] {
            let script = { (value: String, body: [String]) in
                self.slottedScript(parameters: [("s", value)], body: body)
            }
            let filled = script("FILLED", first + [removal] + second)
            assertRejected(filled, line: lineNumber(of: "s", in: filled),
                           mentions: ["`s`", "would be lost", "remove"])
            // The value in the paragraph that stays is not lost.
            let log = try ScriptImporter.parse(source: script("FILLED", second + [removal] + first))
            var document = WordDocument.emptyAuthoringDocument()
            try document.apply(log: log)
            XCTAssertEqual(document.getParagraphs().map { $0.runs.map(\.text).joined() }, ["FILLED"])
        }
    }

    func testSetRunsValueOverwrittenByALaterOpThrows() throws {
        let script = try exportedScript()
        let filled = edit(script, "    heading: \"原見出し\",", "    heading: \"新\",")
        let anchor = try XCTUnwrap(filled.components(separatedBy: "\n")
            .first { $0.contains("\"op_type\":\"setRuns\"") })
        assertRejected(edit(filled, anchor, anchor + "\n" + overwriting("P2")[0].line),
                       line: lineNumber(of: "// @slot heading P2", in: filled),
                       mentions: ["`heading`", "setText"])
        // The same op on another paragraph is no overwrite.
        XCTAssertNoThrow(try ScriptImporter.parse(
            source: edit(filled, anchor, anchor + "\n" + overwriting("P1")[0].line
                .replacingOccurrences(of: "P1", with: "P9"))))
    }

    func testBodyValueOverwrittenByALaterOpThrows() throws {
        for later in overwriting("P1") {
            let script = { (value: String) in
                self.slottedScript(parameters: [("a", value)],
                                   body: ["Paragraph(id: \"P1\") {", "a", "}", later.line])
            }
            assertRejected(script("v"), line: 8, mentions: ["`a`", "P1", later.name])
            // What exporters up to 3.22.0 wrote for a formatted paragraph.
            XCTAssertEqual(try ScriptImporter.parse(source: script("")).entries.count, 2, later.name)
        }
    }

    func testUndoneOverwriteDoesNotCount() throws {
        let opID = "00000000-0000-4000-8000-000000000009"
        let undone = overwriting("P1")[0].line.replacingOccurrences(
            of: "// @op {", with: "// @op {\"op_id\":\"\(opID)\",")
        let script = slottedScript(parameters: [("a", "v")], body: [
            "Paragraph(id: \"P1\") {", "a", "}", undone,
            "// @op {\"op_type\":\"undo\",\"targetOpID\":\"\(opID)\"}",
        ])
        XCTAssertEqual(try ScriptImporter.parse(source: script).entries.count, 3)
    }

    // MARK: - The exporter writes no slot its importer refuses

    /// A formatted paragraph without attributes the DSL cannot spell used to
    /// be exported as a body reference with the default "", which the
    /// paragraph's own `setRuns` then replaced.
    func testSlotOnAPlainParagraphWithFormattedRunsReachesTheDocument() throws {
        var log = OperationLog()
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "", paraId: "P1")), source: .swift)
        log.append(.setRuns(target: ElementID(rawString: "w14:paraId=P1"), runs: [
            RunPayload(text: "原文", bold: true),
        ]), source: .swift)
        let script = try ScriptExporter.exportSwift(
            log: log, slots: [SlotDesignation(name: "s", paraId: "P1")])
        XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                       log.entries.map(\.op))
        let filled = edit(script, "    s: \"原文\"", "    s: \"新\"")
        XCTAssertEqual(try ScriptImporter.parse(source: filled).entries.last?.op,
                       .setRuns(target: ElementID(rawString: "w14:paraId=P1"),
                                runs: [RunPayload(text: "新", bold: true)]))
    }

    private func assertExportRefused(_ log: OperationLog, paraId: String, mentions: String,
                                     file: StaticString = #filePath, line: UInt = #line) {
        XCTAssertThrowsError(try ScriptExporter.exportSwift(
            log: log, slots: [SlotDesignation(name: "s0", paraId: paraId)]),
                             file: file, line: line) { error in
            guard case TranscodeError.slotDesignationFailure("s0", let reason) = error else {
                return XCTFail("expected slotDesignationFailure, got \(error)", file: file, line: line)
            }
            XCTAssertTrue(reason.contains(mentions), reason, file: file, line: line)
        }
    }

    func testExporterRefusesASlotALaterOpWouldOverwrite() throws {
        for source in [OpSource.swift, .word] {
            var log = OperationLog()
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
                text: "x", paraId: "P1")), source: source)
            log.append(.setText(target: ElementID(rawString: "w14:paraId=P1"), text: "final"),
                       source: source)
            assertExportRefused(log, paraId: "P1", mentions: "setText")
        }
    }

    func testExporterRefusesParaIdsTheScriptCannotCarry() throws {
        var empty = OperationLog()
        empty.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "x", paraId: "")), source: .swift)
        assertExportRefused(empty, paraId: "", mentions: "empty")

        for paraId in ["trail ", "two\nlines"] {
            var log = OperationLog()
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
                text: "x", paraId: paraId)), source: .word)
            assertExportRefused(log, paraId: paraId, mentions: "directive line")
        }
        // An inner space is read back, so it is still allowed.
        var inner = OperationLog()
        inner.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "x", paraId: "in ner")), source: .word)
        let script = try ScriptExporter.exportSwift(
            log: inner, slots: [SlotDesignation(name: "s0", paraId: "in ner")])
        XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                       inner.entries.map(\.op))
    }

    /// Line breaks and control characters that must not reach a directive
    /// line. After a lone carriage return the rest would be code.
    private let breaks = ["\r", "\n", "\r\n", "\u{0B}", "\u{0C}", "\u{85}", "\u{2028}", "\u{2029}",
                          "\u{0}", "\u{1B}", "\u{7F}", "\t"]

    func testExporterRefusesABreakInTheParaIdOfASlotDirective() throws {
        for mark in breaks {
            let paraId = "P1\(mark)print(1)"
            var log = OperationLog()
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
                text: "x", paraId: paraId)), source: .word)
            assertExportRefused(log, paraId: paraId, mentions: "directive line")
        }
    }

    /// The same for `// @slot-raw`, whose paraId comes from the carried XML.
    func testExporterRefusesABreakInTheParaIdOfASlotRawDirective() throws {
        for mark in breaks where mark != "\u{0}" {
            let paraId = "P1\(mark)print(1)"
            var log = OperationLog()
            log.append(.carryPart(partPath: "word/document.xml", xml: """
                <w:document xmlns:w="w" xmlns:w14="w14"><w:body><w:p w14:paraId="\(paraId)"><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document>
                """), source: .swift)
            assertExportRefused(log, paraId: paraId, mentions: "directive line")
        }
    }

    func testSlotDirectiveWithABreakInTheNameOrParaIdDoesNotReadBack() {
        for form in [ScriptImporter.SlotForm.opLevel, .raw(.paragraph), .raw(.after("標籤")), .raw(.list)] {
            XCTAssertTrue(ScriptImporter.slotDirectiveReadsBack(form: form, name: "a", paraId: "P1"))
            for mark in breaks {
                for (name, paraId) in [("a\(mark)b", "P1"), ("a\(mark)", "P1"),
                                       ("a", "P\(mark)1"), ("a", "P1\(mark)")] {
                    XCTAssertFalse(ScriptImporter.slotDirectiveReadsBack(
                        form: form, name: name, paraId: paraId),
                        "\(name.debugDescription) \(paraId.debugDescription)")
                }
            }
        }
    }

    /// A slot name with a final line break is no identifier, in either form
    /// of slot.
    func testExporterRefusesASlotNameEndingInALineBreak() throws {
        for source in [OpSource.swift, .word] {
            var log = OperationLog()
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
                text: "x", paraId: "P1")), source: source)
            for name in ["a\n", "a\r", "a\r\n", "a\u{2028}"] {
                XCTAssertThrowsError(try ScriptExporter.exportSwift(
                    log: log, slots: [SlotDesignation(name: name, paraId: "P1")]), name.debugDescription)
            }
        }
    }

    // MARK: - One paraId on several paragraphs

    /// The slot used to put the first paragraph's text into the second, even
    /// with the call site left alone.
    func testExporterRefusesASlotOnAParaIdTwoParagraphsCarry() throws {
        for indent in [nil, 100] as [Int?] {   // DSL spelling, `// @op` spelling
            var log = OperationLog()
            for text in ["first", "second"] {
                log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
                    text: text, paraId: "P1", indentFirstLineChars: indent)), source: .swift)
            }
            assertExportRefused(log, paraId: "P1", mentions: "2 paragraphs")
            // Another paragraph's slot is not affected.
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
                text: "x", paraId: "P2")), source: .swift)
            XCTAssertNoThrow(try ScriptExporter.exportSwift(
                log: log, slots: [SlotDesignation(name: "s", paraId: "P2")]))
        }
    }

    func testDirectiveForAParaIdTwoParagraphsCarryThrows() {
        for value in ["first", "new"] {
            let script = slottedScript(
                directives: ["// @slot a P1"], parameters: [("a", value)],
                body: ["Paragraph(id: \"P1\") {", "\"first\"", "}",
                       "Paragraph(id: \"P1\") {", "\"second\"", "}"])
            assertRejected(script, line: 2, mentions: ["`a`", "P1", "2 paragraphs"])
        }
    }

    /// A paragraph removed before its id was appended again no longer carries
    /// it: the slot fills the new one, and the removed one keeps its own text.
    func testAReusedParaIdMeansTheNewParagraph() throws {
        let p1 = ElementID(rawString: "w14:paraId=P1")
        for indent in [nil, 100] as [Int?] {
            for remove in [Operation.removeParagraph(id: p1), .removeNode(target: p1)] {
                for runs in [nil, "final"] as [String?] {
                    var log = OperationLog()
                    func append(_ text: String, _ paraId: String) {
                        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
                            text: text, paraId: paraId, indentFirstLineChars: indent)), source: .swift)
                    }
                    append("old", "P1")
                    log.append(.setRuns(target: p1, runs: [RunPayload(text: "old runs")]), source: .swift)
                    append("other", "P2")
                    log.append(remove, source: .swift)
                    append("new", "P1")
                    if let runs { log.append(.setRuns(target: p1, runs: [RunPayload(text: runs)]), source: .swift) }

                    let content = runs ?? "new"
                    let script = try ScriptExporter.exportSwift(log: log, slots: [SlotDesignation(name: "s", paraId: "P1")])
                    XCTAssertEqual(script.components(separatedBy: "\"old\"").count, 2, "the removed paragraph keeps its text")
                    for value in [content, "FILLED"] {
                        let filled = try ScriptImporter.parse(source: edit(script, "    s: \"\(content)\"", "    s: \"\(value)\""))
                        var document = WordDocument.emptyAuthoringDocument()
                        try document.apply(log: filled)
                        XCTAssertEqual(document.getParagraphs().map { $0.runs.map(\.text).joined() }, ["other", value])
                    }
                }
            }
        }
        // Removed and not appended again: there is nothing to fill.
        var log = OperationLog()
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "x", paraId: "P1")), source: .swift)
        log.append(.removeParagraph(id: p1), source: .swift)
        assertExportRefused(log, paraId: "P1", mentions: "removeParagraph")
    }

    // MARK: - Undone operations

    /// A slot must not be bound to a `setRuns` that an undo takes out of the
    /// replay: the value would never reach the document.
    func testSlotIsNotBoundToAnUndoneSetRuns() throws {
        for indent in [nil, 100] as [Int?] {
            let batch = UUID()
            var log = OperationLog()
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
                text: "orig", paraId: "P1", indentFirstLineChars: indent)), source: .swift)
            log.append(.batchBegin(label: nil), source: .swift, opID: batch, at: Date())
            log.append(.setRuns(target: ElementID(rawString: "w14:paraId=P1"),
                                runs: [RunPayload(text: "undone")]), source: .swift)
            log.append(.batchEnd, source: .swift)
            log.append(.undo(targetOpID: batch), source: .swift)

            let script = try ScriptExporter.exportSwift(
                log: log, slots: [SlotDesignation(name: "s", paraId: "P1")])
            let filled = try ScriptImporter.parse(source: edit(script, "    s: \"orig\"", "    s: \"NEW\""))
            var document = WordDocument.emptyAuthoringDocument()
            try document.apply(log: filled)
            XCTAssertEqual(document.getParagraphs().map { $0.runs.map(\.text).joined() }, ["NEW"])
        }
    }

    // MARK: - Mistyped directive prefix

    func testDirectiveWithoutTheExactPrefixThrows() throws {
        for spelling in ["//@op {\"op_type\":\"batchEnd\"}", "//  @op {\"op_type\":\"batchEnd\"}",
                         "//\t@op {}", "//@slot a P1", "//  @slot-raw a P1"] {
            let script = """
                import WordDSLSwift
                let document = WordDocument {
                    Section(id: "main") {
                        \(spelling)
                    }
                }
                """
            assertRejected(script, line: 4, mentions: ["// @"])
        }
    }

    // MARK: - Every exported script imports

    /// Every script the exporter writes for the committed .docx fixtures
    /// imports back to the log it came from: without slots, with one slot per
    /// paragraph, and paragraphs-only. A filled-in slot reaches the document.
    func testExporterOutputForEveryFixtureImports() throws {
        let fixtures = URL(fileURLWithPath: #filePath).deletingLastPathComponent()
            .appendingPathComponent("Fixtures")
        let files = (FileManager.default.enumerator(at: fixtures, includingPropertiesForKeys: nil)?
            .compactMap { $0 as? URL } ?? []).filter { $0.pathExtension == "docx" }
        XCTAssertGreaterThanOrEqual(files.count, 40)
        var slotted = 0
        var refused: Set<String> = []

        for file in files {
            let name = file.lastPathComponent
            let parts = try RawPartChannel.readAllParts(from: file)
            let extracted = try ReverseExtractor.reverse(parts: parts).log
            for source in [OpSource.swift, .word] {
                var log = OperationLog()
                for entry in extracted.entries {
                    log.append(entry.op, source: source)
                }
                XCTAssertEqual(
                    try ScriptImporter.parse(source: ScriptExporter.exportSwift(log: log)).entries.map(\.op),
                    log.entries.map(\.op), name)
                for paraId in paraIds(in: String(decoding: parts["word/document.xml"] ?? Data(), as: UTF8.self)) {
                    let slot = SlotDesignation(name: "s", paraId: paraId)
                    let script: String
                    do {
                        script = try ScriptExporter.exportSwift(log: log, slots: [slot])
                    } catch TranscodeError.slotDesignationFailure {
                        refused.insert("\(name) \(paraId)")
                        continue
                    }
                    slotted += 1
                    XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op),
                                   log.entries.map(\.op), "\(name) \(paraId)")
                    var lines = script.components(separatedBy: "\n")
                    let argument = try XCTUnwrap(lines.lastIndex { $0.hasPrefix("    s: \"") })
                    lines[argument] = "    s: \"填入的值\""
                    let filled = try ScriptImporter.parse(source: lines.joined(separator: "\n"))
                    var document = WordDocument.emptyAuthoringDocument()
                    try document.apply(operations: filled.entries.map(\.op))
                    let out = FileManager.default.temporaryDirectory
                        .appendingPathComponent("issue95-\(UUID().uuidString).docx")
                    defer { try? FileManager.default.removeItem(at: out) }
                    try document.writeAuthoringPackage(to: out)
                    let xml = String(decoding: try RawPartChannel.readAllParts(from: out)["word/document.xml"]
                                     ?? Data(), as: UTF8.self)
                    XCTAssertTrue(xml.contains("填入的值"), "\(name) \(paraId): the value is not in the document")
                }
            }
            let plain = try ReverseExtractor.paragraphsOnly(url: file, slots: [])
            XCTAssertNoThrow(try ScriptImporter.parse(source: plain.script), name)
        }
        XCTAssertGreaterThan(slotted, 0)
// Its text sits between bookmark markers in a `setParagraphContent`,
        // which no slot form can fill.
        XCTAssertEqual(refused, ["bookmark-container.normalized.docx 00000001"])
    }

    private func paraIds(in xml: String) -> [String] {
        guard let pattern = try? NSRegularExpression(pattern: #"<w:p [^>]*w14:paraId="([^"]+)""#) else { return [] }
        let ids = pattern.matches(in: xml, range: NSRange(xml.startIndex..., in: xml)).compactMap {
            Range($0.range(at: 1), in: xml).map { String(xml[$0]) }
        }
        return ids.reduce(into: []) { if !$0.contains($1) { $0.append($1) } }
    }
}
