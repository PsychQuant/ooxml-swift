import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#261: a failing `// @op` was reported under an op ID
/// generated for that run, which appears nowhere in the script and changes
/// on every execution. The message now names the script's own `op_id` (when
/// the line wrote one) and the script line.
final class Issue261ScriptOpIDInErrorsTests: XCTestCase {

    private func tempDir() throws -> URL {
        let dir = URL(fileURLWithPath: NSTemporaryDirectory())
            .appendingPathComponent("issue261-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: dir, withIntermediateDirectories: true)
        addTeardownBlock { try? FileManager.default.removeItem(at: dir) }
        return dir
    }

    private func script(_ opLines: [String]) -> String {
        var lines = [
            "import WordDSLSwift",                       // 1
            "",                                          // 2
            "let document = WordDocument {",             // 3
            "    Section(id: \"main\") {",               // 4
            "        Paragraph(id: \"0000A001\") {",     // 5
            "            \"一\"",                         // 6
            "        }",                                 // 7
        ]
        lines += opLines.map { "        \($0)" }         // 8…
        lines += ["    }", "}", ""]
        return lines.joined(separator: "\n")
    }

    private func failureMessage(_ source: String) throws -> String {
        let dir = try tempDir()
        let scriptURL = dir.appendingPathComponent("doc.mdocx.swift")
        try source.write(to: scriptURL, atomically: true, encoding: .utf8)
        do {
            _ = try scriptPipelineExecute(
                scriptPath: scriptURL.path,
                outputPath: dir.appendingPathComponent("out.docx").path)
        } catch EditError.operationLogFailure(let underlying) {
            XCTAssertFalse(FileManager.default.fileExists(
                atPath: dir.appendingPathComponent("out.docx").path),
                "a failed replay must not publish an output")
            return underlying
        }
        XCTFail("the script was expected to fail")
        return ""
    }

    private let missingTarget = "w14:paraId=0000BEEF"

    func testFailureNamesTheScriptOpIDAndLine() throws {
        let opID = "00000000-0000-4000-8000-000000000002"
        let source = script([
            "// @op {\"op_id\":\"\(opID)\",\"ts\":\"1970-01-01T00:00:00Z\",\"op_type\":\"removeParagraph\",\"source\":\"swift\",\"id\":\"\(missingTarget)\"}",
        ])
        let message = try failureMessage(source)
        XCTAssertTrue(message.contains("op \(opID) (script line 8)"), message)
        XCTAssertTrue(message.contains(missingTarget), "the reducer's reason is kept: \(message)")
    }

    /// The ID is spelled as the script spells it, so a case-sensitive search
    /// of the script finds it.
    func testLowerCaseOpIDIsReportedAsWritten() throws {
        let opID = "6f1c2a10-0000-4000-8000-00000000000a"
        let message = try failureMessage(script([
            "// @op {\"op_id\":\"\(opID)\",\"op_type\":\"removeParagraph\",\"id\":\"\(missingTarget)\"}",
        ]))
        XCTAssertTrue(message.contains("op \(opID) (script line 8)"), message)
    }

    func testFailureMessageIsTheSameOnEveryRun() throws {
        let source = script([
            "// @op {\"op_id\":\"00000000-0000-4000-8000-000000000002\",\"op_type\":\"removeParagraph\",\"id\":\"\(missingTarget)\"}",
        ])
        XCTAssertEqual(try failureMessage(source), try failureMessage(source))
    }

    /// A hand-written `// @op` without `op_id`: there is no script ID to
    /// report, so the line alone identifies it. The importer's generated ID
    /// must not leak into the message.
    func testFailureWithoutOpIDNamesTheLineOnly() throws {
        let source = script([
            "// @op {\"op_type\":\"setText\",\"target\":\"w14:paraId=0000A001\",\"text\":\"二\"}",
            "// @op {\"op_type\":\"removeParagraph\",\"id\":\"\(missingTarget)\"}",
        ])
        let message = try failureMessage(source)
        XCTAssertTrue(message.contains("op at script line 9:"), message)
        let uuidPattern = try NSRegularExpression(
            pattern: "[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}")
        XCTAssertEqual(
            uuidPattern.numberOfMatches(in: message, range: NSRange(message.startIndex..., in: message)), 0,
            "no generated op ID may appear: \(message)")
    }

    /// A copied `// @op` line keeps its `op_id`. The failing entry is the
    /// second one, and the message must name its line, not the first line
    /// that carried the same ID.
    func testRepeatedOpIDReportsTheLineOfTheFailingEntry() throws {
        let opID = "00000000-0000-4000-8000-000000000002"
        let source = script([
            "// @op {\"op_id\":\"\(opID)\",\"op_type\":\"setText\",\"target\":\"w14:paraId=0000A001\",\"text\":\"二\"}",
            "// @op {\"op_id\":\"\(opID)\",\"op_type\":\"removeParagraph\",\"id\":\"\(missingTarget)\"}",
        ])
        let (log, origins) = try ScriptImporter.parseWithOrigins(source: source)
        XCTAssertEqual(origins.count, log.entries.count)
        XCTAssertEqual(origins.suffix(2).map(\.line), [8, 9])
        let message = try failureMessage(source)
        XCTAssertTrue(message.contains("op \(opID) (script line 9)"), message)
        XCTAssertFalse(message.contains("script line 8"), message)
    }

    /// Origins that do not line up with the log are not trusted for a line.
    func testOriginsThatDoNotLineUpFallBackToThePosition() {
        var log = OperationLog()
        log.append(.batchEnd, source: .swift)
        log.append(.batchEnd, source: .swift)
        let replay = [UUID(), UUID()]
        let text = "op \(replay[1].uuidString): failed"
        XCTAssertEqual(
            describingScriptOperations(
                in: text, replayOpIDs: replay, log: log,
                origins: [ScriptImporter.OpOrigin(line: 3, scriptOpID: replay[0].uuidString)]),
            "op #2 of 2 in the script: failed")
    }

    func testOriginsRecordLineAndWhetherTheOpIDWasWritten() throws {
        let opID = "00000000-0000-4000-8000-000000000002"
        let source = script([
            "// @op {\"op_id\":\"\(opID)\",\"op_type\":\"setText\",\"target\":\"w14:paraId=0000A001\",\"text\":\"二\"}",
            "// @op {\"op_type\":\"setText\",\"target\":\"w14:paraId=0000A001\",\"text\":\"三\"}",
        ])
        let (log, origins) = try ScriptImporter.parseWithOrigins(source: source)
        XCTAssertEqual(log.entries.count, 3)
        XCTAssertEqual(origins.count, 3)
        // The DSL paragraph: reported at the line that opens the block.
        XCTAssertEqual(origins[0],
                       ScriptImporter.OpOrigin(line: 5, scriptOpID: nil))
        XCTAssertEqual(log.entries[1].opID, UUID(uuidString: opID))
        XCTAssertEqual(origins[1],
                       ScriptImporter.OpOrigin(line: 8, scriptOpID: opID))
        XCTAssertEqual(origins[2],
                       ScriptImporter.OpOrigin(line: 9, scriptOpID: nil))
        // parse(source:) is the same log.
        XCTAssertEqual(try ScriptImporter.parse(source: source).entries.map(\.op),
                       log.entries.map(\.op))
    }

    /// The ID of a `// @op` line stays with that line's entry: a paragraph
    /// block after it wrote none.
    func testAParagraphAfterAnOpLineDoesNotTakeItsOpID() throws {
        let opID = "00000000-0000-4000-8000-000000000002"
        let source = script([
            "// @op {\"op_id\":\"\(opID)\",\"op_type\":\"setText\",\"target\":\"w14:paraId=0000A001\",\"text\":\"二\"}",
            "Paragraph(id: \"0000A002\") {",
            "    \"三\"",
            "}",
        ])
        XCTAssertEqual(try ScriptImporter.parseWithOrigins(source: source).origins, [
            ScriptImporter.OpOrigin(line: 5, scriptOpID: nil),
            ScriptImporter.OpOrigin(line: 8, scriptOpID: opID),
            ScriptImporter.OpOrigin(line: 9, scriptOpID: nil),
        ])
    }

    /// The last line has an origin too, with or without a line end after it.
    func testAnOpOnTheLastLineHasItsLine() throws {
        let opID = "00000000-0000-4000-8000-000000000002"
        let source = script([]) + "// @op {\"op_id\":\"\(opID)\",\"op_type\":\"setText\",\"target\":\"w14:paraId=0000A001\",\"text\":\"二\"}"
        let expected = ScriptImporter.OpOrigin(line: 10, scriptOpID: opID)
        XCTAssertEqual(try ScriptImporter.parseWithOrigins(source: source).origins.last, expected)
        XCTAssertEqual(try ScriptImporter.parseWithOrigins(source: source + "\n").origins.last, expected)
    }

    func testMessageWithoutAReplayIDIsLeftAlone() {
        var log = OperationLog()
        log.append(.batchEnd, source: .swift)
        let text = "word/comments.xml root must be <w:comments>"
        XCTAssertEqual(
            describingScriptOperations(in: text, replayOpIDs: [UUID()], log: log, origins: []),
            text)
    }

    /// The replay itself is unchanged: a script that succeeds produces the
    /// same parts as applying its operations directly.
    func testSuccessfulScriptStillRebuildsTheSameDocument() throws {
        let dir = try tempDir()
        let source = script([
            "// @op {\"op_id\":\"00000000-0000-4000-8000-000000000002\",\"op_type\":\"setText\",\"target\":\"w14:paraId=0000A001\",\"text\":\"二\"}",
        ])
        let scriptURL = dir.appendingPathComponent("doc.mdocx.swift")
        try source.write(to: scriptURL, atomically: true, encoding: .utf8)
        let reference = dir.appendingPathComponent("reference.docx")
        var document = WordDocument.emptyAuthoringDocument()
        try document.apply(operations: try ScriptImporter.parse(source: source).entries.map(\.op))
        try document.writeAuthoringPackage(to: reference)

        let result = try scriptPipelineExecute(
            scriptPath: scriptURL.path,
            outputPath: dir.appendingPathComponent("out.docx").path,
            verifyAgainst: reference.path)
        XCTAssertEqual(result.verified, true, "broken parts: \(result.brokenParts)")
    }
}
