import XCTest
@testable import OOXMLSwift

/// The small items of #298 about the operation log, scripts and raw slots.
final class Issue298LogAndSlotTests: XCTestCase {

    private func log(_ opType: String, _ payload: JSONValue) -> OperationLog {
        var log = OperationLog()
        log.append(.unknown(opType: opType, payload: payload), source: .swift)
        return log
    }

    private func assertSurvives(_ log: OperationLog, line: UInt = #line) throws {
        let ops = log.entries.map(\.op)
        let source = ScriptExporter.exportSwift(log: log)
        XCTAssertEqual(try ScriptImporter.parse(source: source).entries.map(\.op), ops, "script", line: line)
        let data = log.encodeJSONL()
        let decoded = try OperationLog.decodeJSONL(data)
        XCTAssertEqual(decoded.entries.map(\.op), ops, "JSONL", line: line)
        XCTAssertEqual(decoded.entries.map(\.opID), log.entries.map(\.opID), line: line)
        XCTAssertEqual(decoded.encodeJSONL(), data, line: line)
    }

    /// The payload's keys stand beside those of the line itself.
    func testAnUnknownPayloadMayUseTheKeysOfTheLine() throws {
        for key in ["op_id", "ts", "source", "op_type", "$payload"] {
            try assertSurvives(log("future_op", .object([key: .string("v"), "z": .int(1)])))
            try assertSurvives(log("future_op", .object([key: .object([key: .bool(true)])])))
        }
        try assertSurvives(log("future_op", .array([.int(1)])))
        try assertSurvives(log("future_op", .string("v")))
        // Any other payload is written as before.
        let line = String(decoding: log("future_op", .object(["a": .int(1)])).encodeJSONL(), as: UTF8.self)
        XCTAssertTrue(line.hasSuffix(#""op_type":"future_op","a":1}"# + "\n"), line)
    }

    func testAnOperationTypeMayHoldAnyCharacter() throws {
        for opType in ["a\u{1}b", "a\nb", "a\r\nb", "a\"b\\", "新\u{301}"] {
            try assertSurvives(log(opType, .object(["a": .int(1)])))
        }
    }

    // MARK: - Alternative content after a label

    private func fill(_ content: String) throws -> String {
        func document(_ content: String) -> String {
            #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body><w:p w14:paraId="AAAA1111">"#
                + content + "</w:p><w:sectPr/></w:body></w:document>"
        }
        var log = OperationLog()
        log.append(.carryPart(partPath: "word/document.xml", xml: document(content)), source: .swift)
        let script = try ScriptExporter.exportSwift(
            log: log, slots: [SlotDesignation(name: "s", paraId: "AAAA1111", after: "：")])
        let filled = try ScriptImporter.parse(source: script, slotValues: ["s": .text("新")])
        let xml = try XCTUnwrap(RawChannelSlotSurgery.documentCarryXML(log: filled))
        let label = "<w:r><w:t>標題：</w:t></w:r>"
        let value = #"<w:r><w:t xml:space="preserve">新</w:t></w:r>"#
        let parts = xml.components(separatedBy: label + value)
        XCTAssertEqual(parts.count, 2, xml)
        return String(try XCTUnwrap(parts.last).dropLast("</w:p><w:sectPr/></w:body></w:document>".count))
    }

    /// Choice and Fallback hold the same text box twice; only one is shown.
    func testMarkersInAlternativeContentAreKeptOnce() throws {
        let label = "<w:r><w:t>標題：</w:t></w:r>"
        func marks(_ id: Int) -> String {
            #"<w:bookmarkStart w:id="\#(id)" w:name="b\#(id)"/><w:bookmarkEnd w:id="\#(id)"/>"#
        }
        func box(_ content: String) -> String { "<w:txbxContent><w:p>\(content)<w:r><w:t>舊</w:t></w:r></w:p></w:txbxContent>" }
        func alternatives(_ branches: [String]) -> String {
            "<w:r><mc:AlternateContent>\(branches.joined())</mc:AlternateContent></w:r>"
        }
        func choice(_ content: String) -> String { #"<mc:Choice Requires="wps">\#(content)</mc:Choice>"# }
        func fallback(_ content: String) -> String { "<mc:Fallback>\(content)</mc:Fallback>" }

        XCTAssertEqual(try fill(label + alternatives([choice(box(marks(1))), fallback(box(marks(1)))]) + marks(2)),
                       marks(1) + marks(2))
        // Nested ones, and a Fallback that stands alone.
        let nested = alternatives([choice(box(marks(3))), fallback(box(marks(3)))])
        XCTAssertEqual(try fill(label + alternatives([choice(box(marks(1) + nested)), fallback(box(marks(1)))])),
                       marks(1) + marks(3))
        XCTAssertEqual(try fill(label + alternatives([fallback(box(marks(1)))])), marks(1))
    }
}
