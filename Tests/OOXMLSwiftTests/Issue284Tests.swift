import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// `ReverseExtractor.paragraphsOnly` carries all the text of a paragraph, with
/// tabs and breaks in place, and reports what it leaves out (#284).
final class Issue284Tests: XCTestCase {

    private func paragraphsOnly(_ body: String, slots: [SlotDesignation] = []) throws
        -> (script: String, omittedBlocks: [ReverseExtractor.OmittedBodyBlock]) {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("issue284-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try DocxWriter.write(WordDocument(), to: url)
        var parts = try RawPartChannel.readAllParts(from: url)
        parts["word/document.xml"] = Data("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" \
            xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" \
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">\
            <w:body>\(body)</w:body></w:document>
            """.utf8)
        try FileManager.default.removeItem(at: url)
        let archive = try Archive(url: url, accessMode: .create)
        for (path, data) in parts {
            try archive.addEntry(with: path, type: .file, uncompressedSize: Int64(data.count)) { position, size in
                data.subdata(in: Int(position)..<Int(position) + size)
            }
        }
        return try ReverseExtractor.paragraphsOnly(url: url, slots: slots)
    }

    /// The lines between the braces of every `Paragraph`, one array each.
    private func bodies(_ script: String) -> [[String]] {
        var result: [[String]] = []
        var inside = false
        for line in script.components(separatedBy: "\n").map({ $0.trimmingCharacters(in: .whitespaces) }) {
            if line.hasPrefix("Paragraph(") { inside = true; result.append([]) }
            else if line == "}" { inside = false }
            else if inside { result[result.count - 1].append(line) }
        }
        return result
    }

    /// The paragraphs of the script when run, tabs as `\t` and breaks as `\n`.
    private func rebuilt(_ script: String) throws -> [String] {
        var document = WordDocument.emptyAuthoringDocument()
        try document.apply(operations: ScriptImporter.parse(source: script).entries.map(\.op))
        let root = try XCTUnwrap(document.xmlTrees["word/document.xml"]?.root)
        func text(_ node: XmlNode) -> String {
            switch node.localName {
            case "tab": return "\t"
            case "br": return "\n"
            case "noBreakHyphen": return "\u{2011}"
            default: return node.kind == .text ? node.textContent : node.children.map(text).joined()
            }
        }
        return try XCTUnwrap(root.children.first { $0.localName == "body" })
            .children.filter { $0.localName == "p" }.map(text)
    }

    private func run(_ text: String) -> String { "<w:r><w:t xml:space=\"preserve\">\(text)</w:t></w:r>" }

    func testTextOfAllContainersIsInOrderWithTabsAndBreaks() throws {
        let result = try paragraphsOnly("""
            <w:p><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r>\
            <w:hyperlink w:anchor="x">\(run("LINK"))</w:hyperlink>\
            <w:sdt><w:sdtContent>\(run("SDT"))</w:sdtContent></w:sdt>\
            <w:ins w:id="1" w:author="A">\(run("INS"))</w:ins>\
            <w:del w:id="2" w:author="A"><w:r><w:delText>DEL</w:delText></w:r></w:del></w:p>
            """)
        XCTAssertEqual(bodies(result.script), [["\"a\"", "Tab()", "\"b\"", "Break()", "\"cLINKSDTINS\""]])
        XCTAssertEqual(try rebuilt(result.script), ["a\tb\ncLINKSDTINS"])
        XCTAssertEqual(result.omittedBlocks, [])
    }

    func testAtomsAtTheStartAtTheEndAndAlone() throws {
        let result = try paragraphsOnly("""
            <w:p><w:r><w:tab/><w:tab/><w:t>a</w:t></w:r></w:p>\
            <w:p><w:r><w:t>a</w:t><w:tab/></w:r></w:p>\
            <w:p><w:r><w:br/></w:r></w:p>\
            <w:p>\(run(" a "))<w:r><w:tab/></w:r>\(run(" "))</w:p>
            """)
        XCTAssertEqual(bodies(result.script), [
            ["Tab()", "Tab()", "\"a\""], ["\"a\"", "Tab()"], ["Break()"], ["\" a \"", "Tab()", "\" \""],
        ])
        XCTAssertEqual(try rebuilt(result.script), ["\t\ta", "a\t", "\n", " a \t "])
        XCTAssertEqual(result.omittedBlocks, [])
    }

    /// Scripts without tabs or breaks stay as they were.
    func testPlainParagraphsAreUnchanged() throws {
        let result = try paragraphsOnly("""
            <w:p w14:paraId="0A0B0C0D"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>\(run("One"))\(run(" two"))</w:p><w:p/>
            """)
        var log = OperationLog()
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(
            text: "One two", styleId: "Heading1", paraId: "0A0B0C0D")), source: .swift)
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "p2")), source: .swift)
        XCTAssertEqual(result.script, ScriptExporter.exportSwift(log: log))
    }

    func testParagraphWithDeletedMarkRunsOnIntoTheNext() throws {
        let result = try paragraphsOnly("""
            <w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr>\(run("a"))</w:p>\
            <w:p>\(run("b"))</w:p><w:p>\(run("c"))</w:p>
            """)
        XCTAssertEqual(bodies(result.script), [["\"ab\""], ["\"c\""]])
        XCTAssertTrue(result.script.contains("Paragraph(id: \"p2\")"))
        XCTAssertTrue(result.script.contains("Paragraph(id: \"p3\")"), "ids count every paragraph of the source")
    }

    /// A field shows its result; its code is not text and not reported.
    func testFieldCodeIsLeftOut() throws {
        let result = try paragraphsOnly("""
            <w:p>\(run("p. "))<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>\
            <w:r><w:fldChar w:fldCharType="separate"/></w:r>\(run("7"))<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            """)
        XCTAssertEqual(bodies(result.script), [["\"p. 7\""]])
        XCTAssertEqual(result.omittedBlocks, [])
    }

    func testContentThatIsNotTextIsReportedOncePerParagraph() throws {
        let symbol = "<w:r><w:sym w:font=\"Wingdings\" w:char=\"F0FE\"/></w:r>"
        let result = try paragraphsOnly("""
            <w:p>\(run("a"))</w:p>\
            <w:p>\(symbol)\(symbol)\(run("b"))<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p>\
            <w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>\
            <w:p>\(symbol)<w:r><w:footnoteReference w:id="2"/></w:r></w:p>\
            <w:p>\(run("c"))<w:r><w:br w:type="page"/></w:r>\(run("d"))</w:p>
            """)
        XCTAssertEqual(result.omittedBlocks, [
            .init(index: 1, reason: .inlineContent(name: "sym")),
            .init(index: 1, reason: .inlineContent(name: "oMath")),
            .init(index: 2, reason: .table),
            .init(index: 3, reason: .inlineContent(name: "sym")),
            .init(index: 3, reason: .inlineContent(name: "footnoteReference")),
            .init(index: 4, reason: .inlineContent(name: "br")),
        ])
        XCTAssertEqual(bodies(result.script), [["\"a\""], ["\"b\""], ["\"\""], ["\"c\"", "Break()", "\"d\""]])
    }

    /// Ruby text has no place in the script, nor has the box of a form field.
    func testRubyAnnotationAndFormCheckBoxAreReported() throws {
        let result = try paragraphsOnly("""
            <w:p><w:r><w:ruby><w:rt>\(run("han"))</w:rt><w:rubyBase>\(run("B"))</w:rubyBase></w:ruby></w:r></w:p>\
            <w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r>\
            <w:r><w:fldChar w:fldCharType="end"/></w:r>\(run(" yes"))</w:p>
            """)
        XCTAssertEqual(bodies(result.script), [["\"B\""], ["\" yes\""]])
        XCTAssertEqual(result.omittedBlocks, [
            .init(index: 0, reason: .inlineContent(name: "ruby")),
            .init(index: 1, reason: .inlineContent(name: "checkBox")),
        ])
    }

    /// Content in the instruction of a field is not shown, whatever it is.
    func testFieldInTheCodeOfAFieldIsLeftOut() throws {
        func char(_ type: String) -> String { "<w:r><w:fldChar w:fldCharType=\"\(type)\"/></w:r>" }
        let nested = char("begin") + "<w:r><w:instrText>IF </w:instrText></w:r>"
            + char("begin") + "<w:r><w:instrText>X</w:instrText></w:r>" + char("separate") + run("hidden") + "<w:r><w:tab/><w:sym w:font=\"A\" w:char=\"F0FE\"/></w:r>" + char("end")
            + char("separate") + run("shown") + char("end")
        let result = try paragraphsOnly("<w:p>\(nested)</w:p>")
        XCTAssertEqual(bodies(result.script), [["\"shown\""]])
        XCTAssertEqual(result.omittedBlocks, [])
    }

    /// Operations find a paragraph by its id: with two of them the text of the
    /// second went to the first.
    func testParagraphsWithTheSameIDKeepTheirText() throws {
        func paragraph(_ id: String?, _ a: String, _ b: String) -> String {
            "<w:p\(id.map { " w14:paraId=\"\($0)\"" } ?? "")><w:r><w:t>\(a)</w:t><w:tab/><w:t>\(b)</w:t></w:r></w:p>"
        }
        let result = try paragraphsOnly(paragraph("0000000A", "A1", "A2") + paragraph("0000000A", "B1", "B2")
            + paragraph("p4", "C1", "C2") + paragraph(nil, "D1", "D2") + paragraph("p2", "E1", "E2"))
        XCTAssertEqual(try rebuilt(result.script), ["A1\tA2", "B1\tB2", "C1\tC2", "D1\tD2", "E1\tE2"])
        let ids = try ScriptImporter.parse(source: result.script).entries.compactMap { entry -> String? in
            guard case .appendParagraph(_, let payload) = entry.op else { return nil }
            return payload.paraId
        }
        XCTAssertEqual(ids, ["0000000A", "p2-2", "p4", "p4-2", "p2"])
    }

    /// A style without a DSL name makes the paragraph raw operations.
    func testTheSameFileGivesTheSameScript() throws {
        let body = """
            <w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r></w:p>\
            <w:p><w:pPr><w:pStyle w:val="1"/></w:pPr><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r></w:p>
            """
        let script = try paragraphsOnly(body).script
        XCTAssertTrue(script.contains("runID"), script)
        XCTAssertEqual(try paragraphsOnly(body).script, script)
        XCTAssertEqual(try rebuilt(script), ["a\tb", "a\tb"])
    }

    /// A slot holds the whole text of a paragraph, which would drop the tab.
    func testSlotOnParagraphWithATabIsRefused() throws {
        let body = "<w:p><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r></w:p><w:p>\(run("c"))</w:p>"
        XCTAssertThrowsError(try paragraphsOnly(body, slots: [SlotDesignation(name: "s", paraId: "p1")])) {
            guard case TranscodeError.slotDesignationFailure("s", let reason) = $0 else { return XCTFail("\($0)") }
            XCTAssertTrue(reason.contains("setParagraphContent"), reason)
        }
        let result = try paragraphsOnly(body, slots: [SlotDesignation(name: "s", paraId: "p2")])
        XCTAssertEqual(bodies(result.script), [["\"a\"", "Tab()", "\"b\""], ["s"]])
        XCTAssertEqual(try rebuilt(result.script), ["a\tb", "c"])
    }

    // MARK: - Script round trip

    func testSlotReferenceBetweenAtomsKeepsItsPlace() throws {
        let source = """
        import WordDSLSwift

        func makeDocument(
            name: String
        ) -> WordDocument {
            WordDocument {
                Section(id: "main") {
                    Paragraph(id: "p1") {
                        "Name:"
                        Tab()
                        name
                        Break()
                        "end"
                    }
                }
            }
        }

        let document = makeDocument(
            name: "Che"
        )
        """
        XCTAssertEqual(try rebuilt(source), ["Name:\tChe\nend"])
    }

    /// The block has no place for these, so the operations are kept as they are.
    func testBlockIsOnlyUsedWhenItHoldsEverything() throws {
        let target = ElementID(rawString: "w14:paraId=p1")
        let first = UUID(), second = UUID()
        func log(_ run: RunPayload = RunPayload(text: "a"), atoms: [OOXMLSwift.Operation]? = nil,
                 after: [OOXMLSwift.Operation] = []) -> OperationLog {
            var log = OperationLog()
            let operations: [OOXMLSwift.Operation] = [
                .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "p1")),
                .setParagraphContent(target: target, items: [
                    .run(run, id: first), .run(RunPayload(text: "b"), id: second),
                ]),
            ] + (atoms ?? [.insertTab(in: ElementID(libraryUUID: first))]) + after
            for operation in operations { log.append(operation, source: .swift) }
            return log
        }
        let other = OOXMLSwift.Operation.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "z", paraId: "p2"))
        XCTAssertEqual(bodies(ScriptExporter.exportSwift(log: log())), [["\"a\"", "Tab()", "\"b\""]])
        for kept in [
            log(RunPayload(text: "a", bold: true)),
            log(atoms: []),
            log(atoms: [.insertTab(in: ElementID(libraryUUID: second)), .insertTab(in: ElementID(libraryUUID: first))]),
            log(after: [other, .insertBreak(in: ElementID(libraryUUID: first))]),
        ] {
            let script = ScriptExporter.exportSwift(log: kept)
            XCTAssertTrue(script.contains("setParagraphContent"), script)
            XCTAssertEqual(try ScriptImporter.parse(source: script).entries.map(\.op), kept.entries.map(\.op))
        }
    }

    /// The runs of the block are the ones of the operations, also when every
    /// atom is at the end: what comes later in the log goes by their number.
    func testRunsStayApartWhenAllAtomsAreAtTheEnd() throws {
        let target = ElementID(rawString: "w14:paraId=p1")
        let last = UUID()
        var log = OperationLog()
        for operation: OOXMLSwift.Operation in [
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "p1")),
            .setParagraphContent(target: target, items: [
                .run(RunPayload(text: "a"), id: UUID()), .run(RunPayload(text: "b ", preserveSpace: true), id: last),
            ]),
            .insertTab(in: ElementID(libraryUUID: last)),
            .insertRun(in: target, position: 1, run: RunPayload(text: "X")),
        ] { log.append(operation, source: .swift) }
        let script = ScriptExporter.exportSwift(log: log)
        XCTAssertEqual(bodies(script), [["\"a\"", "\"b \"", "Tab()"]])
        func body(_ log: OperationLog) throws -> String {
            var document = WordDocument.emptyAuthoringDocument()
            try document.apply(operations: log.entries.map(\.op))
            return String(decoding: try XmlTreeWriter.serialize(XCTUnwrap(document.xmlTrees["word/document.xml"])), as: UTF8.self)
        }
        XCTAssertEqual(try body(ScriptImporter.parse(source: script)), try body(log))
    }

    /// The content of a block with atoms goes to the paragraph with its id:
    /// with an earlier one of the same id, that one's text was replaced and
    /// the block's own paragraph stayed empty.
    func testBlockWithAtomsNeedsAnIDOfItsOwn() throws {
        func script(_ first: [String], _ second: [String]) -> String {
            let blocks = [first, second].map { (["Paragraph(id: \"00000001\") {"] + $0 + ["}"]).joined(separator: "\n") }
            return "let document = WordDocument {\nSection(id: \"main\") {\n\(blocks.joined(separator: "\n"))\n}\n}\n"
        }
        for first in [["\"a\""], ["\"a\"", "Tab()"]] {
            XCTAssertThrowsError(try ScriptImporter.parse(source: script(first, ["\"b\"", "Tab()"]))) {
                guard case TranscodeError.unsupportedSyntax(let line, _, let reason) = $0 else { return XCTFail("\($0)") }
                XCTAssertEqual(line, first.count + 5)
                XCTAssertTrue(reason.contains("already used on line 3"), reason)
            }
        }
        // Text alone is part of the paragraph's own operation, and comes after.
        XCTAssertEqual(try rebuilt(script(["\"a\"", "Tab()"], ["\"b\""])), ["a\t", "b"])

        // A log that has such paragraphs still comes back as it was.
        var log = OperationLog()
        for text in ["a", "b"] {
            log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "00000001")), source: .swift)
            var content = OrderedInlineContent(paraId: text)
            content.append(text: text)
            content.append { .insertTab(in: $0) }
            for operation in content.operations(target: ElementID(rawString: "w14:paraId=00000001")) {
                log.append(operation, source: .swift)
            }
        }
        let back = try ScriptImporter.parse(source: ScriptExporter.exportSwift(log: log))
        XCTAssertEqual(back.entries.map(\.op), log.entries.map(\.op))
    }
}
