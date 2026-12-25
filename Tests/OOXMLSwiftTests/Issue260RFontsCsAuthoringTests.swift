// Issue260RFontsCsAuthoringTests.swift
// PsychQuant/ooxml-swift#260 — a run whose `<w:rFonts>` carries `w:cs`
// (complex-script font) made the reverse extractor give up on the whole
// `word/document.xml` (`rFonts-attr` → raw channel). The typed model's own
// writer emits exactly that shape for a font set through `fontName` /
// `RFontsProperties`, in the order `w:ascii w:hAnsi w:eastAsia w:cs`, which
// is not the order the reducer stamps (`w:ascii w:eastAsia w:hAnsi …`).
//
// What these tests pin:
//   • `w:cs` / `w:cstheme` are typed (`RunPayload.fontCs` / `fontCsTheme`);
//   • an `<w:rFonts>` whose attributes are in ANY order other than the
//     reducer's canonical one upgrades too, because the extractor records
//     the source order (`RunPayload.fontAttributeOrder`) and the reducer
//     stamps the attributes back in it;
//   • a canonical-order `<w:rFonts>` records no order, so payloads, scripts
//     and bytes for documents that already upgraded are unchanged;
//   • payload JSON written before these keys existed still decodes.
// What they do not cover: `<w:rFonts>` attributes outside the nine named
// below (they still bail with `rFonts-attr`), and the order of rPr child
// ELEMENTS, which stays canonical-only.

import XCTest
@testable import OOXMLSwift

final class Issue260RFontsCsAuthoringTests: XCTestCase {

    // MARK: - Helpers

    private static let prolog = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#
    private static let rootOpen = #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#

    /// A one-paragraph document.xml in the authoring serializer's own shape
    /// (default prolog + root, `w14:paraId`), with `rPr` as the run's
    /// properties and, when given, as the paragraph-mark properties too.
    private func documentXML(rPr: String, markRPr: String? = nil) -> String {
        let pPr = markRPr.map { "<w:pPr><w:rPr>\($0)</w:rPr></w:pPr>" } ?? ""
        return Self.prolog + "\n" + Self.rootOpen
            + #"<w:body><w:p w14:paraId="00000001">"# + pPr
            + "<w:r><w:rPr>\(rPr)</w:rPr><w:t>font</w:t></w:r></w:p></w:body></w:document>"
    }

    private func gapDescription(_ result: ReverseExtractor.Result) -> String {
        result.formGaps.map { "\($0.contentClass)@\($0.xmlPath)" }.joined(separator: ", ")
    }

    /// reverse → exported script → parse → apply → write → document.xml of
    /// the rebuilt package (the same pipeline `ReverseExtractorTests` uses).
    private func rebuildDocumentXML(_ result: ReverseExtractor.Result) throws -> Data {
        let script = ScriptExporter.exportSwift(log: result.log)
        let parsed = try ScriptImporter.parse(source: script)
        var doc = WordDocument.emptyAuthoringDocument()
        try doc.apply(operations: parsed.entries.map(\.op))
        let url = FileManager.default.temporaryDirectory
            .appendingPathComponent("i260-out-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try doc.writeAuthoringPackage(to: url)
        return try XCTUnwrap(RawPartChannel.readAllParts(from: url)["word/document.xml"])
    }

    /// Asserts the document upgrades to the DSL channel and the exported
    /// script rebuilds it byte-equal; returns the run payloads of the single
    /// `setRuns` op for further inspection.
    @discardableResult
    private func assertUpgradesByteEqual(_ xml: String, file: StaticString = #filePath,
                                         line: UInt = #line) throws -> [RunPayload] {
        let source = Data(xml.utf8)
        let result = try ReverseExtractor.reverse(parts: ["word/document.xml": source])
        XCTAssertTrue(result.dslParts.contains("word/document.xml"),
                      "document.xml must upgrade; form gaps: \(gapDescription(result))",
                      file: file, line: line)
        guard result.dslParts.contains("word/document.xml") else { return [] }
        let rebuilt = try rebuildDocumentXML(result)
        XCTAssertEqual(rebuilt, source,
                       "rebuilt document.xml must be byte-equal; "
                       + ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt),
                       file: file, line: line)
        for entry in result.log.entries {
            if case .setRuns(_, let runs) = entry.op { return runs }
        }
        return []
    }

    private func runPayloads(of result: ReverseExtractor.Result) -> [RunPayload] {
        for entry in result.log.entries {
            if case .setRuns(_, let runs) = entry.op { return runs }
        }
        return []
    }

    private func paragraphPayload(of result: ReverseExtractor.Result) -> ParagraphPayload? {
        for entry in result.log.entries {
            if case .appendParagraph(_, let paragraph) = entry.op { return paragraph }
        }
        return nil
    }

    // MARK: - Canonical order (the order Word writes)

    /// `w:cs` after `w:hAnsi` is the reducer's canonical slot: the font is
    /// typed, no source order is recorded, and the bytes round-trip.
    func testCanonicalOrderWithCsUpgradesByteEqual() throws {
        let xml = documentXML(
            rPr: #"<w:rFonts w:ascii="Times New Roman" w:eastAsia="標楷體" w:hAnsi="Times New Roman" w:cs="Mangal"/>"#)
        let runs = try assertUpgradesByteEqual(xml)
        let run = try XCTUnwrap(runs.first)
        XCTAssertEqual(run.fontAscii, "Times New Roman")
        XCTAssertEqual(run.fontEastAsia, "標楷體")
        XCTAssertEqual(run.fontHAnsi, "Times New Roman")
        XCTAssertEqual(run.fontCs, "Mangal")
        XCTAssertNil(run.fontAttributeOrder, "canonical order must not be recorded")
    }

    /// Every attribute the payload models, in canonical order, with `w:cs`
    /// before `w:hint` and `w:cstheme` last.
    func testFullCanonicalAttributeSetUpgradesByteEqual() throws {
        let xml = documentXML(
            rPr: #"<w:rFonts w:ascii="A" w:eastAsia="B" w:hAnsi="C" w:cs="D" w:hint="eastAsia" w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>"#)
        let run = try XCTUnwrap(try assertUpgradesByteEqual(xml).first)
        XCTAssertEqual(run.fontCs, "D")
        XCTAssertEqual(run.fontCsTheme, "minorBidi")
        XCTAssertNil(run.fontAttributeOrder)
    }

    // MARK: - The typed writer's order (what che-word-mcp saves)

    /// The issue's exact run properties: all four axes, `hAnsi` before
    /// `eastAsia`. Extraction alone would end in `byte-mismatch`; the
    /// recorded source order is what lets the reducer reproduce the bytes.
    func testTypedWriterOrderWithCsUpgradesByteEqual() throws {
        let xml = documentXML(
            rPr: #"<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/>"#)
        let run = try XCTUnwrap(try assertUpgradesByteEqual(xml).first)
        XCTAssertEqual(run.fontCs, "Times New Roman")
        XCTAssertEqual(run.fontAttributeOrder, ["ascii", "hAnsi", "eastAsia", "cs"])
    }

    /// End to end through the library's own API, the way a sibling tool sets
    /// a font: create, append, `formatParagraph(fontName:)`, save. The typed
    /// serializer writes the four-axis `<w:rFonts>`; the saved package must
    /// upgrade and its exported script must rebuild document.xml byte-equal.
    func testDocumentWithFontSetThroughTypedAPIUpgrades() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(runs: [Run(text: "Times text")]))
        var format = RunProperties()
        format.fontName = "Times New Roman"
        try doc.formatParagraph(at: 0, with: format)
        let url = FileManager.default.temporaryDirectory
            .appendingPathComponent("i260-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try DocxWriter.write(doc, to: url)
        let parts = try RawPartChannel.readAllParts(from: url)
        let source = try XCTUnwrap(parts["word/document.xml"])
        let sourceXML = String(decoding: source, as: UTF8.self)
        XCTAssertTrue(
            sourceXML.contains(#"<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/>"#),
            "precondition: the typed writer emits the four-axis rFonts; got: \(sourceXML)")

        let result = try ReverseExtractor.reverse(parts: parts)
        XCTAssertTrue(result.dslParts.contains("word/document.xml"),
                      "document.xml must upgrade; form gaps: \(gapDescription(result))")
        guard result.dslParts.contains("word/document.xml") else { return }
        let coverage = RawPartChannel.partLevelCoverage(parts: parts, dslParts: result.dslParts)
        let docPart = try XCTUnwrap(coverage.parts.first { $0.partPath == "word/document.xml" })
        XCTAssertEqual(docPart.coverageRatio, 1.0, accuracy: 1e-12)

        let rebuilt = try rebuildDocumentXML(result)
        XCTAssertEqual(rebuilt, source,
                       "rebuilt document.xml must be byte-equal; "
                       + ReverseExtractor.byteMismatchLocator(source: source, rebuilt: rebuilt))
    }

    /// The typed writer's full order (named axes, hint, then themes with
    /// `hAnsiTheme` before `eastAsiaTheme`) on both the run and the
    /// paragraph mark, which share the rPr extractor and builder.
    func testTypedWriterOrderOnRunAndParagraphMarkUpgradesByteEqual() throws {
        let fonts = #"<w:rFonts w:ascii="A" w:hAnsi="B" w:eastAsia="C" w:cs="D" w:hint="eastAsia" w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/>"#
        let xml = documentXML(rPr: fonts, markRPr: fonts)
        let source = Data(xml.utf8)
        let result = try ReverseExtractor.reverse(parts: ["word/document.xml": source])
        XCTAssertTrue(result.dslParts.contains("word/document.xml"),
                      "document.xml must upgrade; form gaps: \(gapDescription(result))")
        guard result.dslParts.contains("word/document.xml") else { return }
        XCTAssertEqual(try rebuildDocumentXML(result), source)

        let expectedOrder = ["ascii", "hAnsi", "eastAsia", "cs", "hint",
                             "asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"]
        let run = try XCTUnwrap(runPayloads(of: result).first)
        XCTAssertEqual(run.fontCsTheme, "minorBidi")
        XCTAssertEqual(run.fontAttributeOrder, expectedOrder)
        let mark = try XCTUnwrap(paragraphPayload(of: result)?.paragraphMarkRun)
        XCTAssertEqual(mark.fontCs, "D")
        XCTAssertEqual(mark.fontCsTheme, "minorBidi")
        XCTAssertEqual(mark.fontAttributeOrder, expectedOrder)
    }

    /// Recording the order is not tied to `w:cs`: the typed writer's
    /// three-axis form (`hAnsi` before `eastAsia`), which used to end in
    /// `byte-mismatch`, upgrades as well.
    func testNonCanonicalOrderWithoutCsUpgradesByteEqual() throws {
        let xml = documentXML(rPr: #"<w:rFonts w:ascii="A" w:hAnsi="B" w:eastAsia="C"/><w:b/>"#)
        let run = try XCTUnwrap(try assertUpgradesByteEqual(xml).first)
        XCTAssertEqual(run.fontAttributeOrder, ["ascii", "hAnsi", "eastAsia"])
        XCTAssertNil(run.fontCs)
    }

    // MARK: - csTheme

    /// `w:cstheme` alone (lower-case `t`, per the schema) is typed.
    func testCsThemeOnlyUpgradesByteEqual() throws {
        let xml = documentXML(rPr: #"<w:rFonts w:cstheme="minorBidi"/>"#)
        let run = try XCTUnwrap(try assertUpgradesByteEqual(xml).first)
        XCTAssertEqual(run.fontCsTheme, "minorBidi")
        XCTAssertNil(run.fontCs)
        XCTAssertNil(run.fontAttributeOrder)
    }

    /// The camel-case spelling is not the schema's attribute; it must keep
    /// bailing instead of being silently mapped onto `w:cstheme`.
    func testCamelCaseCsThemeStillBails() throws {
        let xml = documentXML(rPr: #"<w:rFonts w:csTheme="minorBidi"/>"#)
        let result = try ReverseExtractor.reverse(parts: ["word/document.xml": Data(xml.utf8)])
        XCTAssertFalse(result.dslParts.contains("word/document.xml"))
        XCTAssertEqual(result.rawReasons["word/document.xml"], "rFonts-attr")
    }

    // MARK: - Runs without cs are unchanged

    /// A canonical-order `<w:rFonts>` without `w:cs` produces the same
    /// payload as before (none of the new keys), the same script and the
    /// same bytes.
    func testRunsWithoutCsKeepPayloadAndBytes() throws {
        let xml = documentXML(
            rPr: #"<w:rFonts w:ascii="Times New Roman" w:eastAsia="ＭＳ ゴシック" w:hAnsi="Times New Roman" w:hint="eastAsia"/><w:b/><w:sz w:val="21"/>"#)
        let runs = try assertUpgradesByteEqual(xml)
        XCTAssertEqual(runs, [RunPayload(
            text: "font", bold: true,
            fontAscii: "Times New Roman", fontEastAsia: "ＭＳ ゴシック", sizeHalfPoints: 21,
            fontHAnsi: "Times New Roman", fontHint: "eastAsia")])

        let encoder = JSONEncoder()
        encoder.outputFormatting = [.sortedKeys]
        let json = String(decoding: try encoder.encode(runs), as: UTF8.self)
        XCTAssertEqual(
            json,
            #"[{"bold":true,"fontAscii":"Times New Roman","fontEastAsia":"ＭＳ ゴシック","fontHAnsi":"Times New Roman","fontHint":"eastAsia","sizeHalfPoints":21,"text":"font"}]"#,
            "the wire form of a run without cs must not gain keys")
    }

    /// The reducer's output for a payload without the new fields is the
    /// fixed order it always stamped.
    func testReducerOrderWithoutNewFieldsIsUnchanged() throws {
        var doc = WordDocument.emptyAuthoringDocument()
        try doc.apply(operations: [
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "P1")),
            .setRuns(target: ElementID(rawString: "w14:paraId=P1"), runs: [RunPayload(
                text: "x", fontAscii: "A", fontEastAsia: "B",
                fontHAnsi: "C", fontHint: "eastAsia",
                fontAsciiTheme: "minorHAnsi", fontEastAsiaTheme: "minorEastAsia",
                fontHAnsiTheme: "minorHAnsi")]),
        ])
        let tree = try XCTUnwrap(doc.xmlTrees["word/document.xml"])
        let xml = String(decoding: try XmlTreeWriter.serialize(tree), as: UTF8.self)
        XCTAssertTrue(
            xml.contains(#"<w:rFonts w:ascii="A" w:eastAsia="B" w:hAnsi="C" w:hint="eastAsia" w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi"/>"#),
            "got: \(xml)")
    }

    // MARK: - Wire compatibility

    /// A payload written before `fontCs` / `fontCsTheme` /
    /// `fontAttributeOrder` existed has none of the keys and still decodes,
    /// with the new fields nil.
    func testPayloadJSONWithoutNewKeysStillDecodes() throws {
        let legacy = #"{"bold":true,"fontAscii":"Times New Roman","fontEastAsia":"標楷體","fontHAnsi":"Times New Roman","text":"舊稿"}"#
        let run = try JSONDecoder().decode(RunPayload.self, from: Data(legacy.utf8))
        XCTAssertEqual(run, RunPayload(text: "舊稿", bold: true, fontAscii: "Times New Roman",
                                       fontEastAsia: "標楷體", fontHAnsi: "Times New Roman"))
        XCTAssertNil(run.fontCs)
        XCTAssertNil(run.fontCsTheme)
        XCTAssertNil(run.fontAttributeOrder)
    }

    /// A pre-existing JSONL op-log line (`setRuns` without the new keys)
    /// decodes, and re-encodes to the same line.
    func testLegacyJSONLSetRunsLineRoundTrips() throws {
        var log = OperationLog()
        log.append(.setRuns(target: ElementID(rawString: "w14:paraId=P1"), runs: [
            RunPayload(text: "x", fontAscii: "A", fontEastAsia: "B", fontHAnsi: "C"),
        ]), source: .swift)
        let wire = log.encodeJSONL()
        let line = String(decoding: wire, as: UTF8.self)
        XCTAssertFalse(line.contains("fontCs"), line)
        XCTAssertFalse(line.contains("fontAttributeOrder"), line)
        let decoded = try OperationLog.decodeJSONL(wire)
        XCTAssertEqual(decoded.entries.map(\.op), log.entries.map(\.op))
        XCTAssertEqual(decoded.encodeJSONL(), wire)
    }

    /// The new fields survive the JSONL wire and the Swift script.
    func testNewFieldsRoundTripJSONLAndScript() throws {
        let run = RunPayload(text: "x", fontAscii: "A", fontEastAsia: "C", fontHAnsi: "B",
                             fontCs: "D", fontCsTheme: "minorBidi",
                             fontAttributeOrder: ["ascii", "hAnsi", "eastAsia", "cs", "cstheme"])
        var log = OperationLog()
        log.append(.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "P1")),
                   source: .swift)
        log.append(.setRuns(target: ElementID(rawString: "w14:paraId=P1"), runs: [run]), source: .swift)

        let viaJSONL = try OperationLog.decodeJSONL(log.encodeJSONL())
        XCTAssertEqual(viaJSONL.entries.map(\.op), log.entries.map(\.op))
        let viaScript = try ScriptImporter.parse(source: ScriptExporter.exportSwift(log: log))
        XCTAssertEqual(viaScript.entries.map(\.op), log.entries.map(\.op))
    }

    // MARK: - Reducer: the recorded order is a hint, never a filter

    /// `fontAttributeOrder` only orders. A set font that the list omits is
    /// still written (after the listed ones, in canonical order); a listed
    /// name with no value, an unknown name and a repeated name write nothing.
    func testReducerNeverDropsOrInventsAttributesFromTheOrderList() throws {
        var doc = WordDocument.emptyAuthoringDocument()
        try doc.apply(operations: [
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "P1")),
            .setRuns(target: ElementID(rawString: "w14:paraId=P1"), runs: [RunPayload(
                text: "x", fontAscii: "A", fontEastAsia: "C", fontHAnsi: "B", fontCs: "D",
                fontAttributeOrder: ["cs", "hint", "bogus", "cs", "hAnsi"])]),
        ])
        let tree = try XCTUnwrap(doc.xmlTrees["word/document.xml"])
        let xml = String(decoding: try XmlTreeWriter.serialize(tree), as: UTF8.self)
        XCTAssertTrue(xml.contains(#"<w:rFonts w:cs="D" w:hAnsi="B" w:ascii="A" w:eastAsia="C"/>"#),
                      "got: \(xml)")
    }

    /// An order list with no font set writes no `<w:rFonts>` at all.
    func testOrderListWithoutFontsWritesNoRFonts() throws {
        var doc = WordDocument.emptyAuthoringDocument()
        try doc.apply(operations: [
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "P1")),
            .setRuns(target: ElementID(rawString: "w14:paraId=P1"), runs: [RunPayload(
                text: "x", bold: true, fontAttributeOrder: ["ascii", "cs"])]),
        ])
        let tree = try XCTUnwrap(doc.xmlTrees["word/document.xml"])
        let xml = String(decoding: try XmlTreeWriter.serialize(tree), as: UTF8.self)
        XCTAssertFalse(xml.contains("rFonts"), "got: \(xml)")
        XCTAssertTrue(xml.contains("<w:rPr><w:b/></w:rPr>"), "got: \(xml)")
    }
}
