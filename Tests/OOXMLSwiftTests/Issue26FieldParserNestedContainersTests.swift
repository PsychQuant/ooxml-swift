import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#26: `FieldParser.parse(paragraph:)` only looked at
/// a paragraph's direct runs, so a field whose runs sit inside a
/// `<w:hyperlink>`, a `<w:fldSimple>`, the `<mc:Fallback>` of an
/// `<mc:AlternateContent>` or an inline `<w:sdt>` was never reported.
///
/// Every paragraph here is read from real XML through `DocxReader` (a
/// minimal synthetic docx built in the temp directory).
final class Issue26FieldParserNestedContainersTests: XCTestCase {

    // MARK: - Fixture plumbing

    private static let namespaces = [
        #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
        #"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
        #"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#,
        #"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#,
    ].joined(separator: " ")

    private var cleanup: [URL] = []

    override func tearDown() {
        for url in cleanup { try? FileManager.default.removeItem(at: url) }
        cleanup = []
        super.tearDown()
    }

    private func textRun(_ text: String) -> String {
        "<w:r><w:t xml:space=\"preserve\">\(text)</w:t></w:r>"
    }

    /// A field in the form Word writes: begin / instrText / separate /
    /// cached result / end, one `<w:r>` each.
    private func fieldRuns(_ instruction: String, cached: String) -> String {
        "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
            + "<w:r><w:instrText xml:space=\"preserve\">\(instruction)</w:instrText></w:r>"
            + "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
            + "<w:r><w:t>\(cached)</w:t></w:r>"
            + "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"
    }

    private func hyperlink(_ inner: String) -> String {
        "<w:hyperlink w:anchor=\"target\">\(inner)</w:hyperlink>"
    }

    private static let beginRun = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
    private static let separateRun = "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r>"
    private static let endRun = "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>"

    private func instructionRun(_ piece: String) -> String {
        "<w:r><w:instrText xml:space=\"preserve\">\(piece)</w:instrText></w:r>"
    }

    /// A field whose instruction is split over several `<w:instrText>` runs,
    /// as Word writes it after an edit inside the field code.
    private func splitFieldRuns(_ pieces: [String], cached: String) -> String {
        Self.beginRun + pieces.map(instructionRun).joined() + Self.separateRun
            + "<w:r><w:t>\(cached)</w:t></w:r>" + Self.endRun
    }

    private func inlineSDT(_ inner: String, id: Int = 26) -> String {
        "<w:sdt><w:sdtPr><w:id w:val=\"\(id)\"/></w:sdtPr><w:sdtContent>\(inner)</w:sdtContent></w:sdt>"
    }

    /// A paragraph built through the API whose only child is an inline
    /// content control with the given content string.
    private func paragraphWithControl(content: String) -> Paragraph {
        var para = Paragraph()
        para.contentControls = [
            ContentControl(sdt: StructuredDocumentTag(id: 2603, tag: "seq"), content: content)
        ]
        return para
    }

    private func makeDocx(paragraphs: [String]) throws -> URL {
        let body = paragraphs.map { "<w:p>\($0)</w:p>" }.joined()
        let documentXML = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
            + "<w:document \(Self.namespaces)><w:body>\(body)<w:sectPr/></w:body></w:document>"
        let parts: [String: Data] = [
            "[Content_Types].xml": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.utf8),
            "_rels/.rels": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.utf8),
            "word/document.xml": Data(documentXML.utf8),
            "word/_rels/document.xml.rels": Data(#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#.utf8),
        ]
        let archive = try Archive(accessMode: .create)
        for name in parts.keys.sorted() {
            let data = parts[name]!
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count), compressionMethod: .deflate) { position, size in
                let start = data.startIndex.advanced(by: Int(position))
                return data.subdata(in: start..<start.advanced(by: size))
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i26-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        cleanup.append(url)
        return url
    }

    /// Reads a one-paragraph document and returns that paragraph.
    private func readParagraph(_ inner: String) throws -> Paragraph {
        let doc = try DocxReader.read(from: makeDocx(paragraphs: [inner]))
        let first = try XCTUnwrap(doc.body.children.first, "the reader returned no body child")
        var paragraph: Paragraph?
        if case .paragraph(let read) = first { paragraph = read }
        // A reader regression must fail the test, not skip it.
        return try XCTUnwrap(paragraph, "the reader did not return a paragraph: \(first)")
    }

    private func sequenceIdentifier(_ field: ParsedField) -> String? {
        if case .sequence(let seq) = field.field { return seq.identifier }
        return nil
    }

    // MARK: - The four containers

    func testFieldParserHandlesHyperlinkWrappedSEQ() throws {
        let para = try readParagraph(
            textRun("See figure ") + hyperlink(fieldRuns(" SEQ Figure \\* ARABIC ", cached: "7"))
        )
        XCTAssertEqual(para.hyperlinks.count, 1, "fixture: the reader types the hyperlink")

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.count, 1)
        let field = try XCTUnwrap(fields.first)
        XCTAssertEqual(field.instrText, " SEQ Figure \\* ARABIC ")
        XCTAssertEqual(sequenceIdentifier(field), "Figure")
        XCTAssertEqual(field.location, .hyperlinkRun(hyperlinkIndex: 0))
        // The indices are relative to the hyperlink's runs, not to para.runs
        // (which holds the single "See figure " run).
        XCTAssertEqual(field.startRunIdx, 0)
        XCTAssertEqual(field.endRunIdx, 4)
        let cachedIdx = try XCTUnwrap(field.cachedResultRunIdx)
        XCTAssertEqual(para.hyperlinks[0].runs[cachedIdx].text, "7")
        XCTAssertEqual(para.runs.count, 1)
    }

    func testFieldParserHandlesFieldSimpleSEQ() throws {
        let para = try readParagraph(
            textRun("Table ")
                + "<w:fldSimple w:instr=\" SEQ Table \\* ARABIC \"><w:r><w:t>3</w:t></w:r></w:fldSimple>"
        )
        XCTAssertEqual(para.fieldSimples.count, 1, "fixture: the reader types the fldSimple")

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.count, 1)
        let field = try XCTUnwrap(fields.first)
        XCTAssertEqual(field.instrText, " SEQ Table \\* ARABIC ")
        XCTAssertEqual(sequenceIdentifier(field), "Table")
        XCTAssertEqual(field.location, .fieldSimple(index: 0))
        // No fldChar runs in a fldSimple; the cached result is its own run.
        XCTAssertEqual(field.startRunIdx, -1)
        XCTAssertEqual(field.endRunIdx, -1)
        let cachedIdx = try XCTUnwrap(field.cachedResultRunIdx)
        XCTAssertEqual(para.fieldSimples[0].runs[cachedIdx].text, "3")
    }

    func testFieldSimpleWithoutAResultRunHasNoCachedResultRun() throws {
        let para = try readParagraph("<w:fldSimple w:instr=\" PAGE \"/>")

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.count, 1)
        let field = try XCTUnwrap(fields.first)
        XCTAssertEqual(field.field, .unknown(instrText: " PAGE "))
        XCTAssertEqual(field.location, .fieldSimple(index: 0))
        XCTAssertNil(field.cachedResultRunIdx)
    }

    func testFieldParserHandlesAlternateContentFallbackSEQ() throws {
        // The same field sits in the Choice and in the Fallback, as Word
        // writes it; it is one field and must be reported once.
        let field = fieldRuns(" SEQ Equation \\* ARABIC ", cached: "4")
        let para = try readParagraph(
            "<mc:AlternateContent><mc:Choice Requires=\"wps\">\(field)</mc:Choice>"
                + "<mc:Fallback>\(field)</mc:Fallback></mc:AlternateContent>"
        )
        XCTAssertEqual(para.alternateContents.count, 1, "fixture: the reader types the AlternateContent")

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.count, 1)
        let parsed = try XCTUnwrap(fields.first)
        XCTAssertEqual(parsed.instrText, " SEQ Equation \\* ARABIC ")
        XCTAssertEqual(sequenceIdentifier(parsed), "Equation")
        XCTAssertEqual(parsed.location, .alternateContentFallbackRun(alternateContentIndex: 0))
        XCTAssertEqual(parsed.startRunIdx, 0)
        XCTAssertEqual(parsed.endRunIdx, 4)
        let cachedIdx = try XCTUnwrap(parsed.cachedResultRunIdx)
        XCTAssertEqual(para.alternateContents[0].fallbackRuns[cachedIdx].text, "4")
    }

    func testFieldParserHandlesInlineSDTSEQ() throws {
        let para = try readParagraph(
            textRun("Figure ")
                + "<w:sdt><w:sdtPr><w:id w:val=\"26\"/><w:tag w:val=\"caption-number\"/></w:sdtPr>"
                + "<w:sdtContent>\(fieldRuns(" SEQ Figure \\* ARABIC ", cached: "9"))</w:sdtContent></w:sdt>"
        )
        XCTAssertEqual(para.contentControls.count, 1, "fixture: the reader types the inline SDT")

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.count, 1)
        let field = try XCTUnwrap(fields.first)
        XCTAssertEqual(field.instrText, " SEQ Figure \\* ARABIC ")
        XCTAssertEqual(sequenceIdentifier(field), "Figure")
        XCTAssertEqual(field.location, .contentControl(index: 0))
        // The control's content is an XML string, not runs: no run indices.
        XCTAssertEqual(field.startRunIdx, -1)
        XCTAssertEqual(field.endRunIdx, -1)
        XCTAssertNil(field.cachedResultRunIdx)
        let content = para.contentControls[0].content
        XCTAssertTrue(content.contains(">9</w:t>"), "cached result stays in the control's content: \(content)")
    }

    func testFieldInAContentControlNestedInAnInlineSDTReportsTheOuterControl() throws {
        let inner = "<w:sdt><w:sdtPr><w:id w:val=\"27\"/></w:sdtPr>"
            + "<w:sdtContent>\(fieldRuns(" SEQ Table \\* ARABIC ", cached: "2"))</w:sdtContent></w:sdt>"
        let para = try readParagraph(
            textRun("lead ")
                + "<w:sdt><w:sdtPr><w:id w:val=\"26\"/></w:sdtPr><w:sdtContent>"
                + fieldRuns(" SEQ Figure \\* ARABIC ", cached: "9") + inner
                + "</w:sdtContent></w:sdt>"
        )
        XCTAssertEqual(para.contentControls.count, 1)
        XCTAssertEqual(para.contentControls[0].children.count, 1, "fixture: the nested SDT is a child control")

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.instrText), [" SEQ Figure \\* ARABIC ", " SEQ Table \\* ARABIC "])
        XCTAssertEqual(fields.map(\.location), [.contentControl(index: 0), .contentControl(index: 0)])
    }

    // MARK: - Inline content control: one result per field, not per instrText

    func testInstructionSplitOverSeveralRunsInAnInlineSDTIsOneField() throws {
        let para = try readParagraph(
            textRun("Figure ") + inlineSDT(splitFieldRuns([" SEQ Figure ", "\\* ARABIC "], cached: "9"))
        )
        XCTAssertEqual(para.contentControls.count, 1, "fixture: the reader types the inline SDT")

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.instrText), [" SEQ Figure \\* ARABIC "])
        let field = try XCTUnwrap(fields.first)
        XCTAssertEqual(sequenceIdentifier(field), "Figure")
        XCTAssertEqual(field.location, .contentControl(index: 0))
        XCTAssertEqual(field.startRunIdx, -1)
        XCTAssertEqual(field.endRunIdx, -1)
        XCTAssertNil(field.cachedResultRunIdx)
    }

    func testTwoSplitFieldsInOneInlineSDTAreTwoFields() throws {
        let para = try readParagraph(inlineSDT(
            splitFieldRuns([" SEQ Figure ", "\\* ARABIC "], cached: "1")
                + textRun(" and ")
                + splitFieldRuns([" SEQ ", "Table", " \\* ARABIC "], cached: "2")
        ))

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.instrText), [" SEQ Figure \\* ARABIC ", " SEQ Table \\* ARABIC "])
        XCTAssertEqual(fields.compactMap(sequenceIdentifier), ["Figure", "Table"])
    }

    /// A field nested in another field's span is its own field: its pieces
    /// do not join the outer instruction, and the outer pieces on both sides
    /// of it stay one instruction. The outer field comes first (it begins
    /// first).
    func testFieldNestedInAnotherFieldInAnInlineSDTIsItsOwnField() throws {
        let nested = splitFieldRuns([" SEQ Figure ", "\\* ARABIC "], cached: "3")
        let para = try readParagraph(inlineSDT(
            Self.beginRun + instructionRun(" IF ") + nested + instructionRun(" = 3 yes no ")
                + Self.separateRun + "<w:r><w:t>yes</w:t></w:r>" + Self.endRun
        ))

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.instrText), [" IF  = 3 yes no ", " SEQ Figure \\* ARABIC "])
        XCTAssertEqual(fields.map(\.location), [.contentControl(index: 0), .contentControl(index: 0)])
        XCTAssertEqual(fields.compactMap(sequenceIdentifier), ["Figure"])
    }

    /// `<w:instrText>` that no begin…end span encloses keeps the rule of a
    /// baked run: one result per element.
    func testInstrTextOutsideAnyFieldCharSpanInAContentControlIsOneResultPerElement() {
        let stray = "<w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:instrText> NUMPAGES </w:instrText></w:r>"
        XCTAssertEqual(
            FieldParser.parse(paragraph: paragraphWithControl(content: stray)).map(\.instrText),
            [" PAGE ", " NUMPAGES "]
        )

        // A span and a stray element side by side, in document order.
        let mixed = "<w:r><w:instrText> PAGE </w:instrText></w:r>"
            + splitFieldRuns([" SEQ Figure ", "\\* ARABIC "], cached: "1")
            + "<w:r><w:instrText> NUMPAGES </w:instrText></w:r>"
        XCTAssertEqual(
            FieldParser.parse(paragraph: paragraphWithControl(content: mixed)).map(\.instrText),
            [" PAGE ", " SEQ Figure \\* ARABIC ", " NUMPAGES "]
        )
    }

    /// A `begin` whose `end` is not in the control's content is not a span:
    /// its pieces are reported one per element, as before.
    func testBeginWithoutEndInAContentControlKeepsOneResultPerElement() {
        let unclosed = Self.beginRun + instructionRun(" SEQ Figure ") + instructionRun("\\* ARABIC ")
        XCTAssertEqual(
            FieldParser.parse(paragraph: paragraphWithControl(content: unclosed)).map(\.instrText),
            [" SEQ Figure ", "\\* ARABIC "]
        )
    }

    // MARK: - Self-closing <w:instrText/> carries no instruction text

    private static let emptyInstructionRun = "<w:r><w:instrText xml:space=\"preserve\"/></w:r>"

    /// Inline content control content.
    func testSelfClosingInstrTextInAContentControlDoesNotSwallowWhatFollows() {
        let content = Self.beginRun + Self.emptyInstructionRun + instructionRun(" SEQ Figure \\* ARABIC ")
            + Self.separateRun + "<w:r><w:t>1</w:t></w:r>" + Self.endRun
        let fields = FieldParser.parse(paragraph: paragraphWithControl(content: content))
        XCTAssertEqual(fields.map(\.instrText), [" SEQ Figure \\* ARABIC "])
        XCTAssertEqual(fields.compactMap(sequenceIdentifier), ["Figure"])

        // Outside a span, and with nothing but a self-closing element.
        let stray = "<w:r><w:instrText/></w:r><w:r><w:t>text</w:t></w:r>"
            + "<w:r><w:instrText> PAGE </w:instrText></w:r>"
        XCTAssertEqual(
            FieldParser.parse(paragraph: paragraphWithControl(content: stray)).map(\.instrText),
            [" PAGE "]
        )
        let onlyEmpty = Self.beginRun + "<w:r><w:instrText/></w:r>" + Self.endRun
        XCTAssertEqual(FieldParser.parse(paragraph: paragraphWithControl(content: onlyEmpty)), [])
    }

    /// Baked form: the whole field in one `Run.rawXML`.
    func testSelfClosingInstrTextInABakedRunDoesNotSwallowWhatFollows() {
        var run = Run(text: "")
        run.rawXML = Self.beginRun + Self.emptyInstructionRun + instructionRun(" SEQ Figure \\* ARABIC ")
            + Self.separateRun + "<w:r><w:t>1</w:t></w:r>" + Self.endRun
        var para = Paragraph()
        para.runs = [run]

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.instrText), [" SEQ Figure \\* ARABIC "])
        XCTAssertEqual(fields.compactMap(sequenceIdentifier), ["Figure"])
        XCTAssertEqual(fields.map(\.startRunIdx), [0])
        XCTAssertEqual(fields.map(\.location), [.paragraphRun])

        // An element whose name only starts with `instrText` is not one.
        run.rawXML = Self.beginRun + "<w:r><w:instrTextFoo>x</w:instrTextFoo></w:r>"
            + instructionRun(" SEQ Table \\* ARABIC ")
            + Self.separateRun + "<w:r><w:t>1</w:t></w:r>" + Self.endRun
        para.runs = [run]
        XCTAssertEqual(FieldParser.parse(paragraph: para).map(\.instrText), [" SEQ Table \\* ARABIC "])
    }

    /// Canonical form: one fldChar per run, the instruction run carrying a
    /// self-closing element ahead of the real one.
    func testSelfClosingInstrTextInACanonicalRunDoesNotSwallowWhatFollows() {
        func rawRun(_ rawXML: String, text: String = "") -> Run {
            var run = Run(text: text)
            run.rawXML = rawXML
            return run
        }
        var para = Paragraph()
        para.runs = [
            rawRun("<w:fldChar w:fldCharType=\"begin\"/>"),
            rawRun("<w:instrText xml:space=\"preserve\"/>"
                + "<w:instrText xml:space=\"preserve\"> SEQ Figure \\* ARABIC </w:instrText>"),
            rawRun("<w:fldChar w:fldCharType=\"separate\"/>"),
            rawRun("<w:t>1</w:t>", text: "1"),
            rawRun("<w:fldChar w:fldCharType=\"end\"/>"),
        ]

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.instrText), [" SEQ Figure \\* ARABIC "])
        XCTAssertEqual(fields.compactMap(sequenceIdentifier), ["Figure"])
        XCTAssertEqual(fields.map(\.startRunIdx), [0])
        XCTAssertEqual(fields.map(\.endRunIdx), [4])
        XCTAssertEqual(fields.map(\.cachedResultRunIdx), [3])
    }

    // MARK: - A field that straddles a container

    /// Pins CURRENT behaviour, it does not state what is wanted: a field
    /// that begins and ends in direct runs and has its result run inside a
    /// `<w:hyperlink>` is reported once, as a direct-run field, with no
    /// cached result run (the result is not in `Paragraph.runs`); the
    /// hyperlink reports nothing.
    func testFieldWithItsResultInsideAHyperlinkIsADirectRunFieldWithoutCachedRun() throws {
        let para = try readParagraph(
            Self.beginRun + instructionRun(" SEQ Figure \\* ARABIC ") + Self.separateRun
                + hyperlink("<w:r><w:t>7</w:t></w:r>")
                + Self.endRun
        )
        XCTAssertEqual(para.runs.count, 4, "fixture: begin, instruction, separate, end")
        XCTAssertEqual(para.hyperlinks.count, 1)
        XCTAssertEqual(para.hyperlinks[0].runs.map(\.text), ["7"])

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.count, 1)
        let field = try XCTUnwrap(fields.first)
        XCTAssertEqual(field.instrText, " SEQ Figure \\* ARABIC ")
        XCTAssertEqual(sequenceIdentifier(field), "Figure")
        XCTAssertEqual(field.location, .paragraphRun)
        XCTAssertEqual(field.startRunIdx, 0)
        XCTAssertEqual(field.endRunIdx, 3)
        XCTAssertNil(field.cachedResultRunIdx)
    }

    // MARK: - Mixed paragraphs

    func testDirectRunFieldThenHyperlinkFieldAreReturnedInDocumentOrder() throws {
        let para = try readParagraph(
            fieldRuns(" SEQ Figure \\* ARABIC ", cached: "1")
                + textRun(" and ")
                + hyperlink(fieldRuns(" REF fig_one \\h ", cached: "Figure 1"))
        )

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.instrText), [" SEQ Figure \\* ARABIC ", " REF fig_one \\h "])
        XCTAssertEqual(fields.map(\.location), [.paragraphRun, .hyperlinkRun(hyperlinkIndex: 0)])
        // Each field's indices are relative to its own run array.
        XCTAssertEqual(para.runs[try XCTUnwrap(fields[0].cachedResultRunIdx)].text, "1")
        XCTAssertEqual(para.hyperlinks[0].runs[try XCTUnwrap(fields[1].cachedResultRunIdx)].text, "Figure 1")
    }

    func testHyperlinkFieldThenDirectRunFieldAreReturnedInDocumentOrder() throws {
        let para = try readParagraph(
            hyperlink(fieldRuns(" REF fig_one \\h ", cached: "Figure 1"))
                + textRun(" and ")
                + fieldRuns(" SEQ Figure \\* ARABIC ", cached: "1")
        )

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.instrText), [" REF fig_one \\h ", " SEQ Figure \\* ARABIC "])
        XCTAssertEqual(fields.map(\.location), [.hyperlinkRun(hyperlinkIndex: 0), .paragraphRun])
    }

    func testAllFourContainersAndADirectFieldAreReturnedInDocumentOrder() throws {
        let alternate = "<mc:AlternateContent><mc:Choice Requires=\"wps\"><w:r><w:t>shape</w:t></w:r></mc:Choice>"
            + "<mc:Fallback>\(fieldRuns(" SEQ E \\* ARABIC ", cached: "5"))</mc:Fallback></mc:AlternateContent>"
        let sdt = "<w:sdt><w:sdtPr><w:id w:val=\"26\"/></w:sdtPr>"
            + "<w:sdtContent>\(fieldRuns(" SEQ A \\* ARABIC ", cached: "1"))</w:sdtContent></w:sdt>"
        let para = try readParagraph(
            sdt
                + "<w:fldSimple w:instr=\" SEQ B \\* ARABIC \"><w:r><w:t>2</w:t></w:r></w:fldSimple>"
                + fieldRuns(" SEQ C \\* ARABIC ", cached: "3")
                + hyperlink(fieldRuns(" SEQ D \\* ARABIC ", cached: "4"))
                + alternate
        )

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.compactMap(sequenceIdentifier), ["A", "B", "C", "D", "E"])
        XCTAssertEqual(fields.map(\.location), [
            .contentControl(index: 0),
            .fieldSimple(index: 0),
            .paragraphRun,
            .hyperlinkRun(hyperlinkIndex: 0),
            .alternateContentFallbackRun(alternateContentIndex: 0),
        ])
    }

    // MARK: - Children built through the API (no source position)

    /// The instructions in the order the writer emits them.
    private func emittedInstructions(_ para: Paragraph) throws -> [String] {
        let xml = para.toXML()
        let regex = try NSRegularExpression(pattern: #"<w:instrText[^>]*>(.*?)</w:instrText>"#)
        return regex.matches(in: xml, range: NSRange(xml.startIndex..., in: xml)).compactMap { match in
            Range(match.range(at: 1), in: xml).map { String(xml[$0]) }
        }
    }

    private func bakedRun(_ identifier: String) -> Run {
        var run = Run(text: "")
        run.rawXML = SequenceField(identifier: identifier, cachedResult: "1").toFieldXML()
        return run
    }

    func testAPIBuiltParagraphReturnsFieldsInTheOrderTheWriterEmitsThem() throws {
        var link = Hyperlink(id: "h1", text: "", url: "https://example.com", relationshipId: "rId9")
        link.runs = [bakedRun("InLink")]
        var para = Paragraph()
        para.runs = [bakedRun("Direct")]
        para.hyperlinks = [link]
        para.contentControls = [
            ContentControl(sdt: StructuredDocumentTag(id: 2601, tag: "seq"),
                           content: SequenceField(identifier: "InControl", cachedResult: "1").toFieldXML())
        ]

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.count, 3)
        XCTAssertEqual(fields.map(\.instrText), try emittedInstructions(para))
        XCTAssertEqual(fields.compactMap(sequenceIdentifier), ["Direct", "InControl", "InLink"])
        XCTAssertEqual(fields.map(\.location),
                       [.paragraphRun, .contentControl(index: 0), .hyperlinkRun(hyperlinkIndex: 0)])
    }

    func testChildrenAppendedToAReadParagraphFollowTheSourceChildren() throws {
        var para = try readParagraph(
            textRun("See ") + hyperlink(fieldRuns(" SEQ InLink \\* ARABIC ", cached: "1"))
        )
        para.runs.append(bakedRun("Appended"))
        para.contentControls.append(
            ContentControl(sdt: StructuredDocumentTag(id: 2602, tag: "seq"),
                           content: SequenceField(identifier: "InControl", cachedResult: "1").toFieldXML())
        )

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.count, 3)
        XCTAssertEqual(fields.map(\.instrText), try emittedInstructions(para))
        XCTAssertEqual(fields.compactMap(sequenceIdentifier), ["InLink", "InControl", "Appended"])
    }

    // MARK: - Source compatibility

    func testDirectRunFieldsReportTheParagraphRunLocation() {
        var run = Run(text: "")
        run.rawXML = SequenceField(identifier: "Figure", cachedResult: "1").toFieldXML()
        var para = Paragraph()
        para.runs = [run]

        let fields = FieldParser.parse(paragraph: para)
        XCTAssertEqual(fields.map(\.location), [.paragraphRun])
        // The pre-#26 initializer still compiles and means "direct run".
        XCTAssertEqual(fields.first, ParsedField(
            startRunIdx: 0, endRunIdx: 0, cachedResultRunIdx: 0,
            instrText: fields.first?.instrText ?? "",
            field: .sequence(SequenceField(identifier: "Figure", cachedResult: "1"))
        ))
    }

    // MARK: - updateAllFields keeps direct runs intact

    /// A nested field's run indices are relative to its container. Used as
    /// indices into `para.runs` they would overwrite an unrelated direct run
    /// (here: "d" for the hyperlink field's cached run 3, "a" for the
    /// fldSimple's cached run 0).
    func testUpdateAllFieldsDoesNotRewriteDirectRunsForNestedFields() throws {
        let letters = ["a", "b", "c", "d", "e"]
        var doc = try DocxReader.read(from: makeDocx(paragraphs: [
            letters.map(textRun).joined() + hyperlink(fieldRuns(" SEQ Figure \\* ARABIC ", cached: "7")),
            letters.map(textRun).joined()
                + "<w:fldSimple w:instr=\" SEQ Figure \\* ARABIC \"><w:r><w:t>8</w:t></w:r></w:fldSimple>",
            textRun("Figure ") + fieldRuns(" SEQ Figure \\* ARABIC ", cached: "9"),
        ]))

        let counters = doc.updateAllFields()

        let paragraphs = doc.body.children.compactMap { child -> Paragraph? in
            if case .paragraph(let p) = child { return p }
            return nil
        }
        XCTAssertEqual(paragraphs.count, 3)
        XCTAssertEqual(paragraphs[0].runs.map(\.text), letters)
        XCTAssertEqual(paragraphs[1].runs.map(\.text), letters)
        // The nested fields are numbered in their own containers.
        XCTAssertEqual(counters, ["Figure": 3])
        XCTAssertEqual(paragraphs[0].hyperlinks[0].runs.map(\.text).joined(), "1")
        XCTAssertEqual(paragraphs[1].fieldSimples[0].runs.map(\.text).joined(), "2")
        XCTAssertEqual(paragraphs[2].runs.map(\.text).joined(), "Figure 3")
    }

    /// The new numbers reach the file, and nothing else in it changes.
    func testUpdatedNumbersInContainersAreWritten() throws {
        func body(_ numbers: [Int]) -> [String] {
            func field(_ index: Int) -> String {
                fieldRuns(" SEQ Figure ", cached: String(numbers[index]))
            }
            let alternate = "<mc:AlternateContent><mc:Choice Requires=\"wps\">\(field(2))</mc:Choice>"
                + "<mc:Fallback>\(field(2))</mc:Fallback></mc:AlternateContent>"
            return [
                textRun("a") + hyperlink(field(0)) + textRun("b") + inlineSDT(textRun("c") + field(1)),
                textRun("d") + alternate
                    + "<w:fldSimple w:instr=\" SEQ Figure \"><w:r><w:t>\(numbers[3])</w:t></w:r></w:fldSimple>",
            ]
        }
        func written(_ doc: WordDocument) throws -> [String] {
            let url = FileManager.default.temporaryDirectory.appendingPathComponent("i26-\(UUID().uuidString).docx")
            cleanup.append(url)
            try DocxWriter.write(doc, to: url)
            return try DocxReader.read(from: url).body.children.compactMap { child -> String? in
                if case .paragraph(let paragraph) = child { return paragraph.toXML() }
                return nil
            }
        }
        var doc = try DocxReader.read(from: makeDocx(paragraphs: body([9, 9, 9, 9])))
        XCTAssertEqual(doc.updateAllFields(), ["Figure": 4])
        let expected = try DocxReader.read(from: makeDocx(paragraphs: body([1, 2, 3, 4])))
        XCTAssertEqual(try written(doc), try written(expected))
        XCTAssertNotEqual(
            try written(doc), try written(DocxReader.read(from: makeDocx(paragraphs: body([9, 9, 9, 9])))))
    }
}
