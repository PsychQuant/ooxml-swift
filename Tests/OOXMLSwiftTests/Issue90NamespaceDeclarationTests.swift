import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#90: a written part that uses a namespace prefix
/// (`<w:p w14:paraId="…">`) must bind it. Before the fix three writers could
/// leave `w14:` unbound: the op-log append on a source whose root has no
/// `xmlns:w14`, API-built headers / footers, and the document-root guard whose
/// oracle did not see nested tables or raw block elements.
final class Issue90NamespaceDeclarationTests: XCTestCase {

    private let w14URI = "http://schemas.microsoft.com/office/word/2010/wordml"

    // MARK: - Helpers

    /// Prefixes used on element or attribute names with no declaration in
    /// scope. Empty means the part is namespace-well-formed.
    private func unboundPrefixes(_ xml: String) throws -> Set<String> {
        let tree = try XmlTreeReader.parse(Data(xml.utf8))
        return BodySurgery.unboundPrefixes(tree.root, scope: [])
    }

    /// The root element's start tag, from `<name` through its `>`.
    private func rootOpenTag(_ xml: String) -> String {
        var rest = Substring(xml)
        while let lt = rest.firstIndex(of: "<") {
            let after = rest[rest.index(after: lt)...]
            if let c = after.first, c != "?", c != "!" {
                let end = after.firstIndex(of: ">") ?? rest.endIndex
                return String(rest[lt...end])
            }
            rest = after
        }
        return ""
    }

    private func count(_ needle: String, in haystack: String) -> Int {
        haystack.components(separatedBy: needle).count - 1
    }

    private func part(_ name: String, of data: Data, file: StaticString = #filePath, line: UInt = #line) throws -> String {
        let archive = try Archive(data: data, accessMode: .read)
        let entry = try XCTUnwrap(archive[name], "\(name) missing", file: file, line: line)
        var bytes = Data()
        _ = try archive.extract(entry) { bytes.append($0) }
        return String(decoding: bytes, as: UTF8.self)
    }

    private func savedPart(_ name: String, of document: WordDocument, file: StaticString = #filePath, line: UInt = #line) throws -> String {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i90-out-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try DocxWriter.write(document, to: url)
        return try part(name, of: try Data(contentsOf: url), file: file, line: line)
    }

    private func zip(_ parts: [String: String]) throws -> URL {
        let archive = try Archive(accessMode: .create)
        for name in parts.keys.sorted() {
            let data = Data(parts[name]!.utf8)
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count), compressionMethod: .deflate) { position, size in
                let start = data.startIndex.advanced(by: Int(position))
                return data.subdata(in: start..<start.advanced(by: size))
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i90-src-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        return url
    }

    /// A minimal package whose `word/document.xml` is `documentXML`.
    private func docx(documentXML: String) throws -> URL {
        try zip([
            "[Content_Types].xml": #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
            "_rels/.rels": #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
            "word/document.xml": documentXML,
            "word/_rels/document.xml.rels": #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#,
        ])
    }

    private let prolog = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
    private let wOnlyRoot = #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#

    private func assertNamespaceWellFormed(_ xml: String, _ what: String, file: StaticString = #filePath, line: UInt = #line) throws {
        XCTAssertEqual(try unboundPrefixes(xml), [], "\(what): unbound prefix in \(xml.prefix(600))", file: file, line: line)
        // The same fact, read off the text: a `w14:` name needs a declaration.
        if xml.contains(" w14:") || xml.contains("<w14:") {
            XCTAssertTrue(xml.contains("xmlns:w14=\"\(w14URI)\""), "\(what): w14 used but never declared", file: file, line: line)
        }
    }

    // MARK: - word/document.xml: the reported case

    /// The owner's repro: `vml-rich.docx` has no `xmlns:w14` on its root;
    /// appending a paragraph (what an anchorless insert does) stamps
    /// `w14:paraId` on it.
    func testAppendParagraphToSourceWithoutW14DeclarationStaysWellFormed() throws {
        let fixture = try CorpusFixtureBuilder.buildVMLRich()
        defer { try? FileManager.default.removeItem(at: fixture.url) }
        let sourceXML = String(decoding: try CorpusFixtureBuilder.readPart("word/document.xml", from: fixture.url), as: UTF8.self)
        XCTAssertFalse(rootOpenTag(sourceXML).contains("xmlns:w14"), "fixture premise: the source root does not declare w14")

        var doc = try DocxReader.read(from: fixture.url)
        defer { doc.close() }
        doc.appendParagraph(Paragraph(text: "appended"))
        let xml = try savedPart("word/document.xml", of: doc)

        XCTAssertTrue(xml.contains("w14:paraId=\""), "the appended paragraph carries a stamped paraId")
        XCTAssertTrue(xml.contains("appended"))
        try assertNamespaceWellFormed(xml, "append")
        XCTAssertEqual(count("xmlns:w14=", in: xml), 1, "declared exactly once")
    }

    /// Same source, the indexed insert (typed-dirty path).
    func testInsertParagraphIntoSourceWithoutW14DeclarationStaysWellFormed() throws {
        let fixture = try CorpusFixtureBuilder.buildVMLRich()
        defer { try? FileManager.default.removeItem(at: fixture.url) }
        var doc = try DocxReader.read(from: fixture.url)
        defer { doc.close() }
        try doc.insertParagraph(Paragraph(text: "inserted"), at: .paragraphIndex(0))
        let xml = try savedPart("word/document.xml", of: doc)

        XCTAssertTrue(xml.contains("w14:paraId=\""))
        try assertNamespaceWellFormed(xml, "insert")
        XCTAssertEqual(count("xmlns:w14=", in: xml), 1, "declared exactly once")
    }

    /// The in-memory writer (scratch mode) on the same edit.
    func testAppendParagraphWriteDataStaysWellFormed() throws {
        let fixture = try CorpusFixtureBuilder.buildVMLRich()
        defer { try? FileManager.default.removeItem(at: fixture.url) }
        var doc = try DocxReader.read(from: fixture.url)
        defer { doc.close() }
        doc.appendParagraph(Paragraph(text: "appended"))
        let xml = try part("word/document.xml", of: try DocxWriter.writeData(doc))
        try assertNamespaceWellFormed(xml, "append + writeData")
    }

    /// The declaration is the only thing added outside the new paragraph:
    /// the prolog, the other root attributes and everything after stay.
    func testAppendKeepsEveryOtherSourceByte() throws {
        let rootAndFirstParagraph: String = #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"><w:body><w:p><w:r><w:t>One</w:t></w:r></w:p>"#
        let head: String = "\(prolog)\(rootAndFirstParagraph)"
        let tail = "</w:body></w:document>"
        let source = try docx(documentXML: head + tail)
        defer { try? FileManager.default.removeItem(at: source) }
        var doc = try DocxReader.read(from: source)
        defer { doc.close() }
        doc.appendParagraph(Paragraph(text: "appended"))
        let saved = try savedPart("word/document.xml", of: doc)

        try assertNamespaceWellFormed(saved, "append")
        let declaration = " xmlns:w14=\"\(w14URI)\""
        XCTAssertEqual(count(declaration, in: saved), 1, saved)
        XCTAssertTrue(rootOpenTag(saved).hasSuffix("\(declaration) mc:Ignorable=\"w14\">"), "declared after the last xmlns, mc:Ignorable untouched: \(rootOpenTag(saved))")
        let withoutDeclaration = saved.replacingOccurrences(of: declaration, with: "")
        XCTAssertTrue(withoutDeclaration.hasPrefix(head), withoutDeclaration)
        XCTAssertTrue(withoutDeclaration.hasSuffix(tail), withoutDeclaration)
        let added = String(withoutDeclaration.dropFirst(head.count).dropLast(tail.count))
        XCTAssertTrue(added.hasPrefix("<w:p w14:paraId=\""), added)
        XCTAssertTrue(added.hasSuffix("<w:r><w:t>appended</w:t></w:r></w:p>"), added)
    }

    // MARK: - API-built header / footer (issue instance 1)

    private func paragraphWithW14(_ text: String, paraId: String) -> Paragraph {
        var paragraph = Paragraph(text: text)
        paragraph.w14ParaId = paraId
        paragraph.w14TextId = "77777777"
        return paragraph
    }

    func testAPIBuiltHeaderWithW14ParagraphDeclaresW14() throws {
        let header = Header(id: "rId10", paragraphs: [paragraphWithW14("head", paraId: "0A0B0C0D")])
        let xml = try header.toXML()
        XCTAssertTrue(xml.contains(#"w14:paraId="0A0B0C0D""#))
        try assertNamespaceWellFormed(xml, "Header.toXML")
        XCTAssertTrue(rootOpenTag(xml).contains("xmlns:w14=\"\(w14URI)\""), rootOpenTag(xml))
    }

    func testAPIBuiltFooterWithW14ParagraphDeclaresW14() throws {
        let footer = Footer(id: "rId11", paragraphs: [paragraphWithW14("foot", paraId: "0A0B0C0E")])
        let xml = try footer.toXML()
        XCTAssertTrue(xml.contains(#"w14:paraId="0A0B0C0E""#))
        try assertNamespaceWellFormed(xml, "Footer.toXML")
        XCTAssertTrue(rootOpenTag(xml).contains("xmlns:w14=\"\(w14URI)\""), rootOpenTag(xml))
    }

    /// The same two parts as they reach the package.
    func testAPIBuiltHeaderAndFooterAreWellFormedInTheSavedPackage() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "body"))
        doc.headers.append(Header(id: "rId10", paragraphs: [paragraphWithW14("head", paraId: "0A0B0C0D")]))
        doc.footers.append(Footer(id: "rId11", paragraphs: [paragraphWithW14("foot", paraId: "0A0B0C0E")]))
        let data = try DocxWriter.writeData(doc)
        let headerName = "word/\(doc.headers[0].fileName)"
        let footerName = "word/\(doc.footers[0].fileName)"
        let header = try part(headerName, of: data)
        let footer = try part(footerName, of: data)
        XCTAssertTrue(header.contains(#"w14:paraId="0A0B0C0D""#), header)
        XCTAssertTrue(footer.contains(#"w14:paraId="0A0B0C0E""#), footer)
        try assertNamespaceWellFormed(header, headerName)
        try assertNamespaceWellFormed(footer, footerName)
    }

    /// Footnotes and endnotes share the container root helper.
    func testAPIBuiltFootnotesAndEndnotesWithW14ParagraphDeclareW14() throws {
        var footnote = Footnote(id: 1, text: "note", paragraphIndex: 0)
        footnote.bodyChildren = [.paragraph(paragraphWithW14("note", paraId: "0A0B0C0F"))]
        let footnotes = try FootnotesCollection(footnotes: [footnote]).toXML()
        XCTAssertTrue(footnotes.contains(#"w14:paraId="0A0B0C0F""#))
        try assertNamespaceWellFormed(footnotes, "FootnotesCollection.toXML")

        var endnote = Endnote(id: 1, text: "note", paragraphIndex: 0)
        endnote.bodyChildren = [.paragraph(paragraphWithW14("note", paraId: "0A0B0C10"))]
        let endnotes = try EndnotesCollection(endnotes: [endnote]).toXML()
        XCTAssertTrue(endnotes.contains(#"w14:paraId="0A0B0C10""#))
        try assertNamespaceWellFormed(endnotes, "EndnotesCollection.toXML")

        // Without w14 content both keep the two-namespace default root.
        let plain = try FootnotesCollection(footnotes: [Footnote(id: 1, text: "note", paragraphIndex: 0)]).toXML()
        XCTAssertEqual(rootOpenTag(plain), #"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#)
    }

    // MARK: - The authoring-package writer

    /// The second writer that serializes `word/document.xml` from the tree.
    func testAuthoringPackageDeclaresW14ForAnAppendedParagraph() throws {
        let fixture = try CorpusFixtureBuilder.buildVMLRich()
        defer { try? FileManager.default.removeItem(at: fixture.url) }
        var doc = try DocxReader.read(from: fixture.url)
        defer { doc.close() }
        try doc.apply(operations: [.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "appended", paraId: "0C0C0C0C"))])
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i90-authoring-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try doc.writeAuthoringPackage(to: url)
        let xml = try part("word/document.xml", of: try Data(contentsOf: url))
        XCTAssertTrue(xml.contains(#"w14:paraId="0C0C0C0C""#), xml)
        try assertNamespaceWellFormed(xml, "authoring package")
        XCTAssertEqual(count("xmlns:w14=", in: xml), 1)
    }

    // MARK: - Nested table and raw block (issue instances 2 and 3)

    /// A captured root without `xmlns:w14` and a w14 id only inside a table
    /// nested in a cell: the old guard's oracle never looked there.
    func testW14ParagraphInsideNestedTableCellGetsDeclaration() throws {
        var inner = Table(rowCount: 1, columnCount: 1)
        inner.rows[0].cells[0].paragraphs = [paragraphWithW14("deep", paraId: "0D0E0F01")]
        var outer = Table(rowCount: 1, columnCount: 1)
        outer.rows[0].cells[0].nestedTables = [inner]

        var doc = WordDocument()
        doc.documentRootAttributes = [
            "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        ]
        doc.body.children.append(.table(outer))
        let xml = try part("word/document.xml", of: try DocxWriter.writeData(doc))

        XCTAssertTrue(xml.contains(#"w14:paraId="0D0E0F01""#), xml)
        try assertNamespaceWellFormed(xml, "nested table")
        XCTAssertTrue(rootOpenTag(xml).contains("xmlns:w14=\"\(w14URI)\""), rootOpenTag(xml))
    }

    /// A raw block element whose XML uses `w14:` under the same kind of root.
    func testRawBlockElementUsingW14GetsDeclaration() throws {
        var doc = WordDocument()
        doc.documentRootAttributes = [
            "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        ]
        doc.body.children.append(.paragraph(Paragraph(text: "plain")))
        doc.body.children.append(.rawBlockElement(RawElement(
            name: "customXml",
            xml: #"<w:customXml w:element="block"><w:p w14:paraId="0D0E0F02"><w:r><w:t>raw</w:t></w:r></w:p></w:customXml>"#)))
        let xml = try part("word/document.xml", of: try DocxWriter.writeData(doc))

        XCTAssertTrue(xml.contains(#"w14:paraId="0D0E0F02""#), xml)
        try assertNamespaceWellFormed(xml, "raw block")
        XCTAssertTrue(rootOpenTag(xml).contains("xmlns:w14=\"\(w14URI)\""), rootOpenTag(xml))
    }

    // MARK: - Nothing changes where nothing is unbound

    /// A part with no w14 content is written exactly as before.
    func testPartsWithoutW14AreByteIdentical() throws {
        var paragraph = Paragraph(text: "plain header")
        paragraph.properties.alignment = .center
        let header = Header(id: "rId10", paragraphs: [paragraph])
        let footer = Footer(id: "rId11", paragraphs: [Paragraph(text: "plain footer")])
        let wRoot = #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word""#
        // Typed steps keep each expression cheap for the type checker.
        let headerBody: String = paragraph.toXML()
        let footerBody: String = Paragraph(text: "plain footer").toXML()
        let expectedHeader: String = "\(prolog)<w:hdr \(wRoot)>\(headerBody)</w:hdr>"
        let expectedFooter: String = "\(prolog)<w:ftr \(wRoot)>\(footerBody)</w:ftr>"
        XCTAssertEqual(try header.toXML(), expectedHeader)
        XCTAssertEqual(try footer.toXML(), expectedFooter)
        XCTAssertFalse(try header.toXML().contains("w14"))

        // A read document saved untouched keeps its document.xml bytes.
        let fixture = try CorpusFixtureBuilder.buildVMLRich()
        defer { try? FileManager.default.removeItem(at: fixture.url) }
        let sourceBytes = try CorpusFixtureBuilder.readPart("word/document.xml", from: fixture.url)
        var doc = try DocxReader.read(from: fixture.url)
        defer { doc.close() }
        let saved = try savedPart("word/document.xml", of: doc)
        XCTAssertEqual(Data(saved.utf8), sourceBytes)
        let scratch = try part("word/document.xml", of: try DocxWriter.writeData(doc))
        XCTAssertEqual(Data(scratch.utf8), sourceBytes)
    }

    /// The text "w14:" in character data or an attribute value is not a use
    /// of the prefix.
    func testW14InTextOrAttributeValueDoesNotAddADeclaration() throws {
        var paragraph = Paragraph(text: "the w14:paraId attribute, <w14:checkbox> and xmlns:w14")
        paragraph.properties.style = "w14:notAPrefix"
        let header = Header(id: "rId10", paragraphs: [paragraph])
        let xml = try header.toXML()
        XCTAssertFalse(rootOpenTag(xml).contains("xmlns:w14"), rootOpenTag(xml))
        XCTAssertEqual(try unboundPrefixes(xml), [])
    }

    // MARK: - No duplicate declaration

    /// A root that already declares w14 is left alone.
    func testRootAlreadyDeclaringW14IsNotDeclaredTwice() throws {
        // Reader path: header root attributes captured from a source part.
        var header = Header(id: "rId10", paragraphs: [paragraphWithW14("head", paraId: "0A0B0C0D")])
        header.rootAttributes = [
            "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "xmlns:w14": w14URI,
        ]
        let headerXML = try header.toXML()
        XCTAssertEqual(count("xmlns:w14=", in: headerXML), 1, headerXML)
        try assertNamespaceWellFormed(headerXML, "header with declared w14")

        // Create-from-scratch document: the canonical root declares w14.
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "body"))
        let scratch = try part("word/document.xml", of: try DocxWriter.writeData(doc))
        XCTAssertEqual(count("xmlns:w14=", in: scratch), 1)
        XCTAssertEqual(rootOpenTag(scratch), DocxWriter.wordCanonicalRootOpenTag)
        try assertNamespaceWellFormed(scratch, "scratch document")

        // A source that declares w14: append, save, still one declaration.
        let declaredRoot: String = #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="\#(w14URI)"><w:body><w:p w14:paraId="11111111"><w:r><w:t>One</w:t></w:r></w:p></w:body></w:document>"#
        let source = try docx(documentXML: "\(prolog)\(declaredRoot)")
        defer { try? FileManager.default.removeItem(at: source) }
        var read = try DocxReader.read(from: source)
        defer { read.close() }
        read.appendParagraph(Paragraph(text: "Two"))
        let saved = try savedPart("word/document.xml", of: read)
        XCTAssertEqual(count("xmlns:w14=", in: saved), 1, saved)
        try assertNamespaceWellFormed(saved, "source with declared w14")
    }

    /// A block that binds the prefix itself (the surgical writer and the
    /// graft path do this) needs nothing at the root.
    func testLocallyDeclaredW14DoesNotTouchTheRoot() throws {
        let body: String = #"<w:body><w:p><w:r><w:t>One</w:t></w:r></w:p><w:p xmlns:w14="\#(w14URI)" w14:paraId="22222222"><w:r><w:t>Two</w:t></w:r></w:p></w:body></w:document>"#
        let source = try docx(documentXML: "\(prolog)\(wOnlyRoot)\(body)")
        defer { try? FileManager.default.removeItem(at: source) }
        let sourceBytes = try CorpusFixtureBuilder.readPart("word/document.xml", from: source)
        var doc = try DocxReader.read(from: source)
        defer { doc.close() }
        let saved = try savedPart("word/document.xml", of: doc)
        XCTAssertEqual(Data(saved.utf8), sourceBytes)
    }

    // MARK: - The shared helper

    func testHelperDeclaresAtTheRootAfterTheLastDeclaration() throws {
        let xml: String = "\(prolog)" + #"<w:hdr xmlns:w="urn:w" xmlns:r="urn:r" mc:Ignorable="x"><w:p w14:paraId="1"/></w:hdr>"#
        let repaired = NamespaceDeclarationRepair.declaringUnboundPrefixes(in: xml)
        let expectedRoot: String = #"<w:hdr xmlns:w="urn:w" xmlns:r="urn:r" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="\#(w14URI)" mc:Ignorable="x">"#
        XCTAssertEqual(rootOpenTag(repaired), expectedRoot)
        XCTAssertTrue(repaired.hasPrefix(prolog), repaired)
        XCTAssertTrue(repaired.hasSuffix(#"<w:p w14:paraId="1"/></w:hdr>"#), repaired)
        XCTAssertEqual(try unboundPrefixes(repaired), [])
        // Running it again changes nothing.
        XCTAssertEqual(NamespaceDeclarationRepair.declaringUnboundPrefixes(in: repaired), repaired)
    }

    /// Any prefix of the code base's standard table is covered the same way;
    /// here `w15` in a raw run element under the default header root.
    func testOtherStandardPrefixInARawElementIsDeclared() throws {
        var run = Run(text: "x")
        run.rawElements = [RawElement(name: "w15:footnoteColumns", xml: #"<w15:footnoteColumns w15:val="2"/>"#)]
        let header = Header(id: "rId10", paragraphs: [Paragraph(runs: [run])])
        let xml = try header.toXML()
        XCTAssertTrue(xml.contains("<w15:footnoteColumns"), xml)
        XCTAssertEqual(try unboundPrefixes(xml), [])
        XCTAssertTrue(rootOpenTag(xml).hasSuffix(#" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">"#), rootOpenTag(xml))
    }

    func testHelperLeavesBoundAndUnknownPrefixesAlone() throws {
        let bound: String = "\(prolog)" + #"<w:hdr xmlns:w="urn:w"><w:p xmlns:w14="urn:other" w14:paraId="1"/><!-- <w:p w14:x="1"/> --><w:t>w14:paraId</w:t></w:hdr>"#
        XCTAssertEqual(NamespaceDeclarationRepair.declaringUnboundPrefixes(in: bound), bound)
        // A prefix with no known URI cannot be declared; the part is unchanged.
        let unknown: String = "\(prolog)" + #"<w:hdr xmlns:w="urn:w"><w:p vendorx:id="1"/></w:hdr>"#
        XCTAssertEqual(NamespaceDeclarationRepair.declaringUnboundPrefixes(in: unknown), unknown)
        // Self-closing root, single quotes, whitespace around `=`.
        let odd = "<w:hdr xmlns:w = 'urn:w' w14:x='a>b'/>"
        XCTAssertEqual(NamespaceDeclarationRepair.declaringUnboundPrefixes(in: odd),
                       "<w:hdr xmlns:w = 'urn:w' xmlns:w14=\"\(w14URI)\" w14:x='a>b'/>")
    }
}
