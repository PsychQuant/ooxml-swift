import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#254: `replaceContentControlContent` judges a
/// replacement fragment by parsing it in the document's namespace context.
/// Structural elements are recognised by namespace URI and local name (and
/// still by the literal `w:` prefix), and a fragment that does not parse is
/// refused. A fragment is content the writer emits as it stands, which is
/// content that starts with `<w:`; anything else is text the writer escapes,
/// and it is not parsed.
final class Issue254ContentControlNamespaceCheckTests: XCTestCase {

    private static let transitional = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    private static let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main"
    private static let original = "<w:p><w:r><w:t>original</w:t></w:r></w:p>"

    // MARK: - Fixture helpers

    /// A document with one paragraph-level plain-text SDT (id 100000) whose
    /// content is `original`. `rootAttributes` stands in for what the reader
    /// captures from the source `<w:document>` open tag; empty means a
    /// document built in code.
    private func makeDoc(rootAttributes: [String: String] = [:]) -> WordDocument {
        var doc = WordDocument()
        doc.documentRootAttributes = rootAttributes
        let sdt = StructuredDocumentTag(id: 100000, tag: "x", alias: "X", type: .plainText)
        var para = Paragraph()
        para.contentControls = [ContentControl(sdt: sdt, content: Self.original)]
        doc.body.children = [.paragraph(para)]
        return doc
    }

    private func control(of doc: WordDocument) -> ContentControl? {
        for child in doc.body.children {
            if case .paragraph(let p) = child, let control = p.contentControls.first {
                return control
            }
        }
        return nil
    }

    private func content(of doc: WordDocument) -> String? {
        control(of: doc)?.content
    }

    /// The fragment is refused with `disallowedElement(expected)` and the
    /// control keeps its previous content.
    private func assertDisallowed(
        _ fragment: String, _ expected: String,
        rootAttributes: [String: String] = [:],
        file: StaticString = #filePath, line: UInt = #line
    ) {
        var doc = makeDoc(rootAttributes: rootAttributes)
        XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: fragment), file: file, line: line) { error in
            guard case WordError.disallowedElement(let name) = error else {
                XCTFail("expected disallowedElement(\(expected)), got \(error)", file: file, line: line); return
            }
            XCTAssertEqual(name, expected, file: file, line: line)
        }
        XCTAssertEqual(content(of: doc), Self.original, "a refused fragment must not be written", file: file, line: line)
    }

    /// The fragment is refused with `parseError` and the control keeps its
    /// previous content. Returns the error message.
    @discardableResult
    private func assertParseError(
        _ fragment: String,
        rootAttributes: [String: String] = [:],
        file: StaticString = #filePath, line: UInt = #line
    ) -> String {
        // Only content the writer emits as it stands is parsed.
        XCTAssertTrue(ContentControl.isMarkupContent(fragment), "not a fragment for the writer: \(fragment)", file: file, line: line)
        var doc = makeDoc(rootAttributes: rootAttributes)
        var message = ""
        XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: fragment), file: file, line: line) { error in
            guard case WordError.parseError(let text) = error else {
                XCTFail("expected parseError, got \(error)", file: file, line: line); return
            }
            message = text
        }
        XCTAssertEqual(content(of: doc), Self.original, "a refused fragment must not be written", file: file, line: line)
        return message
    }

    /// The fragment is accepted and stored verbatim.
    private func assertAccepted(
        _ fragment: String,
        rootAttributes: [String: String] = [:],
        file: StaticString = #filePath, line: UInt = #line
    ) {
        var doc = makeDoc(rootAttributes: rootAttributes)
        XCTAssertNoThrow(try doc.replaceContentControlContent(id: 100000, contentXML: fragment), file: file, line: line)
        XCTAssertEqual(content(of: doc), fragment, file: file, line: line)
    }

    // MARK: - Structural elements are judged by namespace, not by prefix text

    /// The bypass from the issue: another prefix bound to the WordprocessingML
    /// namespace inside the fragment.
    func testStructuralElementUnderAnotherPrefixIsRejected() {
        assertDisallowed(
            "<w:p><w:r><w:t>x</w:t></w:r></w:p><x:sdt xmlns:x=\"\(Self.transitional)\"><x:sdtContent/></x:sdt>",
            "w:sdt")
        assertDisallowed("<w:p/><x:body xmlns:x=\"\(Self.transitional)\"/>", "w:body")
        assertDisallowed("<w:p><w:pPr><x:sectPr xmlns:x=\"\(Self.transitional)\"/></w:pPr></w:p>", "w:sectPr")
    }

    /// A default namespace declaration binds unprefixed names the same way.
    func testStructuralElementInDefaultNamespaceIsRejected() {
        assertDisallowed("<w:p/><sdt xmlns=\"\(Self.transitional)\"><sdtContent/></sdt>", "w:sdt")
        assertDisallowed("<w:p><w:pPr><sectPr xmlns=\"\(Self.transitional)\"/></w:pPr></w:p>", "w:sectPr")
    }

    /// The strict-conformance namespace names the same elements.
    func testStructuralElementInStrictNamespaceIsRejected() {
        assertDisallowed("<w:p/><s:sdt xmlns:s=\"\(Self.strict)\"/>", "w:sdt")
        assertDisallowed("<w:p/><s:body xmlns:s=\"\(Self.strict)\"></s:body>", "w:body")
        // A strict document: `w` itself is bound to the strict namespace.
        assertDisallowed("<w:p><w:r><w:sdt/></w:r></w:p>", "w:sdt", rootAttributes: ["xmlns:w": Self.strict])
    }

    /// A second prefix the document root binds to WordprocessingML is not a
    /// way round the check either.
    func testStructuralElementUnderDocumentRootAliasIsRejected() {
        let root = ["xmlns:w": Self.transitional, "xmlns:wx": Self.transitional]
        assertDisallowed("<w:p/><wx:sdt><wx:sdtContent/></wx:sdt>", "w:sdt", rootAttributes: root)
        assertDisallowed("<w:p><w:pPr><wx:sectPr/></w:pPr></w:p>", "w:sectPr", rootAttributes: root)
    }

    /// The three refusals 3.22.0 already made stay as they were, at any depth.
    func testStructuralElementsUnderTheUsualPrefixAreStillRejected() {
        assertDisallowed("<w:p><w:r><w:t>x</w:t></w:r></w:p><w:sdt></w:sdt>", "w:sdt")
        assertDisallowed("<w:body></w:body>", "w:body")
        assertDisallowed("<w:p><w:pPr><w:sectPr/></w:pPr></w:p>", "w:sectPr")
        assertDisallowed("<w:tbl><w:tr><w:tc><w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt></w:tc></w:tr></w:tbl>", "w:sdt")
    }

    /// The first structural element in document order is the one reported.
    func testFirstStructuralElementIsReported() {
        assertDisallowed("<w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:sdt/>", "w:sectPr")
    }

    // MARK: - Names that only look like structural elements are accepted

    /// `w:sdtPr`, `w:sdtContent` and `w:sdtEndPr` share the text `<w:sdt` with
    /// the banned element; the text match refused them by accident.
    func testElementsWhoseNameStartsWithSdtAreNotBlocked() {
        assertAccepted("<w:sdtContent><w:p><w:r><w:t>x</w:t></w:r></w:p></w:sdtContent>")
        assertAccepted("<w:p><w:sdtPr/><w:sdtEndPr/></w:p>")
        assertAccepted("<w:p><w:bodyDiv/><w:sectPrChange/></w:p>")
    }

    /// The same local name under another prefix, in a namespace that is not
    /// WordprocessingML, is not a structural element; neither is an
    /// unprefixed one with no default namespace. 3.22.0 accepted these too.
    /// Known leftover, not fixed here: the reader of this package is
    /// namespace-blind at this point (it dispatches on the local name), so it
    /// reads such an `x:sdt` back as a content control.
    func testStructuralLocalNameInAnotherNamespaceIsAccepted() {
        assertAccepted("<w:p><x:sdt xmlns:x=\"urn:example:other\"><x:body/><x:sectPr/></x:sdt></w:p>")
        assertAccepted("<w:p><sdt/></w:p>")
    }

    /// Text, comments, CDATA and attribute values are not elements.
    func testStructuralNameInsideTextCommentOrAttributeIsAccepted() {
        assertAccepted("<w:p><w:r><w:t>&lt;w:sdt&gt; and &lt;w:body&gt;</w:t></w:r></w:p>")
        assertAccepted("<w:p><!-- <w:sdt> --><w:r><w:t><![CDATA[<w:sectPr/>]]></w:t></w:r></w:p>")
        assertAccepted("<w:p><w:r><w:t xml:space=\"preserve\" w:note=\"&lt;w:sdt>\">x</w:t></w:r></w:p>")
    }

    // MARK: - The fragment has to parse in the document's namespace context

    /// A fragment that closes more than it opens was written as it stood and
    /// left `document.xml` ill-formed.
    func testFragmentWithUnmatchedEndTagIsRejected() {
        assertParseError("<w:p/></w:p><w:p>")
        assertParseError("<w:r/></w:r></w:p><w:p><w:r><w:t>x</w:t>")
    }

    func testUnbalancedFragmentIsRejected() {
        assertParseError("<w:p><w:r><w:t>x</w:t></w:r>")
        assertParseError("<w:p><w:r></w:p></w:r>")
        assertParseError("<w:p")
        assertParseError("<w:p/><!-- never closed")
    }

    /// The whole fragment has to be well-formed before a structural element
    /// is reported: an unbalanced fragment is a parse failure even when the
    /// element left open is a structural one.
    func testUnbalancedStructuralElementIsAParseFailure() {
        assertParseError("<w:sdt>")
        assertParseError("<w:p/><w:sdt><w:sdtContent>")
    }

    /// The fragment cannot step out of the element it is checked inside:
    /// closing that element and opening it again is not a way to hide a
    /// structural element from the check.
    func testFragmentCannotCloseTheSurroundingElement() {
        var doc = makeDoc()
        for wrapperName in ["w:document", "w:body", "w:sdtContent", "wrapper", "fragment"] {
            // `x:sdt` so that only the parse can refuse it: a literal
            // `w:sdt` would be refused by its text as well.
            let fragment = "<w:p/></\(wrapperName)><x:sdt xmlns:x=\"\(Self.transitional)\"/><\(wrapperName)>"
            XCTAssertTrue(ContentControl.isMarkupContent(fragment))
            XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: fragment), "\(wrapperName)")
            XCTAssertEqual(content(of: doc), Self.original, "\(wrapperName)")
        }
    }

    /// A prefix neither the document root nor the fragment declares cannot be
    /// resolved; the message names the prefix so the caller knows what to
    /// declare.
    func testUndeclaredPrefixIsRejected() {
        let root = ["xmlns:w": Self.transitional]
        let onElement = assertParseError("<w:p><zz:thing/></w:p>", rootAttributes: root)
        XCTAssertTrue(onElement.contains("zz"), "message should name the prefix: \(onElement)")
        let onAttribute = assertParseError("<w:p w15:collapsed=\"1\"/>", rootAttributes: root)
        XCTAssertTrue(onAttribute.contains("w15"), "message should name the prefix: \(onAttribute)")
        // An undeclared prefix does not hide a structural local name behind a
        // different error-free path: the fragment is refused either way.
        assertParseError("<w:p><zz:sdt/></w:p>", rootAttributes: root)
    }

    /// A prefix leaves scope with the element that declared it.
    func testPrefixDeclaredOnASiblingIsNotInScope() {
        assertParseError(
            "<w:p><a:x xmlns:a=\"urn:example:a\"/></w:p><w:p><a:x/></w:p>",
            rootAttributes: ["xmlns:w": Self.transitional])
    }

    func testPrefixDeclaredInTheFragmentIsAccepted() {
        let root = ["xmlns:w": Self.transitional]
        assertAccepted("<w:p xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" w15:collapsed=\"1\"/>", rootAttributes: root)
        assertAccepted("<w:p><zz:thing xmlns:zz=\"urn:example:zz\" zz:a=\"1\"><zz:inner/></zz:thing></w:p>", rootAttributes: root)
    }

    func testPrefixDeclaredOnTheDocumentRootIsAccepted() {
        let root = [
            "xmlns:w": Self.transitional,
            "xmlns:w15": "http://schemas.microsoft.com/office/word/2012/wordml",
            "xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "mc:Ignorable": "w15",
        ]
        assertAccepted("<w:p w15:collapsed=\"1\"><w:hyperlink r:id=\"rId7\"><w:r><w:t>x</w:t></w:r></w:hyperlink></w:p>", rootAttributes: root)
    }

    /// A document root that declares other prefixes but not `w` still gets
    /// the transitional binding for `w`.
    func testWPrefixIsBoundWhenTheDocumentRootDoesNotDeclareIt() {
        let root = ["xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"]
        assertAccepted("<w:p><w:r><w:t>x</w:t></w:r></w:p>", rootAttributes: root)
        assertDisallowed("<w:p/><w:sdt/>", "w:sdt", rootAttributes: root)
    }

    /// A document built in code has no captured root attributes; the writer
    /// gives it the full Word namespace set, so the prefixes of that set
    /// resolve in a fragment too.
    func testDocumentBuiltInCodeResolvesThePrefixesTheWriterDeclares() throws {
        assertAccepted("<w:p w14:paraId=\"1A2B3C4D\"><w:hyperlink r:id=\"rId7\"><w:r><w:t>x</w:t></w:r></w:hyperlink></w:p>")
        // Every prefix accepted here has to be declared by the open tag the
        // writer really emits for such a document.
        let openTag = try DocxWriter.renderDocumentRootOpenTag([:])
        XCTAssertTrue(openTag.contains("xmlns:w14=\""))
        XCTAssertTrue(openTag.contains("xmlns:r=\""))
        assertParseError("<w:p zz:a=\"1\"/>")
    }

    /// What the check accepts for a document built in code stays readable
    /// after a write: the prefix it resolved is one the written root declares.
    func testAcceptedFragmentOfDocumentBuiltInCodeSurvivesWriteAndRead() throws {
        var doc = makeDoc()
        let fragment = "<w:r><w:rPr><w14:ligatures w14:val=\"none\"/></w:rPr><w:t>Hello</w:t></w:r>"
        try doc.replaceContentControlContent(id: 100000, contentXML: fragment)

        let url = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue254-\(UUID().uuidString).docx")
        try DocxWriter.writeData(doc).write(to: url)
        defer { try? FileManager.default.removeItem(at: url) }
        let reread = try DocxReader.read(from: url)

        let controls = reread.getParagraphs().flatMap { $0.contentControls }
        let control = try XCTUnwrap(controls.first(where: { $0.sdt.id == 100000 }))
        XCTAssertTrue(control.content.contains("Hello"), control.content)
        XCTAssertTrue(control.content.contains("w14:ligatures"), control.content)
    }

    /// A captured root attribute whose name the writer would refuse is left
    /// out of the context; it does not make every fragment unparseable.
    func testUnwritableRootAttributeNameDoesNotBreakTheCheck() {
        let root = ["xmlns:w": Self.transitional, "xmlns:bad name": "urn:example:bad"]
        assertAccepted("<w:p/>", rootAttributes: root)
        assertDisallowed("<w:sdt/>", "w:sdt", rootAttributes: root)
    }

    /// A namespace URI on the document root that needs escaping in an
    /// attribute value does not break the check either.
    func testRootNamespaceValueIsEscaped() {
        let root = ["xmlns:w": Self.transitional, "xmlns:q": "http://example.com/ns?a=1&b=2"]
        assertAccepted("<w:p><q:x/></w:p>", rootAttributes: root)
        assertDisallowed("<w:p><q:x><w:sdt/></q:x></w:p>", "w:sdt", rootAttributes: root)
    }

    /// A problem in the document root's own declarations (here a namespace
    /// name that is not a URI) is not the fragment's fault: the fragment is
    /// still judged on its own content.
    func testProblemInRootDeclarationIsNotBlamedOnTheFragment() {
        let root = ["xmlns:w": Self.transitional, "xmlns:q": "not a uri \"<c>"]
        assertAccepted("<w:p><q:x/></w:p>", rootAttributes: root)
        assertDisallowed("<w:p/><w:sdt/>", "w:sdt", rootAttributes: root)
        assertParseError("<w:p/></w:p><w:p>", rootAttributes: root)
    }

    /// A name with two colons is not a qualified name.
    func testMalformedQualifiedNameIsRejected() {
        assertParseError("<w:a:b/>")
    }

    // MARK: - The literal `w:` prefix stays refused whatever it is bound to

    /// 3.22.0 refused these by their text and they stay refused. The reader
    /// of this package decides "this is a content control" by local name
    /// alone and the writer emits content that starts with `<w:` as it
    /// stands, so a `w:sdt` whose `w` is bound to some other URI would come
    /// back from the next read as a real nested content control.
    func testStructuralElementUnderLiteralWPrefixBoundElsewhereIsRejected() {
        assertDisallowed("<w:sdt xmlns:w=\"urn:example:x\"><w:sdtContent/></w:sdt>", "w:sdt")
        assertDisallowed("<w:p/><w:body xmlns:w=\"urn:example:x\"></w:body>", "w:body")
        assertDisallowed("<w:p><w:pPr><w:sectPr xmlns:w=\"urn:example:x\"/></w:pPr></w:p>", "w:sectPr")
        // Rebound on an ancestor inside the fragment.
        assertDisallowed("<w:p xmlns:w=\"urn:example:x\"><w:r><w:sdt/></w:r></w:p>", "w:sdt")
    }

    /// The same when it is the document root that binds `w` to another URI.
    func testStructuralElementUnderWPrefixOfARootBoundElsewhereIsRejected() {
        let root = ["xmlns:w": "urn:example:x"]
        assertDisallowed("<w:p><w:sdt><w:sdtContent/></w:sdt></w:p>", "w:sdt", rootAttributes: root)
        assertDisallowed("<w:body/>", "w:body", rootAttributes: root)
        assertDisallowed("<w:p><w:pPr><w:sectPr/></w:pPr></w:p>", "w:sectPr", rootAttributes: root)
        // Only the three structural names: the rest of the fragment passes.
        assertAccepted("<w:p><w:sdtPr/><w:r><w:t>x</w:t></w:r></w:p>", rootAttributes: root)
    }

    // MARK: - Content the writer emits as text is not parsed as XML

    /// `ContentControl.toXML` writes content that does not start with `<w:`
    /// as escaped text inside `<w:p><w:r><w:t>`. Such content is text, not a
    /// fragment: it is accepted as in 3.22.0 and written escaped.
    func testPlainTextIsAcceptedAndWrittenEscaped() throws {
        let cases = [
            ("Tom & Jerry", "Tom &amp; Jerry"),
            ("a < b", "a &lt; b"),
            ("plain text &amp; more", "plain text &amp;amp; more"),
            ("1 > 0 && x", "1 &gt; 0 &amp;&amp; x"),
        ]
        for (text, written) in cases {
            var doc = makeDoc()
            XCTAssertNoThrow(try doc.replaceContentControlContent(id: 100000, contentXML: text), text)
            XCTAssertEqual(content(of: doc), text)
            let xml = try XCTUnwrap(control(of: doc)).toXML()
            XCTAssertTrue(
                xml.contains("<w:sdtContent><w:p><w:r><w:t>\(written)</w:t></w:r></w:p></w:sdtContent>"),
                "\(text): \(xml)")
        }
    }

    /// Markup-looking content that does not start with `<w:` (leading white
    /// space, an end tag first, a first element under another prefix) is text
    /// for the writer too. It is written escaped, so it cannot unbalance
    /// `document.xml`, and it is accepted as in 3.22.0.
    func testContentThatDoesNotStartWithAWElementIsWrittenAsText() throws {
        let cases = [
            " <w:p><w:r><w:t>x</w:t></w:r></w:p>",
            "<x:r xmlns:x=\"\(Self.transitional)\"><x:t>x</x:t></x:r>",
            "<zz:thing/>",
        ]
        for text in cases {
            XCTAssertFalse(ContentControl.isMarkupContent(text), text)
            var doc = makeDoc()
            XCTAssertNoThrow(try doc.replaceContentControlContent(id: 100000, contentXML: text), text)
            let xml = try XCTUnwrap(control(of: doc)).toXML()
            let open = "<w:sdtContent><w:p><w:r><w:t>"
            let close = "</w:t></w:r></w:p></w:sdtContent></w:sdt>"
            let start = try XCTUnwrap(xml.range(of: open), "\(text): \(xml)").upperBound
            XCTAssertTrue(xml.hasSuffix(close), "\(text): \(xml)")
            let written = xml[start...].dropLast(close.count)
            XCTAssertFalse(written.contains("<"), "\(text): \(xml)")
            XCTAssertTrue(written.contains("&lt;"), "\(text): \(xml)")
        }
    }

    /// The issue's own example: content that starts with an end tag. The
    /// writer would escape it into visible text, so `document.xml` would stay
    /// well-formed, but it can only be a fragment cut in the wrong place and
    /// is refused, and nothing is stored.
    func testContentStartingWithAnEndTagIsRejected() {
        for text in ["</w:p><w:p>", "  </w:p><w:p>", "</w:r>", "</x:anything>"] {
            XCTAssertFalse(ContentControl.isMarkupContent(text), text)
            var doc = makeDoc()
            XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: text), text) { error in
                guard case WordError.parseError(let message) = error else {
                    return XCTFail("expected parseError, got \(error)")
                }
                XCTAssertTrue(message.contains("end tag"), message)
            }
            XCTAssertEqual(content(of: doc), Self.original, text)
        }
    }

    /// Text that contains the literal `<w:sdt`, `<w:body` or `<w:sectPr` was
    /// refused by 3.22.0 and stays refused (the stricter of the two rules),
    /// with the name 3.22.0 reported: `w:sdt` before `w:body` before
    /// `w:sectPr`, whatever their order in the text.
    func testTextNamingAStructuralElementIsStillRefused() {
        assertDisallowed("see <w:sdt> for details", "w:sdt")
        assertDisallowed(" <w:p><w:pPr><w:sectPr/></w:pPr></w:p>", "w:sectPr")
        assertDisallowed("</w:p><w:body>", "w:body")
        assertDisallowed("<q:x><w:sectPr/><w:sdt/></q:x>", "w:sdt")
    }

    // MARK: - Prefixes the writer always declares on the document root

    /// The full writer declares `r` on the document root even when the source
    /// root did not, so a document read from a file whose root declares only
    /// `w` takes a fragment that uses `r:` without a declaration of its own.
    func testRelationshipPrefixIsBoundWhenTheDocumentRootDoesNotDeclareIt() throws {
        let root = ["xmlns:w": Self.transitional]
        let fragment = "<w:hyperlink r:id=\"rId7\"><w:r><w:t>Hello</w:t></w:r></w:hyperlink>"
        assertAccepted(fragment, rootAttributes: root)
        // The binding comes from the open tag the writer emits for this root.
        let openTag = try DocxWriter.renderDocumentRootOpenTag(root)
        XCTAssertTrue(openTag.contains("xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""), openTag)

        // Nothing beyond what that tag declares: `w14` is only added for
        // documents whose paragraphs carry a `w14:paraId`.
        XCTAssertFalse(openTag.contains("xmlns:w14"), openTag)
        let message = assertParseError("<w:p w14:paraId=\"1A2B3C4D\"/>", rootAttributes: root)
        XCTAssertTrue(message.contains("w14"), message)
    }

    /// What the check accepts for such a document is readable after a write.
    func testFragmentUsingRelationshipPrefixSurvivesWriteAndRead() throws {
        var doc = makeDoc(rootAttributes: ["xmlns:w": Self.transitional])
        let fragment = "<w:hyperlink r:id=\"rId7\"><w:r><w:t>Hello</w:t></w:r></w:hyperlink>"
        try doc.replaceContentControlContent(id: 100000, contentXML: fragment)

        let url = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue254-r-\(UUID().uuidString).docx")
        try DocxWriter.writeData(doc).write(to: url)
        defer { try? FileManager.default.removeItem(at: url) }
        let reread = try DocxReader.read(from: url)

        let controls = reread.getParagraphs().flatMap { $0.contentControls }
        let control = try XCTUnwrap(controls.first(where: { $0.sdt.id == 100000 }))
        XCTAssertTrue(control.content.contains("r:id=\"rId7\""), control.content)
        XCTAssertTrue(control.content.contains("Hello"), control.content)
    }

    // MARK: - XML declaration

    func testXMLDeclarationIsStillReportedAsDisallowed() {
        assertDisallowed("<?xml version=\"1.0\"?><w:p/>", "<?xml")
        assertDisallowed("\n  <?xml version=\"1.0\" encoding=\"UTF-8\"?><w:p/>", "<?xml")
    }

    /// An XML declaration is only legal at the very start of a document, so
    /// one in the middle of a fragment makes `document.xml` ill-formed.
    func testXMLDeclarationInTheMiddleIsRejected() {
        var doc = makeDoc()
        XCTAssertThrowsError(try doc.replaceContentControlContent(id: 100000, contentXML: "<w:p/><?xml version=\"1.0\"?><w:p/>"))
        XCTAssertEqual(content(of: doc), Self.original)
    }

    // MARK: - What was accepted and well-formed stays accepted

    func testOrdinaryFragmentsAreAccepted() {
        assertAccepted("<w:p><w:r><w:t>Hello</w:t></w:r></w:p>")
        assertAccepted("<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t xml:space=\"preserve\"> two </w:t></w:r></w:p>")
        assertAccepted("<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>")
        assertAccepted("")
        assertAccepted("<w:r><w:t>caf\u{00E9} \u{6F22}\u{5B57}</w:t></w:r>")
    }

    /// The fragment is checked before the control is looked up, as before:
    /// a good fragment for an unknown id reports the id.
    func testUnknownIdWithAcceptableFragmentReportsNotFound() {
        var doc = makeDoc()
        XCTAssertThrowsError(try doc.replaceContentControlContent(id: 999999, contentXML: "<w:p/>")) { error in
            guard case WordError.contentControlNotFound(let id) = error else {
                XCTFail("expected contentControlNotFound, got \(error)"); return
            }
            XCTAssertEqual(id, 999999)
        }
    }
}
