import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#245 and PsychQuant/che-word-mcp#303: a delete call
/// takes the references to the deleted resource out of `word/document.xml`.
/// All fixtures are synthetic.
final class Issue245DeleteReferencesTests: XCTestCase {

    private static let namespaces = [
        #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
        #"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#,
        #"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
        #"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#,
        #"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing""#,
        #"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#,
        #"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#,
        #"xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup""#,
        #"xmlns:v="urn:schemas-microsoft-com:vml""#,
    ].joined(separator: " ")
    private static let w = #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#
    private static let officeRels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"

    private var cleanup: [URL] = []

    override func tearDown() {
        for url in cleanup { try? FileManager.default.removeItem(at: url) }
        cleanup = []
        super.tearDown()
    }

    // MARK: - Fixture plumbing

    private func makeDocx(body: String, sectPr: String = "<w:sectPr/>", sharedHeaderPart: Bool = false) throws -> URL {
        let wml = "application/vnd.openxmlformats-officedocument.wordprocessingml."
        let words = ["header1": "header", "header2": "header", "footer1": "footer",
                     "footnotes": "footnotes", "endnotes": "endnotes", "comments": "comments"]
        let overrides = words.sorted { $0.key < $1.key }
            .map { "<Override PartName=\"/word/\($0.key).xml\" ContentType=\"\(wml)\($0.value)+xml\"/>" }.joined()
        func notes(_ root: String, _ entry: String) -> String {
            let plain = [1, 2].map { "<w:\(entry) w:id=\"\($0)\"><w:p><w:r><w:t>note\($0)</w:t></w:r></w:p></w:\(entry)>" }.joined()
            return "<w:\(root) \(Self.w)>\(plain)</w:\(root)>"
        }
        func header(_ root: String, _ text: String) -> String {
            "<w:\(root) \(Self.w)><w:p><w:r><w:t>\(text)</w:t></w:r></w:p></w:\(root)>"
        }
        let second = sharedHeaderPart ? "header1" : "header2"
        let rows = [("rId4", "image", "media/image1.png"), ("rId5", "image", "media/image2.png"),
                    ("rId11", "header", "header1.xml"), ("rId12", "header", "\(second).xml"),
                    ("rId13", "footer", "footer1.xml"), ("rId14", "footnotes", "footnotes.xml"),
                    ("rId15", "endnotes", "endnotes.xml"), ("rId16", "comments", "comments.xml")]
            .map { "<Relationship Id=\"\($0.0)\" Type=\"\(Self.officeRels)\($0.1)\" Target=\"\($0.2)\"/>" }.joined()
        let rels = { (content: String) in
            "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\(content)</Relationships>"
        }
        let parts: [String: String] = [
            "[Content_Types].xml": #"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>"# + overrides + "</Types>",
            "_rels/.rels": rels("<Relationship Id=\"rId1\" Type=\"\(Self.officeRels)officeDocument\" Target=\"word/document.xml\"/>"),
            "word/document.xml": "<w:document \(Self.namespaces)><w:body>\(body)\(sectPr)</w:body></w:document>",
            "word/_rels/document.xml.rels": rels(rows),
            "word/media/image1.png": "png", "word/media/image2.png": "png2",
            "word/header1.xml": header("hdr", "H1"), "word/header2.xml": header("hdr", "H2"),
            "word/_rels/header1.xml.rels": rels(""),
            "word/footer1.xml": header("ftr", "F1"),
            "word/footnotes.xml": notes("footnotes", "footnote"), "word/endnotes.xml": notes("endnotes", "endnote"),
            "word/comments.xml": notes("comments", "comment").replacingOccurrences(of: " w:id=", with: " w:author=\"A\" w:id="),
        ]
        let archive = try Archive(accessMode: .create)
        for name in parts.keys.sorted() {
            let data = Data(parts[name]!.utf8)
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count)) { position, size in
                data.subdata(in: Int(position)..<(Int(position) + size))
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i245-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        cleanup.append(url)
        return url
    }

    private func save(_ doc: WordDocument) throws -> [String: String] {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i245-out-\(UUID().uuidString).docx")
        cleanup.append(url)
        try DocxWriter.write(doc, to: url)
        var parts: [String: String] = [:]
        let archive = try Archive(url: url, accessMode: .read)
        for entry in archive where entry.type == .file {
            var data = Data()
            _ = try archive.extract(entry) { data.append($0) }
            parts[entry.path] = String(decoding: data, as: UTF8.self)
        }
        return parts
    }

    private func p(_ content: String) -> String { "<w:p>\(content)</w:p>" }
    private func run(_ content: String) -> String { "<w:r>\(content)</w:r>" }
    private func text(_ value: String) -> String { run("<w:t>\(value)</w:t>") }
    private func table(_ content: String) -> String {
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/>\(content)</w:tc></w:tr></w:tbl>"
    }
    private func control(_ content: String) -> String { "<w:sdt><w:sdtPr><w:id w:val=\"7\"/></w:sdtPr><w:sdtContent>\(content)</w:sdtContent></w:sdt>" }
    private func picture(_ id: String) -> String {
        "<w:drawing><wp:inline><wp:extent cx=\"9525\" cy=\"9525\"/><wp:docPr id=\"1\" name=\"P\"/><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">"
            + "<pic:pic><pic:blipFill><a:blip r:embed=\"\(id)\"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"
    }

    /// `content` in every place the body can hold a run.
    private func everywhere(_ content: String) -> String {
        p(text("plain") + run(content))
            + p("<w:hyperlink w:anchor=\"b\">\(text("link"))\(run(content))</w:hyperlink>")
            + p("<w:fldSimple w:instr=\" PAGE \">\(text("field"))\(run(content))</w:fldSimple>")
            + p(control(text("inline") + run(content)))
            + p("<w:smartTag w:element=\"e\">\(text("tag"))\(run(content))</w:smartTag>")
            + p("<w:ins w:id=\"90\" w:author=\"A\">\(text("ins"))\(run(content))</w:ins>")
            + control(p(text("block") + run(content)))
            + table(p(text("cell") + run(content)) + table(p(text("nested") + run(content))) + p(text("after")))
    }
    private let survivors = ["plain", "link", "field", "inline", "tag", "ins", "block", "cell", "nested", "after"]

    private func assertReferences(
        _ pattern: String, gone id: String, kept other: String, in xml: String, file: StaticString = #filePath, line: UInt = #line
    ) throws {
        func count(_ id: String) throws -> Int {
            let regex = try NSRegularExpression(pattern: pattern.replacingOccurrences(of: "ID", with: id))
            return regex.numberOfMatches(in: xml, range: NSRange(xml.startIndex..., in: xml))
        }
        XCTAssertEqual(try count(id), 0, xml, file: file, line: line)
        XCTAssertEqual(try count(other), 1, xml, file: file, line: line)
        for text in survivors { XCTAssertTrue(xml.contains(">\(text)<"), "\(text) missing:\n\(xml)", file: file, line: line) }
        XCTAssertNoThrow(try XMLDocument(xmlString: xml, options: []), file: file, line: line)
    }

    // MARK: - Notes, comments, pictures

    func testDeletingANoteRemovesEveryReference() throws {
        for kind in ["footnote", "endnote"] {
            for treeBacked in [false, true] {
                let reference = { (id: Int) in "<w:rPr><w:vertAlign w:val=\"superscript\"/></w:rPr><w:\(kind)Reference w:id=\"\(id)\"/>" }
                var doc = try readAutoClosing(
                    from: makeDocx(body: everywhere(reference(1)) + p(run(reference(2)))), wireTreeBackedViews: treeBacked)
                if kind == "footnote" { try doc.deleteFootnote(footnoteId: 1) } else { try doc.deleteEndnote(endnoteId: 1) }
                let xml = try XCTUnwrap(save(doc)["word/document.xml"])
                try assertReferences("<w:\(kind)Reference w:id=\"ID\"", gone: "1", kept: "2", in: xml)
                XCTAssertTrue(xml.contains(p(run(reference(2)))), "an untouched paragraph keeps its bytes:\n\(xml)")
            }
        }
    }

    func testDeletingACommentRemovesItsRangeAndReference() throws {
        for treeBacked in [false, true] {
            func commented(_ id: Int, _ content: String) -> String {
                "<w:commentRangeStart w:id=\"\(id)\"/>\(content)<w:commentRangeEnd w:id=\"\(id)\"/>\(run("<w:commentReference w:id=\"\(id)\"/>"))"
            }
            let body = "<w:commentRangeStart w:id=\"1\"/>" + everywhere("<w:commentReference w:id=\"1\"/>")
                + p(commented(1, text("甲"))) + p(commented(2, text("乙")))
            var doc = try readAutoClosing(from: makeDocx(body: body), wireTreeBackedViews: treeBacked)
            try doc.deleteComment(commentId: 1)
            let xml = try XCTUnwrap(save(doc)["word/document.xml"])
            XCTAssertFalse(xml.contains("<w:commentRangeStart w:id=\"1\"") || xml.contains("<w:commentRangeEnd w:id=\"1\""), xml)
            try assertReferences("<w:commentReference w:id=\"ID\"", gone: "1", kept: "2", in: xml)
            XCTAssertTrue(xml.contains("甲") && xml.contains(p(commented(2, text("乙")))), xml)
        }
    }

    func testDeletingAPictureRemovesEveryUse() throws {
        let vml = "<w:pict><v:shape id=\"s\"><v:imagedata r:id=\"rId4\"/></v:shape></w:pict>"
        let alternate = "<mc:AlternateContent><mc:Choice Requires=\"wps\">\(picture("rId4"))</mc:Choice><mc:Fallback>\(vml)</mc:Fallback></mc:AlternateContent>"
        for treeBacked in [false, true] {
            let body = everywhere(picture("rId4")) + p(run(vml)) + p(run(alternate)) + p(run(picture("rId5")))
            var doc = try readAutoClosing(from: makeDocx(body: body), wireTreeBackedViews: treeBacked)
            try doc.deleteImage(imageId: "rId4")
            let parts = try save(doc)
            try assertReferences("r:(embed|id)=\"ID\"", gone: "rId4", kept: "rId5", in: XCTUnwrap(parts["word/document.xml"]))
            XCTAssertFalse(try XCTUnwrap(parts["word/_rels/document.xml.rels"]).contains("rId4"))
        }
    }

    /// The text of a run that also holds the picture stays.
    func testDeletingAPictureKeepsTheTextOfItsRun() throws {
        var doc = try readAutoClosing(from: makeDocx(body: p(run("<w:t>圖說</w:t>" + picture("rId4")))))
        try doc.deleteImage(imageId: "rId4")
        let xml = try XCTUnwrap(save(doc)["word/document.xml"])
        XCTAssertTrue(xml.contains("圖說"), xml)
        XCTAssertFalse(xml.contains("rId4"), xml)
    }

    /// Taking a picture out of a group would take the whole group, so the call
    /// refuses and changes nothing.
    func testAPictureInsideAGroupIsRefused() throws {
        let member = { (id: String) in "<pic:pic><pic:blipFill><a:blip r:embed=\"\(id)\"/></pic:blipFill></pic:pic>" }
        let group = "<w:drawing><wp:inline><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp>"
            + member("rId4") + member("rId5") + "</wpg:wgp></a:graphicData></a:graphic></wp:inline></w:drawing>"
        var doc = try readAutoClosing(from: makeDocx(body: p(run(picture("rId4"))) + p(run(group))))
        let before = doc.body.children
        XCTAssertThrowsError(try doc.deleteImage(imageId: "rId4"))
        XCTAssertEqual(doc.body.children, before)
        XCTAssertTrue(doc.images.contains { $0.id == "rId4" })
        XCTAssertFalse(doc.modifiedPartsView.contains("word/document.xml"))
    }

    /// Ids are given again after a delete; the old text must not point at the
    /// new note.
    func testANewNoteDoesNotTakeOverOldReferences() throws {
        var doc = try readAutoClosing(from: makeDocx(
            body: p(text("甲") + run("<w:footnoteReference w:id=\"2\"/>")) + p(text("乙"))))
        try doc.deleteFootnote(footnoteId: 2)
        let id = try doc.insertFootnote(text: "新", paragraphIndex: 1)
        let xml = try XCTUnwrap(save(doc)["word/document.xml"])
        XCTAssertEqual(xml.components(separatedBy: "<w:footnoteReference w:id=\"\(id)\"").count, 2, xml)
        XCTAssertTrue(xml.contains("甲"), xml)
    }
}
