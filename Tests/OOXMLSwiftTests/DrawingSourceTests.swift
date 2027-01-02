import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// A drawing that the model does not hold in full is written back as it was
/// read when its paragraph is edited. All fixtures are synthetic.
final class DrawingSourceTests: XCTestCase {

    private static let namespaces = #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart""#

    private func open(_ body: String, header: String = "") throws -> WordDocument {
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        let package = "http://schemas.openxmlformats.org/package/2006"
        let wml = "application/vnd.openxmlformats-officedocument.wordprocessingml"
        let image = "<Relationship Id=\"rId4\" Type=\"\(rel)/image\" Target=\"media/image1.png\"/><Relationship Id=\"rId5\" Type=\"\(rel)/image\" Target=\"media/image2.png\"/>"
        let parts: [(String, String)] = [
            ("[Content_Types].xml", "<Types xmlns=\"\(package)/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/><Override PartName=\"/word/document.xml\" ContentType=\"\(wml).document.main+xml\"/><Override PartName=\"/word/header1.xml\" ContentType=\"\(wml).header+xml\"/></Types>"),
            ("_rels/.rels", "<Relationships xmlns=\"\(package)/relationships\"><Relationship Id=\"rId1\" Type=\"\(rel)/officeDocument\" Target=\"word/document.xml\"/></Relationships>"),
            ("word/document.xml", "<w:document \(Self.namespaces)><w:body>\(body)<w:sectPr><w:headerReference w:type=\"default\" r:id=\"rId9\"/></w:sectPr></w:body></w:document>"),
            ("word/_rels/document.xml.rels", "<Relationships xmlns=\"\(package)/relationships\">\(image)<Relationship Id=\"rId9\" Type=\"\(rel)/header\" Target=\"header1.xml\"/></Relationships>"),
            ("word/header1.xml", "<w:hdr \(Self.namespaces)>\(header.isEmpty ? "<w:p/>" : header)</w:hdr>"),
            ("word/_rels/header1.xml.rels", "<Relationships xmlns=\"\(package)/relationships\">\(image)</Relationships>"),
            ("word/media/image1.png", "png"), ("word/media/image2.png", "png2"),
        ]
        let archive = try Archive(accessMode: .create)
        for (name, content) in parts {
            let data = Data(content.utf8)
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count)) { position, size in
                data.subdata(in: Int(position)..<Int(position) + size)
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("drawing-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        defer { try? FileManager.default.removeItem(at: url) }
        return try readAutoClosing(from: url)
    }

    private func part(_ name: String, of document: WordDocument) throws -> String {
        let archive = try Archive(data: DocxWriter.writeData(document), accessMode: .read)
        var data = Data()
        _ = try archive.extract(try XCTUnwrap(archive[name])) { data.append($0) }
        let xml = String(decoding: data, as: UTF8.self)
        XCTAssertNoThrow(try XMLDocument(xmlString: xml, options: []), xml)
        return xml
    }

    private func frame(_ uri: String, _ content: String, extent: String = "<wp:extent cx=\"9525\" cy=\"9525\"/>") -> String {
        "<w:drawing><wp:inline distT=\"0\" wp14:anchorId=\"1A2B3C4D\">\(extent)<wp:docPr id=\"41\" name=\"P\"/><a:graphic><a:graphicData uri=\"\(uri)\">\(content)</a:graphicData></a:graphic></wp:inline></w:drawing>"
    }
    private func picture(_ id: String) -> String {
        "<pic:pic><pic:blipFill><a:blip r:embed=\"\(id)\"><a:lum bright=\"70000\"/></a:blip><a:srcRect l=\"1000\"/></pic:blipFill></pic:pic>"
    }
    /// What `Run` holds at most in part.
    private var drawings: [String] {
        let group = "<wpg:wgp>\(picture("rId4"))\(picture("rId5"))</wpg:wgp>"
        let shape = "<wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>框</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp>"
        return [
            frame("urn:chart", "<c:chart r:id=\"rId5\"/>"),
            frame("urn:shape", shape),
            frame("urn:group", group),
            frame("urn:picture", picture("rId4")),
            frame("urn:picture", picture("rId4"), extent: ""),
        ]
    }

    func testAnEditOfTheParagraphKeepsTheDrawing() throws {
        for drawing in drawings {
            // In a run of its own, and between two texts of one run.
            for run in ["<w:r>\(drawing)</w:r>", "<w:r><w:t>甲</w:t>\(drawing)<w:t>乙</w:t></w:r>"] {
                let content = "\(run)<w:r><w:t>old</w:t></w:r>"
                var document = try open("<w:p>\(content)</w:p>", header: "<w:p>\(content)</w:p>")
                XCTAssertEqual(try document.replaceText(find: "old", with: "new", options: ReplaceOptions(scope: .all)), 2)
                for name in ["word/document.xml", "word/header1.xml"] {
                    let xml = try part(name, of: document)
                    XCTAssertTrue(xml.contains("\(run)<w:r><w:t>new</w:t></w:r>"), "\(name)\n\(xml)")
                }
            }
        }
    }

    /// Also when the edit is in the run that holds the drawing, in which the
    /// text stands in two places.
    func testAnEditOfTheRunKeepsTheDrawing() throws {
        for drawing in drawings {
            var document = try open("<w:p><w:r><w:t>甲</w:t>\(drawing)<w:t>乙</w:t></w:r></w:p>")
            guard case .paragraph(var paragraph) = document.body.children[0] else { return XCTFail("fixture") }
            paragraph.runs[0].text = "丙"
            document.body.children[0] = .paragraph(paragraph)
            document.markPartDirty("word/document.xml")
            let xml = try part("word/document.xml", of: document)
            XCTAssertTrue(xml.contains(drawing) && xml.contains("丙"), xml)
            XCTAssertEqual(xml.components(separatedBy: "<w:drawing>").count, 2, xml)
        }
    }

    /// A change of the typed picture is written; the first picture of a group
    /// cannot be changed through it.
    func testAChangeOfThePictureIsWritten() throws {
        var document = try open("<w:p><w:r>\(frame("urn:picture", picture("rId4")))</w:r></w:p>")
        try document.updateImage(imageId: "rId4", widthPx: 10)
        XCTAssertTrue(try part("word/document.xml", of: document).contains("cx=\"95250\""))

        document = try open("<w:p><w:r>\(drawings[2])</w:r></w:p>")
        XCTAssertThrowsError(try document.updateImage(imageId: "rId4", widthPx: 10))
        XCTAssertThrowsError(try document.setImageStyle(imageId: "rId4", hasBorder: true))
        XCTAssertTrue(try part("word/document.xml", of: document).contains(drawings[2]))
    }

    /// The text of a text box does not shift the whitespace that is put back
    /// into the runs after it.
    func testWhitespaceAfterATextBoxIsKept() throws {
        let document = try open("<w:p><w:r>\(drawings[1])</w:r><w:r><w:t>a</w:t></w:r><w:r><w:t xml:space=\"preserve\"> </w:t></w:r><w:r><w:t>b</w:t></w:r></w:p>")
        XCTAssertEqual(document.getParagraphs().first?.runs.map(\.text), ["", "a", " ", "b"])
    }

    /// A paragraph that holds nothing but a chart is not empty.
    func testARejectedMarkKeepsAChart() throws {
        let mark = "<w:pPr><w:rPr><w:ins w:id=\"1\" w:author=\"A\" w:date=\"2026-10-01T00:00:00Z\"/></w:rPr></w:pPr>"
        var document = try open("<w:p>\(mark)<w:r>\(drawings[0])</w:r></w:p><w:p><w:r><w:t>x</w:t></w:r></w:p>")
        try document.rejectRevision(revisionId: 1)
        let xml = try part("word/document.xml", of: document)
        XCTAssertTrue(xml.contains("<w:p><w:r>\(drawings[0])</w:r><w:r><w:t>x</w:t></w:r></w:p>"), xml)
    }
}
