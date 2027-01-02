import Foundation
import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// A package whose `word/document.xml` has the given body, for tests that look
/// at what a save does to the source XML.
enum BodyFixture {
    static let rootOpenTag = "<w:document " + [
        #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
        #"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#,
        #"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
        #"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#,
        #"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing""#,
        #"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#,
        #"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#,
        #"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#,
        #"xmlns:v="urn:schemas-microsoft-com:vml""#,
        #"mc:Ignorable="w14""#,
    ].joined(separator: " ") + ">"

    static func makeDocx(body: String, sectPr: String = "<w:sectPr/>") throws -> URL {
        let prolog = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        let documentXML: String = prolog + rootOpenTag + "<w:body>" + body + sectPr + "</w:body></w:document>"
        let parts: [String: String] = [
            "[Content_Types].xml": prolog + #"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#,
            "_rels/.rels": prolog + #"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
            "word/document.xml": documentXML,
            "word/_rels/document.xml.rels": prolog + #"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#,
        ]
        let archive = try Archive(accessMode: .create)
        for name in parts.keys.sorted() {
            let data = Data(parts[name]!.utf8)
            try archive.addEntry(
                with: name, type: .file, uncompressedSize: Int64(data.count), compressionMethod: .deflate
            ) { position, size in
                let start = data.startIndex.advanced(by: Int(position))
                return data.subdata(in: start..<start.advanced(by: size))
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("body-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        return url
    }

    /// `word/document.xml` as a save of `document` writes it.
    static func savedDocumentXML(_ document: WordDocument) throws -> String {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("body-out-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try DocxWriter.write(document, to: url)
        return String(decoding: try CorpusFixtureBuilder.readPart("word/document.xml", from: url), as: UTF8.self)
    }

    /// Reads a package with `body`, runs `edit`, and returns the saved XML.
    static func edited(
        body: String, sectPr: String = "<w:sectPr/>", treeBacked: Bool = false,
        _ edit: (inout WordDocument) throws -> Void
    ) throws -> String {
        let source = try makeDocx(body: body, sectPr: sectPr)
        defer { try? FileManager.default.removeItem(at: source) }
        var document = try DocxReader.read(from: source, wireTreeBackedViews: treeBacked)
        defer { document.close() }
        try edit(&document)
        return try savedDocumentXML(document)
    }
}
