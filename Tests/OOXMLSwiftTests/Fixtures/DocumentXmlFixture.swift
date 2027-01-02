import Foundation
import ZIPFoundation
@testable import OOXMLSwift

/// A minimal package around a synthetic `word/document.xml` body.
enum DocumentXmlFixture {

    static let namespaces = #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#
        + #" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#

    static func write(_ body: String, rootAttributes: String = namespaces) throws -> URL {
        let header = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#
        let relationships = "http://schemas.openxmlformats.org/package/2006/relationships"
        let parts: [(String, String)] = [
            ("[Content_Types].xml", #"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#),
            ("_rels/.rels", #"<Relationships xmlns="\#(relationships)"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#),
            ("word/document.xml", "<w:document \(rootAttributes)><w:body>\(body)</w:body></w:document>"),
            ("word/_rels/document.xml.rels", #"<Relationships xmlns="\#(relationships)"></Relationships>"#),
        ]
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("fixture-\(UUID().uuidString).docx")
        let archive = try Archive(url: url, accessMode: .create)
        for (name, xml) in parts {
            let data = Data((header + "\r\n" + xml).utf8)
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count)) { position, size in
                data.subdata(in: Int(position)..<(Int(position) + size))
            }
        }
        return url
    }

    /// `word/document.xml` of the document as saved.
    static func documentXML(of document: WordDocument) throws -> String {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("saved-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: url) }
        try DocxWriter.write(document, to: url)
        let archive = try Archive(url: url, accessMode: .read)
        guard let entry = archive["word/document.xml"] else { throw CocoaError(.fileNoSuchFile) }
        var data = Data()
        _ = try archive.extract(entry) { data.append($0) }
        return String(decoding: data, as: UTF8.self)
    }
}
