import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#226 (direction 3) and #98 (candidate 2): whatever
/// operation edits one block, every other block and every other part of the
/// package is saved byte for byte. A new operation that writes more than it
/// changed is caught by adding one line here.
final class Issue226UntouchedBlocksTests: XCTestCase {

    /// Each holds something the typed model does not write the way the source
    /// did: attribute order, attributes and elements it has no field for,
    /// whitespace without `xml:space`.
    private let kept = [
        #"<w:p w:rsidR="00AA00AA" w14:paraId="0A000001" w:vendor="v"><w:pPr><w:kinsoku w:val="0"/><w:ind w:right="10" w:left="20" w:firstLineChars="100"/></w:pPr><w:r><w:rPr><w:sz w:val="21"/><w:b/></w:rPr><w:t>原文甲</w:t></w:r><w:r><w:t> </w:t></w:r></w:p>"#,
        #"<w:tbl><w:tblPr><w:tblLook w:val="04A0"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="1234"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>原文乙</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        #"<w:sdt><w:sdtPr><w:id w:val="5"/><w:vendor/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>原文丙</w:t></w:r></w:p></w:sdtContent></w:sdt>"#,
        #"<w:p><w:pPr><w:sectPr><w:pgSz w:h="100" w:w="200"/></w:sectPr></w:pPr></w:p>"#,
    ]
    private let sectPr = #"<w:sectPr w:rsidR="00AA00AA"><w:pgSz w:h="15840" w:w="12240"/></w:sectPr>"#

    private var body: String {
        #"<w:p w14:paraId="0B000001"><w:r><w:t>目標</w:t></w:r></w:p>"#
            + "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>目標格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
            + kept.joined() + #"<w:p w14:paraId="0B000002"><w:r><w:t>末</w:t></w:r></w:p>"#
    }

    private typealias Edit = (inout WordDocument) throws -> Void

    private let edits: [(String, Edit)] = [
        ("appendParagraph", { $0.appendParagraph(Paragraph(text: "新")) }),
        ("insertParagraph", { $0.insertParagraph(Paragraph(text: "新"), at: 0) }),
        ("updateParagraph", { try $0.updateParagraph(at: 0, text: "新") }),
        ("deleteParagraph", { try $0.deleteParagraph(at: 0) }),
        ("replaceText", { _ = try $0.replaceText(find: "目標", with: "新") }),
        ("formatParagraph", { try $0.formatParagraph(at: 0, with: RunProperties(bold: true)) }),
        ("applyStyle", { try $0.applyStyle(at: 0, style: "Title") }),
        ("setParagraphFormat", { document in
            var properties = ParagraphProperties()
            properties.alignment = .center
            try document.setParagraphFormat(at: 0, properties: properties)
        }),
        ("setCharacterSpacing", { try $0.setCharacterSpacing(at: 0, spacing: 20) }),
        ("appendTable", { $0.appendTable(Table(rowCount: 1, columnCount: 1)) }),
        ("insertTable", { $0.insertTable(Table(rowCount: 1, columnCount: 1), at: 1) }),
        ("updateCell", { try $0.updateCell(tableIndex: 0, row: 0, col: 0, text: "新") }),
        ("setTableIndent", { try $0.setTableIndent(tableIndex: 0, value: 100) }),
        ("deleteTable", { try $0.deleteTable(at: 0) }),
        ("insertBulletList", { _ = $0.insertBulletList(items: ["新"], at: 0) }),
        ("insertHyperlink", { _ = $0.insertHyperlink(url: "https://example.com", text: "新", at: 0) }),
        ("insertBookmark", { _ = try $0.insertBookmark(name: "mark", at: 0) }),
        ("insertComment", { _ = try $0.insertComment(text: "新", author: "T", paragraphIndex: 0) }),
        ("insertFootnote", { _ = try $0.insertFootnote(text: "新", paragraphIndex: 0) }),
        ("insertEndnote", { _ = try $0.insertEndnote(text: "新", paragraphIndex: 0) }),
        ("insertTableOfContents", { $0.insertTableOfContents(at: 0) }),
        ("insertTextAsRevision", { document in
            document.enableTrackChanges(author: "T")
            _ = try document.insertTextAsRevision(text: "新", atParagraph: 0, position: 1)
        }),
        ("insertEquation", { try $0.insertEquation(at: .paragraphIndex(0), latex: "x", displayMode: true) }),
        ("addStyle", { try $0.addStyle(Style(id: "New", name: "New", type: .paragraph)) }),
        ("setParagraphText", { try $0.setParagraphText(id: ElementID(rawString: "w14:paraId=0B000001"), "新") }),
    ]

    func testEveryOperationKeepsTheBlocksItDoesNotEdit() throws {
        for treeBacked in [false, true] {
            for (name, edit) in edits {
                let label = "\(name), tree-backed: \(treeBacked)"
                let xml = try BodyFixture.edited(body: body, sectPr: sectPr, treeBacked: treeBacked, edit)
                for block in kept { XCTAssertTrue(xml.contains(block), "\(label) rewrote \(block)\nin \(xml)") }
                XCTAssertTrue(xml.contains(sectPr), "\(label) rewrote the section properties in \(xml)")
            }
        }
    }

    /// Two edits in one session, so that the second starts from what the first left.
    func testASecondOperationKeepsThemToo() throws {
        for (name, edit) in edits where name != "deleteParagraph" {
            for (after, second) in edits where ["updateCell", "appendParagraph", "setParagraphText"].contains(after) && name != "deleteTable" {
                let xml = try BodyFixture.edited(body: body, sectPr: sectPr) { document in
                    try edit(&document)
                    // An inserted block moves the targets; these three do not depend on one.
                    if after == "updateCell", name.hasSuffix("Table") { return }
                    try second(&document)
                }
                for block in kept { XCTAssertTrue(xml.contains(block), "\(after) after \(name) rewrote \(block)\nin \(xml)") }
            }
        }
    }

    /// The other parts of the package: unknown ones, and known ones the edit
    /// has nothing to do with.
    func testAnEditKeepsTheOtherPartsOfThePackage() throws {
        let others = [
            "customXml/item1.xml": "<?xml version='1.0'?>\n<a  b = '1'/>",
            "word/theme/theme1.xml": #"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="x"  />"#,
            "word/settings.xml": #"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:vendor  w:val='1'/></w:settings>"#,
            "word/media/image9.png": "not really a picture",
        ]
        let source = try BodyFixture.makeDocx(body: body, sectPr: sectPr)
        defer { try? FileManager.default.removeItem(at: source) }
        do {
            let archive = try Archive(url: source, accessMode: .update)
            for (path, content) in others {
                let data = Data(content.utf8)
                try archive.addEntry(with: path, type: .file, uncompressedSize: Int64(data.count)) { position, size in
                    data.subdata(in: Int(position)..<Int(position) + size)
                }
            }
        }
        var document = try readAutoClosing(from: source)
        try document.updateParagraph(at: 0, text: "新")
        let saved = FileManager.default.temporaryDirectory.appendingPathComponent("i226-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: saved) }
        try DocxWriter.write(document, to: saved)
        let before = try entries(of: source)
        var after = try entries(of: saved)
        XCTAssertNotEqual(after["word/document.xml"], before["word/document.xml"])
        after["word/document.xml"] = before["word/document.xml"]
        for (path, bytes) in before { XCTAssertEqual(after[path], bytes, "\(path) was changed") }
    }

    private func entries(of url: URL) throws -> [String: Data] {
        var result: [String: Data] = [:]
        let archive = try Archive(url: url, accessMode: .read)
        for entry in archive {
            var data = Data()
            _ = try archive.extract(entry) { data.append($0) }
            result[entry.path] = data
        }
        return result
    }
}
