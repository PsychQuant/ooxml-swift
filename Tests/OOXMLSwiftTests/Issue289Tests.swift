import XCTest
@testable import OOXMLSwift

/// Where Foundation on Linux does less than on macOS (#289). Both platforms
/// have to give these results.
final class Issue289Tests: XCTestCase {

    func testReplacingAFileKeepsItsPermissions() throws {
        let manager = FileManager.default
        let folder = manager.temporaryDirectory.appendingPathComponent("issue289-\(UUID().uuidString)")
        try manager.createDirectory(at: folder, withIntermediateDirectories: true)
        defer { try? manager.removeItem(at: folder) }
        let target = folder.appendingPathComponent("a.docx")

        for mode in [0o600, 0o640, 0o664] {
            try DocxWriter.write(WordDocument(), to: target)
            try manager.setAttributes([.posixPermissions: mode], ofItemAtPath: target.path)
            var changed = WordDocument()
            changed.appendParagraph(Paragraph(text: "\(mode)"))
            try DocxWriter.write(changed, to: target)
            XCTAssertEqual(try manager.attributesOfItem(atPath: target.path)[.posixPermissions] as? Int, mode)
            XCTAssertEqual(try DocxReader.read(from: target).getText(), "\(mode)")
        }
        XCTAssertEqual(try manager.contentsOfDirectory(atPath: folder.path), ["a.docx"])
    }

    /// Content that is not well-formed is left alone, not repaired.
    func testReplacingTextInBrokenContentChangesNothing() throws {
        for text in ["find & more", "find &nbsp; more", "find < more"] {
            let xml = "<w:r><w:t>\(text)</w:t></w:r>"
            let result = try TextReplacementEngine.replaceInContentXML(xml, find: "find", with: "x")
            XCTAssertEqual(result.xml, xml)
            XCTAssertEqual(result.replacements, 0)
            XCTAssertEqual(TextReplacementEngine.flatTextOfContentXML(xml), "")
        }
        let valid = "<w:r><w:t>find &amp; more</w:t></w:r>"
        XCTAssertEqual(try TextReplacementEngine.replaceInContentXML(valid, find: "find", with: "x").xml,
                       "<w:r><w:t>x &amp; more</w:t></w:r>")
        XCTAssertEqual(TextReplacementEngine.flatTextOfContentXML(valid), "find & more")
    }
}
