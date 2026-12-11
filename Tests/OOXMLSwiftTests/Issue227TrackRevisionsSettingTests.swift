import Foundation
import XCTest
@testable import OOXMLSwift

/// Regression tests for [PsychQuant/ooxml-swift#227](https://github.com/PsychQuant/ooxml-swift/issues/227).
///
/// The track-changes setting was read and written as `<w:trackChanges/>`.
/// WordprocessingML has no such element; the setting is `<w:trackRevisions/>`
/// (ECMA-376 Part 1 §17.15.1.90). So a Word-saved document in review mode
/// read as untracked, and a document ooxml-swift "enabled track changes" on
/// opened in Word with Track Changes off.
final class Issue227TrackRevisionsSettingTests: XCTestCase {

    private static let settingsOpen =
        #"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#

    /// A minimal .docx whose `<w:settings>` holds exactly `settingsChildren`.
    private func buildFixture(settingsChildren: String) throws -> URL {
        let staging = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue227-staging-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: staging, withIntermediateDirectories: true)
        defer { try? FileManager.default.removeItem(at: staging) }

        func write(_ content: String, to relativePath: String) throws {
            let url = staging.appendingPathComponent(relativePath)
            try FileManager.default.createDirectory(
                at: url.deletingLastPathComponent(), withIntermediateDirectories: true)
            try content.write(to: url, atomically: true, encoding: .utf8)
        }

        try write("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\
            <Default Extension="xml" ContentType="application/xml"/>\
            <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>\
            <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>\
            </Types>
            """, to: "[Content_Types].xml")
        try write("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\
            <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>\
            </Relationships>
            """, to: "_rels/.rels")
        try write("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\
            <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>\
            </Relationships>
            """, to: "word/_rels/document.xml.rels")
        try write("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Issue 227 fixture</w:t></w:r></w:p></w:body></w:document>
            """, to: "word/document.xml")
        try write("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            \(Self.settingsOpen)\(settingsChildren)</w:settings>
            """, to: "word/settings.xml")

        let docxURL = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue227-\(UUID().uuidString).docx")
        try ZipHelper.zip(staging, to: docxURL)
        return docxURL
    }

    private func settingsXML(of docx: URL) throws -> String {
        let unzipped = try ZipHelper.unzip(docx)
        defer { ZipHelper.cleanup(unzipped) }
        return try String(
            contentsOf: unzipped.appendingPathComponent("word/settings.xml"), encoding: .utf8)
    }

    /// Saves the document and returns the serialized `word/settings.xml`.
    private func savedSettingsXML(_ document: WordDocument) throws -> String {
        let outURL = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue227-out-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: outURL) }
        try DocxWriter.write(document, to: outURL)
        return try settingsXML(of: outURL)
    }

    /// Element local names directly under `<w:settings>`, in output order.
    private func settingsChildNames(_ xml: String) throws -> [String] {
        let tree = try XmlTreeReader.parse(Data(xml.utf8))
        return tree.root.children.filter { $0.kind == .element }.map { $0.localName }
    }

    private func read(_ settingsChildren: String) throws -> WordDocument {
        let fixture = try buildFixture(settingsChildren: settingsChildren)
        defer { try? FileManager.default.removeItem(at: fixture) }
        return try DocxReader.read(from: fixture)
    }

    // MARK: - Reader

    /// What Word writes for a document in review mode.
    func testReaderTreatsTrackRevisionsAsEnabled() throws {
        let doc = try read(#"<w:trackRevisions/><w:defaultTabStop w:val="720"/>"#)
        XCTAssertTrue(doc.isTrackChangesEnabled())
    }

    func testReaderHonoursExplicitOffValues() throws {
        for off in ["0", "false", "off"] {
            let doc = try read(#"<w:trackRevisions w:val="\#(off)"/><w:defaultTabStop w:val="720"/>"#)
            XCTAssertFalse(doc.isTrackChangesEnabled(), "w:val=\"\(off)\" is off")
        }
        for on in ["1", "true", "on"] {
            let doc = try read(#"<w:trackRevisions w:val="\#(on)"/><w:defaultTabStop w:val="720"/>"#)
            XCTAssertTrue(doc.isTrackChangesEnabled(), "w:val=\"\(on)\" is on")
        }
    }

    func testReaderDefaultsToOffWhenNeitherElementIsPresent() throws {
        let doc = try read(#"<w:defaultTabStop w:val="720"/>"#)
        XCTAssertFalse(doc.isTrackChangesEnabled())
    }

    /// Files saved by an earlier ooxml-swift carry the legacy spelling.
    func testReaderToleratesLegacyTrackChanges() throws {
        let doc = try read(#"<w:trackChanges/><w:defaultTabStop w:val="720"/>"#)
        XCTAssertTrue(doc.isTrackChangesEnabled())
    }

    /// When both are present the WordprocessingML element decides: it is the
    /// one Word reads and writes.
    func testCanonicalElementWinsOverLegacy() throws {
        let off = try read(#"<w:trackRevisions w:val="0"/><w:trackChanges/>"#)
        XCTAssertFalse(off.isTrackChangesEnabled())
        let on = try read(#"<w:trackRevisions/><w:trackChanges w:val="0"/>"#)
        XCTAssertTrue(on.isTrackChangesEnabled())
    }

    // MARK: - Writer

    func testEnableWritesTrackRevisionsNotTrackChanges() throws {
        var doc = try read(#"<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>"#)
        doc.enableTrackChanges(author: "Tester")

        let xml = try savedSettingsXML(doc)
        XCTAssertTrue(xml.contains("<w:trackRevisions/>"))
        XCTAssertFalse(xml.contains("<w:trackChanges"), "<w:trackChanges> is not a WordprocessingML element")
        XCTAssertEqual(try settingsChildNames(xml), ["zoom", "trackRevisions", "defaultTabStop"])
    }

    func testScratchDocumentWritesTrackRevisions() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "scratch"))
        doc.enableTrackChanges(author: "Tester")

        let xml = try savedSettingsXML(doc)
        XCTAssertFalse(xml.contains("<w:trackChanges"))
        let names = try settingsChildNames(xml)
        XCTAssertEqual(names.first, "trackRevisions")
        XCTAssertTrue(names.contains("defaultTabStop"))
    }

    /// `revisionView` precedes `trackRevisions` in CT_Settings and
    /// `doNotTrackMoves` follows it directly.
    func testTrackRevisionsLandsInSchemaPosition() throws {
        var doc = try read(
            #"<w:zoom w:percent="100"/><w:revisionView w:markup="0"/>"#
            + #"<w:doNotTrackMoves/><w:defaultTabStop w:val="720"/>"#)
        doc.enableTrackChanges(author: "Tester")

        let names = try settingsChildNames(try savedSettingsXML(doc))
        XCTAssertEqual(names, ["zoom", "revisionView", "trackRevisions", "doNotTrackMoves", "defaultTabStop"])
    }

    /// The first following element here (`strictFirstAndLastChars`) was
    /// missing from the old successor table, so the flag used to land after
    /// it, before `compat`.
    func testTrackRevisionsPrecedesLessCommonSuccessors() throws {
        var doc = try read(#"<w:zoom w:percent="100"/><w:strictFirstAndLastChars/><w:compat/>"#)
        doc.enableTrackChanges(author: "Tester")

        let names = try settingsChildNames(try savedSettingsXML(doc))
        XCTAssertEqual(names, ["zoom", "trackRevisions", "strictFirstAndLastChars", "compat"])
    }

    func testEnableOnExplicitlyOffElementTurnsItOnInPlace() throws {
        var doc = try read(#"<w:trackRevisions w:val="0"/><w:defaultTabStop w:val="720"/>"#)
        XCTAssertFalse(doc.isTrackChangesEnabled(), "fixture precondition")
        doc.enableTrackChanges(author: "Tester")

        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(try settingsChildNames(xml), ["trackRevisions", "defaultTabStop"])
        let reread = try XmlTreeReader.parse(Data(xml.utf8))
        XCTAssertTrue(reread.root.settingsTrackRevisionsEnabled)
    }

    func testDisableRemovesWordAuthoredTrackRevisions() throws {
        var doc = try read(#"<w:trackRevisions/><w:defaultTabStop w:val="720"/>"#)
        XCTAssertTrue(doc.isTrackChangesEnabled(), "fixture precondition")
        doc.disableTrackChanges()

        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(try settingsChildNames(xml), ["defaultTabStop"])
    }

    /// A source `<w:trackRevisions/>` survives a save that rewrites
    /// settings.xml for another reason.
    func testOtherSettingsEditKeepsSourceTrackRevisions() throws {
        var doc = try read(#"<w:trackRevisions/><w:defaultTabStop w:val="720"/>"#)
        doc.setEvenAndOddHeaders(true)

        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(try settingsChildNames(xml), ["trackRevisions", "defaultTabStop", "evenAndOddHeaders"])
        XCTAssertTrue(xml.contains("<w:trackRevisions/>"))
    }

    // MARK: - Legacy files

    /// Rewriting settings.xml of a legacy file replaces `<w:trackChanges/>`
    /// with the element Word honours; the typed flag stays on.
    func testRewritingLegacyFileReplacesTrackChangesWithTrackRevisions() throws {
        var doc = try read(#"<w:trackChanges/><w:defaultTabStop w:val="720"/>"#)
        doc.setEvenAndOddHeaders(true)

        let xml = try savedSettingsXML(doc)
        XCTAssertFalse(xml.contains("<w:trackChanges"))
        XCTAssertEqual(try settingsChildNames(xml), ["trackRevisions", "defaultTabStop", "evenAndOddHeaders"])
    }

    func testDisableOnLegacyFileRemovesTrackChanges() throws {
        var doc = try read(#"<w:trackChanges/><w:defaultTabStop w:val="720"/>"#)
        doc.disableTrackChanges()

        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(try settingsChildNames(xml), ["defaultTabStop"])
    }

    /// A legacy file saved without touching settings is not rewritten: the
    /// part stays byte-equal, legacy element included.
    func testUntouchedLegacySettingsStayByteEqual() throws {
        let fixture = try buildFixture(settingsChildren: #"<w:trackChanges/><w:defaultTabStop w:val="720"/>"#)
        defer { try? FileManager.default.removeItem(at: fixture) }
        let source = try settingsXML(of: fixture)

        let doc = try DocxReader.read(from: fixture)
        XCTAssertEqual(try savedSettingsXML(doc), source)
    }

    func testUntouchedTrackRevisionsSettingsStayByteEqual() throws {
        let fixture = try buildFixture(settingsChildren: #"<w:trackRevisions/><w:defaultTabStop w:val="720"/>"#)
        defer { try? FileManager.default.removeItem(at: fixture) }
        let source = try settingsXML(of: fixture)

        let doc = try DocxReader.read(from: fixture)
        XCTAssertEqual(try savedSettingsXML(doc), source)
    }

    /// A file that carries both spellings keeps only the canonical one when
    /// settings.xml is rewritten.
    func testRewriteWithBothElementsKeepsOnlyTrackRevisions() throws {
        var doc = try read(#"<w:trackRevisions/><w:trackChanges/><w:defaultTabStop w:val="720"/>"#)
        XCTAssertTrue(doc.isTrackChangesEnabled(), "fixture precondition")
        doc.setEvenAndOddHeaders(true)

        let xml = try savedSettingsXML(doc)
        XCTAssertFalse(xml.contains("<w:trackChanges"))
        XCTAssertEqual(try settingsChildNames(xml), ["trackRevisions", "defaultTabStop", "evenAndOddHeaders"])
    }

    /// An explicit "off" element is dropped when settings.xml is rewritten for
    /// another reason; absent means off, so the state is the same.
    func testRewriteDropsExplicitlyOffTrackRevisions() throws {
        var doc = try read(#"<w:trackRevisions w:val="0"/><w:defaultTabStop w:val="720"/>"#)
        doc.setEvenAndOddHeaders(true)

        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(try settingsChildNames(xml), ["defaultTabStop", "evenAndOddHeaders"])
        XCTAssertFalse(try XmlTreeReader.parse(Data(xml.utf8)).root.settingsTrackRevisionsEnabled)
    }

    // MARK: - Round trip

    func testEnableSaveReadRoundTrip() throws {
        var doc = try read(#"<w:defaultTabStop w:val="720"/>"#)
        doc.enableTrackChanges(author: "Tester")

        let outURL = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue227-rt-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: outURL) }
        try DocxWriter.write(doc, to: outURL)
        XCTAssertTrue(try DocxReader.read(from: outURL).isTrackChangesEnabled())
    }
}
