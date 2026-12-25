import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// Regression coverage for PsychQuant/ooxml-swift#246.
///
/// `DocxWriter` claims every relationship of the hyperlink type
/// (`typedManagedRelationshipTypes`), and `RelationshipsOverlay.merge` drops a
/// source row of a claimed type that the typed model does not list. The reader
/// never filled `WordDocument.hyperlinkReferences`, so for a document read
/// from disk that list was empty and EVERY external hyperlink relationship of
/// the source disappeared the first time `word/_rels/document.xml.rels` was
/// rewritten, while `word/document.xml` kept its `<w:hyperlink r:id="…">`
/// elements: the saved package referenced relationships that no longer
/// existed.
///
/// Two groups of tests:
/// - "Package round trips" read a synthetic .docx, edit it through the public
///   API, save it and inspect the written parts. They need the reader's rels
///   parser and the writer's relationship merge to work at all, see
///   `requireRelationshipStack()`.
/// - "Components" exercise the same decisions without a package (the merge
///   on rels text, the model on documents built in memory) and run anywhere.
///
/// Every package below is synthetic and authored by this file.
final class Issue246SourceHyperlinkRelationshipsTests: XCTestCase {

    // MARK: - Fixture

    private let pkgNS = "http://schemas.openxmlformats.org/package/2006/relationships"
    private let rNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    private let wNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    private let stylesType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
    private let settingsType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings"
    private let fontTableType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable"
    private let webSettingsType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings"
    private let headerType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
    private let hyperlinkType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"

    private let relsPath = "word/_rels/document.xml.rels"

    /// The attribute text of the three source hyperlink rows, exactly as the
    /// fixture spells it.
    /// - `rId5`: the ordinary shape Word writes.
    /// - `rId6`: attributes in another order, and a Target whose `&`, `"` and
    ///   `'` are escaped three different ways. All of it is legal XML that the
    ///   relationship merge can read; none of it is what the writer itself
    ///   would spell.
    /// - `rId7`: no `TargetMode` at all.
    ///
    /// The tests compare attribute text, not whole tags: the merge re-emits a
    /// preserved row as `<Relationship ` + the source attribute text (which
    /// itself starts with the source's separator) + `/>`.
    private var plainRow: String {
        #"Id="rId5" Type="\#(hyperlinkType)" Target="https://example.com/plain" TargetMode="External""#
    }
    private var escapedRow: String {
        #"TargetMode="External" Target="https://example.com/q?a=1&amp;b=&quot;x&quot;&#38;c=it&apos;s" Type="\#(hyperlinkType)" Id="rId6""#
    }
    private var modelessRow: String {
        #"Id="rId7" Type="\#(hyperlinkType)" Target="appendix.docx""#
    }
    private let escapedRowURL = #"https://example.com/q?a=1&b="x"&c=it's"#

    private var sourceDocumentRels: String {
        #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="\#(pkgNS)">"#
            + #"<Relationship Id="rId1" Type="\#(stylesType)" Target="styles.xml"/>"#
            + #"<Relationship Id="rId2" Type="\#(settingsType)" Target="settings.xml"/>"#
            + #"<Relationship Id="rId3" Type="\#(fontTableType)" Target="fontTable.xml"/>"#
            + #"<Relationship Id="rId4" Type="\#(webSettingsType)" Target="webSettings.xml"/>"#
            + "<Relationship \(plainRow)/><Relationship \(escapedRow)/><Relationship \(modelessRow)/>"
            + "</Relationships>"
    }

    private func hyperlinkParagraph(_ rId: String, _ text: String) -> String {
        #"<w:p><w:hyperlink r:id="\#(rId)" w:history="1"><w:r><w:t>\#(text)</w:t></w:r></w:hyperlink></w:p>"#
    }

    private func documentXML(body: String, sectPr: String = "<w:sectPr/>") -> String {
        #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="\#(wNS)" xmlns:r="\#(rNS)"><w:body>"#
            + body + sectPr + "</w:body></w:document>"
    }

    private var defaultBody: String {
        hyperlinkParagraph("rId5", "plain") + hyperlinkParagraph("rId6", "escaped") + hyperlinkParagraph("rId7", "modeless")
            + "<w:p><w:r><w:t>tail</w:t></w:r></w:p>"
    }

    private func part(_ root: String) -> String {
        #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:\#(root) xmlns:w="\#(wNS)"/>"#
    }

    private func contentTypes(extraOverrides: String = "") -> String {
        #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#
            + #"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#
            + #"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#
            + #"<Default Extension="xml" ContentType="application/xml"/>"#
            + #"<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>"#
            + #"<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>"#
            + #"<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>"#
            + #"<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>"#
            + #"<Override PartName="/word/webSettings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"/>"#
            + extraOverrides
            + "</Types>"
    }

    private var packageRels: String {
        #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="\#(pkgNS)">"#
            + #"<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>"#
            + "</Relationships>"
    }

    private func package(
        documentXML: String? = nil, documentRels: String? = nil,
        contentTypes: String? = nil, extraParts: [String: String] = [:]
    ) throws -> Data {
        var parts: [String: String] = [
            "[Content_Types].xml": contentTypes ?? self.contentTypes(),
            "_rels/.rels": packageRels,
            relsPath: documentRels ?? sourceDocumentRels,
            "word/document.xml": documentXML ?? self.documentXML(body: defaultBody),
            "word/styles.xml": part("styles"),
            "word/settings.xml": part("settings"),
            "word/fontTable.xml": part("fonts"),
            "word/webSettings.xml": part("webSettings"),
        ]
        for (name, xml) in extraParts { parts[name] = xml }
        let archive = try Archive(accessMode: .create)
        for name in parts.keys.sorted() {
            let data = Data(parts[name]!.utf8)
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count),
                                 compressionMethod: .deflate) { position, size in
                let start = data.startIndex.advanced(by: Int(position))
                return data.subdata(in: start..<start.advanced(by: size))
            }
        }
        return try XCTUnwrap(archive.data)
    }

    /// The package round trips below can only say something about #246 where
    /// relationships can be read and merged in the first place: the reader
    /// must see the rows of a rels part, and the inspector scan the writer's
    /// merge relies on (`PackageInspector.scanRels`) must see them too. Both
    /// always hold with Darwin's Foundation. With swift-corelibs Foundation
    /// neither does (`XMLElement.attribute(forName:)` answers nil for an
    /// element in a default namespace, and `XMLParser` never reaches the
    /// inspector's scanner subclasses), so no package with relationships can
    /// be read or re-serialized there at all; the round trips are skipped
    /// then instead of failing for a reason that is not theirs. The probe
    /// asks the two parsers directly and does not depend on the fix.
    private func requireRelationshipStack() throws {
        let data = Data(sourceDocumentRels.utf8)
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i246-probe-\(UUID().uuidString).rels")
        try data.write(to: url)
        defer { try? FileManager.default.removeItem(at: url) }
        let readerRows = try DocxReader.parseRelationshipsFile(at: url).relationships.count
        let inspectorRows = PackageInspector.scanRels(data).allIds.count
        try XCTSkipUnless(readerRows == 7 && inspectorRows == 7,
                          "this Foundation cannot read relationship parts (reader sees \(readerRows) of 7 rows, inspector \(inspectorRows)); package round trips are not meaningful here")
    }

    private func read(_ data: Data) throws -> WordDocument {
        try requireRelationshipStack()
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i246-\(UUID().uuidString).docx")
        try data.write(to: url)
        defer { try? FileManager.default.removeItem(at: url) }
        return try DocxReader.read(from: url)
    }

    private struct Saved {
        var relsXML: String
        var documentXML: String
        /// Decoded `<Relationship>` declarations of the written rels part.
        var rows: [(id: String, type: String, target: String, targetMode: String?)]
        var duplicateIds: [String]
        var extra: [String: String]
    }

    /// Save and read the written parts back. `DocxWriter.write` (a real file
    /// target) rewrites only what is dirty; `DocxWriter.writeData` re-emits
    /// every typed part, the rels part included.
    private func save(_ document: WordDocument, inMemory: Bool = false, alsoReading extraPaths: [String] = []) throws -> Saved {
        let dest = FileManager.default.temporaryDirectory.appendingPathComponent("i246-out-\(UUID().uuidString).docx")
        if inMemory {
            try DocxWriter.writeData(document).write(to: dest)
        } else {
            try DocxWriter.write(document, to: dest)
        }
        defer { try? FileManager.default.removeItem(at: dest) }
        let dir = try ZipHelper.unzip(dest)
        defer { ZipHelper.cleanup(dir) }
        let relsData = try Data(contentsOf: dir.appendingPathComponent(relsPath))
        let documentData = try Data(contentsOf: dir.appendingPathComponent("word/document.xml"))
        let scan = PackageInspector.scanRels(relsData)
        XCTAssertTrue(scan.parsed, "the written rels part must be well-formed")
        var extra: [String: String] = [:]
        for path in extraPaths {
            // Absent from the written package → absent from `extra`.
            guard let data = try? Data(contentsOf: dir.appendingPathComponent(path)) else { continue }
            extra[path] = String(decoding: data, as: UTF8.self)
        }
        return Saved(
            relsXML: String(decoding: relsData, as: UTF8.self),
            documentXML: String(decoding: documentData, as: UTF8.self),
            rows: PackageInspector.scanRelsDescriptors(relsData).descriptors,
            duplicateIds: scan.duplicateIds,
            extra: extra)
    }

    /// The `r:id` of every `<w:hyperlink>` start tag in a part, in order.
    private func hyperlinkRelationshipIds(in xml: String) throws -> [String] {
        let regex = try NSRegularExpression(pattern: #"<w:hyperlink\b[^>]*?\br:id="([^"]*)""#)
        let ns = xml as NSString
        return regex.matches(in: xml, range: NSRange(location: 0, length: ns.length)).map { ns.substring(with: $0.range(at: 1)) }
    }

    /// Every `r:id` a `<w:hyperlink>` of the written `word/document.xml` uses
    /// must be declared, as a hyperlink relationship, by the written rels.
    private func assertNoDanglingHyperlinks(_ saved: Saved, file: StaticString = #filePath, line: UInt = #line) throws {
        let declared = Set(saved.rows.filter { $0.type == hyperlinkType }.map(\.id))
        for id in try hyperlinkRelationshipIds(in: saved.documentXML) {
            XCTAssertTrue(declared.contains(id),
                          "word/document.xml uses r:id=\"\(id)\" but the written rels do not declare it:\n\(saved.relsXML)",
                          file: file, line: line)
        }
        XCTAssertEqual(saved.duplicateIds, [], "no relationship id may be declared twice", file: file, line: line)
    }

    private func hyperlinkId(in document: WordDocument, text: String, file: StaticString = #filePath, line: UInt = #line) throws -> String {
        try XCTUnwrap(document.getHyperlinks().first { $0.text == text }?.id, "fixture hyperlink '\(text)' not found", file: file, line: line)
    }

    // MARK: - Package round trips: reader

    /// The root cause: the typed model must know the hyperlink relationships
    /// the source declares, with the decoded id and target.
    func testReaderFillsHyperlinkReferencesFromTheSourceRelationships() throws {
        var document = try read(package())
        defer { document.close() }

        XCTAssertEqual(document.hyperlinkReferences, [
            HyperlinkReference(relationshipId: "rId5", url: "https://example.com/plain"),
            HyperlinkReference(relationshipId: "rId6", url: escapedRowURL),
            HyperlinkReference(relationshipId: "rId7", url: "appendix.docx"),
        ], "only the hyperlink rows, in source order, with decoded targets")
        XCTAssertEqual(document.modifiedParts, [], "reading must not mark anything dirty")
    }

    // MARK: - Package round trips: the reported failure

    /// The issue's repro: read, force a rewrite of the rels part, save. The
    /// three source rows must still be there, byte for byte, in their source
    /// position, and nothing in `word/document.xml` may dangle.
    func testSourceHyperlinkRelationshipsSurviveARelsRewrite() throws {
        var document = try read(package())
        defer { document.close() }

        document.markPartDirty(relsPath)
        let saved = try save(document)

        for row in [plainRow, escapedRow, modelessRow] {
            XCTAssertTrue(saved.relsXML.contains(row), "source row lost or respelled: \(row)\n\(saved.relsXML)")
        }
        XCTAssertEqual(saved.rows.map(\.id), ["rId1", "rId2", "rId3", "rId4", "rId5", "rId6", "rId7"],
                       "untouched rows keep their source order")
        XCTAssertEqual(try hyperlinkRelationshipIds(in: saved.documentXML), ["rId5", "rId6", "rId7"])
        try assertNoDanglingHyperlinks(saved)
    }

    /// Same, when `word/document.xml` is re-emitted by the typed writer in the
    /// same save (the issue: "有沒有經過 typed 重寫都會發生").
    func testSourceHyperlinkRelationshipsSurviveWhenTheBodyIsRewrittenToo() throws {
        var document = try read(package())
        defer { document.close() }

        document.markPartDirty(relsPath)
        document.markPartDirty("word/document.xml")
        let saved = try save(document)

        for row in [plainRow, escapedRow, modelessRow] {
            XCTAssertTrue(saved.relsXML.contains(row), "source row lost or respelled: \(row)\n\(saved.relsXML)")
        }
        XCTAssertEqual(try hyperlinkRelationshipIds(in: saved.documentXML), ["rId5", "rId6", "rId7"])
        try assertNoDanglingHyperlinks(saved)
    }

    /// `writeData` rewrites the rels part on every call, so before the fix it
    /// lost the hyperlink relationships of a document nobody had edited.
    func testWriteDataOfAnUneditedDocumentKeepsTheSourceHyperlinkRelationships() throws {
        var document = try read(package())
        defer { document.close() }

        let saved = try save(document, inMemory: true)

        for row in [plainRow, escapedRow, modelessRow] {
            XCTAssertTrue(saved.relsXML.contains(row), "source row lost or respelled: \(row)\n\(saved.relsXML)")
        }
        XCTAssertEqual(saved.rows.map(\.id), ["rId1", "rId2", "rId3", "rId4", "rId5", "rId6", "rId7"])
        XCTAssertEqual(try hyperlinkRelationshipIds(in: saved.documentXML), ["rId5", "rId6", "rId7"])
        try assertNoDanglingHyperlinks(saved)
    }

    /// A source hyperlink row whose target the model did not change keeps its
    /// own `TargetMode`, including having none: the writer must not turn a
    /// row it merely carried along into an external one.
    func testUnchangedSourceRowKeepsItsOwnTargetMode() throws {
        var document = try read(package())
        defer { document.close() }

        document.markPartDirty(relsPath)
        let saved = try save(document)

        let modeless = try XCTUnwrap(saved.rows.first { $0.id == "rId7" })
        XCTAssertEqual(modeless.target, "appendix.docx")
        XCTAssertNil(modeless.targetMode, "the source row had no TargetMode")
        let escaped = try XCTUnwrap(saved.rows.first { $0.id == "rId6" })
        XCTAssertEqual(escaped.target, escapedRowURL, "decoded target unchanged")
        XCTAssertEqual(escaped.targetMode, "External")
    }

    // MARK: - Package round trips: editing a document that has source hyperlinks

    /// A new hyperlink gets an id nothing in the source rels uses (the
    /// count-based allocation answered `rId4` here before the reader fix, the
    /// webSettings row, and `rId7` with the reader fix alone), is declared
    /// with an escaped target, and the source rows stay as they were.
    func testInsertingAHyperlinkNextToSourceHyperlinksAllocatesAFreeId() throws {
        var document = try read(package())
        defer { document.close() }

        let newURL = "https://new.example/?a=1&b=<2>"
        _ = document.insertHyperlink(url: newURL, text: "added")
        let newId = try XCTUnwrap(document.hyperlinkReferences.last?.relationshipId)
        XCTAssertFalse(["rId1", "rId2", "rId3", "rId4", "rId5", "rId6", "rId7"].contains(newId),
                       "new hyperlink id \(newId) collides with a relationship of the source package")

        let saved = try save(document)

        for row in [plainRow, escapedRow, modelessRow] {
            XCTAssertTrue(saved.relsXML.contains(row), "source row lost or respelled: \(row)\n\(saved.relsXML)")
        }
        XCTAssertTrue(saved.relsXML.contains(#"Id="rId4" Type="\#(webSettingsType)" Target="webSettings.xml"/>"#),
                      "the unmanaged row must be untouched:\n\(saved.relsXML)")
        let added = try XCTUnwrap(saved.rows.first { $0.id == newId }, "the new relationship is not declared:\n\(saved.relsXML)")
        XCTAssertEqual(added.type, hyperlinkType)
        XCTAssertEqual(added.target, newURL)
        XCTAssertEqual(added.targetMode, "External")
        XCTAssertTrue(saved.relsXML.contains(#"Target="https://new.example/?a=1&amp;b=&lt;2&gt;""#),
                      "the new target must be escaped once:\n\(saved.relsXML)")
        XCTAssertEqual(try hyperlinkRelationshipIds(in: saved.documentXML), ["rId5", "rId6", "rId7", newId])
        try assertNoDanglingHyperlinks(saved)
    }

    /// Two inserts in a row must not hand out the same id either.
    func testTwoInsertedHyperlinksGetDistinctFreeIds() throws {
        var document = try read(package())
        defer { document.close() }

        _ = document.insertHyperlink(url: "https://one.example", text: "one")
        _ = document.insertHyperlink(url: "https://two.example", text: "two")
        let ids = document.hyperlinkReferences.map(\.relationshipId)
        XCTAssertEqual(Set(ids).count, 5, "ids must be unique: \(ids)")
        XCTAssertTrue(Set(ids.suffix(2)).isDisjoint(with: ["rId1", "rId2", "rId3", "rId4"]),
                      "new ids must not reuse a non-hyperlink relationship of the source: \(ids)")

        let saved = try save(document)
        XCTAssertEqual(saved.rows.filter { $0.type == hyperlinkType }.count, 5)
        try assertNoDanglingHyperlinks(saved)
    }

    /// Deleting a hyperlink that came from the file removes its relationship
    /// and its `<w:hyperlink>`, and leaves the other source rows alone.
    func testDeletingASourceHyperlinkRemovesItsRelationship() throws {
        var document = try read(package())
        defer { document.close() }

        try document.deleteHyperlink(hyperlinkId: try hyperlinkId(in: document, text: "plain"))
        XCTAssertEqual(document.hyperlinkReferences.map(\.relationshipId), ["rId6", "rId7"])

        let saved = try save(document)

        XCTAssertFalse(saved.rows.contains { $0.id == "rId5" }, "the deleted relationship is still declared:\n\(saved.relsXML)")
        XCTAssertTrue(saved.relsXML.contains(escapedRow), "untouched source row lost or respelled:\n\(saved.relsXML)")
        XCTAssertTrue(saved.relsXML.contains(modelessRow), "untouched source row lost or respelled:\n\(saved.relsXML)")
        XCTAssertEqual(try hyperlinkRelationshipIds(in: saved.documentXML), ["rId6", "rId7"])
        try assertNoDanglingHyperlinks(saved)
    }

    /// Two `<w:hyperlink>` elements may share one relationship. Deleting one
    /// of them must not take the relationship away from the other.
    func testDeletingOneOfTwoHyperlinksSharingARelationshipKeepsTheRelationship() throws {
        let body = hyperlinkParagraph("rId5", "first") + hyperlinkParagraph("rId5", "second")
        var document = try read(package(documentXML: documentXML(body: body)))
        defer { document.close() }

        try document.deleteHyperlink(hyperlinkId: try hyperlinkId(in: document, text: "first"))
        let saved = try save(document)

        XCTAssertEqual(try hyperlinkRelationshipIds(in: saved.documentXML), ["rId5"])
        XCTAssertTrue(saved.relsXML.contains(plainRow), "the relationship the remaining hyperlink uses was dropped:\n\(saved.relsXML)")
        try assertNoDanglingHyperlinks(saved)

        // The last user going away does remove it.
        try document.deleteHyperlink(hyperlinkId: try hyperlinkId(in: document, text: "second"))
        let savedAgain = try save(document)
        XCTAssertFalse(savedAgain.rows.contains { $0.id == "rId5" }, "no hyperlink uses rId5 any more:\n\(savedAgain.relsXML)")
        XCTAssertEqual(try hyperlinkRelationshipIds(in: savedAgain.documentXML), [])
    }

    /// Changing the URL of a hyperlink that came from the file rewrites that
    /// one row (same id, new escaped target, external) and no other.
    func testUpdatingASourceHyperlinkURLRewritesItsRelationship() throws {
        var document = try read(package())
        defer { document.close() }

        let newURL = "https://changed.example/?p=1&q=2"
        try document.updateHyperlink(hyperlinkId: try hyperlinkId(in: document, text: "modeless"), url: newURL)
        let saved = try save(document)

        let updated = try XCTUnwrap(saved.rows.first { $0.id == "rId7" }, "the updated relationship is gone:\n\(saved.relsXML)")
        XCTAssertEqual(updated.type, hyperlinkType)
        XCTAssertEqual(updated.target, newURL)
        XCTAssertEqual(updated.targetMode, "External", "a URL set through the API is an external target")
        XCTAssertTrue(saved.relsXML.contains(#"Target="https://changed.example/?p=1&amp;q=2""#), saved.relsXML)
        XCTAssertTrue(saved.relsXML.contains(plainRow), "untouched source row lost or respelled:\n\(saved.relsXML)")
        XCTAssertTrue(saved.relsXML.contains(escapedRow), "untouched source row lost or respelled:\n\(saved.relsXML)")
        XCTAssertEqual(saved.rows.map(\.id), ["rId1", "rId2", "rId3", "rId4", "rId5", "rId6", "rId7"])
        try assertNoDanglingHyperlinks(saved)
    }

    // MARK: - Package round trips: nothing changes for an untouched document

    /// Filling `hyperlinkReferences` must not make the writer believe the
    /// typed model has relationships the source lacks: without an edit the
    /// rels part is not rewritten at all.
    func testUntouchedDocumentKeepsItsRelsPartByteForByte() throws {
        var document = try read(package())
        defer { document.close() }

        let saved = try save(document)
        XCTAssertEqual(saved.relsXML, sourceDocumentRels)
    }

    /// An edit that has nothing to do with relationships leaves the rels part
    /// alone as well.
    func testUnrelatedBodyEditKeepsTheRelsPartByteForByte() throws {
        var document = try read(package())
        defer { document.close() }

        document.appendParagraph(Paragraph(text: "more"))
        let saved = try save(document)
        XCTAssertEqual(saved.relsXML, sourceDocumentRels)
        XCTAssertEqual(try hyperlinkRelationshipIds(in: saved.documentXML), ["rId5", "rId6", "rId7"])
        try assertNoDanglingHyperlinks(saved)
    }

    // MARK: - Package round trips: relationship ids are scoped per part

    /// A header's hyperlink lives in `header1.xml.rels` and may use the same
    /// id as a body hyperlink. Deleting the header one must not take the
    /// body's relationship out of the typed model (the "legacy document-scope
    /// reference" sweep in `deleteHyperlink` did exactly that once the
    /// reader started filling `hyperlinkReferences`).
    func testDeletingAHeaderHyperlinkKeepsTheBodyRelationshipWithTheSameId() throws {
        let headerRelsPath = "word/_rels/header1.xml.rels"
        let rels = sourceDocumentRels.replacingOccurrences(
            of: "</Relationships>",
            with: #"<Relationship Id="rId8" Type="\#(headerType)" Target="header1.xml"/></Relationships>"#)
        let header = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="\#(wNS)" xmlns:r="\#(rNS)">"#
            + hyperlinkParagraph("rId5", "header link") + "</w:hdr>"
        let headerRels = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="\#(pkgNS)">"#
            + #"<Relationship Id="rId5" Type="\#(hyperlinkType)" Target="https://header.example" TargetMode="External"/>"#
            + "</Relationships>"
        let data = try package(
            documentXML: documentXML(body: defaultBody, sectPr: #"<w:sectPr><w:headerReference w:type="default" r:id="rId8"/></w:sectPr>"#),
            documentRels: rels,
            contentTypes: contentTypes(extraOverrides: #"<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>"#),
            extraParts: ["word/header1.xml": header, headerRelsPath: headerRels])
        var document = try read(data)
        defer { document.close() }
        XCTAssertEqual(document.headers.count, 1, "fixture must carry a header")

        try document.deleteHyperlink(hyperlinkId: try hyperlinkId(in: document, text: "header link"))
        XCTAssertEqual(document.hyperlinkReferences.map(\.relationshipId), ["rId5", "rId6", "rId7"],
                       "the body's own rId5 belongs to another part's id space")

        document.markPartDirty(relsPath)
        let saved = try save(document, alsoReading: [headerRelsPath])

        XCTAssertTrue(saved.relsXML.contains(plainRow), "the body relationship was dropped:\n\(saved.relsXML)")
        XCTAssertFalse((saved.extra[headerRelsPath] ?? "").contains("https://header.example"),
                       "the header's own relationship must be gone")
        try assertNoDanglingHyperlinks(saved)
    }

    // MARK: - Components: the merge

    private func typedHyperlink(_ id: String, _ url: String) -> RelationshipDescriptor {
        // What `DocxWriter` builds for a `HyperlinkReference`: id, URL, and
        // always `External`.
        RelationshipDescriptor(id: id, type: hyperlinkType, target: url, targetMode: "External")
    }

    private func typedFixedSlots() -> [RelationshipDescriptor] {
        [RelationshipDescriptor(id: "rId1", type: stylesType, target: "styles.xml", targetMode: nil),
         RelationshipDescriptor(id: "rId2", type: settingsType, target: "settings.xml", targetMode: nil),
         RelationshipDescriptor(id: "rId3", type: fontTableType, target: "fontTable.xml", targetMode: nil)]
    }

    private var managedTypes: Set<String> { [stylesType, settingsType, fontTableType, hyperlinkType] }

    private func ids(inRelsXML xml: String) -> [String] { RelationshipsOverlay.rawIds(inRelsXML: xml) }

    /// While the typed model names the same (decoded) target, the source row
    /// goes out with its own attribute text: order, escaping, and its own
    /// `TargetMode` or lack of one.
    func testMergeKeepsASourceHyperlinkRowVerbatimWhileItsTargetIsUnchanged() {
        let typed = typedFixedSlots() + [
            typedHyperlink("rId5", "https://example.com/plain"),
            typedHyperlink("rId6", escapedRowURL),
            typedHyperlink("rId7", "appendix.docx"),
        ]
        let merged = RelationshipsOverlay(originalRelsXML: sourceDocumentRels)
            .merge(typedRels: typed, typedManagedTypes: managedTypes, targetOnlyTypes: [hyperlinkType])

        for row in [plainRow, escapedRow, modelessRow] {
            XCTAssertTrue(merged.contains(row), "source row lost or respelled: \(row)\n\(merged)")
        }
        XCTAssertFalse(merged.contains(#"Target="appendix.docx" TargetMode"#), "no TargetMode may be invented for rId7:\n\(merged)")
        XCTAssertEqual(ids(inRelsXML: merged), ["rId1", "rId2", "rId3", "rId4", "rId5", "rId6", "rId7"])
    }

    /// A changed target is the typed model's to write: same id, same place,
    /// escaped once, external.
    func testMergeRewritesASourceHyperlinkRowWhoseTargetChanged() {
        let typed = typedFixedSlots() + [
            typedHyperlink("rId5", "https://example.com/plain"),
            typedHyperlink("rId6", "https://changed.example/?p=1&q=2"),
            typedHyperlink("rId7", "appendix.docx"),
        ]
        let merged = RelationshipsOverlay(originalRelsXML: sourceDocumentRels)
            .merge(typedRels: typed, typedManagedTypes: managedTypes, targetOnlyTypes: [hyperlinkType])

        XCTAssertTrue(merged.contains(#"<Relationship Id="rId6" Type="\#(hyperlinkType)" Target="https://changed.example/?p=1&amp;q=2" TargetMode="External"/>"#), merged)
        XCTAssertFalse(merged.contains(escapedRow), "the old row must be gone:\n\(merged)")
        XCTAssertTrue(merged.contains(plainRow), merged)
        XCTAssertTrue(merged.contains(modelessRow), merged)
        XCTAssertEqual(ids(inRelsXML: merged), ["rId1", "rId2", "rId3", "rId4", "rId5", "rId6", "rId7"])
    }

    /// A source hyperlink row the typed model no longer lists is a deletion,
    /// as for every managed type; a typed hyperlink the source lacks is
    /// appended.
    func testMergeDropsADeletedHyperlinkRowAndAppendsANewOne() {
        let typed = typedFixedSlots() + [
            typedHyperlink("rId6", escapedRowURL),
            typedHyperlink("rId7", "appendix.docx"),
            typedHyperlink("rId8", "https://new.example"),
        ]
        let merged = RelationshipsOverlay(originalRelsXML: sourceDocumentRels)
            .merge(typedRels: typed, typedManagedTypes: managedTypes, targetOnlyTypes: [hyperlinkType])

        XCTAssertEqual(ids(inRelsXML: merged), ["rId1", "rId2", "rId3", "rId4", "rId6", "rId7", "rId8"])
        XCTAssertTrue(merged.contains(escapedRow), merged)
        XCTAssertTrue(merged.contains(modelessRow), merged)
        XCTAssertTrue(merged.contains(#"<Relationship Id="rId8" Type="\#(hyperlinkType)" Target="https://new.example" TargetMode="External"/>"#), merged)
    }

    /// The source row is preferred only for a row of the same type: an id the
    /// typed model now uses for something else is the typed model's row.
    func testMergeDoesNotKeepASourceRowWhoseIdNowBelongsToAnotherType() {
        let imageType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
        let typed = typedFixedSlots() + [
            RelationshipDescriptor(id: "rId5", type: imageType, target: "https://example.com/plain", targetMode: nil),
            typedHyperlink("rId6", escapedRowURL),
            typedHyperlink("rId7", "appendix.docx"),
        ]
        let merged = RelationshipsOverlay(originalRelsXML: sourceDocumentRels)
            .merge(typedRels: typed, typedManagedTypes: managedTypes.union([imageType]), targetOnlyTypes: [hyperlinkType])

        XCTAssertFalse(merged.contains(plainRow), merged)
        XCTAssertTrue(merged.contains(#"<Relationship Id="rId5" Type="\#(imageType)" Target="https://example.com/plain"/>"#), merged)
    }

    /// Without `targetOnlyTypes` the merge is what it was: a managed row the
    /// typed model still lists is rebuilt from the typed model.
    func testMergeWithoutTargetOnlyTypesStillRebuildsManagedRows() {
        let typed = typedFixedSlots() + [
            typedHyperlink("rId5", "https://example.com/plain"),
            typedHyperlink("rId6", escapedRowURL),
            typedHyperlink("rId7", "appendix.docx"),
        ]
        let merged = RelationshipsOverlay(originalRelsXML: sourceDocumentRels)
            .merge(typedRels: typed, typedManagedTypes: managedTypes)

        XCTAssertFalse(merged.contains(escapedRow), merged)
        XCTAssertTrue(merged.contains(#"<Relationship Id="rId7" Type="\#(hyperlinkType)" Target="appendix.docx" TargetMode="External"/>"#), merged)
    }

    // MARK: - Components: the model

    private func paragraph(hyperlinkId: String, relationshipId: String, text: String) -> Paragraph {
        var paragraph = Paragraph()
        paragraph.hyperlinks.append(Hyperlink.external(
            id: hyperlinkId, text: text, url: "https://example.com/plain", relationshipId: relationshipId, tooltip: nil))
        return paragraph
    }

    /// The id of a new hyperlink must avoid the ids `hyperlinkReferences`
    /// already lists, wherever they sit. The old count (`4 + number of
    /// references`) answered `rId5` here.
    func testInsertHyperlinkAvoidsTheIdsAlreadyListed() {
        var document = WordDocument()
        document.hyperlinkReferences = [HyperlinkReference(relationshipId: "rId5", url: "https://example.com/plain")]
        document.appendParagraph(paragraph(hyperlinkId: "h1", relationshipId: "rId5", text: "plain"))

        _ = document.insertHyperlink(url: "https://new.example", text: "added")

        let ids = document.hyperlinkReferences.map(\.relationshipId)
        XCTAssertEqual(ids.count, 2)
        XCTAssertEqual(Set(ids).count, 2, "the new hyperlink reused an id: \(ids)")
    }

    /// A document built from scratch keeps the numbering it always had.
    func testScratchDocumentStillNumbersItsHyperlinksFromRId4() {
        var document = WordDocument()
        _ = document.insertHyperlink(url: "https://one.example", text: "one")
        _ = document.insertHyperlink(url: "https://two.example", text: "two")
        XCTAssertEqual(document.hyperlinkReferences.map(\.relationshipId), ["rId4", "rId5"])
    }

    /// Headers and hyperlinks of a document built in memory are declared by
    /// one rels part: no id may be handed out twice, and the save (which
    /// refuses a duplicate) must go through. The written rels are read with
    /// the merge's text scan, so this runs where `requireRelationshipStack()`
    /// skips.
    private func assertHeadersAndHyperlinksSaveWithDistinctIds(
        _ document: WordDocument, file: StaticString = #filePath, line: UInt = #line
    ) throws {
        let modelIds = document.headers.map(\.id) + document.hyperlinkReferences.map(\.relationshipId)
        XCTAssertEqual(Set(modelIds).count, modelIds.count, "an id was handed out twice: \(modelIds)", file: file, line: line)

        let dest = FileManager.default.temporaryDirectory.appendingPathComponent("i246-scratch-\(UUID().uuidString).docx")
        defer { try? FileManager.default.removeItem(at: dest) }
        try DocxWriter.write(document, to: dest)
        let dir = try ZipHelper.unzip(dest)
        defer { ZipHelper.cleanup(dir) }
        let relsXML = try String(contentsOf: dir.appendingPathComponent(relsPath), encoding: .utf8)
        let written = ids(inRelsXML: relsXML)
        XCTAssertEqual(Set(written).count, written.count, "an id is declared twice:\n\(relsXML)", file: file, line: line)
        XCTAssertTrue(Set(modelIds).isSubset(of: written), "\(modelIds) are not all declared:\n\(relsXML)", file: file, line: line)
    }

    /// `addHeaderOfType` used to assign `rId(1000 + header index)` without
    /// checking it, and a new hyperlink takes the highest used id plus one:
    /// the hyperlink landed on the id the next header was about to take.
    func testHyperlinkBetweenTwoAddedHeadersDoesNotShareAnId() throws {
        var document = WordDocument()
        _ = try document.addHeaderOfType(text: "default", type: .default)
        _ = document.insertHyperlink(url: "https://example.com/between", text: "between")
        _ = try document.addHeaderOfType(text: "first", type: .first)

        XCTAssertEqual(document.headers.count, 2)
        try assertHeadersAndHyperlinksSaveWithDistinctIds(document)
    }

    /// Same, for `cloneHeaderForSection`.
    func testHyperlinkBetweenTwoClonedHeadersDoesNotShareAnId() throws {
        var document = WordDocument()
        let source = try document.addHeaderOfType(text: "default", type: .default)
        _ = try document.cloneHeaderForSection(sourceFileName: source, targetSectionIndex: 0, type: .default)
        _ = document.insertHyperlink(url: "https://example.com/between", text: "between")
        _ = try document.cloneHeaderForSection(sourceFileName: source, targetSectionIndex: 0, type: .default)

        XCTAssertEqual(document.headers.count, 3)
        try assertHeadersAndHyperlinksSaveWithDistinctIds(document)
    }

    /// Deleting one of two body hyperlinks that share a relationship keeps
    /// the relationship listed; deleting the last one removes it.
    func testDeleteHyperlinkKeepsAReferenceAnotherBodyHyperlinkStillUses() throws {
        var document = WordDocument()
        document.hyperlinkReferences = [HyperlinkReference(relationshipId: "rId5", url: "https://example.com/plain")]
        document.appendParagraph(paragraph(hyperlinkId: "h1", relationshipId: "rId5", text: "first"))
        document.appendParagraph(paragraph(hyperlinkId: "h2", relationshipId: "rId5", text: "second"))

        try document.deleteHyperlink(hyperlinkId: "h1")
        XCTAssertEqual(document.hyperlinkReferences.map(\.relationshipId), ["rId5"],
                       "h2 still points at rId5")

        try document.deleteHyperlink(hyperlinkId: "h2")
        XCTAssertEqual(document.hyperlinkReferences, [])
    }
}
