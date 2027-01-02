import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#203 / #201: saving a document that was read from a
/// file registers every part this save adds, and leaves the source's own
/// registrations alone. No test here marks `[Content_Types].xml` or the
/// relationships dirty: the writer has to notice by itself.
final class Issue203NewPartRegistrationTests: XCTestCase {
    private let relBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    private let typeBase = "application/vnd.openxmlformats-officedocument.wordprocessingml."
    private let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    // MARK: - Synthetic package

    /// A two-paragraph package with the given extra parts. `overrides` and
    /// `rels` are the extra rows; styles is the only part always registered.
    private func package(
        parts extra: [String: String] = [:],
        overrides: [(part: String, type: String)] = [],
        rels: [String] = [],
        mainType: String = "document.main+xml",
        contentTypes: String? = nil
    ) throws -> URL {
        let overrideRows = overrides.map { #"<Override PartName="\#($0.part)" ContentType="\#($0.type)"/>"# }.joined()
        var parts = [
            "[Content_Types].xml": contentTypes ?? """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="\(typeBase)\(mainType)"/><Override PartName="/word/styles.xml" ContentType="\(typeBase)styles+xml"/>\(overrideRows)</Types>
            """,
            "_rels/.rels": """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="\(relBase)officeDocument" Target="word/document.xml"/></Relationships>
            """,
            "word/_rels/document.xml.rels": """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="\(relBase)styles" Target="styles.xml"/>\(rels.joined())</Relationships>
            """,
            "word/document.xml": #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="\#(w)"><w:body><w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#,
            "word/styles.xml": #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="\#(w)"/>"#,
        ]
        parts.merge(extra) { $1 }
        let archive = try Archive(accessMode: .create)
        for name in parts.keys.sorted() {
            let data = Data(parts[name]!.utf8)
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count), compressionMethod: .deflate) { position, size in
                data.subdata(in: Int(position)..<(Int(position) + size))
            }
        }
        let url = temporaryFile()
        try XCTUnwrap(archive.data).write(to: url)
        return url
    }

    private func temporaryFile() -> URL {
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("i203-\(UUID().uuidString).docx")
        addTeardownBlock { try? FileManager.default.removeItem(at: url) }
        return url
    }

    private struct Saved {
        var url: URL
        var contentTypes: String
        var rels: [(id: String, type: String, target: String, targetMode: String?)]
        var relsXML: String
        var parts: [String: String]

        /// Every declared part and every internal relationship target exists.
        var danglingReferences: [String] {
            var missing: [String] = []
            for name in ContentTypesOverlay(originalContentTypesXML: contentTypes).declaredPartNames
            where parts[String(name.dropFirst())] == nil { missing.append("Override \(name)") }
            for rel in rels where rel.targetMode != "External" {
                let path = ProfileXML.normalizedRelationshipTarget(rel.target)
                if parts[String(path.dropFirst())] == nil { missing.append("\(rel.id) -> \(path)") }
            }
            return missing
        }
        func rows(_ type: String) -> [String] { rels.filter { $0.type.hasSuffix("/" + type) }.map { "\($0.id) \($0.target)" } }
        func declares(_ part: String) -> Bool { contentTypes.contains("PartName=\"/\(part)\"") }
    }

    private func save(_ document: WordDocument) throws -> Saved {
        let url = temporaryFile()
        try DocxWriter.write(document, to: url)
        let archive = try Archive(url: url, accessMode: .read)
        var parts: [String: String] = [:]
        for entry in archive where entry.type == .file {
            var data = Data()
            _ = try archive.extract(entry) { data.append($0) }
            parts[entry.path] = String(decoding: data, as: UTF8.self)
        }
        let relsXML = try XCTUnwrap(parts["word/_rels/document.xml.rels"])
        return Saved(url: url, contentTypes: try XCTUnwrap(parts["[Content_Types].xml"]),
                     rels: PackageInspector.scanRelsDescriptors(Data(relsXML.utf8)).descriptors,
                     relsXML: relsXML, parts: parts)
    }

    private func assertRegistered(_ part: String, _ relType: String, in saved: Saved, line: UInt = #line) {
        XCTAssertNotNil(saved.parts[part], "the part is written", line: line)
        XCTAssertTrue(saved.declares(part), saved.contentTypes, line: line)
        XCTAssertEqual(saved.rows(relType).count, 1, saved.relsXML, line: line)
        XCTAssertEqual(saved.danglingReferences, [], line: line)
    }

    // MARK: - #203: the first use of a part registers it

    func testFirstCommentIsRegistered() throws {
        var document = try readAutoClosing(from: package())
        let id = try document.insertComment(text: "check", author: "Reviewer", paragraphIndex: 0)
        XCTAssertFalse(document.modifiedPartsView.contains("[Content_Types].xml"), "the writer notices by itself")
        let saved = try save(document)
        assertRegistered("word/comments.xml", "comments", in: saved)
        XCTAssertFalse(saved.declares("word/commentsExtended.xml"))

        let again = try readAutoClosing(from: saved.url)
        XCTAssertEqual(again.comments.comments.map(\.id), [id])
    }

    func testFirstResolvedCommentRegistersTheExtendedPart() throws {
        var document = try readAutoClosing(from: package())
        _ = try document.insertComment(text: "check", author: "Reviewer", paragraphIndex: 0)
        document.comments.comments[0].paraId = "0A0B0C0D"
        document.comments.comments[0].done = true
        let saved = try save(document)
        assertRegistered("word/comments.xml", "comments", in: saved)
        assertRegistered("word/commentsExtended.xml", "commentsExtended", in: saved)
    }

    func testFirstFootnoteAndEndnoteAreRegistered() throws {
        var document = try readAutoClosing(from: package())
        _ = try document.insertFootnote(text: "foot", paragraphIndex: 0)
        _ = try document.insertEndnote(text: "end", paragraphIndex: 1)
        let saved = try save(document)
        assertRegistered("word/footnotes.xml", "footnotes", in: saved)
        assertRegistered("word/endnotes.xml", "endnotes", in: saved)
    }

    func testFirstListDefinitionAndSettingsAreRegistered() throws {
        var document = try readAutoClosing(from: package())
        _ = document.numbering.createBulletList()
        document.markTypedDirty("word/numbering.xml")
        document.markTypedDirty("word/settings.xml")
        let saved = try save(document)
        assertRegistered("word/numbering.xml", "numbering", in: saved)
        assertRegistered("word/settings.xml", "settings", in: saved)
        XCTAssertFalse(saved.declares("word/fontTable.xml"), "a font table the package lacks is not declared")
    }

    func testAnEditThatAddsNoPartLeavesTheRegistrationsByteIdentical() throws {
        let source = try package()
        var document = try readAutoClosing(from: source)
        document.appendParagraph(Paragraph(text: "three"))
        let saved = try save(document)
        let before = try save(readAutoClosing(from: source))
        XCTAssertEqual(saved.contentTypes, before.contentTypes)
        XCTAssertEqual(saved.relsXML, before.relsXML)
    }

    func testASecondSaveAddsNothing() throws {
        var document = try readAutoClosing(from: package())
        _ = try document.insertComment(text: "a", author: "Reviewer", paragraphIndex: 0)
        let first = try save(document)
        _ = try document.insertComment(text: "b", author: "Reviewer", paragraphIndex: 1)
        document.markTypedDirty("word/_rels/document.xml.rels")
        let second = try save(document)
        XCTAssertEqual(second.rows("comments"), first.rows("comments"), "the relationship keeps its id")
        XCTAssertEqual(second.contentTypes, first.contentTypes)
    }

    /// An operation leaves the relationships as a tree that is written as it
    /// is; a part added through the typed API afterwards has to get into it.
    func testAFootnoteAfterARelationshipOperationIsRegistered() throws {
        var document = try readAutoClosing(from: package())
        try document.apply(operations: [.addRelationship(
            part: "word/_rels/document.xml.rels", id: "rId77", type: relBase + "hyperlink",
            target: "https://example.com/", targetMode: "External")])
        _ = try document.insertFootnote(text: "foot", paragraphIndex: 0)
        let saved = try save(document)
        assertRegistered("word/footnotes.xml", "footnotes", in: saved)
        XCTAssertEqual(saved.rows("hyperlink"), ["rId77 https://example.com/"])
    }

    /// The package finds its properties through `_rels/.rels`.
    func testFirstDocumentPropertiesAreRegisteredInThePackage() throws {
        let type = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
        let source = try package()
        for operationFirst in [false, true] {
            var document = try readAutoClosing(from: source)
            if operationFirst {
                try document.apply(operations: [.addRelationship(
                    part: "_rels/.rels", id: "rId9", type: "urn:example:other", target: "word/styles.xml", targetMode: nil)])
            }
            document.properties.title = "Title"
            document.markPartDirty("docProps/core.xml")
            let saved = try save(document)
            let rels = try XCTUnwrap(saved.parts["_rels/.rels"])
            let rows = PackageInspector.scanRelsDescriptors(Data(rels.utf8), part: "_rels/.rels").descriptors
            XCTAssertEqual(rows.filter { $0.type == type }.map(\.target), ["docProps/core.xml"], rels)
            XCTAssertEqual(Set(rows.map(\.id)).count, rows.count, rels)
            XCTAssertTrue(saved.declares("docProps/core.xml"))
            // The source's own rows are kept. (An operation on a part that was
            // not loaded starts from an empty one, which is not this test's.)
            if operationFirst { continue }
            XCTAssertEqual(rows.map(\.target), ["word/document.xml", "docProps/core.xml"], rels)

            var again = try readAutoClosing(from: saved.url)
            again.properties.title = "Other"
            again.markPartDirty("docProps/core.xml")
            XCTAssertEqual(try save(again).parts["_rels/.rels"], rels, "a registered part is not registered twice")
        }
    }

    // MARK: - A part the typed model does not list is not a deleted part

    private func notes(_ kind: String, extra: String = "") -> String {
        #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:\#(kind)s xmlns:w="\#(w)"><w:\#(kind) w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:\#(kind)>\#(extra)</w:\#(kind)s>"#
    }

    func testFirstCommentKeepsSeparatorOnlyNotesAndUnknownParts() throws {
        let header = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="\#(w)"><w:p/></w:hdr>"#
        let rows = [
            #"<Relationship Id="rId10" Type="\#(relBase)footnotes" Target="footnotes.xml"/>"#,
            #"<Relationship Id="rId11" Type="\#(relBase)endnotes" Target="/word/endnotes.xml"/>"#,
            #"<Relationship Id="rId12" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/>"#,
            #"<Relationship Id="rId13" Type="\#(relBase)header" Target="/word/header7.xml"/>"#,
            #"<Relationship Id="rId14" Type="\#(relBase)image" Target="https://example.com/a.png" TargetMode="External"/>"#,
            #"<Relationship Id="rId15" Type="\#(relBase)image" Target="/word/pics/p.png"/>"#,
        ]
        let source = try package(
            parts: ["word/footnotes.xml": notes("footnote"), "word/endnotes.xml": notes("endnote"),
                    "word/people.xml": "<people/>", "word/header7.xml": header, "word/pics/p.png": "png"],
            overrides: [("/word/footnotes.xml", typeBase + "footnotes+xml"), ("/word/endnotes.xml", typeBase + "endnotes+xml"),
                        ("/word/people.xml", typeBase + "people+xml"), ("/word/header7.xml", typeBase + "header+xml")],
            rels: rows)
        var document = try readAutoClosing(from: source)
        XCTAssertTrue(document.footnotes.footnotes.isEmpty)
        XCTAssertTrue(document.headers.isEmpty, "precondition: the reader skips a header behind an absolute target")
        _ = try document.insertComment(text: "check", author: "Reviewer", paragraphIndex: 0)
        let saved = try save(document)

        assertRegistered("word/comments.xml", "comments", in: saved)
        for row in rows {
            let attributes = row.dropFirst("<Relationship".count)
            XCTAssertTrue(saved.relsXML.contains(attributes), "\(row)\n\(saved.relsXML)")
        }
        for part in ["footnotes", "endnotes", "people", "header7"] {
            XCTAssertTrue(saved.declares("word/\(part).xml"), part)
        }
        XCTAssertEqual(saved.parts["word/footnotes.xml"], notes("footnote"))
    }

    /// The reader looks for comments and notes at fixed paths. Writing a second
    /// part would take the ones it did not read out of the document.
    func testACommentOrNoteIsRefusedWhenTheSourceKeepsThemInAnotherPart() throws {
        let comments = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="\#(w)"><w:comment w:id="0" w:author="Reviewer"><w:p><w:r><w:t>old</w:t></w:r></w:p></w:comment></w:comments>"#
        let source = try package(
            parts: ["word/comments2.xml": comments, "word/footnotes2.xml": notes("footnote")],
            overrides: [("/word/comments2.xml", typeBase + "comments+xml"), ("/word/footnotes2.xml", typeBase + "footnotes+xml")],
            rels: [#"<Relationship Id="rId5" Type="\#(relBase)comments" Target="comments2.xml"/>"#,
                   #"<Relationship Id="rId6" Type="\#(relBase)footnotes" Target="footnotes2.xml"/>"#])
        var commented = try readAutoClosing(from: source)
        _ = try commented.insertComment(text: "new", author: "Reviewer", paragraphIndex: 0)
        var noted = try readAutoClosing(from: source)
        _ = try noted.insertFootnote(text: "new", paragraphIndex: 0)
        for (document, part) in [(commented, "/word/comments2.xml"), (noted, "/word/footnotes2.xml")] {
            let output = temporaryFile()
            XCTAssertThrowsError(try DocxWriter.write(document, to: output)) { error in
                guard case WordError.invalidDocx(let message) = error else { return XCTFail("\(error)") }
                XCTAssertTrue(message.contains(part), message)
            }
            XCTAssertFalse(FileManager.default.fileExists(atPath: output.path))
        }

        var edited = try readAutoClosing(from: source)
        edited.appendParagraph(Paragraph(text: "three"))
        let saved = try save(edited)
        XCTAssertEqual(saved.rows("comments"), ["rId5 comments2.xml"])
        XCTAssertEqual(saved.parts["word/comments2.xml"], comments)
    }

    func testFirstCommentKeepsTheMainPartsContentType() throws {
        var document = try readAutoClosing(from: package(mainType: "template.main+xml"))
        _ = try document.insertComment(text: "check", author: "Reviewer", paragraphIndex: 0)
        XCTAssertTrue(try save(document).contentTypes.contains(typeBase + "template.main+xml"))
    }

    func testSingleQuotedContentTypesSurviveTheFirstComment() throws {
        let contentTypes = """
        <?xml version='1.0' encoding='UTF-8' standalone='yes'?>
        <Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Override PartName='/word/document.xml' ContentType='\(typeBase)document.main+xml'/><Override PartName='/word/styles.xml' ContentType='\(typeBase)styles+xml'/></Types>
        """
        var document = try readAutoClosing(from: package(contentTypes: contentTypes))
        _ = try document.insertComment(text: "check", author: "Reviewer", paragraphIndex: 0)
        let saved = try save(document)
        XCTAssertTrue(saved.contentTypes.contains(#"Extension="rels""#), saved.contentTypes)
        assertRegistered("word/comments.xml", "comments", in: saved)
    }

    // MARK: - Deletions still take effect

    func testDeletingTheLastEntriesEmptiesTheParts() throws {
        var document = try readAutoClosing(from: package())
        let comment = try document.insertComment(text: "gone-comment", author: "Reviewer", paragraphIndex: 0)
        let footnote = try document.insertFootnote(text: "gone-note", paragraphIndex: 0)
        var reopened = try readAutoClosing(from: save(document).url)
        try reopened.deleteComment(commentId: comment)
        try reopened.deleteFootnote(footnoteId: footnote)
        let saved = try save(reopened)
        XCTAssertFalse(try XCTUnwrap(saved.parts["word/comments.xml"]).contains("gone-comment"))
        XCTAssertFalse(try XCTUnwrap(saved.parts["word/footnotes.xml"]).contains("gone-note"))
        XCTAssertTrue(try XCTUnwrap(saved.parts["word/footnotes.xml"]).contains("w:separator"))
        XCTAssertEqual(saved.danglingReferences, [])
    }

    func testReopeningTheLastResolvedCommentReachesTheFile() throws {
        var document = try readAutoClosing(from: package())
        _ = try document.insertComment(text: "check", author: "Reviewer", paragraphIndex: 0)
        document.comments.comments[0].paraId = "0A0B0C0D"
        document.comments.comments[0].done = true
        let resolved = try save(document)
        XCTAssertTrue(try XCTUnwrap(resolved.parts["word/commentsExtended.xml"]).contains(#"w15:done="1""#))

        for part in ["word/comments.xml", "word/commentsExtended.xml"] {
            var reopened = try readAutoClosing(from: resolved.url)
            let id = try XCTUnwrap(reopened.comments.comments.first?.id)
            reopened.comments.markAsDone(id, done: false)
            reopened.markPartDirty(part)
            let saved = try save(reopened)
            XCTAssertFalse(try XCTUnwrap(saved.parts["word/commentsExtended.xml"]).contains(#"w15:done="1""#), part)
            XCTAssertEqual(try readAutoClosing(from: saved.url).comments.comments.map(\.done), [false], part)
            XCTAssertEqual(saved.danglingReferences, [], part)
        }

        var emptied = try readAutoClosing(from: resolved.url)
        try emptied.deleteComment(commentId: try XCTUnwrap(emptied.comments.comments.first?.id))
        XCTAssertFalse(try XCTUnwrap(save(emptied).parts["word/commentsExtended.xml"]).contains("0A0B0C0D"))
    }

    /// Entries without a state are the source's own and stay as they are.
    func testAPlainExtendedPartIsKeptAsItIs() throws {
        let extended = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="0A0B0C0D" w15:done="0"/></w15:commentsEx>"#
        let comments = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="\#(w)" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:comment w:id="0" w:author="Reviewer"><w:p w14:paraId="0A0B0C0D"><w:r><w:t>old</w:t></w:r></w:p></w:comment></w:comments>"#
        var document = try readAutoClosing(from: package(
            parts: ["word/comments.xml": comments, "word/commentsExtended.xml": extended],
            overrides: [("/word/comments.xml", typeBase + "comments+xml"), ("/word/commentsExtended.xml", typeBase + "commentsExtended+xml")],
            rels: [#"<Relationship Id="rId5" Type="\#(relBase)comments" Target="comments.xml"/>"#,
                   #"<Relationship Id="rId6" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>"#]))
        try document.updateComment(commentId: 0, text: "new")
        XCTAssertEqual(try save(document).parts["word/commentsExtended.xml"], extended)
    }

    func testARemovedHeaderLosesItsRegistration() throws {
        var document = try readAutoClosing(from: package())
        let header = document.addHeader(text: "top")
        var reopened = try readAutoClosing(from: save(document).url)
        XCTAssertEqual(reopened.headers.count, 1)
        reopened.headers.removeAll()
        reopened.markPartDirty("[Content_Types].xml")
        reopened.markPartDirty("word/_rels/document.xml.rels")
        let saved = try save(reopened)
        XCTAssertFalse(saved.declares("word/\(header.fileName)"))
        XCTAssertEqual(saved.rows("header"), [])
    }

    // MARK: - #201: two relationships of one type

    func testASecondSettingsRelationshipIsKept() throws {
        let settings = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="\#(w)"/>"#
        var document = try readAutoClosing(from: package(
            parts: ["word/settings.xml": settings, "word/settings2.xml": settings],
            overrides: [("/word/settings.xml", typeBase + "settings+xml"), ("/word/settings2.xml", typeBase + "settings+xml")],
            rels: [#"<Relationship Id="rId5" Type="\#(relBase)settings" Target="settings.xml"/>"#,
                   #"<Relationship Id="rId6" Type="\#(relBase)settings" Target="settings2.xml"/>"#]))
        _ = try document.insertComment(text: "check", author: "Reviewer", paragraphIndex: 0)
        let saved = try save(document)
        XCTAssertEqual(saved.rows("settings"), ["rId5 settings.xml", "rId6 settings2.xml"])
        XCTAssertTrue(saved.declares("word/settings2.xml"))
        XCTAssertEqual(saved.danglingReferences, [])
    }

    /// Two styles parts are a package the relationship gate refuses
    /// (PsychQuant/macdoc#196). The dropped second row used to hide the
    /// malformation from the gate.
    func testTwoStylesPartsAreRefusedByNameInsteadOfLosingOne() throws {
        let styles = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="\#(w)"/>"#
        var document = try readAutoClosing(from: package(
            parts: ["word/styles2.xml": styles],
            overrides: [("/word/styles2.xml", typeBase + "styles+xml")],
            rels: [#"<Relationship Id="rId6" Type="\#(relBase)styles" Target="styles2.xml"/>"#]))
        _ = try document.insertComment(text: "check", author: "Reviewer", paragraphIndex: 0)
        let output = temporaryFile()
        XCTAssertThrowsError(try DocxWriter.write(document, to: output)) { error in
            XCTAssertEqual(error as? DocumentFormattingProfileError, .duplicateRelationship("styles"))
        }
        XCTAssertFalse(FileManager.default.fileExists(atPath: output.path))
    }
}
