import Foundation
import XCTest
@testable import OOXMLSwift

/// Regression tests for [PsychQuant/ooxml-swift#113](https://github.com/PsychQuant/ooxml-swift/issues/113).
///
/// `<w:documentProtection>` of `word/settings.xml` had no typed model: a
/// caller could neither see whether a document was protected nor set or lift
/// protection. `WordDocument.documentProtection` now reads the element,
/// writes it at its `CT_Settings` position (after `doNotTrackFormatting`,
/// before `autoFormatOverride`), and removes it when set to `nil`. Password
/// hash attributes are carried, never computed.
final class Issue113DocumentProtectionTests: XCTestCase {

    private static let transitionalOpen =
        #"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#
    private static let strictOpen =
        #"<w:settings xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main">"#

    /// What Word writes for a read-only document protected with a password
    /// (legacy and current hash attributes side by side).
    private static let passwordProtected =
        #"<w:documentProtection w:edit="readOnly" w:enforcement="1""#
        + #" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash""#
        + #" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14""#
        + #" w:cryptSpinCount="100000" w:hash="q83vEjRWeJA=" w:salt="AAECAwQFBgc=""#
        + #" w:algorithmName="SHA-512" w:hashValue="3q2+7w==" w:saltValue="yv66vg==""#
        + #" w:spinCount="100000"/>"#

    /// A minimal .docx. `settingsXML` is the whole `<w:settings>` element;
    /// `nil` builds a package with no settings part at all.
    private func buildFixture(settingsXML: String?) throws -> URL {
        let staging = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue113-staging-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: staging, withIntermediateDirectories: true)
        defer { try? FileManager.default.removeItem(at: staging) }

        func write(_ content: String, to relativePath: String) throws {
            let url = staging.appendingPathComponent(relativePath)
            try FileManager.default.createDirectory(
                at: url.deletingLastPathComponent(), withIntermediateDirectories: true)
            try content.write(to: url, atomically: true, encoding: .utf8)
        }

        let settingsOverride = settingsXML == nil ? "" :
            #"<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>"#
        let settingsRelationship = settingsXML == nil ? "" :
            #"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>"#

        try write("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>\
            <Default Extension="xml" ContentType="application/xml"/>\
            <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>\
            \(settingsOverride)\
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
            \(settingsRelationship)\
            </Relationships>
            """, to: "word/_rels/document.xml.rels")
        try write("""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Issue 113 fixture</w:t></w:r></w:p></w:body></w:document>
            """, to: "word/document.xml")
        if let settingsXML {
            try write("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                \(settingsXML)
                """, to: "word/settings.xml")
        }

        let docxURL = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue113-\(UUID().uuidString).docx")
        try ZipHelper.zip(staging, to: docxURL)
        return docxURL
    }

    private func buildFixture(settingsChildren: String) throws -> URL {
        try buildFixture(settingsXML: Self.transitionalOpen + settingsChildren + "</w:settings>")
    }

    /// `word/settings.xml` of a package, or `nil` when it has none.
    private func settingsXML(of docx: URL) throws -> String? {
        let unzipped = try ZipHelper.unzip(docx)
        defer { ZipHelper.cleanup(unzipped) }
        let url = unzipped.appendingPathComponent("word/settings.xml")
        guard FileManager.default.fileExists(atPath: url.path) else { return nil }
        return try String(contentsOf: url, encoding: .utf8)
    }

    private func save(_ document: WordDocument) throws -> URL {
        let outURL = FileManager.default.temporaryDirectory
            .appendingPathComponent("issue113-out-\(UUID().uuidString).docx")
        try DocxWriter.write(document, to: outURL)
        return outURL
    }

    /// Saves the document and returns the serialized `word/settings.xml`.
    private func savedSettingsXML(_ document: WordDocument) throws -> String {
        let outURL = try save(document)
        defer { try? FileManager.default.removeItem(at: outURL) }
        return try XCTUnwrap(try settingsXML(of: outURL), "saved package has no word/settings.xml")
    }

    /// Element local names directly under `<w:settings>`, in output order.
    private func settingsChildNames(_ xml: String) throws -> [String] {
        let tree = try XmlTreeReader.parse(Data(xml.utf8))
        return tree.root.children.filter { $0.kind == .element }.map { $0.localName }
    }

    /// The serialized `<…documentProtection …/>` element, or `nil`.
    private func protectionElement(in xml: String) -> String? {
        guard let start = xml.range(of: "documentProtection"),
              let open = xml[..<start.lowerBound].lastIndex(of: "<"),
              let close = xml[start.upperBound...].firstIndex(of: ">") else { return nil }
        return String(xml[open...close])
    }

    private func read(_ settingsChildren: String) throws -> WordDocument {
        let fixture = try buildFixture(settingsChildren: settingsChildren)
        defer { try? FileManager.default.removeItem(at: fixture) }
        return try DocxReader.read(from: fixture)
    }

    private func read(settingsXML: String?) throws -> WordDocument {
        let fixture = try buildFixture(settingsXML: settingsXML)
        defer { try? FileManager.default.removeItem(at: fixture) }
        return try DocxReader.read(from: fixture)
    }

    // MARK: - Reader

    func testReaderReadsEachEditMode() throws {
        let modes: [(String, DocumentProtection.EditMode)] = [
            ("none", .none), ("readOnly", .readOnly), ("comments", .comments),
            ("trackedChanges", .trackedChanges), ("forms", .forms),
        ]
        for (raw, mode) in modes {
            let doc = try read(
                #"<w:documentProtection w:edit="\#(raw)" w:enforcement="1"/><w:defaultTabStop w:val="720"/>"#)
            let protection = try XCTUnwrap(doc.documentProtection, "w:edit=\"\(raw)\"")
            XCTAssertEqual(protection.edit, mode, "w:edit=\"\(raw)\"")
            XCTAssertEqual(protection.edit.rawValue, raw)
            XCTAssertTrue(protection.enforcement)
            XCTAssertFalse(protection.formatting)
            XCTAssertEqual(protection.preservedAttributes, [])
        }
    }

    func testEditModeComparesByRawValue() {
        XCTAssertEqual(DocumentProtection.EditMode(rawValue: "forms"), .forms)
        XCTAssertEqual(DocumentProtection.EditMode.unknown("forms"), .forms)
        XCTAssertEqual(DocumentProtection.EditMode(rawValue: "futureMode"), .unknown("futureMode"))
        XCTAssertNotEqual(DocumentProtection.EditMode.unknown("futureMode"), .unknown("otherMode"))
        XCTAssertNotEqual(DocumentProtection.EditMode.readOnly, DocumentProtection.EditMode.none)
    }

    func testReaderReadsEnforcementInEverySpelling() throws {
        for on in ["1", "true", "on"] {
            let doc = try read(#"<w:documentProtection w:edit="forms" w:enforcement="\#(on)"/>"#)
            XCTAssertEqual(doc.documentProtection?.enforcement, true, "w:enforcement=\"\(on)\" is on")
        }
        for off in ["0", "false", "off"] {
            let doc = try read(#"<w:documentProtection w:edit="forms" w:enforcement="\#(off)"/>"#)
            let protection = try XCTUnwrap(doc.documentProtection)
            XCTAssertFalse(protection.enforcement, "w:enforcement=\"\(off)\" is off")
            XCTAssertEqual(protection.edit, .forms, "the edit mode is still reported when not enforced")
        }
    }

    /// `CT_DocProtect` has no required attribute; each one defaults to off.
    func testReaderDefaultsForAbsentAttributes() throws {
        let doc = try read(#"<w:documentProtection/><w:defaultTabStop w:val="720"/>"#)
        XCTAssertEqual(
            doc.documentProtection,
            DocumentProtection(edit: .none, formatting: false, enforcement: false))
    }

    /// What Word writes for "limit formatting to a selection of styles".
    func testReaderReadsFormattingRestriction() throws {
        let on = try read(#"<w:documentProtection w:formatting="1" w:enforcement="1"/>"#)
        XCTAssertEqual(
            on.documentProtection,
            DocumentProtection(edit: .none, formatting: true, enforcement: true))
        let off = try read(#"<w:documentProtection w:edit="comments" w:formatting="false" w:enforcement="true"/>"#)
        XCTAssertEqual(
            off.documentProtection,
            DocumentProtection(edit: .comments, formatting: false, enforcement: true))
    }

    func testReaderReturnsNilWithoutTheElement() throws {
        let doc = try read(#"<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>"#)
        XCTAssertNil(doc.documentProtection)
    }

    func testReaderKeepsPasswordAttributesVerbatim() throws {
        let doc = try read(Self.passwordProtected + #"<w:defaultTabStop w:val="720"/>"#)
        let protection = try XCTUnwrap(doc.documentProtection)
        XCTAssertEqual(protection.edit, .readOnly)
        XCTAssertTrue(protection.enforcement)
        XCTAssertTrue(protection.hasPasswordHash)
        XCTAssertEqual(
            protection.preservedAttributes.map { "\($0.qualifiedName)=\($0.value)" },
            [
                "w:cryptProviderType=rsaAES", "w:cryptAlgorithmClass=hash",
                "w:cryptAlgorithmType=typeAny", "w:cryptAlgorithmSid=14",
                "w:cryptSpinCount=100000", "w:hash=q83vEjRWeJA=", "w:salt=AAECAwQFBgc=",
                "w:algorithmName=SHA-512", "w:hashValue=3q2+7w==", "w:saltValue=yv66vg==",
                "w:spinCount=100000",
            ])
        XCTAssertFalse(DocumentProtection(edit: .readOnly).hasPasswordHash)
    }

    /// The reader matches settings children by local name, so a Strict
    /// (ISO/IEC 29500 Strict) part reads like a Transitional one.
    func testReaderReadsStrictNamespaceSettings() throws {
        let doc = try read(settingsXML:
            Self.strictOpen
            + #"<w:documentProtection w:edit="trackedChanges" w:enforcement="true"/>"#
            + #"<w:defaultTabStop w:val="720"/></w:settings>"#)
        XCTAssertEqual(
            doc.documentProtection,
            DocumentProtection(edit: .trackedChanges, formatting: false, enforcement: true))
    }

    func testReadingDoesNotMarkSettingsDirty() throws {
        let doc = try read(Self.passwordProtected + #"<w:defaultTabStop w:val="720"/>"#)
        XCTAssertFalse(doc.modifiedPartsView.contains("word/settings.xml"))
    }

    // MARK: - Fidelity: the element is left alone unless its value changes

    /// The source spelling here (single quotes, inner whitespace) is not what
    /// the tree writer would produce, so byte equality proves the part was
    /// not rewritten.
    func testUntouchedProtectedSettingsStayByteEqual() throws {
        let fixture = try buildFixture(settingsChildren:
            "<w:zoom w:percent=\"100\"/><w:documentProtection  w:edit='forms'\n w:enforcement='1' />"
            + #"<w:defaultTabStop w:val="720"/>"#)
        defer { try? FileManager.default.removeItem(at: fixture) }
        let source = try XCTUnwrap(try settingsXML(of: fixture))

        let doc = try DocxReader.read(from: fixture)
        XCTAssertEqual(doc.documentProtection?.edit, .forms, "fixture precondition")
        XCTAssertEqual(try savedSettingsXML(doc), source)
    }

    /// open → mutate → save: an edit elsewhere in the document leaves the
    /// protected settings part byte-equal.
    func testBodyEditKeepsProtectedSettingsByteEqual() throws {
        let fixture = try buildFixture(settingsChildren:
            "<w:zoom w:percent=\"100\"/><w:documentProtection  w:edit='forms'\n w:enforcement='1' />"
            + #"<w:defaultTabStop w:val="720"/>"#)
        defer { try? FileManager.default.removeItem(at: fixture) }
        let source = try XCTUnwrap(try settingsXML(of: fixture))

        var doc = try DocxReader.read(from: fixture)
        doc.appendParagraph(Paragraph(text: "an unrelated edit"))
        XCTAssertEqual(try savedSettingsXML(doc), source)
    }

    func testAssigningTheSameValueChangesNothing() throws {
        let fixture = try buildFixture(
            settingsChildren: Self.passwordProtected + #"<w:defaultTabStop w:val="720"/>"#)
        defer { try? FileManager.default.removeItem(at: fixture) }
        let source = try XCTUnwrap(try settingsXML(of: fixture))

        var doc = try DocxReader.read(from: fixture)
        let current = doc.documentProtection
        doc.documentProtection = current
        XCTAssertFalse(doc.modifiedPartsView.contains("word/settings.xml"))
        XCTAssertEqual(try savedSettingsXML(doc), source)

        var unprotected = try read(#"<w:defaultTabStop w:val="720"/>"#)
        unprotected.documentProtection = nil
        XCTAssertFalse(unprotected.modifiedPartsView.contains("word/settings.xml"))
    }

    /// A settings rewrite for another reason (track changes, even/odd
    /// headers) keeps the element, password attributes included, exactly as
    /// Word wrote it.
    func testPasswordAttributesSurviveUnrelatedSettingsRewrite() throws {
        var doc = try read(
            #"<w:zoom w:percent="100"/>"# + Self.passwordProtected
            + #"<w:defaultTabStop w:val="720"/><w:compat/>"#)
        doc.enableTrackChanges(author: "Tester")
        doc.setEvenAndOddHeaders(true)

        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(protectionElement(in: xml), Self.passwordProtected)
        XCTAssertEqual(
            try settingsChildNames(xml),
            ["zoom", "trackRevisions", "documentProtection", "defaultTabStop", "evenAndOddHeaders", "compat"])
    }

    /// After `close()` the writer no longer overlays the source archive and
    /// rewrites every part; settings.xml still starts from the tree read
    /// earlier, and the element comes out as read.
    func testPasswordAttributesSurviveFullRewrite() throws {
        var doc = try read(
            #"<w:zoom w:percent="100"/>"# + Self.passwordProtected + #"<w:defaultTabStop w:val="720"/>"#)
        doc.close()
        XCTAssertFalse(doc.modifiedPartsView.contains("word/settings.xml"), "fixture precondition")

        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(protectionElement(in: xml), Self.passwordProtected)
        XCTAssertEqual(try settingsChildNames(xml), ["zoom", "documentProtection", "defaultTabStop"])
    }

    func testUnknownEditValueRoundTrips() throws {
        let element = #"<w:documentProtection w:edit="futureMode" w:enforcement="1"/>"#
        var doc = try read(element + #"<w:defaultTabStop w:val="720"/>"#)
        XCTAssertEqual(doc.documentProtection?.edit, .unknown("futureMode"))
        XCTAssertEqual(doc.documentProtection?.edit.rawValue, "futureMode")

        // Through a settings rewrite for another reason.
        doc.setEvenAndOddHeaders(true)
        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(protectionElement(in: xml), element)

        // Through a change to another field of the same element.
        doc.documentProtection?.enforcement = false
        XCTAssertEqual(
            protectionElement(in: try savedSettingsXML(doc)),
            #"<w:documentProtection w:edit="futureMode" w:enforcement="0"/>"#)

        // And set through the API.
        var fresh = try read(#"<w:defaultTabStop w:val="720"/>"#)
        fresh.documentProtection = DocumentProtection(edit: .unknown("futureMode"))
        XCTAssertEqual(
            protectionElement(in: try savedSettingsXML(fresh)),
            #"<w:documentProtection w:edit="futureMode" w:enforcement="1"/>"#)
    }

    /// A document without the element does not gain one when settings.xml is
    /// rewritten for another reason, nor when it is saved untouched.
    func testDocumentWithoutProtectionDoesNotGainOne() throws {
        let fixture = try buildFixture(
            settingsChildren: #"<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>"#)
        defer { try? FileManager.default.removeItem(at: fixture) }
        let source = try XCTUnwrap(try settingsXML(of: fixture))

        var doc = try DocxReader.read(from: fixture)
        XCTAssertEqual(try savedSettingsXML(doc), source)

        doc.enableTrackChanges(author: "Tester")
        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(try settingsChildNames(xml), ["zoom", "trackRevisions", "defaultTabStop"])
        XCTAssertFalse(xml.contains("documentProtection"))
    }

    // MARK: - Setting protection

    func testSetProtectionWritesElementWithoutPassword() throws {
        var doc = try read(#"<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>"#)
        doc.documentProtection = DocumentProtection(edit: .readOnly)
        XCTAssertTrue(doc.modifiedPartsView.contains("word/settings.xml"))

        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(
            protectionElement(in: xml),
            #"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#)
        XCTAssertEqual(try settingsChildNames(xml), ["zoom", "documentProtection", "defaultTabStop"])
    }

    func testSetProtectionWritesEachField() throws {
        let cases: [(DocumentProtection, String)] = [
            (DocumentProtection(edit: .comments),
             #"<w:documentProtection w:edit="comments" w:enforcement="1"/>"#),
            (DocumentProtection(edit: .trackedChanges),
             #"<w:documentProtection w:edit="trackedChanges" w:enforcement="1"/>"#),
            (DocumentProtection(edit: .forms, enforcement: false),
             #"<w:documentProtection w:edit="forms" w:enforcement="0"/>"#),
            (DocumentProtection(formatting: true),
             #"<w:documentProtection w:formatting="1" w:enforcement="1"/>"#),
            (DocumentProtection(edit: .readOnly, formatting: true),
             #"<w:documentProtection w:edit="readOnly" w:formatting="1" w:enforcement="1"/>"#),
        ]
        for (protection, expected) in cases {
            var doc = try read(#"<w:defaultTabStop w:val="720"/>"#)
            doc.documentProtection = protection
            let saved = try save(doc)
            defer { try? FileManager.default.removeItem(at: saved) }
            XCTAssertEqual(protectionElement(in: try XCTUnwrap(try settingsXML(of: saved))), expected)
            XCTAssertEqual(try DocxReader.read(from: saved).documentProtection, protection)
        }
    }

    /// `CT_Settings` is a sequence: … `revisionView`, `trackRevisions`,
    /// `doNotTrackMoves`, `doNotTrackFormatting`, `documentProtection`,
    /// `autoFormatOverride`, `styleLockTheme`, `styleLockQFSet`,
    /// `defaultTabStop` …
    func testSetProtectionLandsBetweenItsSchemaNeighbours() throws {
        var doc = try read(
            #"<w:zoom w:percent="100"/><w:revisionView w:markup="0"/><w:trackRevisions/>"#
            + #"<w:doNotTrackMoves/><w:doNotTrackFormatting/>"#
            + #"<w:autoFormatOverride/><w:styleLockTheme/><w:styleLockQFSet/>"#
            + #"<w:defaultTabStop w:val="720"/><w:compat/>"#)
        doc.documentProtection = DocumentProtection(edit: .forms)

        XCTAssertEqual(
            try settingsChildNames(try savedSettingsXML(doc)),
            ["zoom", "revisionView", "trackRevisions", "doNotTrackMoves", "doNotTrackFormatting",
             "documentProtection",
             "autoFormatOverride", "styleLockTheme", "styleLockQFSet", "defaultTabStop", "compat"])
    }

    /// Each schema neighbour alone still anchors the element correctly.
    func testSetProtectionPositionAgainstSingleNeighbours() throws {
        for predecessor in ["revisionView", "trackRevisions", "doNotTrackMoves", "doNotTrackFormatting"] {
            var doc = try read("<w:\(predecessor)/>" + #"<w:compat/>"#)
            doc.documentProtection = DocumentProtection(edit: .readOnly)
            XCTAssertEqual(
                try settingsChildNames(try savedSettingsXML(doc)),
                [predecessor, "documentProtection", "compat"], "after \(predecessor)")
        }
        for successor in ["autoFormatOverride", "styleLockTheme", "styleLockQFSet", "defaultTabStop",
                          "strictFirstAndLastChars", "listSeparator"] {
            var doc = try read(#"<w:zoom w:percent="100"/>"# + "<w:\(successor)/>")
            doc.documentProtection = DocumentProtection(edit: .readOnly)
            XCTAssertEqual(
                try settingsChildNames(try savedSettingsXML(doc)),
                ["zoom", "documentProtection", successor], "before \(successor)")
        }
    }

    /// Protection and track changes switched on in one save: both land in
    /// order whichever was set first.
    func testSetProtectionTogetherWithTrackChanges() throws {
        var doc = try read(#"<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>"#)
        doc.documentProtection = DocumentProtection(edit: .trackedChanges)
        doc.enableTrackChanges(author: "Tester")

        XCTAssertEqual(
            try settingsChildNames(try savedSettingsXML(doc)),
            ["zoom", "trackRevisions", "documentProtection", "defaultTabStop"])
    }

    /// With nothing after it in the part, the element is appended.
    func testSetProtectionAppendsWhenNoSuccessorIsPresent() throws {
        var doc = try read(#"<w:zoom w:percent="100"/><w:trackRevisions/>"#)
        doc.documentProtection = DocumentProtection(edit: .readOnly)
        XCTAssertEqual(
            try settingsChildNames(try savedSettingsXML(doc)),
            ["zoom", "trackRevisions", "documentProtection"])
    }

    func testSetProtectionOnStrictNamespaceSettings() throws {
        var doc = try read(settingsXML:
            Self.strictOpen + #"<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/></w:settings>"#)
        doc.documentProtection = DocumentProtection(edit: .comments)

        let saved = try save(doc)
        defer { try? FileManager.default.removeItem(at: saved) }
        let xml = try XCTUnwrap(try settingsXML(of: saved))
        XCTAssertTrue(xml.contains(Self.strictOpen), "the part keeps its Strict namespace")
        XCTAssertEqual(
            protectionElement(in: xml),
            #"<w:documentProtection w:edit="comments" w:enforcement="1"/>"#)
        XCTAssertEqual(try settingsChildNames(xml), ["zoom", "documentProtection", "defaultTabStop"])
        XCTAssertEqual(
            try DocxReader.read(from: saved).documentProtection, DocumentProtection(edit: .comments))
    }

    /// The new element uses the prefix the part binds to the
    /// WordprocessingML namespace, whatever it is.
    func testSetProtectionFollowsThePartsPrefix() throws {
        var doc = try read(settingsXML:
            #"<x:settings xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#
            + #"<x:zoom x:percent="100"/><x:defaultTabStop x:val="720"/></x:settings>"#)
        doc.documentProtection = DocumentProtection(edit: .forms)

        let saved = try save(doc)
        defer { try? FileManager.default.removeItem(at: saved) }
        let xml = try XCTUnwrap(try settingsXML(of: saved))
        XCTAssertEqual(
            protectionElement(in: xml),
            #"<x:documentProtection x:edit="forms" x:enforcement="1"/>"#)
        XCTAssertEqual(
            try DocxReader.read(from: saved).documentProtection, DocumentProtection(edit: .forms))
    }

    /// A root in the default namespace has no prefix, but attributes cannot
    /// use the default namespace: they take the prefix the part declares for
    /// the same namespace.
    func testSetProtectionOnDefaultNamespaceSettings() throws {
        let namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        var doc = try read(settingsXML:
            "<settings xmlns=\"\(namespace)\" xmlns:w=\"\(namespace)\">"
            + #"<zoom w:percent="100"/><defaultTabStop w:val="720"/></settings>"#)
        doc.documentProtection = DocumentProtection(edit: .readOnly)

        let saved = try save(doc)
        defer { try? FileManager.default.removeItem(at: saved) }
        let xml = try XCTUnwrap(try settingsXML(of: saved))
        XCTAssertEqual(
            protectionElement(in: xml),
            #"<documentProtection w:edit="readOnly" w:enforcement="1"/>"#)
        XCTAssertEqual(try settingsChildNames(xml), ["zoom", "documentProtection", "defaultTabStop"])
        XCTAssertEqual(
            try DocxReader.read(from: saved).documentProtection, DocumentProtection(edit: .readOnly))
    }

    // MARK: - Changing protection

    /// Changing one typed field rewrites that attribute only; the password
    /// hash and the spelling of the other attributes stay.
    func testChangingEditModeKeepsPasswordAttributes() throws {
        var doc = try read(Self.passwordProtected + #"<w:defaultTabStop w:val="720"/>"#)
        doc.documentProtection?.edit = .comments

        let saved = try save(doc)
        defer { try? FileManager.default.removeItem(at: saved) }
        XCTAssertEqual(
            protectionElement(in: try XCTUnwrap(try settingsXML(of: saved))),
            Self.passwordProtected.replacingOccurrences(of: #"w:edit="readOnly""#, with: #"w:edit="comments""#))
        let reread = try XCTUnwrap(try DocxReader.read(from: saved).documentProtection)
        XCTAssertEqual(reread.edit, .comments)
        XCTAssertTrue(reread.hasPasswordHash)
    }

    func testTurningEnforcementOffKeepsTheRest() throws {
        var doc = try read(
            #"<w:documentProtection w:edit="readOnly" w:formatting="true" w:enforcement="true" w:hash="q83vEjRWeJA="/>"#)
        doc.documentProtection?.enforcement = false
        XCTAssertEqual(
            protectionElement(in: try savedSettingsXML(doc)),
            #"<w:documentProtection w:edit="readOnly" w:formatting="true" w:enforcement="0" w:hash="q83vEjRWeJA="/>"#)
    }

    func testTurningEnforcementOnInPlace() throws {
        // Explicitly off.
        var doc = try read(#"<w:documentProtection w:edit="forms" w:enforcement="0"/><w:compat/>"#)
        doc.documentProtection?.enforcement = true
        var xml = try savedSettingsXML(doc)
        XCTAssertEqual(protectionElement(in: xml), #"<w:documentProtection w:edit="forms" w:enforcement="1"/>"#)
        XCTAssertEqual(try settingsChildNames(xml), ["documentProtection", "compat"])

        // Attribute absent: added after the typed attributes already there.
        doc = try read(#"<w:documentProtection w:edit="forms" w:hash="q83vEjRWeJA="/><w:compat/>"#)
        doc.documentProtection?.enforcement = true
        xml = try savedSettingsXML(doc)
        XCTAssertEqual(
            protectionElement(in: xml),
            #"<w:documentProtection w:edit="forms" w:enforcement="1" w:hash="q83vEjRWeJA="/>"#)
    }

    /// `.none` and "no formatting restriction" are written by leaving the
    /// attribute out, which is what their absence means.
    func testClearingEditModeAndFormattingDropsTheAttributes() throws {
        var doc = try read(#"<w:documentProtection w:edit="readOnly" w:formatting="1" w:enforcement="1"/>"#)
        doc.documentProtection?.edit = .none
        doc.documentProtection?.formatting = false
        XCTAssertEqual(
            protectionElement(in: try savedSettingsXML(doc)),
            #"<w:documentProtection w:enforcement="1"/>"#)

        doc = try read(#"<w:documentProtection w:enforcement="1" w:hash="q83vEjRWeJA="/>"#)
        doc.documentProtection?.edit = .forms
        doc.documentProtection?.formatting = true
        XCTAssertEqual(
            protectionElement(in: try savedSettingsXML(doc)),
            #"<w:documentProtection w:edit="forms" w:formatting="1" w:enforcement="1" w:hash="q83vEjRWeJA="/>"#)
    }

    /// A value built from scratch carries no password: assigning it to a
    /// password-protected document replaces the whole element.
    func testReplacingWithFreshValueDropsPasswordAttributes() throws {
        var doc = try read(Self.passwordProtected + #"<w:defaultTabStop w:val="720"/>"#)
        doc.documentProtection = DocumentProtection(edit: .forms)
        let xml = try savedSettingsXML(doc)
        XCTAssertEqual(protectionElement(in: xml), #"<w:documentProtection w:edit="forms" w:enforcement="1"/>"#)
        XCTAssertEqual(try settingsChildNames(xml), ["documentProtection", "defaultTabStop"])
    }

    // MARK: - Clearing protection

    func testClearProtectionRemovesOnlyThatElement() throws {
        var doc = try read(
            #"<w:zoom w:percent="100"/><w:trackRevisions/>"# + Self.passwordProtected
            + #"<w:defaultTabStop w:val="720"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>"#)
        XCTAssertNotNil(doc.documentProtection, "fixture precondition")
        doc.documentProtection = nil
        XCTAssertTrue(doc.modifiedPartsView.contains("word/settings.xml"))

        let saved = try save(doc)
        defer { try? FileManager.default.removeItem(at: saved) }
        let xml = try XCTUnwrap(try settingsXML(of: saved))
        XCTAssertFalse(xml.contains("documentProtection"))
        XCTAssertEqual(try settingsChildNames(xml), ["zoom", "trackRevisions", "defaultTabStop", "compat"])
        XCTAssertTrue(xml.contains(#"w:name="compatibilityMode""#))

        let reread = try DocxReader.read(from: saved)
        XCTAssertNil(reread.documentProtection)
        XCTAssertTrue(reread.isTrackChangesEnabled())
    }

    func testSetSaveReadClearRoundTrip() throws {
        var doc = try read(#"<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>"#)
        doc.documentProtection = DocumentProtection(edit: .trackedChanges, formatting: true)

        let protected = try save(doc)
        defer { try? FileManager.default.removeItem(at: protected) }
        var reread = try DocxReader.read(from: protected)
        XCTAssertEqual(
            reread.documentProtection,
            DocumentProtection(edit: .trackedChanges, formatting: true, enforcement: true))

        reread.documentProtection = nil
        let cleared = try save(reread)
        defer { try? FileManager.default.removeItem(at: cleared) }
        XCTAssertNil(try DocxReader.read(from: cleared).documentProtection)
        XCTAssertEqual(
            try settingsChildNames(try XCTUnwrap(try settingsXML(of: cleared))), ["zoom", "defaultTabStop"])
    }

    // MARK: - No settings part, scratch documents

    /// Covers the settings part itself. Whether a part the source package
    /// never had gets declared in `[Content_Types].xml` and the document
    /// relationships is the writer's overlay logic, the same for every
    /// settings mutation, and not what this issue changes.
    func testDocumentWithNoSettingsPart() throws {
        let fixture = try buildFixture(settingsXML: nil)
        defer { try? FileManager.default.removeItem(at: fixture) }

        var doc = try DocxReader.read(from: fixture)
        XCTAssertNil(doc.documentProtection)

        // Saved untouched, the package still has no settings part.
        let untouched = try save(doc)
        defer { try? FileManager.default.removeItem(at: untouched) }
        XCTAssertNil(try settingsXML(of: untouched))

        // Protecting it creates the part with the element in place.
        doc.documentProtection = DocumentProtection(edit: .readOnly)
        let protected = try save(doc)
        defer { try? FileManager.default.removeItem(at: protected) }
        let xml = try XCTUnwrap(try settingsXML(of: protected))
        XCTAssertEqual(
            protectionElement(in: xml),
            #"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#)
        let names = try settingsChildNames(xml)
        XCTAssertEqual(names.first, "documentProtection")
        XCTAssertTrue(names.contains("defaultTabStop"))

        XCTAssertEqual(
            try DocxReader.read(from: protected).documentProtection, DocumentProtection(edit: .readOnly))
    }

    func testScratchDocument() throws {
        var doc = WordDocument()
        doc.appendParagraph(Paragraph(text: "scratch"))
        XCTAssertNil(doc.documentProtection)
        XCTAssertFalse(try savedSettingsXML(doc).contains("documentProtection"))

        doc.documentProtection = DocumentProtection(edit: .forms)
        doc.enableTrackChanges(author: "Tester")
        let saved = try save(doc)
        defer { try? FileManager.default.removeItem(at: saved) }
        let xml = try XCTUnwrap(try settingsXML(of: saved))
        XCTAssertEqual(protectionElement(in: xml), #"<w:documentProtection w:edit="forms" w:enforcement="1"/>"#)
        XCTAssertEqual(
            Array(try settingsChildNames(xml).prefix(3)),
            ["trackRevisions", "documentProtection", "defaultTabStop"])
        XCTAssertEqual(
            try DocxReader.read(from: saved).documentProtection, DocumentProtection(edit: .forms))

        doc.documentProtection = nil
        XCTAssertFalse(try savedSettingsXML(doc).contains("documentProtection"))
    }
}
