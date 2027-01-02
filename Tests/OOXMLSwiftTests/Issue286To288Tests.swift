// Issue286To288Tests.swift
// PsychQuant/ooxml-swift#286 — `EditError.localizedDescription` says why.
// PsychQuant/ooxml-swift#287 — a run with only `fontName`, appended to a
// document read from disk, keeps the font on the complex-script axis too.
// PsychQuant/ooxml-swift#288 — applying a batch of operations copies each part
// once and does not search the whole document for every paragraph.

import XCTest
@testable import OOXMLSwift

final class Issue286To288Tests: XCTestCase {

    // MARK: - Helpers

    private static let documentPart = "word/document.xml"

    private func document(_ body: String) throws -> WordDocument {
        let xml = #"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"# + "\n"
            + #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">"#
            + "<w:body>\(body)</w:body></w:document>"
        var doc = WordDocument()
        doc.xmlTrees[Self.documentPart] = try XmlTreeReader.parse(Data(xml.utf8))
        return doc
    }

    private func xml(_ doc: WordDocument) throws -> String {
        let tree = try XCTUnwrap(doc.xmlTrees[Self.documentPart])
        return String(decoding: try XmlTreeWriter.serialize(tree), as: UTF8.self)
    }

    private func body(_ doc: WordDocument) throws -> String {
        let all = try xml(doc)
        let start = try XCTUnwrap(all.range(of: "<w:body>")).upperBound
        let end = try XCTUnwrap(all.range(of: "</w:body>")).lowerBound
        return String(all[start..<end])
    }

    private func id(_ paraId: String) -> ElementID { ElementID(rawString: "w14:paraId=\(paraId)") }

    private func paraId(_ number: Int) -> String { String(format: "%08X", number + 1) }

    /// #297: the same id in a header and in the document: the document's is changed,
    /// every time. A dictionary's order differs from one instance to the next.
    func testAnIDInSeveralPartsMeansTheMainDocument() throws {
        let paragraph = #"<w:p w14:paraId="0000000A"><w:r><w:t>old</w:t></w:r></w:p>"#
        let namespaces = #"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
        for _ in 0..<20 {
            var doc = try document(paragraph)
            for number in 1...6 {
                doc.xmlTrees["word/header\(number).xml"] = try XmlTreeReader.parse(
                    Data("<w:hdr \(namespaces)>\(paragraph)</w:hdr>".utf8))
            }
            try doc.apply(operations: [.setRuns(target: id("0000000A"), runs: [RunPayload(text: "new")])])
            XCTAssertTrue(try body(doc).contains("new"))
            for number in 1...6 {
                let header = try XCTUnwrap(doc.xmlTrees["word/header\(number).xml"])
                XCTAssertFalse(String(decoding: try XmlTreeWriter.serialize(header), as: UTF8.self).contains("new"))
            }
        }
    }

    // MARK: - #286

    func testEveryEditErrorDescribesWhatItCarries() {
        let cases: [(EditError, [String])] = [
            (.pathNotFound(id("0000000A")), ["w14:paraId=0000000A"]),
            (.preserveViolation(part: "word/styles.xml", expected: "aa", actual: "bb"),
             ["word/styles.xml", "aa", "bb"]),
            (.unsupportedOperation("no such thing"), ["no such thing"]),
            (.notImplemented("not yet"), ["not yet"]),
            (.operationLogFailure(underlying: "op_id 7, line 12: missing"), ["op_id 7, line 12: missing"]),
        ]
        for (error, parts) in cases {
            // Through `Error`, as a caller that catches anything sees it.
            let text = (error as Error).localizedDescription
            for part in parts {
                XCTAssertTrue(text.contains(part), "\(error): \(text)")
            }
        }
    }

    func testAFailedOperationNamesItsTargetInTheDescription() throws {
        var doc = try document(#"<w:p w14:paraId="00000001"/>"#)
        XCTAssertThrowsError(try doc.apply(operations: [
            .setRuns(target: id("0000000F"), runs: [RunPayload(text: "x")]),
        ])) { error in
            XCTAssertTrue(error.localizedDescription.contains("0000000F"), error.localizedDescription)
        }
    }

    // MARK: - #287

    /// The four axes, in the order this path has always written the first three.
    func testFontNameReachesAllFourAxesOnTheOperationPath() throws {
        var doc = try document(#"<w:p w14:paraId="00000001"/>"#)
        var run = Run(text: "font")
        run.properties.fontName = "Arial"
        doc.appendParagraph(Paragraph(runs: [run]))
        XCTAssertEqual(doc.operationLog.entries.count, 2, "precondition: the operation path was taken")
        let written = try body(doc)
        XCTAssertTrue(
            written.contains(#"<w:rFonts w:ascii="Arial" w:eastAsia="Arial" w:hAnsi="Arial" w:cs="Arial"/>"#),
            written)
        // The typed writer sets the same four attributes to the same font.
        let typed = run.toXML()
        for axis in ["ascii", "eastAsia", "hAnsi", "cs"] {
            XCTAssertTrue(typed.contains("w:\(axis)=\"Arial\""), typed)
        }
    }

    /// `rFonts` says which axes are set; the font name does not fill in `w:cs`.
    func testRFontsWithoutAComplexScriptFontGetsNone() throws {
        var doc = try document(#"<w:p w14:paraId="00000001"/>"#)
        var run = Run(text: "font")
        run.properties.fontName = "Arial"
        run.properties.rFonts = RFontsProperties(ascii: "Arial", hAnsi: "Arial", eastAsia: "PMingLiU")
        doc.appendParagraph(Paragraph(runs: [run]))
        XCTAssertEqual(doc.operationLog.entries.count, 2, "precondition: the operation path was taken")
        let written = try body(doc)
        XCTAssertTrue(written.contains("<w:rFonts "), written)
        XCTAssertFalse(written.contains("w:cs="), written)
    }

    // MARK: - #288, same result

    /// One batch against one operation per call. Every call starts without an
    /// index, so the second form is what a search per operation gives.
    private func assertSameAsOneByOne(_ body: String, _ operations: [OOXMLSwift.Operation],
                                      file: StaticString = #filePath, line: UInt = #line) throws {
        let start = try document(body)
        let ids = operations.indices.map {
            UUID(uuidString: String(format: "00000000-0000-0000-0000-%012X", $0 + 1))!
        }
        var batch = start
        try batch.apply(operations: operations, opIDs: ids)
        var single = start
        for (operation, opID) in zip(operations, ids) {
            try single.apply(operations: [operation], opIDs: [opID])
        }
        XCTAssertEqual(try xml(batch), try xml(single), file: file, line: line)
        XCTAssertNotEqual(try xml(batch), try xml(start), "the operations did nothing", file: file, line: line)
    }

    func testABatchGivesWhatTheSameOperationsGiveOneByOne() throws {
        let box = #"<w:r><w:pict><w:txbxContent><w:p w14:paraId="0000000B"><w:r><w:t>in</w:t></w:r></w:p></w:txbxContent></w:pict></w:r>"#
        let source = #"<w:p w14:paraId="0000000A">"# + box + "</w:p>"
            + #"<w:p w14:paraId="0000000C"><w:r><w:t>c</w:t></w:r></w:p>"#
            + #"<w:p w14:paraId="0000000C"><w:r><w:t>second c</w:t></w:r></w:p>"#
            + "<w:sectPr/>"
        try assertSameAsOneByOne(source, [
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "00000001")),
            .setRuns(target: id("00000001"), runs: [RunPayload(text: "one", bold: true)]),
            // Two paragraphs carry this id: the first is the one that changes.
            .setRuns(target: id("0000000C"), runs: [RunPayload(text: "first of two")]),
            .setRuns(target: id("0000000B"), runs: [RunPayload(text: "box")]),
            .appendTable(in: nil, table: TablePayload(rows: 1, columns: 1, cells: [["cell"]])),
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "no id")),
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: "00000002")),
            .setRuns(target: id("00000002"), runs: [RunPayload(text: "two")]),
            // The same id once more: from here the first one counts.
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "again", paraId: "00000001")),
            .setRuns(target: id("00000001"), runs: [RunPayload(text: "one, changed")]),
            .insertParagraphAfter(after: id("00000001"),
                                  paragraph: ParagraphPayload(text: "", paraId: "00000003")),
            .setRuns(target: id("00000003"), runs: [RunPayload(text: "three")]),
        ])
    }

    /// Two elements carry an id, one goes, a third comes: the second is the
    /// first now, not the one that was added.
    func testAnIDThatWasSharedStaysOneToSearchFor() throws {
        let box = #"<w:r><w:pict><w:txbxContent><w:p w14:paraId="0000000B"/></w:txbxContent></w:pict></w:r>"#
        try assertSameAsOneByOne(#"<w:p w14:paraId="0000000A">"# + box + "</w:p>"
            + #"<w:p w14:paraId="0000000B"><w:r><w:t>second</w:t></w:r></w:p><w:p w14:paraId="0000000C"/>"#, [
            .setRuns(target: id("0000000C"), runs: [RunPayload(text: "c")]),
            .setRuns(target: id("0000000C"), runs: [RunPayload(text: "c again")]),
            .setRuns(target: id("0000000A"), runs: [RunPayload(text: "a")]),
            .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "third", paraId: "0000000B")),
            .setRuns(target: id("0000000B"), runs: [RunPayload(text: "changed")]),
        ])
    }

    /// Replacing a paragraph's content takes the text box in it away.
    func testAnIDInReplacedContentIsNoLongerFound() throws {
        let box = #"<w:r><w:pict><w:txbxContent><w:p w14:paraId="0000000B"/></w:txbxContent></w:pict></w:r>"#
        var doc = try document(#"<w:p w14:paraId="0000000A">"# + box + "</w:p>"
            + #"<w:p w14:paraId="0000000C"/>"#)
        let before = try xml(doc)
        XCTAssertThrowsError(try doc.apply(operations: [
            .setRuns(target: id("0000000C"), runs: [RunPayload(text: "c")]),
            .setRuns(target: id("0000000C"), runs: [RunPayload(text: "c again")]),
            .setRuns(target: id("0000000A"), runs: [RunPayload(text: "a")]),
            .setRuns(target: id("0000000B"), runs: [RunPayload(text: "gone")]),
        ])) { error in
            XCTAssertTrue(error.localizedDescription.contains("0000000B"), error.localizedDescription)
        }
        XCTAssertEqual(try xml(doc), before, "a failed batch leaves the document alone")
    }

    /// A copy of the document made before the batch shares its trees.
    func testABatchLeavesACopyOfTheDocumentAlone() throws {
        var doc = try document(#"<w:p w14:paraId="0000000A"><w:r><w:t>a</w:t></w:r></w:p>"#)
        let copy = doc
        let before = try xml(copy)
        let opID = UUID()
        try doc.apply(operations: [
            .setRuns(target: id("0000000A"), runs: [RunPayload(text: "b")]),
            .setRuns(target: id("0000000A"), runs: [RunPayload(text: "c")]),
        ], opIDs: [UUID(), opID])
        XCTAssertEqual(try xml(copy), before)
        XCTAssertTrue(try body(doc).contains(">c<"))
    }

    /// Undo writes the earlier text into a copy, not into the tree it shares.
    func testUndoLeavesACopyOfTheDocumentAlone() throws {
        var doc = try document(
            #"<w:p w14:paraId="0000000A"><w:r><w:t w14:paraId="0000000B">a</w:t></w:r></w:p>"#)
        let opID = UUID()
        try doc.apply(operations: [
            .setText(target: id("0000000B"), text: "b"),
        ], opIDs: [opID])
        let copy = doc
        let before = try xml(copy)
        try doc.apply(operations: [.undo(targetOpID: opID)])
        XCTAssertNotEqual(try xml(doc), before, "precondition: undo changed the text")
        XCTAssertEqual(try xml(copy), before)
    }

    /// Nodes parsed from an operation's XML hold no place in the part's bytes,
    /// wherever in the batch the operation is.
    func testInsertedXMLIsWrittenAsGiven() throws {
        let source = #"<w:p w14:paraId="0000000A"><w:r><w:t>a</w:t></w:r></w:p>"#
        let fragment = #"<w:p w14:paraId="0000000B"><w:r><w:t xml:space="preserve"> b </w:t></w:r></w:p>"#
        let sibling = OOXMLSwift.Operation.insertSiblingAfter(after: id("0000000A"), nodeXML: fragment)
        let appended = OOXMLSwift.Operation.appendParagraph(
            in: nil, paragraph: ParagraphPayload(text: "c", paraId: "0000000C"))
        let c = #"<w:p w14:paraId="0000000C"><w:r><w:t>c</w:t></w:r></w:p>"#

        var last = try document(source)
        try last.apply(operations: [sibling])
        XCTAssertEqual(try body(last), source + fragment)

        var followed = try document(source)
        try followed.apply(operations: [sibling, appended])
        XCTAssertEqual(try body(followed), source + fragment + c)

        // Undo applies the rest of the batch again.
        let textID = source.replacingOccurrences(of: "<w:t>", with: #"<w:t w14:paraId="0000000D">"#)
        let opID = UUID()
        var undone = try document(textID)
        try undone.apply(operations: [
            sibling, .setText(target: id("0000000D"), text: "changed"), appended,
        ], opIDs: [UUID(), opID, UUID()])
        try undone.apply(operations: [.undo(targetOpID: opID)])
        XCTAssertEqual(try body(undone), textID + fragment + c)

        var node = try document(source)
        try node.apply(operations: [
            .insertNode(parent: id("0000000A"), position: 1, nodeXML: "<w:r><w:t>2</w:t></w:r>"), appended,
        ])
        XCTAssertEqual(try body(node), source.replacingOccurrences(of: "</w:p>", with: "<w:r><w:t>2</w:t></w:r></w:p>") + c)
    }

    /// What an operation adds, takes away, moves or renames is known to the
    /// ones after it in the batch.
    func testLaterOperationsSeeWhatTheBatchChanged() throws {
        func paragraph(_ id: String) -> String { #"<w:p w14:paraId="\#(id)"><w:r><w:t>\#(id)</w:t></w:r></w:p>"# }
        let source = paragraph("0000000A") + paragraph("0000000B") + paragraph("0000000D")
            + #"<w:tbl w14:paraId="0000000E"/><w:sectPr/>"#
        func set(_ target: String) -> OOXMLSwift.Operation {
            .setRuns(target: id(target), runs: [RunPayload(text: "set")])
        }
        let added = ParagraphPayload(text: "", paraId: "00000001")
        let end = OOXMLSwift.Operation.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "end"))
        // Each change, a target it takes away and one that is there after it.
        let changes: [(OOXMLSwift.Operation, gone: String?, there: String)] = [
            (.removeParagraph(id: id("0000000B")), "0000000B", "0000000D"),
            (.removeNode(target: id("0000000B")), "0000000B", "0000000D"),
            (.moveNode(source: id("0000000B"), destinationParent: id("0000000E"), destinationIndex: 0), nil, "0000000B"),
            (.updateAttribute(target: id("0000000B"), prefix: "w14", localName: "paraId", value: "0000000F"),
             "0000000B", "0000000F"),
            (.updateAttribute(target: id("0000000B"), prefix: "w14", localName: "paraId", value: "0000000D"),
             "0000000B", "0000000D"),
            (.insertParagraphAfter(after: id("0000000A"), paragraph: added), nil, "00000001"),
            (.insertParagraphBefore(before: id("0000000A"), paragraph: added), nil, "00000001"),
            (.insertSiblingAfter(after: id("0000000A"), nodeXML: "<w:p/>"), nil, "0000000D"),
        ]
        for (change, gone, there) in changes {
            // The first two make the index and the place of the body's end.
            let batch = [set("0000000A"), end, change, set(there), end]
            try assertSameAsOneByOne(source, batch)
            guard let gone else { continue }
            var doc = try document(source)
            XCTAssertThrowsError(try doc.apply(operations: batch + [set(gone)]), "\(change)") { error in
                XCTAssertTrue(error.localizedDescription.contains(gone), error.localizedDescription)
            }
        }
    }

    /// Runs are found by the ids the operations gave them.
    func testLaterOperationsSeeTheRunsOfTheBatch() throws {
        let source = #"<w:p w14:paraId="0000000A"/><w:p w14:paraId="0000000B"/>"#
        let run = UUID(), other = UUID()
        func content(_ target: String, _ runs: [UUID]) -> OOXMLSwift.Operation {
            .setParagraphContent(target: id(target), items: runs.map { .run(RunPayload(text: "r"), id: $0) })
        }
        let atom = OOXMLSwift.Operation.insertTab(in: ElementID(libraryUUID: run))
        // Also the same id in two paragraphs, where the first counts, and then in one again.
        try assertSameAsOneByOne(source, [
            content("0000000A", [other]), content("0000000B", [run]), atom,
            content("0000000A", [run, other]), atom, .insertBreak(in: ElementID(libraryUUID: other)),
            content("0000000A", [other]), atom, .insertNoBreakHyphen(in: id("0000000A")),
        ])
        var doc = try document(source)
        XCTAssertThrowsError(try doc.apply(operations: [
            content("0000000A", [run]), atom, content("0000000A", [other]), atom,
        ])) { error in
            XCTAssertTrue(error.localizedDescription.contains(run.uuidString), error.localizedDescription)
        }
    }

    func testABlockAfterASectionMarkerGoesInFrontOfIt() throws {
        let end = OOXMLSwift.Operation.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "end"))
        try assertSameAsOneByOne("<w:p/>", [
            end, .appendBlockMarker(marker: InlineMarker(localName: "sectPr", attributes: [])), end, end,
        ])
    }

    // MARK: - #288, cost

    private func scriptLikeOperations(_ count: Int) -> [OOXMLSwift.Operation] {
        (0..<count).flatMap { number -> [OOXMLSwift.Operation] in
            [.appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: paraId(number))),
             .setRuns(target: id(paraId(number)),
                      runs: [RunPayload(text: "text \(number)", bold: true)])]
        }
    }

    func testApplyingABatchScalesWithTheNumberOfParagraphs() throws {
        let empty = try document("")
        try XCTAssertScalesLinearly("apply", baseSize: 500, repeats: 3, prepare: scriptLikeOperations) {
            var doc = empty
            try doc.apply(operations: $0)
        }
    }

    func testApplyingTabsScalesWithTheNumberOfParagraphs() throws {
        let empty = try document("")
        try XCTAssertScalesLinearly("tabs", baseSize: 500, repeats: 3, prepare: { count in
            (0..<count).flatMap { number -> [OOXMLSwift.Operation] in
                let run = UUID()
                return [
                    .appendParagraph(in: nil, paragraph: ParagraphPayload(text: "", paraId: paraId(number))),
                    .setParagraphContent(target: id(paraId(number)), items: [
                        .run(RunPayload(text: "a"), id: run), .run(RunPayload(text: "b"), id: UUID()),
                    ]),
                    .insertTab(in: ElementID(libraryUUID: run)),
                ]
            }
        }) {
            var doc = empty
            try doc.apply(operations: $0)
        }
    }

    func testReversingFormattedParagraphsScalesWithTheirNumber() throws {
        try XCTAssertScalesLinearly("reverse", baseSize: 250, repeats: 3, prepare: { count -> [String: Data] in
            var doc = try document("")
            try doc.apply(operations: scriptLikeOperations(count))
            let parts = [Self.documentPart: Data(try xml(doc).utf8)]
            let result = try ReverseExtractor.reverse(parts: parts)
            XCTAssertTrue(result.dslParts.contains(Self.documentPart),
                          "precondition: \(result.formGaps.map(\.contentClass))")
            return parts
        }) {
            _ = try ReverseExtractor.reverse(parts: $0)
        }
    }
}
