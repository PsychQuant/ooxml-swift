import Foundation
import XCTest
import ZIPFoundation
@testable import OOXMLSwift

/// Tracked changes read from a file: kept by an edit, and accepted or rejected
/// in what is saved, not only in the returned result. Each test saves and looks
/// at `word/document.xml`.
///
/// PsychQuant/che-word-mcp#279, #284, #288, #289, #291, #296, #297, #323;
/// PsychQuant/ooxml-swift#231, #233.
final class RevisionResolutionTests: XCTestCase {

    private let by = #"w:author="A" w:date="2026-10-01T00:00:00Z""#

    private func run(_ text: String, _ properties: String = "") -> String {
        let rPr = properties.isEmpty ? "" : "<w:rPr>\(properties)</w:rPr>"
        return "<w:r>\(rPr)<w:t>\(text)</w:t></w:r>"
    }

    private func marked(_ marks: String, _ text: String = "", pPr: String = "") -> String {
        "<w:p><w:pPr>\(pPr)<w:rPr>\(marks)</w:rPr></w:pPr>\(text.isEmpty ? "" : run(text))</w:p>"
    }

    private func open(_ body: String, treeBacked: Bool = false) throws -> WordDocument {
        let package = "http://schemas.openxmlformats.org/package/2006"
        let parts: [(String, String)] = [
            ("[Content_Types].xml", #"<Types xmlns="\#(package)/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#),
            ("_rels/.rels", #"<Relationships xmlns="\#(package)/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#),
            ("word/document.xml", #"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"><w:body>\#(body)</w:body></w:document>"#),
        ]
        let archive = try Archive(accessMode: .create)
        for (name, content) in parts {
            let data = Data((#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"# + content).utf8)
            try archive.addEntry(with: name, type: .file, uncompressedSize: Int64(data.count)) { position, size in
                data.subdata(in: Int(position)..<Int(position) + size)
            }
        }
        let url = FileManager.default.temporaryDirectory.appendingPathComponent("revisions-\(UUID().uuidString).docx")
        try XCTUnwrap(archive.data).write(to: url)
        defer { try? FileManager.default.removeItem(at: url) }
        return try readAutoClosing(from: url, wireTreeBackedViews: treeBacked)
    }

    /// The content of `<w:body>` as saved.
    private func saved(_ document: WordDocument) throws -> String {
        let archive = try Archive(data: DocxWriter.writeData(document), accessMode: .read)
        var data = Data()
        _ = try archive.extract(try XCTUnwrap(archive["word/document.xml"])) { data.append($0) }
        let xml = String(decoding: data, as: UTF8.self)
        let start = try XCTUnwrap(xml.range(of: "<w:body>")).upperBound
        let end = try XCTUnwrap(xml.range(of: "</w:body>")).lowerBound
        return String(xml[start..<end])
    }

    private func saved(_ body: String, _ change: (inout WordDocument) throws -> Void) throws -> String {
        var document = try open(body)
        try change(&document)
        return try saved(document)
    }

    // MARK: - Kept by an edit (che-word-mcp#279, #284, ooxml-swift#231)

    private var formatted: String {
        let runChange = "<w:rPrChange w:id=\"7\" \(by)><w:rPr><w:i/></w:rPr></w:rPrChange>"
        let paragraphChange = "<w:pPrChange w:id=\"8\" \(by)><w:pPr><w:jc w:val=\"right\"/></w:pPr></w:pPrChange>"
        return "<w:p><w:pPr><w:jc w:val=\"center\"/>\(paragraphChange)</w:pPr>\(run("alpha", "<w:b/>" + runChange))\(run(" beta"))</w:p>"
    }

    func testFormattingChangesSurviveAnEditOfTheirParagraph() throws {
        let xml = try saved(formatted) { document in
            XCTAssertEqual(try document.replaceText(find: "beta", with: "BETA"), 1)
        }
        XCTAssertEqual(xml, formatted.replacingOccurrences(of: " beta", with: " BETA")
            .replacingOccurrences(of: "<w:t> BETA", with: "<w:t xml:space=\"preserve\"> BETA"))
    }

    func testFormattingChangeInsideAnInsertionSurvivesAnEdit() throws {
        let change = "<w:rPrChange w:id=\"7\" \(by)><w:rPr/></w:rPrChange>"
        let body = "<w:p><w:ins w:id=\"6\" \(by)>\(run("new", "<w:b/>" + change))</w:ins>\(run("beta"))</w:p>"
        let xml = try saved(body) { _ = try $0.replaceText(find: "beta", with: "BETA") }
        XCTAssertTrue(xml.contains("<w:ins w:id=\"6\" \(by)><w:r><w:rPr><w:b/><w:rPrChange w:id=\"7\" \(by)><w:rPr></w:rPr></w:rPrChange></w:rPr><w:t>new</w:t></w:r></w:ins>"), xml)
    }

    func testFormattingChangeInAHyperlinkAndOnAParagraphMarkSurvivesAnEdit() throws {
        let change = "<w:rPrChange w:id=\"7\" \(by)><w:rPr><w:i/></w:rPr></w:rPrChange>"
        let body = "<w:p><w:pPr><w:rPr><w:b/>\(change)</w:rPr></w:pPr><w:hyperlink w:anchor=\"x\">\(run("link", "<w:b/>" + change))</w:hyperlink>\(run("beta"))</w:p>"
        let edited = try saved(body) { _ = try $0.replaceText(find: "beta", with: "BETA") }
        XCTAssertEqual(edited.components(separatedBy: change).count - 1, 2, edited)

        let accepted = try saved(body) { try $0.tryAcceptAllRevisions() }
        XCTAssertFalse(accepted.contains("rPrChange"), accepted)
        XCTAssertEqual(accepted.components(separatedBy: "<w:b/>").count - 1, 2, accepted)

        let rejected = try saved(body) { try $0.tryRejectAllRevisions() }
        XCTAssertFalse(rejected.contains("rPrChange"), rejected)
        XCTAssertEqual(rejected.components(separatedBy: "<w:rPr><w:i/></w:rPr>").count - 1, 2, rejected)
    }

    func testAttributesAndDatesOfARevisionAreWrittenAsRead() throws {
        let mark = #"<w:ins w:id="1" w:author="A" w:date="2026-10-01T00:00:00.123Z" w16du:dateUtc="2026-09-30T16:00:00Z"/>"#
        let wrapper = #"<w:ins w:id="2" w:author="B &amp; C">"#
        let body = "<w:p><w:pPr><w:rPr>\(mark)</w:rPr></w:pPr>\(wrapper)\(run("new"))</w:ins>\(run("beta"))</w:p>"
        var document = try open(body)
        let listed = document.getRevisionsFull()
        XCTAssertEqual(listed.map(\.isParagraphMark), [true, false])
        XCTAssertEqual(listed[0].date.timeIntervalSince1970, 1_790_812_800.123, accuracy: 0.01)
        _ = try document.replaceText(find: "beta", with: "BETA")
        let xml = try saved(document)
        XCTAssertTrue(xml.contains(mark), xml)
        XCTAssertTrue(xml.contains(wrapper), xml)
    }

    func testRejectResolvesEveryMarkWithTheId() throws {
        let mark = "<w:ins w:id=\"1\" \(by)/>"
        let xml = try saved(marked(mark) + marked(mark) + "<w:p>\(run("rest"))</w:p>") {
            try $0.rejectRevision(revisionId: 1)
            XCTAssertTrue($0.getRevisionsFull().isEmpty)
        }
        XCTAssertEqual(xml, "<w:p>\(run("rest"))</w:p>")
    }

    // MARK: - Rejecting a deletion (che-word-mcp#291)

    func testRejectedDeletionIsLiveTextAgain() throws {
        let deletion = "<w:del w:id=\"5\" \(by)><w:r><w:rPr><w:b/></w:rPr><w:delText xml:space=\"preserve\"> a</w:delText><w:tab/><w:delText xml:space=\"preserve\"> </w:delText></w:r></w:del>"
        for rejectAll in [false, true] {
            let xml = try saved("<w:p>\(run("x"))\(deletion)</w:p>") {
                if rejectAll { try $0.tryRejectAllRevisions() } else { try $0.rejectRevision(revisionId: 5) }
                guard case .paragraph(let paragraph) = $0.body.children[0] else { return XCTFail("no paragraph") }
                XCTAssertEqual(paragraph.getText(), "x a ")
            }
            XCTAssertEqual(xml, "<w:p>\(run("x"))<w:r><w:rPr><w:b/></w:rPr><w:t xml:space=\"preserve\"> a</w:t><w:tab/><w:t xml:space=\"preserve\"> </w:t></w:r></w:p>")
        }
    }

    func testRejectedDeletionOfAFieldOrAroundALinkHasNoDeletedTextLeft() throws {
        let field = "<w:del w:id=\"5\" \(by)><w:r><w:delInstrText> PAGE </w:delInstrText></w:r></w:del>"
        let link = "<w:del w:id=\"6\" \(by)><w:hyperlink w:anchor=\"x\"><w:r><w:delText>link</w:delText></w:r></w:hyperlink></w:del>"
        for rejectAll in [false, true] {
            let xml = try saved("<w:p>\(field)\(link)</w:p>") {
                if rejectAll { return try $0.tryRejectAllRevisions() }
                try $0.rejectRevision(revisionId: 5)
                try $0.rejectRevision(revisionId: 6)
            }
            XCTAssertEqual(xml, "<w:p><w:r><w:instrText> PAGE </w:instrText></w:r><w:hyperlink w:anchor=\"x\"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>")
        }
    }

    // MARK: - Formatting changes (che-word-mcp#288)

    func testAcceptedAndRejectedFormattingChanges() throws {
        let accepted = "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr>\(run("alpha", "<w:b/>"))\(run(" beta"))</w:p>"
        let rejected = "<w:p><w:pPr><w:jc w:val=\"right\"/></w:pPr>\(run("alpha", "<w:i/>"))\(run(" beta"))</w:p>"
        let space = { (xml: String) in xml.replacingOccurrences(of: "<w:t xml:space=\"preserve\"> beta", with: "<w:t> beta") }
        XCTAssertEqual(space(try saved(formatted) { try $0.tryAcceptAllRevisions() }), accepted)
        XCTAssertEqual(space(try saved(formatted) { try $0.tryRejectAllRevisions() }), rejected)
        XCTAssertEqual(space(try saved(formatted) {
            try $0.acceptRevision(revisionId: 7)
            try $0.acceptRevision(revisionId: 8)
        }), accepted)
        XCTAssertEqual(space(try saved(formatted) {
            try $0.rejectRevision(revisionId: 7)
            try $0.rejectRevision(revisionId: 8)
        }), rejected)
    }

    func testRejectedParagraphFormatKeepsMarkFormattingAndSection() throws {
        let section = "<w:sectPr><w:pgSz w:w=\"100\" w:h=\"200\"/></w:sectPr>"
        let body = "<w:p><w:pPr><w:jc w:val=\"center\"/><w:rPr><w:b/></w:rPr>\(section)<w:pPrChange w:id=\"8\" \(by)><w:pPr/></w:pPrChange></w:pPr>\(run("a"))</w:p>"
        let xml = try saved(body) { try $0.rejectRevision(revisionId: 8) }
        XCTAssertEqual(xml, "<w:p><w:pPr><w:rPr><w:b/></w:rPr>\(section)</w:pPr>\(run("a"))</w:p>")
    }

    func testASecondFormattingChangeKeepsTheEarlierFormatting() throws {
        var document = WordDocument()
        document.appendParagraph(Paragraph(text: "text"))
        document.enableTrackChanges(author: "A")
        let first = try document.applyRunPropertiesAsRevision(
            atParagraph: 0, atRunIndex: 0, newProperties: RunProperties(bold: true))
        let second = try document.applyRunPropertiesAsRevision(
            atParagraph: 0, atRunIndex: 0, newProperties: RunProperties(bold: true, italic: true))
        XCTAssertFalse(document.getRevisionsFull().contains { $0.id == first })
        try document.rejectRevision(revisionId: second)
        XCTAssertTrue(try saved(document).contains(">\(run("text"))</w:p>"))
    }

    // MARK: - Moves (che-word-mcp#289)

    private var moved: String {
        """
        <w:p><w:moveFromRangeStart w:id="20" \(by) w:name="move1"/><w:moveFrom w:id="21" \(by)>\(run("moved"))</w:moveFrom><w:moveFromRangeEnd w:id="20"/>\(run("x"))</w:p>\
        <w:p><w:moveToRangeStart w:id="22" \(by) w:name="move1"/><w:moveTo w:id="23" \(by)>\(run("moved"))</w:moveTo><w:moveToRangeEnd w:id="22"/>\(run("y"))</w:p>
        """
    }

    func testEitherHalfResolvesTheWholeMove() throws {
        let atTarget = "<w:p>\(run("x"))</w:p><w:p>\(run("moved"))\(run("y"))</w:p>"
        let atSource = "<w:p>\(run("moved"))\(run("x"))</w:p><w:p>\(run("y"))</w:p>"
        for id in [21, 23] {
            XCTAssertEqual(try saved(moved) { document in
                try document.acceptRevision(revisionId: id)
                XCTAssertTrue(document.getRevisionsFull().isEmpty)
            }, atTarget)
            XCTAssertEqual(try saved(moved) { try $0.rejectRevision(revisionId: id) }, atSource)
        }
        XCTAssertEqual(try saved(moved) { try $0.tryAcceptAllRevisions() }, atTarget)
        XCTAssertEqual(try saved(moved) { try $0.tryRejectAllRevisions() }, atSource)
    }

    func testAMoveMadeHereHasNoRangesButBothHalvesAreFound() throws {
        for (accept, expected) in [(true, ["b", "xab"]), (false, ["ab", "xb"])] {
            var document = WordDocument()
            document.appendParagraph(Paragraph(text: "ab"))
            document.appendParagraph(Paragraph(text: "xb"))
            document.enableTrackChanges(author: "A")
            let ids = try document.moveTextAsRevision(fromParagraph: 0, fromStart: 0, fromEnd: 1, toParagraph: 1, toPosition: 1)
            if accept { try document.acceptRevision(revisionId: ids.fromId) } else { try document.rejectRevision(revisionId: ids.toId) }
            XCTAssertTrue(document.getRevisionsFull().isEmpty)
            XCTAssertEqual(document.getParagraphs().map { $0.getText() }, expected)
        }
    }

    func testAMovedParagraphLeavesNoEmptyParagraphBehind() throws {
        let body = """
            <w:moveFromRangeStart w:id="20" \(by) w:name="m"/><w:p><w:pPr><w:rPr><w:moveFrom w:id="21" \(by)/></w:rPr></w:pPr><w:moveFrom w:id="22" \(by)>\(run("moved"))</w:moveFrom></w:p><w:moveFromRangeEnd w:id="20"/>\
            <w:p>\(run("mid"))</w:p>\
            <w:moveToRangeStart w:id="23" \(by) w:name="m"/><w:p><w:pPr><w:rPr><w:moveTo w:id="24" \(by)/></w:rPr></w:pPr><w:moveTo w:id="25" \(by)>\(run("moved"))</w:moveTo></w:p><w:moveToRangeEnd w:id="23"/>\
            <w:p>\(run("end"))</w:p>
            """
        let text = { (words: [String]) in words.map { "<w:p>\(self.run($0))</w:p>" }.joined() }
        let accepted = try saved(body) { try $0.acceptRevision(revisionId: 22) }
        XCTAssertEqual(accepted, text(["mid", "moved", "end"]))
        let rejected = try saved(body) { try $0.rejectRevision(revisionId: 25) }
        XCTAssertEqual(rejected, text(["moved", "mid", "end"]))
        XCTAssertEqual(try saved(body) { try $0.tryAcceptAllRevisions() }, accepted)
        XCTAssertEqual(try saved(body) { try $0.tryRejectAllRevisions() }, rejected)
    }

    // MARK: - Structural changes (che-word-mcp#323)

    private func row(_ trPr: String, _ text: String, tcPr: String = "", cell: String? = nil) -> String {
        "<w:tr>\(trPr.isEmpty ? "" : "<w:trPr>\(trPr)</w:trPr>")<w:tc><w:tcPr><w:tcW w:w=\"100\" w:type=\"dxa\"/>\(tcPr)</w:tcPr>\(cell ?? "<w:p>\(run(text))</w:p>")</w:tc></w:tr>"
    }

    private func table(_ rows: String, tblPr: String = "") -> String {
        "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/>\(tblPr)</w:tblPr><w:tblGrid><w:gridCol w:w=\"100\"/></w:tblGrid>\(rows)</w:tbl>"
    }

    private var structural: String {
        let rows = row("<w:ins w:id=\"32\" \(by)/>", "ins") + row("<w:del w:id=\"33\" \(by)/>", "del")
            + row("<w:trPrChange w:id=\"34\" \(by)><w:trPr/></w:trPrChange>", "chg",
                  tcPr: "<w:tcPrChange w:id=\"35\" \(by)><w:tcPr/></w:tcPrChange>",
                  cell: marked("<w:del w:id=\"36\" \(by)/>"))
        return marked("<w:del w:id=\"30\" \(by)/>") + marked("<w:ins w:id=\"37\" \(by)/>", "p")
            + table(rows, tblPr: "<w:tblPrChange w:id=\"31\" \(by)><w:tblPr/></w:tblPrChange>")
            + "<w:p>\(run("end"))</w:p><w:sectPr><w:pgSz w:w=\"100\" w:h=\"200\"/><w:sectPrChange w:id=\"38\" \(by)><w:sectPr/></w:sectPrChange></w:sectPr>"
    }

    func testAcceptAllLeavesNoStructuralChange() throws {
        var document = try open(structural)
        XCTAssertEqual(document.revisionMarkupCounts(), [
            "ins": 2, "del": 3, "tblPrChange": 1, "trPrChange": 1, "tcPrChange": 1, "sectPrChange": 1,
        ])
        try document.tryAcceptAllRevisions()
        XCTAssertEqual(document.revisionMarkupCounts(), [:])
        XCTAssertTrue(document.getRevisionsFull().isEmpty)
        XCTAssertEqual(
            try saved(document),
            "<w:p>\(run("p"))</w:p>"
                + table(row("", "ins") + row("", "", cell: "<w:p></w:p>"))
                + "<w:p>\(run("end"))</w:p><w:sectPr><w:pgSz w:w=\"100\" w:h=\"200\"/></w:sectPr>")
    }

    func testRejectAllReportsTheFormattingItCannotRestore() throws {
        var document = try open(marked("<w:ins w:id=\"39\" \(by)/>") + structural)
        XCTAssertThrowsError(try document.tryRejectAllRevisions()) { error in
            guard case RevisionError.partialFailure(let ids)? = error as? RevisionError else {
                return XCTFail("\(error)")
            }
            XCTAssertEqual(ids.sorted(), [31, 34, 35, 37, 38])
        }
        let xml = try saved(document)
        XCTAssertFalse(xml.contains("<w:del "), xml)
        XCTAssertFalse(xml.contains("<w:t>ins</w:t>"), xml)
        XCTAssertTrue(xml.contains("<w:t>del</w:t>"), xml)
        XCTAssertEqual(document.revisionMarkupCounts(), [
            "ins": 1, "tblPrChange": 1, "trPrChange": 1, "tcPrChange": 1, "sectPrChange": 1,
        ])
        XCTAssertEqual(document.getRevisionsFull().map(\.id), [37])
    }

    func testDeletedMarkJoinsOnlyEquallyFormattedParagraphs() throws {
        let deleted = "<w:del w:id=\"30\" \(by)/>"
        let center = "<w:jc w:val=\"center\"/>"
        XCTAssertEqual(
            try saved(marked(deleted, "a", pPr: center) + marked(deleted, "b", pPr: center) + "<w:p><w:pPr>\(center)</w:pPr>\(run("c"))</w:p>") {
                try $0.tryAcceptAllRevisions()
            },
            "<w:p><w:pPr>\(center)</w:pPr>\(run("a"))\(run("b"))\(run("c"))</w:p>")

        // Which paragraph's formatting wins is not in the standard.
        let differing = marked(deleted, "a", pPr: center) + "<w:p>\(run("b"))</w:p>"
        XCTAssertEqual(try saved(differing) {
            XCTAssertThrowsError(try $0.tryAcceptAllRevisions())
            XCTAssertEqual($0.revisionMarkupCounts(), ["del": 1])
        }, differing)

        // Nor does a deleted mark join a table or cross the end of a cell.
        let beforeTable = marked(deleted, "a") + table(row("", "x")) + "<w:p/>"
        XCTAssertThrowsError(try saved(beforeTable) { try $0.tryAcceptAllRevisions() })
    }

    func testARowThatStartsAMergeIsReportedInsteadOfRemoved() throws {
        let rows = row("<w:del w:id=\"33\" \(by)/>", "top", tcPr: "<w:vMerge w:val=\"restart\"/>")
            + row("", "", tcPr: "<w:vMerge/>")
        XCTAssertEqual(try saved(table(rows) + "<w:p/>") {
            XCTAssertThrowsError(try $0.tryAcceptAllRevisions())
            XCTAssertEqual($0.revisionMarkupCounts(), ["del": 1])
        }, table(rows) + "<w:p/>")
    }

    func testRowsInsideANestedTableAndTheOrderOfACell() throws {
        let inner = table(row("<w:del w:id=\"33\" \(by)/>", "gone"))
        let cell = marked("<w:del w:id=\"34\" \(by)/>") + "<w:p>\(run("a"))</w:p>\(inner)<w:p>\(run("b"))</w:p>\(table(row("", "kept")))<w:p>\(run("c"))</w:p>"
        let xml = try saved(table(row("", "", cell: cell)) + "<w:p/>") { try $0.tryAcceptAllRevisions() }
        XCTAssertTrue(xml.contains("<w:p>\(run("a"))</w:p><w:p>\(run("b"))</w:p>\(table(row("", "kept")))<w:p>\(run("c"))</w:p></w:tc>"), xml)
    }

    func testChangesTheModelKeepsRawAreResolvedOrReported() throws {
        let control = "<w:sdt><w:sdtPr><w:id w:val=\"1\"/></w:sdtPr><w:sdtContent><w:ins w:id=\"40\" \(by)>\(run("in"))</w:ins><w:del w:id=\"41\" \(by)><w:r><w:delText>out</w:delText></w:r></w:del></w:sdtContent></w:sdt>"
        let nested = "<w:ins w:id=\"42\" \(by)>\(run("a"))<w:del w:id=\"43\" \(by)><w:r><w:delText>b</w:delText></w:r></w:del></w:ins>"
        let body = "<w:p>\(control)\(nested)</w:p>"
        let accepted = try saved(body) { try $0.tryAcceptAllRevisions() }
        XCTAssertTrue(accepted.contains("<w:sdtContent>\(run("in"))</w:sdtContent></w:sdt>\(run("a"))</w:p>"), accepted)
        let rejected = try saved(body) { try $0.tryRejectAllRevisions() }
        XCTAssertTrue(rejected.contains("<w:sdtContent>\(run("out"))</w:sdtContent></w:sdt></w:p>"), rejected)
    }

    /// Blocks that are still connected to their tree nodes (#244, #250) are
    /// resolved and reported like any other.
    func testTreeBackedBlocksAreResolvedLikeOthers() throws {
        let link = "<w:p><w:hyperlink w:anchor=\"x\">\(run("l", "<w:b/><w:rPrChange w:id=\"7\" \(by)><w:rPr/></w:rPrChange>"))</w:hyperlink></w:p>"
        let joined = marked("<w:ins w:id=\"50\" \(by)/>", "a") + "<w:p>\(run("b"))</w:p>"
        let cell = table(row("", "", cell: joined)) + "<w:p/>"
        for body in [structural, link + structural, joined, cell] {
            for accepting in [true, false] {
                var outcomes: [String] = []
                for treeBacked in [false, true] {
                    var document = try open(body, treeBacked: treeBacked)
                    do {
                        if accepting { try document.tryAcceptAllRevisions() } else { try document.tryRejectAllRevisions() }
                    } catch { outcomes.append("\(error)") }
                    outcomes.append(try saved(document))
                }
                XCTAssertEqual(Array(outcomes.prefix(outcomes.count / 2)), Array(outcomes.suffix(outcomes.count / 2)))
            }
        }
        for body in [joined, cell] {
            let single = try [false, true].map { treeBacked -> String in
                var document = try open(body, treeBacked: treeBacked)
                try document.rejectRevision(revisionId: 50)
                return try saved(document)
            }
            XCTAssertEqual(single[0], single[1])
            XCTAssertFalse(single[0].contains("<w:ins"), single[0])
        }
    }

    /// Only a block that has changes lets go of its node.
    func testBlocksWithoutChangesStayTreeBacked() throws {
        let plain = "<w:p>\(run("a", "<w:b/><w:rtl/>"))</w:p>" + table(row("", "x"))
        var document = try open("<w:p><w:ins w:id=\"1\" \(by)>\(run("n"))</w:ins></w:p>" + plain, treeBacked: true)
        try document.tryAcceptAllRevisions()
        guard case .paragraph(let paragraph) = document.body.children[1],
              case .table(let table) = document.body.children[2] else { return XCTFail("fixture") }
        XCTAssertNotNil(paragraph.xmlNode)
        XCTAssertNotNil(table.xmlNode)
    }

    /// A block whose node was edited is saved from the node. Resolving its
    /// revisions through the model used to report success and save them all.
    func testARevisionInABlockEditedThroughItsNodeIsRefused() throws {
        let change = "<w:rPrChange w:id=\"8\" \(by)><w:rPr/></w:rPrChange>"
        let body = "<w:p>\(run("old", "<w:b/>" + change))<w:ins w:id=\"9\" \(by)>\(run("new"))</w:ins></w:p>"
        for accepting in [true, false] {
            var document = try open(body, treeBacked: true)
            guard case .paragraph(let paragraph) = document.body.children[0], let node = paragraph.xmlNode else {
                return XCTFail("fixture")
            }
            node.children[0].children[1].children = [.text("edited")]
            node.children[0].children[1].markDirty()
            document.markPartDirty("word/document.xml")
            for id in [8, 9] {
                XCTAssertThrowsError(try accepting ? document.acceptRevision(revisionId: id) : document.rejectRevision(revisionId: id))
            }
            XCTAssertThrowsError(try accepting ? document.tryAcceptAllRevisions() : document.tryRejectAllRevisions())
            XCTAssertEqual(Set(document.getRevisionsFull().map(\.id)), [8, 9])
            let xml = try saved(document)
            XCTAssertTrue(xml.contains("edited") && xml.contains("<w:b/>"), xml)
            XCTAssertTrue(xml.contains("<w:ins w:id=\"9\"") && xml.contains("<w:rPrChange w:id=\"8\""), xml)
        }
    }

    /// Accept all rewrites a block that has nothing but records of earlier
    /// formatting, unless its node was edited: the model has only the text.
    func testAcceptAllKeepsTheFormattingOfABlockEditedThroughItsNode() throws {
        let body = "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr>\(run("old", "<w:b/><w:rPrChange w:id=\"8\" \(by)><w:rPr/></w:rPrChange>"))</w:p>"
        var document = try open(body, treeBacked: true)
        guard case .paragraph(let paragraph) = document.body.children[0], let node = paragraph.xmlNode else {
            return XCTFail("fixture")
        }
        node.children[1].children[1].children = [.text("edited")]
        node.children[1].children[1].markDirty()
        document.markPartDirty("word/document.xml")
        XCTAssertThrowsError(try document.tryAcceptAllRevisions())
        let xml = try saved(document)
        XCTAssertTrue(xml.contains("edited") && xml.contains("<w:b/>"), xml)
    }

    /// The paragraph after a nested table is not the one the text would join.
    func testARejectedMarkInACellDoesNotJoinAcrossANestedTable() throws {
        let inner = table(row("", "inner"))
        let cell = marked("<w:ins w:id=\"50\" \(by)/>", "a") + inner + "<w:p>\(run("b"))</w:p>"
        let body = table(row("", "", cell: cell)) + "<w:p/>"
        let xml = try saved(body) {
            XCTAssertThrowsError(try $0.rejectRevision(revisionId: 50))
            XCTAssertThrowsError(try $0.tryRejectAllRevisions())
        }
        XCTAssertEqual(xml, body)
    }

    func testAPartWithoutChangesIsNotRewritten() throws {
        var document = try open("<w:p>\(run("a"))</w:p>")
        try document.tryAcceptAllRevisions()
        XCTAssertFalse(document.modifiedPartsView.contains("word/document.xml"))
    }

    /// The reader accepts tables nested five deep, and a save may run on a
    /// thread with 512 KB of stack (#153, #195).
    func testNestedTablesFitASmallStack() {
        func nested(_ depth: Int) -> Table {
            var cell = TableCell(text: "x")
            if depth > 0 { cell.nestedTables = [nested(depth - 1)] }
            var row = TableRow(cells: [cell])
            row.properties.rawChildren = [RawElement(name: "ins", xml: "<w:ins w:id=\"1\"/>")]
            return Table(rows: [row])
        }
        let children: [BodyChild] = [.table(nested(5))]
        let done = expectation(description: "resolved")
        let thread = Thread {
            var sweep = RevisionSweep(accepting: true)
            var copy = children
            sweep.resolve(&copy, keepsAParagraph: false)
            XCTAssertTrue(sweep.changed)
            done.fulfill()
        }
        thread.stackSize = 512 * 1024
        thread.start()
        wait(for: [done], timeout: 30)
    }

    // MARK: - Time (ooxml-swift#233)

    func testAcceptAllAndRejectAllAreLinear() throws {
        func seconds(_ count: Int, accepting: Bool) throws -> Double {
            let body = (0..<count).map { "<w:p><w:ins w:id=\"\($0 + 1)\" \(by)>\(run("t"))</w:ins>\(run("u"))</w:p>" }.joined()
            var document = try open(body)
            let start = Date()
            if accepting { try document.tryAcceptAllRevisions() } else { try document.tryRejectAllRevisions() }
            return Date().timeIntervalSince(start)
        }
        for accepting in [true, false] {
            let small = try seconds(300, accepting: accepting)
            let large = try seconds(2400, accepting: accepting)
            print("resolve all, accepting \(accepting): 300 in \(small) s, 2400 in \(large) s")
            // Eight times the work; the old one took 64 times as long.
            XCTAssertLessThan(large, max(small, 0.01) * 24)
        }
    }

    // MARK: - Inserted text and the order of a run (che-word-mcp#296, #297)

    func testInsertedTextTakesTheFormattingOfTheCharacterBeforeIt() throws {
        let change = "<w:rPrChange w:id=\"7\" \(by)><w:rPr/></w:rPrChange>"
        let body = "<w:p>\(run("ab", "<w:b/>" + change))\(run("cd", "<w:i/>"))</w:p>"
        for (position, properties) in [(0, "<w:b/>"), (1, "<w:b/>"), (2, "<w:b/>"), (3, "<w:i/>"), (4, "<w:i/>")] {
            let xml = try saved(body) {
                $0.enableTrackChanges(author: "B")
                _ = try $0.insertTextAsRevision(text: "NEW", atParagraph: 0, position: position)
            }
            XCTAssertTrue(xml.contains(">" + run("NEW", properties) + "</w:ins>"), "\(position): \(xml)")
        }
        let empty = try saved(marked("<w:ins w:id=\"1\" \(by)/><w:b/>")) {
            $0.enableTrackChanges(author: "B")
            _ = try $0.insertTextAsRevision(text: "NEW", atParagraph: 0, position: 0)
        }
        XCTAssertTrue(empty.contains(">" + run("NEW", "<w:b/>") + "</w:ins>"), empty)
    }

    func testARunKeepsTheOrderOfItsChildren() throws {
        let hint = "<w:r><w:lastRenderedPageBreak/><w:t>gamma delta</w:t></w:r>"
        let mixed = "<w:r><w:t>a</w:t><w:br/><w:t>bc</w:t></w:r>"
        let body = "<w:p>\(run("Alpha"))\(hint)\(mixed)</w:p>"
        XCTAssertEqual(try saved(body) { _ = try $0.replaceText(find: "Alpha", with: "Beta") },
                       body.replacingOccurrences(of: "Alpha", with: "Beta"))
        // Also when the run's own text changes.
        XCTAssertEqual(try saved(body) { _ = try $0.replaceText(find: "gamma", with: "G") },
                       body.replacingOccurrences(of: "gamma", with: "G"))
    }

    // MARK: - Underline and complex-script size (che-word-mcp#277)

    func testUnderlineColourAndComplexScriptSizeSurviveAnEdit() throws {
        let properties = [
            #"<w:sz w:val="24"/><w:szCs w:val="21"/><w:u w:val="single" w:color="FF0000" w:themeColor="accent1"/>"#,
            #"<w:szCs w:val="21"/>"#,
            #"<w:sz w:val="24"/><w:u w:val="wavyDouble" w:color="FF0000"/>"#,
            #"<w:sz w:val="24"/><w:szCs w:val="24"/><w:u w:val="none" w:color="auto"/>"#,
            #"<w:sz w:val="12pt"/>"#,
        ]
        let body = "<w:p>" + properties.map { run("t", $0) }.joined() + run("beta") + "</w:p>"
        XCTAssertEqual(try saved(body) { _ = try $0.replaceText(find: "beta", with: "B") },
                       body.replacingOccurrences(of: "beta", with: "B"))

        var changed = try XCTUnwrap(try open(body).getParagraphs().first).runs[0].properties
        changed.fontSize = 30
        changed.underline = .double
        XCTAssertEqual(changed.toXML(), #"<w:sz w:val="30"/><w:szCs w:val="30"/><w:u w:val="double" w:color="FF0000" w:themeColor="accent1"/>"#)
        changed.underline = nil
        XCTAssertTrue(changed.toXML().hasSuffix(#"<w:u w:val="none"/>"#))
    }
}
