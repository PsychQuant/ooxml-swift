import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#24: with `insertBookmark: true`,
/// `wrapCaptionSequenceFields` builds a `<w:bookmarkStart>` run and a
/// `<w:bookmarkEnd>` run around the SEQ run. The SEQ run inherits the source
/// run's `position` (PsychQuant/che-word-mcp#267); the two marker runs did not, so in a paragraph
/// loaded by the reader (runs carry `position > 0`) the markers were emitted
/// apart from the field they wrap.
final class Issue24BookmarkMarkerPositionTests: XCTestCase {

    private func wrappedParagraph(sourcePosition: Int?) throws -> Paragraph {
        var doc = WordDocument()
        var sourceRun = Run(text: "圖 4-1：前後期報酬率分布直方圖")
        sourceRun.position = sourcePosition
        doc.body.children = [.paragraph(Paragraph(runs: [sourceRun]))]

        let pattern = try NSRegularExpression(pattern: "圖 4-(\\d+)：")
        _ = try doc.wrapCaptionSequenceFields(
            pattern: pattern,
            sequenceName: "Figure",
            insertBookmark: true,
            bookmarkTemplate: "fig_${number}"
        )
        guard case .paragraph(let p) = doc.body.children[0] else {
            XCTFail("expected paragraph")
            return Paragraph()
        }
        return p
    }

    func testBookmarkMarkerRunsInheritSourceRunPosition() throws {
        let p = try wrappedParagraph(sourcePosition: 1)

        let startIdx = try XCTUnwrap(p.runs.firstIndex { ($0.rawXML ?? "").contains("bookmarkStart") })
        let seqIdx = try XCTUnwrap(p.runs.firstIndex { ($0.rawXML ?? "").contains("SEQ Figure") })
        let endIdx = try XCTUnwrap(p.runs.firstIndex { ($0.rawXML ?? "").contains("bookmarkEnd") })

        XCTAssertEqual(startIdx + 1, seqIdx, "bookmarkStart must sit immediately before the SEQ run")
        XCTAssertEqual(seqIdx + 1, endIdx, "bookmarkEnd must sit immediately after the SEQ run")
        XCTAssertEqual(p.runs[startIdx].position, 1)
        XCTAssertEqual(p.runs[seqIdx].position, 1)
        XCTAssertEqual(p.runs[endIdx].position, 1)
    }

    /// The serialized paragraph is what Word reads: the bookmark must wrap the
    /// field, between the caption prefix and the trailing caption text.
    func testSerializedParagraphKeepsBookmarkAroundField() throws {
        let p = try wrappedParagraph(sourcePosition: 1)
        let xml = p.toXML()

        let prefix = try XCTUnwrap(xml.range(of: "圖 4-"))
        let start = try XCTUnwrap(xml.range(of: "<w:bookmarkStart"))
        let seq = try XCTUnwrap(xml.range(of: "SEQ Figure"))
        let end = try XCTUnwrap(xml.range(of: "<w:bookmarkEnd"))
        let suffix = try XCTUnwrap(xml.range(of: "：前後期報酬率分布直方圖"))

        XCTAssertLessThan(prefix.lowerBound, start.lowerBound, "prefix text precedes bookmarkStart: \(xml)")
        XCTAssertLessThan(start.lowerBound, seq.lowerBound, "bookmarkStart precedes the SEQ field: \(xml)")
        XCTAssertLessThan(seq.lowerBound, end.lowerBound, "bookmarkEnd follows the SEQ field: \(xml)")
        XCTAssertLessThan(end.lowerBound, suffix.lowerBound, "bookmarkEnd precedes the trailing text: \(xml)")
    }

    /// API-built paragraphs (no source position) keep working as before.
    func testUnpositionedParagraphStillWrapsFieldInBookmark() throws {
        let p = try wrappedParagraph(sourcePosition: nil)
        let xml = p.toXML()

        let start = try XCTUnwrap(xml.range(of: "<w:bookmarkStart"))
        let seq = try XCTUnwrap(xml.range(of: "SEQ Figure"))
        let end = try XCTUnwrap(xml.range(of: "<w:bookmarkEnd"))
        XCTAssertLessThan(start.lowerBound, seq.lowerBound)
        XCTAssertLessThan(seq.lowerBound, end.lowerBound)
    }
}
