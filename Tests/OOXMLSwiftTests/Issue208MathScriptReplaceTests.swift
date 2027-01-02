import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#208: `ReplaceOptions.mathScriptInsensitive` folds
/// the document's text as well as the search text, and replaces the original
/// characters behind a match.
final class Issue208MathScriptReplaceTests: XCTestCase {

    private let folding = ReplaceOptions(mathScriptInsensitive: true)

    private func replaced(
        _ texts: [String], _ find: String, _ replacement: String, _ options: ReplaceOptions
    ) throws -> (count: Int, texts: [String]) {
        var runs = texts.map { Run(text: $0) }
        let count = try TextReplacementEngine.replace(runs: &runs, find: find, with: replacement, options: options)
        return (count, runs.map(\.text))
    }

    func testBothDirections() throws {
        var result = try replaced(["拒絕 H₀ 與 H0。"], "H0", "K", folding)
        XCTAssertEqual(result.count, 2)
        XCTAssertEqual(result.texts, ["拒絕 K 與 K。"])
        result = try replaced(["拒絕 H₀ 與 H0。"], "H₀", "K", folding)
        XCTAssertEqual(result.count, 2)
        XCTAssertEqual(result.texts, ["拒絕 K 與 K。"])
    }

    func testOffByDefault() throws {
        let result = try replaced(["拒絕 H0"], "H₀", "K", ReplaceOptions())
        XCTAssertEqual(result.count, 0)
        XCTAssertEqual(result.texts, ["拒絕 H0"])
    }

    /// Text before the match that changes length when folded must not shift it.
    func testPositionsAreThoseOfTheOriginalText() throws {
        let result = try replaced(["é X\u{304}\u{323} 한 ŷ=x², end"], "x2", "z", folding)
        XCTAssertEqual(result.count, 1)
        XCTAssertEqual(result.texts, ["é X\u{304}\u{323} 한 ŷ=z, end"])
    }

    func testAnAccentGoesWithItsLetter() throws {
        XCTAssertEqual(try replaced(["ŷ+1"], "y", "z", folding).texts, ["z+1"])
        // Also when the accent sits at the start of the next run.
        XCTAssertEqual(try replaced(["aX", "\u{304}b"], "X", "Y", folding).texts.joined(), "aYb")
    }

    /// The same formatting rule as without folding (#193).
    func testMatchAcrossRuns() throws {
        XCTAssertEqual(try replaced(["aH", "₀b"], "H0", "K1", folding).texts, ["aK", "1b"])
        XCTAssertEqual(try replaced(["aH", "₀b"], "H0", "Key", folding).texts, ["aKey", "b"])
    }

    func testCaseOptionStillApplies() throws {
        XCTAssertEqual(try replaced(["H₀"], "h0", "K", folding).count, 0)
        let ignoringCase = ReplaceOptions(matchCase: false, mathScriptInsensitive: true)
        XCTAssertEqual(try replaced(["H₀"], "h0", "K", ignoringCase).texts, ["K"])
    }

    func testASearchTextOfOnlyAnAccentFindsNothing() throws {
        XCTAssertEqual(try replaced(["X\u{304}"], "\u{304}", "", folding).count, 0)
    }

    func testRegexIsNotFolded() throws {
        let options = ReplaceOptions(regex: true, mathScriptInsensitive: true)
        XCTAssertEqual(try replaced(["H₀ H0"], "H0", "K", options).texts, ["H₀ K"])
    }

    func testContentControlText() throws {
        let xml = "<w:r><w:t>H</w:t></w:r><w:r><w:t>₀ x</w:t></w:r>"
        let result = try TextReplacementEngine.replaceInContentXML(xml, find: "H0", with: "K1", options: folding)
        XCTAssertEqual(result.replacements, 1)
        XCTAssertEqual(result.xml, "<w:r><w:t>K</w:t></w:r><w:r><w:t>1 x</w:t></w:r>")
    }

    /// A match that runs into an equation is refused in folded form too.
    func testAMatchAcrossAnEquationIsStillRefused() throws {
        var paragraph = Paragraph(runs: [Run(text: "see H₀")])
        paragraph.runs[0].position = 1
        paragraph.unrecognizedChildren = [UnrecognizedChild(
            name: "oMath", rawXML: "<m:oMath><m:r><m:t>δ</m:t></m:r></m:oMath>", position: 2)]
        var document = WordDocument()
        document.body.children = [.paragraph(paragraph)]
        let refused = try document.replaceTextWithBoundaryDetection(find: "H0δ", with: "K", options: folding)
        guard case .refusedDueToOMMLBoundary(let occurrences) = refused else {
            return XCTFail("expected a refusal, got \(refused)")
        }
        XCTAssertEqual(occurrences.map(\.matchSpan), [4..<7])
        XCTAssertEqual(
            try document.replaceTextWithBoundaryDetection(find: "H0", with: "K", options: folding),
            .replaced(count: 1))
    }
}
