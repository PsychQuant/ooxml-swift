import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#193: a replacement across runs of the same length
/// keeps the formatting of every run; of another length it takes the
/// formatting of the run the match starts in.
final class Issue193CrossRunFormattingTests: XCTestCase {

    private func run(_ text: String, font: String) -> Run {
        var properties = RunProperties()
        properties.fontName = font
        return Run(text: text, properties: properties)
    }

    private func summary(_ runs: [Run]) -> [String] {
        runs.map { "\($0.properties.fontName ?? "-"):\($0.text)" }
    }

    func testSameLengthIsCutAtTheRunBoundaries() throws {
        var runs = [run("a□", font: "Symbol"), run("同", font: "A"), run("意b", font: "B")]
        XCTAssertEqual(try TextReplacementEngine.replace(runs: &runs, find: "□同意", with: "■不同"), 1)
        XCTAssertEqual(summary(runs), ["Symbol:a■", "A:不", "B:同b"])
    }

    func testSeveralSameLengthMatches() throws {
        var runs = [run("xa", font: "A"), run("byxa", font: "B"), run("b", font: "C")]
        XCTAssertEqual(try TextReplacementEngine.replace(runs: &runs, find: "ab", with: "12"), 2)
        XCTAssertEqual(summary(runs), ["A:x1", "B:2yx1", "C:2"])
    }

    func testAnotherLengthTakesTheFormattingOfTheFirstRun() throws {
        var runs = [run("a□", font: "Symbol"), run("同", font: "A"), run("意b", font: "B")]
        XCTAssertEqual(try TextReplacementEngine.replace(runs: &runs, find: "□同意", with: "■"), 1)
        XCTAssertEqual(summary(runs), ["Symbol:a■", "B:b"])
    }

    func testRegexMeasuresTheExpandedReplacement() throws {
        var runs = [run("ab", font: "A"), run("cd", font: "B")]
        let options = ReplaceOptions(regex: true)
        XCTAssertEqual(try TextReplacementEngine.replace(runs: &runs, find: "(b)(c)", with: "$2$1", options: options), 1)
        XCTAssertEqual(summary(runs), ["A:ac", "B:bd"])
    }

    /// Runs without text between the two stay where they are.
    func testMarkerAndFieldRunsBetweenAreKept() throws {
        var field = Run(text: "")
        field.rawXML = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>"
        var marker = Run(text: "")
        marker.rawElements = [RawElement(name: "commentReference", xml: "<w:commentReference w:id=\"1\"/>")]
        var runs = [run("ab", font: "A"), field, marker, run("cd", font: "B")]
        XCTAssertEqual(try TextReplacementEngine.replace(runs: &runs, find: "abcd", with: "1234"), 1)
        XCTAssertEqual(runs.map(\.text), ["12", "", "", "34"])
        XCTAssertEqual(runs[1].rawXML, field.rawXML)
        XCTAssertEqual(runs[2].rawElements?.count, 1)
    }

    func testHyperlinkAndFieldResultRuns() throws {
        var paragraph = Paragraph(runs: [])
        paragraph.hyperlinks = [Hyperlink(id: "h", runs: [run("ab", font: "A"), run("cd", font: "B")], anchor: "x")]
        paragraph.fieldSimples = [FieldSimple(instr: " REF x ", runs: [run("ab", font: "A"), run("cd", font: "B")])]
        var document = WordDocument()
        document.body.children = [.paragraph(paragraph)]
        XCTAssertEqual(try document.replaceText(find: "bc", with: "XY"), 2)
        guard case .paragraph(let result) = document.body.children[0] else { return XCTFail("no paragraph") }
        XCTAssertEqual(summary(result.hyperlinks[0].runs), ["A:aX", "B:Yd"])
        XCTAssertEqual(summary(result.fieldSimples[0].runs), ["A:aX", "B:Yd"])
    }

    func testTextElementsInAContentControl() throws {
        let xml = "<w:r><w:t>ab</w:t></w:r><w:r><w:t>cd</w:t></w:r>"
        let same = try TextReplacementEngine.replaceInContentXML(xml, find: "bc", with: "XY")
        XCTAssertEqual(same.replacements, 1)
        XCTAssertEqual(same.xml, "<w:r><w:t>aX</w:t></w:r><w:r><w:t>Yd</w:t></w:r>")
        let longer = try TextReplacementEngine.replaceInContentXML(xml, find: "bc", with: "XYZ")
        XCTAssertEqual(longer.xml, "<w:r><w:t>aXYZ</w:t></w:r><w:r><w:t>d</w:t></w:r>")
    }

    /// A cut can put a space at the edge of an element, where Word drops it
    /// unless the element says to preserve it.
    func testASpaceAtACutIsPreserved() throws {
        let xml = "<w:r><w:t>ab</w:t></w:r><w:r><w:t>cd</w:t></w:r>"
        let result = try TextReplacementEngine.replaceInContentXML(xml, find: "bc", with: " Y")
        XCTAssertEqual(
            result.xml, "<w:r><w:t xml:space=\"preserve\">a </w:t></w:r><w:r><w:t>Yd</w:t></w:r>")
    }

    /// A run that starts with a combining mark: the joined text counts one
    /// character less than the runs do, and everything after it was replaced
    /// one character too early.
    func testMatchesAfterARunThatStartsWithACombiningMark() throws {
        for regex in [false, true] {
            var runs = [Run(text: "e"), Run(text: "\u{301}xa"), Run(text: "bc")]
            XCTAssertEqual(try TextReplacementEngine.replace(
                runs: &runs, find: "ab", with: "12", options: ReplaceOptions(regex: regex)), 1)
            XCTAssertEqual(runs.map(\.text), ["e", "\u{301}x1", "2c"])

            let xml = "<w:r><w:t>e</w:t></w:r><w:r><w:t>\u{301}xabc</w:t></w:r>"
            let result = try TextReplacementEngine.replaceInContentXML(
                xml, find: "b", with: "--", options: ReplaceOptions(regex: regex))
            XCTAssertEqual(Array(result.xml.unicodeScalars),
                           Array("<w:r><w:t>e</w:t></w:r><w:r><w:t>\u{301}xa--c</w:t></w:r>".unicodeScalars))
        }
    }
}
