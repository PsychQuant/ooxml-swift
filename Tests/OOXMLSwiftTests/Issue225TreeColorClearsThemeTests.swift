import Foundation
import XCTest
@testable import OOXMLSwift

/// Regression tests for [PsychQuant/ooxml-swift#225](https://github.com/PsychQuant/ooxml-swift/issues/225).
///
/// The tree / op-log colour edit reused an existing `<w:color>` and set only
/// `w:val`. A `w:themeColor` (and its `w:themeTint` / `w:themeShade`) already
/// on the node stayed, and Word gives the theme colour precedence, so the new
/// colour had no visible effect on a theme-coloured run. The typed path
/// clears the theme triple when a literal colour is set (#223); these pin the
/// same rule on the tree path.
final class Issue225TreeColorClearsThemeTests: XCTestCase {

    private func attr(_ name: String, _ value: String) -> XmlAttribute {
        XmlAttribute(prefix: "w", localName: name, value: value)
    }

    /// One run whose `<w:rPr>` holds the given children.
    private func makeBody(rPrChildren: [XmlNode]) -> (XmlTree, ElementID) {
        let runUUID = UUID()
        let wt = XmlNode.element(prefix: "w", localName: "t", children: [XmlNode.text("hello")])
        var runChildren: [XmlNode] = []
        if !rPrChildren.isEmpty {
            runChildren.append(XmlNode.element(prefix: "w", localName: "rPr", children: rPrChildren))
        }
        runChildren.append(wt)
        let wr = XmlNode.element(prefix: "w", localName: "r", children: runChildren)
        wr.libraryUUID = runUUID
        let wp = XmlNode.element(prefix: "w", localName: "p", children: [wr])
        let body = XmlNode.element(prefix: "w", localName: "body", children: [wp])
        let doc = XmlNode.element(prefix: "w", localName: "document", children: [body])
        return (XmlTree.synthesized(root: doc), ElementID(libraryUUID: runUUID))
    }

    private func colorNode(attributes: [XmlAttribute]) -> XmlNode {
        let node = XmlNode.element(prefix: "w", localName: "color")
        node.attributes = attributes
        return node
    }

    private func rPrChild(_ localName: String, _ tree: XmlTree, runID: ElementID) -> XmlNode? {
        OperationReducer.findNode(elementID: runID, in: tree)?
            .children.first(where: { $0.kind == .element && $0.localName == "rPr" })?
            .children.first(where: { $0.kind == .element && $0.localName == localName })
    }

    private func attributeNames(_ node: XmlNode) -> [String] {
        node.attributes.map { "\($0.prefix ?? ""):\($0.localName)" }.sorted()
    }

    /// The issue's example: `<w:color w:val="000000" w:themeColor="text1"/>`.
    func testSettingColorDropsThemeColor() throws {
        let (base, runID) = makeBody(rPrChildren: [
            colorNode(attributes: [attr("val", "000000"), attr("themeColor", "text1")])
        ])
        var log = OperationLog()
        log.append(.setRunFormat(target: runID, format: RunFormatPayload(color: "FF0000")), source: .swift)

        let result = try OperationReducer.materialize(log: log, base: base)
        let color = try XCTUnwrap(rPrChild("color", result, runID: runID))
        XCTAssertEqual(color.attributeValue(prefix: "w", localName: "val"), "FF0000")
        XCTAssertNil(color.attributeValue(prefix: "w", localName: "themeColor"),
                     "a stale w:themeColor wins over w:val in Word")
        XCTAssertEqual(attributeNames(color), ["w:val"])
    }

    func testSettingColorDropsThemeTintAndShadeToo() throws {
        let (base, runID) = makeBody(rPrChildren: [
            colorNode(attributes: [
                attr("val", "2F5496"), attr("themeColor", "accent1"),
                attr("themeTint", "99"), attr("themeShade", "BF"),
            ])
        ])
        var log = OperationLog()
        log.append(.setRunFormat(target: runID, format: RunFormatPayload(color: "00AA00")), source: .swift)

        let result = try OperationReducer.materialize(log: log, base: base)
        let color = try XCTUnwrap(rPrChild("color", result, runID: runID))
        XCTAssertEqual(attributeNames(color), ["w:val"])
        XCTAssertEqual(color.attributeValue(prefix: "w", localName: "val"), "00AA00")
    }

    /// A node with a theme colour and no `w:val` (not schema-valid, since
    /// `w:val` is required, but a hand-built tree can hold one).
    func testSettingColorOnThemeOnlyNodeLeavesOnlyVal() throws {
        let (base, runID) = makeBody(rPrChildren: [
            colorNode(attributes: [attr("themeColor", "accent2")])
        ])
        var log = OperationLog()
        log.append(.setRunFormat(target: runID, format: RunFormatPayload(color: "123456")), source: .swift)

        let result = try OperationReducer.materialize(log: log, base: base)
        let color = try XCTUnwrap(rPrChild("color", result, runID: runID))
        XCTAssertEqual(attributeNames(color), ["w:val"])
        XCTAssertEqual(color.attributeValue(prefix: "w", localName: "val"), "123456")
    }

    /// Attributes the rule does not name stay (a foreign-namespace attribute
    /// on the same node is not ours to drop).
    func testOtherAttributesOnColorNodeSurvive() throws {
        let foreign = XmlAttribute(prefix: "w14", localName: "themeColor", value: "keep")
        let (base, runID) = makeBody(rPrChildren: [
            colorNode(attributes: [attr("val", "000000"), attr("themeColor", "text1"), foreign])
        ])
        var log = OperationLog()
        log.append(.setRunFormat(target: runID, format: RunFormatPayload(color: "FF0000")), source: .swift)

        let result = try OperationReducer.materialize(log: log, base: base)
        let color = try XCTUnwrap(rPrChild("color", result, runID: runID))
        XCTAssertEqual(attributeNames(color), ["w14:themeColor", "w:val"])
    }

    /// An edit that does not set a colour leaves a theme-coloured run alone.
    func testFormatWithoutColorKeepsThemeColor() throws {
        let (base, runID) = makeBody(rPrChildren: [
            colorNode(attributes: [attr("val", "000000"), attr("themeColor", "text1"), attr("themeTint", "80")])
        ])
        var log = OperationLog()
        log.append(.setRunFormat(target: runID, format: RunFormatPayload(bold: true, fontSizeHalfPoints: 28)), source: .swift)

        let result = try OperationReducer.materialize(log: log, base: base)
        let color = try XCTUnwrap(rPrChild("color", result, runID: runID))
        XCTAssertEqual(attributeNames(color), ["w:themeColor", "w:themeTint", "w:val"])
        XCTAssertEqual(color.attributeValue(prefix: "w", localName: "val"), "000000")
    }

    /// The underline's own theme colour lives on `<w:u>`, not `<w:color>`;
    /// a text colour edit does not touch it.
    func testUnderlineThemeColorIsNotTouched() throws {
        let underline = XmlNode.element(prefix: "w", localName: "u")
        underline.attributes = [attr("val", "single"), attr("color", "000000"), attr("themeColor", "text1")]
        let (base, runID) = makeBody(rPrChildren: [
            underline,
            colorNode(attributes: [attr("val", "000000"), attr("themeColor", "text1")]),
        ])
        var log = OperationLog()
        log.append(.setRunFormat(target: runID, format: RunFormatPayload(color: "FF0000")), source: .swift)

        let result = try OperationReducer.materialize(log: log, base: base)
        let u = try XCTUnwrap(rPrChild("u", result, runID: runID))
        XCTAssertEqual(attributeNames(u), ["w:color", "w:themeColor", "w:val"])
        let color = try XCTUnwrap(rPrChild("color", result, runID: runID))
        XCTAssertEqual(attributeNames(color), ["w:val"])
    }

    /// A run with no colour yet still gets a plain `<w:color w:val>`.
    func testSettingColorOnPlainRunStillWorks() throws {
        let (base, runID) = makeBody(rPrChildren: [])
        var log = OperationLog()
        log.append(.setRunFormat(target: runID, format: RunFormatPayload(color: "FF0000")), source: .swift)

        let result = try OperationReducer.materialize(log: log, base: base)
        let color = try XCTUnwrap(rPrChild("color", result, runID: runID))
        XCTAssertEqual(attributeNames(color), ["w:val"])
        XCTAssertEqual(color.attributeValue(prefix: "w", localName: "val"), "FF0000")
    }

    /// The value already equals the new colour; the theme attributes still go.
    func testSettingSameColorValueStillDropsThemeColor() throws {
        let (base, runID) = makeBody(rPrChildren: [
            colorNode(attributes: [attr("val", "FF0000"), attr("themeColor", "accent2"), attr("themeShade", "BF")])
        ])
        var log = OperationLog()
        log.append(.setRunFormat(target: runID, format: RunFormatPayload(color: "FF0000")), source: .swift)

        let result = try OperationReducer.materialize(log: log, base: base)
        let color = try XCTUnwrap(rPrChild("color", result, runID: runID))
        XCTAssertEqual(attributeNames(color), ["w:val"])
        XCTAssertEqual(color.attributeValue(prefix: "w", localName: "val"), "FF0000")
    }

    /// Same rule on a tree parsed from bytes and written back: the serialized
    /// `<w:color>` carries the new value and no theme attribute, and the rest
    /// of the run is untouched.
    func testParsedTreeRoundTripDropsThemeAttributes() throws {
        let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        let source = "<w:document xmlns:w=\"\(w)\"><w:body><w:p><w:r><w:rPr>"
            + "<w:b/><w:color w:val=\"2F5496\" w:themeColor=\"accent1\" w:themeShade=\"BF\"/><w:sz w:val=\"28\"/>"
            + "</w:rPr><w:t>hello</w:t></w:r></w:p></w:body></w:document>"
        let base = try XmlTreeReader.parse(Data(source.utf8))
        func firstElement(_ name: String, in node: XmlNode) -> XmlNode? {
            if node.kind == .element && node.localName == name { return node }
            for child in node.children {
                if let found = firstElement(name, in: child) { return found }
            }
            return nil
        }
        let run = try XCTUnwrap(firstElement("r", in: base.root))
        let runUUID = UUID()
        run.libraryUUID = runUUID

        var log = OperationLog()
        log.append(
            .setRunFormat(target: ElementID(libraryUUID: runUUID), format: RunFormatPayload(color: "FF0000")),
            source: .swift)
        let result = try OperationReducer.materialize(log: log, base: base)
        let xml = String(decoding: try XmlTreeWriter.serialize(result), as: UTF8.self)

        XCTAssertTrue(xml.contains("<w:color w:val=\"FF0000\"/>"), xml)
        XCTAssertFalse(xml.contains("themeColor"), xml)
        XCTAssertFalse(xml.contains("themeShade"), xml)
        XCTAssertTrue(xml.contains("<w:b/>"), xml)
        XCTAssertTrue(xml.contains("<w:sz w:val=\"28\"/>"), xml)
        XCTAssertTrue(xml.contains("<w:t>hello</w:t>"), xml)
    }
}
