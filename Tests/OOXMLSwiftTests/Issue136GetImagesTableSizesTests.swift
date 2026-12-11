import Foundation
import XCTest
@testable import OOXMLSwift

/// Regression tests for [PsychQuant/ooxml-swift#136](https://github.com/PsychQuant/ooxml-swift/issues/136).
///
/// `WordDocument.getImages()` looked for each image's `Drawing` only in the
/// runs of top-level body paragraphs. An image inside a table cell (the usual
/// side-by-side layout) came back as `0x0`, which reads the same as an image
/// the body never references.
final class Issue136GetImagesTableSizesTests: XCTestCase {

    private func image(_ id: String) -> ImageReference {
        ImageReference(id: id, fileName: "\(id).png", contentType: "image/png", data: Data([0x89]))
    }

    /// A paragraph holding one drawing of `widthPx` x `heightPx`.
    private func paragraph(imageId: String, widthPx: Int, heightPx: Int) -> Paragraph {
        var run = Run(text: "")
        run.drawing = Drawing(
            width: widthPx * Drawing.emuPerPixel,
            height: heightPx * Drawing.emuPerPixel,
            imageId: imageId)
        return Paragraph(runs: [run])
    }

    private func table(cellParagraphs: [Paragraph], nested: [Table] = []) -> Table {
        var cell = TableCell(paragraphs: cellParagraphs)
        cell.nestedTables = nested
        return Table(rows: [TableRow(cells: [cell])])
    }

    private func size(of id: String, in doc: WordDocument) -> [Int]? {
        doc.getImages().first(where: { $0.id == id }).map { [$0.widthPx, $0.heightPx] }
    }

    /// The issue's reproduction: a 1x1 table whose cell paragraph holds the drawing.
    func testImageInsideTableCellReportsItsSize() {
        var doc = WordDocument()
        doc.images = [image("rId5")]
        doc.body.children = [
            .table(table(cellParagraphs: [paragraph(imageId: "rId5", widthPx: 120, heightPx: 80)]))
        ]
        XCTAssertEqual(size(of: "rId5", in: doc), [120, 80])
    }

    func testImageInsideNestedTableReportsItsSize() {
        var doc = WordDocument()
        doc.images = [image("rId5")]
        let inner = table(cellParagraphs: [paragraph(imageId: "rId5", widthPx: 64, heightPx: 48)])
        doc.body.children = [
            .table(table(cellParagraphs: [Paragraph(text: "outer")], nested: [inner]))
        ]
        XCTAssertEqual(size(of: "rId5", in: doc), [64, 48])
    }

    func testImageInsideBlockLevelContentControlReportsItsSize() {
        var doc = WordDocument()
        doc.images = [image("rId5")]
        doc.body.children = [
            .contentControl(
                ContentControl(sdt: StructuredDocumentTag(id: 1, tag: "pic"), content: ""),
                children: [.paragraph(paragraph(imageId: "rId5", widthPx: 30, heightPx: 20))])
        ]
        XCTAssertEqual(size(of: "rId5", in: doc), [30, 20])
    }

    /// A clickable picture: the drawing's run sits inside a hyperlink.
    func testImageInsideHyperlinkReportsItsSize() {
        var doc = WordDocument()
        doc.images = [image("rId5")]
        var linkRun = Run(text: "")
        linkRun.drawing = Drawing(
            width: 50 * Drawing.emuPerPixel, height: 40 * Drawing.emuPerPixel, imageId: "rId5")
        var link = Hyperlink.external(id: "h1", text: "", url: "https://example.com", relationshipId: "rId9")
        link.runs = [linkRun]
        var para = Paragraph(text: "see ")
        para.hyperlinks = [link]
        doc.body.children = [.paragraph(para)]
        XCTAssertEqual(size(of: "rId5", in: doc), [50, 40])
    }

    /// A drawing in the result runs of a simple field (`<w:fldSimple>`).
    func testImageInsideSimpleFieldReportsItsSize() {
        var doc = WordDocument()
        doc.images = [image("rId5")]
        var para = Paragraph(text: "before")
        para.fieldSimples = [
            FieldSimple(
                instr: " INCLUDEPICTURE \"a.png\" ",
                runs: paragraph(imageId: "rId5", widthPx: 90, heightPx: 60).runs)
        ]
        doc.body.children = [.table(table(cellParagraphs: [para]))]
        XCTAssertEqual(size(of: "rId5", in: doc), [90, 60])
    }

    func testTopLevelImageStillReportsItsSize() {
        var doc = WordDocument()
        doc.images = [image("rId5"), image("rId6")]
        doc.body.children = [
            .paragraph(paragraph(imageId: "rId5", widthPx: 10, heightPx: 20)),
            .table(table(cellParagraphs: [paragraph(imageId: "rId6", widthPx: 30, heightPx: 40)])),
        ]
        XCTAssertEqual(size(of: "rId5", in: doc), [10, 20])
        XCTAssertEqual(size(of: "rId6", in: doc), [30, 40])
    }

    /// An image nothing in the body references is still `0x0`.
    func testUnreferencedImageStaysZero() {
        var doc = WordDocument()
        doc.images = [image("rId5")]
        doc.body.children = [.paragraph(Paragraph(text: "no picture"))]
        XCTAssertEqual(size(of: "rId5", in: doc), [0, 0])
    }

    /// Headers have their own relationships part, so `rId5` there is a
    /// different target. A header drawing must not size a body image.
    func testHeaderDrawingWithSameRelationshipIdIsNotUsed() {
        var doc = WordDocument()
        doc.images = [image("rId5")]
        doc.body.children = [.paragraph(Paragraph(text: "no picture"))]
        var header = Header(id: "rId8", paragraphs: [], type: .default)
        header.bodyChildren = [.paragraph(paragraph(imageId: "rId5", widthPx: 999, heightPx: 999))]
        doc.headers = [header]
        XCTAssertEqual(size(of: "rId5", in: doc), [0, 0])
    }

    /// Same image referenced more than once: unchanged from before the fix
    /// (first drawing within a paragraph, last paragraph in document order).
    func testRepeatedImageKeepsExistingPick() {
        var doc = WordDocument()
        doc.images = [image("rId5")]
        var twoInOne = paragraph(imageId: "rId5", widthPx: 10, heightPx: 10)
        twoInOne.runs += paragraph(imageId: "rId5", widthPx: 20, heightPx: 20).runs
        doc.body.children = [.paragraph(twoInOne)]
        XCTAssertEqual(size(of: "rId5", in: doc), [10, 10], "first drawing within a paragraph")

        doc.body.children = [
            .paragraph(paragraph(imageId: "rId5", widthPx: 10, heightPx: 10)),
            .paragraph(paragraph(imageId: "rId5", widthPx: 20, heightPx: 20)),
        ]
        XCTAssertEqual(size(of: "rId5", in: doc), [20, 20], "last paragraph in document order")
    }
}
