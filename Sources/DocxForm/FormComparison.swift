// FormComparison.swift — what differs between two filled copies of one form
// (macdoc#333).
//
// Meant for making a blank template out of filled copies: whatever only one
// copy has was put there by whoever filled it in. Tables are paired by
// document order and cells by their place on the grid; tables whose grids do
// not line up are reported once and never compared cell by cell, because the
// pairing would be a guess. What both copies have is taken as the form itself
// and not reported.
//
// Read-only. Not compared: paragraphs outside tables, text boxes, images.

import Foundation

/// The parts of a .docx package a comparison reads.
public struct FormComparisonInput {
    public let documentXML: [UInt8]
    /// `docProps/core.xml`; nil when the package has none, which counts as
    /// both properties being empty.
    public let corePropertiesXML: [UInt8]?

    public init(documentXML: [UInt8], corePropertiesXML: [UInt8]?) {
        self.documentXML = documentXML
        self.corePropertiesXML = corePropertiesXML
    }
}

/// A stretch of cell text drawn with one highlight or shading.
public struct FormattedText: Equatable {
    /// `w:highlight`'s value, or `w:shd`'s pattern and fill as `clear/FFFF00`.
    public let value: String
    public let text: String

    public init(value: String, text: String) {
        self.value = value
        self.text = text
    }
}

/// Why two tables were not compared cell by cell.
public enum TableMismatch: Equatable {
    case onlyInFirst
    case onlyInSecond
    case size(firstRows: Int, firstColumns: Int, secondRows: Int, secondColumns: Int)
    /// Same size, but cells are merged differently: the grid positions of the
    /// cells only one side has.
    case mergedCells(first: [String], second: [String])
    /// The reason the grid cannot be read, for each side where that is so.
    case unreadable(first: String?, second: String?)
}

public enum FormDifference: Equatable {
    case table(Int, TableMismatch)
    case text(CellPosition, first: String, second: String)
    /// Text in a continuation cell of a vertical merge, which Word hides.
    case hiddenText(CellPosition, first: String, second: String)
    /// Each side lists only what the other side does not have.
    case highlight(CellPosition, first: [FormattedText], second: [FormattedText])
    case shading(CellPosition, first: [FormattedText], second: [FormattedText])
    case creator(first: String, second: String)
    case lastModifiedBy(first: String, second: String)
}

public enum FormComparison {
    public static let corePropertiesPart = "docProps/core.xml"

    /// Differences in document order, document properties last. Throws
    /// `XMLScanError` when a part cannot be read.
    public static func compare(_ first: FormComparisonInput, _ second: FormComparisonInput) throws -> [FormDifference] {
        let a = try XMLTagIndex(first.documentXML), b = try XMLTagIndex(second.documentXML)
        let tablesA = a.elements(named: "w:tbl"), tablesB = b.elements(named: "w:tbl")
        var out: [FormDifference] = []
        for k in 0..<max(tablesA.count, tablesB.count) {
            if k >= tablesB.count {
                out.append(.table(k + 1, .onlyInFirst))
            } else if k >= tablesA.count {
                out.append(.table(k + 1, .onlyInSecond))
            } else {
                out += compareTables(number: k + 1, tablesA[k], in: a, tablesB[k], in: b)
            }
        }

        let propertiesA = try CoreProperties(first.corePropertiesXML)
        let propertiesB = try CoreProperties(second.corePropertiesXML)
        if propertiesA.creator != propertiesB.creator {
            out.append(.creator(first: propertiesA.creator, second: propertiesB.creator))
        }
        if propertiesA.lastModifiedBy != propertiesB.lastModifiedBy {
            out.append(.lastModifiedBy(first: propertiesA.lastModifiedBy, second: propertiesB.lastModifiedBy))
        }
        return out
    }

    // MARK: Tables

    private static func compareTables(number: Int, _ tableA: Int, in a: XMLTagIndex,
                                      _ tableB: Int, in b: XMLTagIndex) -> [FormDifference] {
        let gridA: TableGrid, gridB: TableGrid
        switch (readGrid(tableA, in: a), readGrid(tableB, in: b)) {
        case (.success(let x), .success(let y)): (gridA, gridB) = (x, y)
        case (let x, let y):
            return [.table(number, .unreadable(first: x.failureDetail, second: y.failureDetail))]
        }
        guard gridA.rowCount == gridB.rowCount, gridA.columnCount == gridB.columnCount else {
            return [.table(number, .size(firstRows: gridA.rowCount, firstColumns: gridA.columnCount,
                                         secondRows: gridB.rowCount, secondColumns: gridB.columnCount))]
        }
        let labelsA = gridA.cells.map(\.label), labelsB = gridB.cells.map(\.label)
        guard labelsA == labelsB else {
            let (setA, setB) = (Set(labelsA), Set(labelsB))
            return [.table(number, .mergedCells(first: labelsA.filter { !setB.contains($0) },
                                                second: labelsB.filter { !setA.contains($0) }))]
        }

        var out: [FormDifference] = []
        for (cellA, cellB) in zip(gridA.cells, gridB.cells) {
            let position = CellPosition.cell(table: number, rows: cellA.rows, columns: cellA.columns)
            let contentA = CellContent(of: cellA.tc, in: a), contentB = CellContent(of: cellB.tc, in: b)
            let sameText = contentA.text == contentB.text
            if !sameText { out.append(.text(position, first: contentA.text, second: contentB.text)) }

            let highlight = difference(contentA.highlights, contentB.highlights, comparingOffsets: sameText)
            if !highlight.first.isEmpty || !highlight.second.isEmpty {
                out.append(.highlight(position, first: highlight.first, second: highlight.second))
            }
            let shading = difference(contentA.shadings, contentB.shadings, comparingOffsets: sameText)
            if !shading.first.isEmpty || !shading.second.isEmpty {
                out.append(.shading(position, first: shading.first, second: shading.second))
            }
        }
        // Equal cells imply equal continuation cells, so these pair up too.
        for (cellA, cellB) in zip(gridA.continuations, gridB.continuations) {
            let textA = CellContent(of: cellA.tc, in: a).text, textB = CellContent(of: cellB.tc, in: b).text
            if textA != textB {
                out.append(.hiddenText(.cell(table: number, rows: cellA.rows, columns: cellA.columns),
                                       first: textA, second: textB))
            }
        }
        return out
    }

    private static func readGrid(_ table: Int, in index: XMLTagIndex) -> Result<TableGrid, TableGrid.Unreadable> {
        do {
            return .success(try TableGrid(table: table, in: index))
        } catch let error as TableGrid.Unreadable {
            return .failure(error)
        } catch {
            return .failure(TableGrid.Unreadable(detail: "\(error)"))
        }
    }

    /// Removes what both sides have. Offsets count only when the cell text is
    /// the same on both sides: they tell a mark on the first box from the same
    /// mark on the second. When the text differs, everything after the
    /// difference has moved, so only value and text are compared.
    private static func difference(_ a: [CellContent.Span], _ b: [CellContent.Span],
                                   comparingOffsets: Bool) -> (first: [FormattedText], second: [FormattedText]) {
        func matches(_ x: CellContent.Span, _ y: CellContent.Span) -> Bool {
            x.formatted == y.formatted && (!comparingOffsets || x.offset == y.offset)
        }
        var onlyA: [FormattedText] = []
        var rest = b
        for span in a {
            if let k = rest.firstIndex(where: { matches(span, $0) }) {
                rest.remove(at: k)
            } else {
                onlyA.append(span.formatted)
            }
        }
        return (onlyA, rest.map(\.formatted))
    }
}

private extension Result where Failure == TableGrid.Unreadable {
    var failureDetail: String? {
        if case .failure(let error) = self { return error.detail }
        return nil
    }
}

/// The text of one cell's own paragraphs (not of nested tables or text boxes)
/// and the stretches of it that carry a highlight or shading.
private struct CellContent {
    struct Span {
        let offset: Int
        var formatted: FormattedText
    }

    private(set) var text = ""
    private(set) var highlights: [Span] = []
    private(set) var shadings: [Span] = []

    init(of tc: Int, in index: XMLTagIndex) {
        let paragraphs = FormOperations.flattenBlocks(index.children(of: tc), in: index)
            .filter { index.tags[$0].name == "w:p" }
        for (k, p) in paragraphs.enumerated() {
            if k > 0 { text += "\n" }
            var openHighlight = false, openShading = false
            for run in index.descendants(of: p)
            where ["w:r", "m:r"].contains(index.tags[run].name) && index.ancestor(of: run, named: "w:p") == p {
                let piece = Self.text(of: run, in: index)
                guard !piece.isEmpty else { continue }
                let rPr = index.child(of: run, named: "w:rPr")
                let offset = text.unicodeScalars.count
                openHighlight = Self.add(rPr.flatMap { Self.highlight(in: $0, index) }, piece, at: offset,
                                         continuing: openHighlight, to: &highlights)
                openShading = Self.add(rPr.flatMap { Self.shading(in: $0, index) }, piece, at: offset,
                                       continuing: openShading, to: &shadings)
                text += piece
            }
        }
    }

    /// Appends to the previous span when it reaches up to this run with the
    /// same value, so how the text is split into runs makes no difference.
    private static func add(_ value: String?, _ piece: String, at offset: Int, continuing: Bool,
                            to spans: inout [Span]) -> Bool {
        guard let value else { return false }
        if continuing, let last = spans.last, last.formatted.value == value {
            spans[spans.count - 1].formatted = FormattedText(value: value, text: last.formatted.text + piece)
        } else {
            spans.append(Span(offset: offset, formatted: FormattedText(value: value, text: piece)))
        }
        return true
    }

    private static func text(of run: Int, in index: XMLTagIndex) -> String {
        var out = ""
        for child in index.children(of: run) {
            switch index.tags[child].name {
            case "w:t", "m:t": out += index.text(of: child)
            case "w:tab": out += "\t"
            case "w:br", "w:cr": out += "\n"
            case "w:noBreakHyphen": out += "\u{2011}"
            case "w:sym":
                // A ticked box is often a symbol-font character with no w:t.
                if let code = index.attribute("w:char", of: child).flatMap({ UInt32($0, radix: 16) }),
                   let scalar = Unicode.Scalar(code) {
                    out.unicodeScalars.append(scalar)
                }
            default: break
            }
        }
        return out
    }

    private static func highlight(in rPr: Int, _ index: XMLTagIndex) -> String? {
        guard let element = index.child(of: rPr, named: "w:highlight"),
              let value = index.attribute("w:val", of: element), value != "none" else { return nil }
        return value
    }

    /// nil when the shading draws nothing: no pattern over an automatic fill.
    private static func shading(in rPr: Int, _ index: XMLTagIndex) -> String? {
        guard let element = index.child(of: rPr, named: "w:shd") else { return nil }
        let pattern = index.attribute("w:val", of: element) ?? "clear"
        let fill = index.attribute("w:themeFill", of: element)
            ?? index.attribute("w:fill", of: element)?.uppercased() ?? "AUTO"
        if ["clear", "nil"].contains(pattern), fill == "AUTO" { return nil }
        return "\(pattern)/\(fill == "AUTO" ? "auto" : fill)"
    }
}

private struct CoreProperties {
    var creator = ""
    var lastModifiedBy = ""

    init(_ xml: [UInt8]?) throws {
        guard let xml else { return }
        let index = try XMLTagIndex(xml)
        guard let root = index.tags.indices.first else { return }
        for element in index.children(of: root) {
            // Prefixes are the producer's choice; the two local names are not.
            switch index.tags[element].name.split(separator: ":").last {
            case "creator": creator = index.text(of: element)
            case "lastModifiedBy": lastModifiedBy = index.text(of: element)
            default: break
            }
        }
    }
}
