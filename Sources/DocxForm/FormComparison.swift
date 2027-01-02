// FormComparison.swift — what differs between two filled copies of one form
// (macdoc#333).
//
// Meant for making a blank template out of filled copies: whatever only one
// copy has was put there by whoever filled it in. Sibling tables are paired in
// order by their equal cells and layout, and cells by their place on the grid;
// a pair whose grids do not line up is reported once and never compared cell
// by cell, because the pairing would be a guess. What both copies have is
// taken as the form itself and not reported.
//
// Read-only. `FormComparison.compare` lists what is not compared.

import Foundation

/// The parts of a .docx package a comparison reads.
public struct FormComparisonInput {
    public let documentXML: [UInt8]
    /// `docProps/core.xml`; nil when the package has none, which counts as
    /// both properties being empty.
    public let corePropertiesXML: [UInt8]?
    /// `word/numbering.xml`. When either copy has none that can be read, list
    /// bullets are not compared.
    public let numberingXML: [UInt8]?

    public init(documentXML: [UInt8], corePropertiesXML: [UInt8]?, numberingXML: [UInt8]?) {
        self.documentXML = documentXML
        self.corePropertiesXML = corePropertiesXML
        self.numberingXML = numberingXML
    }
}

public enum FormComparisonError: Error, Equatable, CustomStringConvertible {
    /// The part's root is not `w:document`: another kind of part, or a
    /// document whose producer bound the namespace to another prefix.
    case notAWordDocument(root: String?)

    public var description: String {
        switch self {
        case .notAWordDocument(let root):
            return "主文件的根元素是 \(root.map { "<\($0)>" } ?? "空的")，不是 <w:document>，無法比對"
        }
    }
}

/// A stretch of cell text drawn with one highlight, shading or symbol font.
public struct FormattedText: Equatable {
    /// `w:highlight`'s value; `w:shd`'s pattern and fill as `clear/FFFF00`,
    /// followed by the pattern colour when the pattern draws with it
    /// (`solid/auto/000000`); or the font of a `w:sym` character.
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

/// Table numbers count every table in document order. They are the first
/// copy's, except in `.table(_, .onlyInSecond)`.
public enum FormDifference: Equatable {
    /// Tables nested in a table only one copy has are not listed separately.
    case table(Int, TableMismatch)
    /// The text as a reader sees it: a list bullet starts its paragraph, a
    /// legacy checkbox field reads ☒ or ☐, and a legacy dropdown its choice.
    case text(CellPosition, first: String, second: String)
    /// Text in a continuation cell of a vertical merge, which Word hides.
    case hiddenText(CellPosition, first: String, second: String)
    /// Each side lists only what the other side does not have.
    case highlight(CellPosition, first: [FormattedText], second: [FormattedText])
    case shading(CellPosition, first: [FormattedText], second: [FormattedText])
    /// The same symbol character in different fonts, which draws another glyph.
    case symbolFont(CellPosition, first: [FormattedText], second: [FormattedText])
    case creator(first: String, second: String)
    case lastModifiedBy(first: String, second: String)
}

public enum FormComparison {
    public static let corePropertiesPart = "docProps/core.xml"

    /// Differences in document order, document properties last. Throws
    /// `XMLScanError` when a part cannot be read and `FormComparisonError`
    /// when the main part is not a Word document.
    ///
    /// Not compared, so an empty result does not rule them out:
    /// - paragraphs outside tables, text boxes and images;
    /// - numbers Word generates, and list bullets from a paragraph style;
    /// - font colour, underline, strikethrough and other character formatting;
    /// - shading of a whole paragraph, cell or table (`w:shd` outside `w:rPr`),
    ///   and any highlight or shading that comes from a style;
    /// - the highlight or shading of an empty paragraph.
    ///
    /// Text a tracked change deleted or moved away does not count.
    public static func compare(_ first: FormComparisonInput, _ second: FormComparisonInput) throws -> [FormDifference] {
        var a = try FormCopy(first), b = try FormCopy(second)
        // Bullets known on one side only would all look like differences.
        if a.numbering == nil || b.numbering == nil {
            a.numbering = nil
            b.numbering = nil
        }
        var out = compareTables(a.topLevelTables, in: a, b.topLevelTables, in: b)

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

    // MARK: Pairing tables

    /// Most table pairs the counterparts are searched over; beyond it sibling
    /// tables pair in order.
    private static let maxTablePairs = 1_000_000

    /// Compares two lists of sibling tables. Order alone would shift every
    /// table after an extra one, so tables that share cell texts pair first,
    /// always keeping both orders (see `counterparts`). What is left
    /// between two pairs is paired in order when both sides have equally many,
    /// and is otherwise reported as having no counterpart.
    private static func compareTables(_ tablesA: [Int], in a: FormCopy, _ tablesB: [Int], in b: FormCopy) -> [FormDifference] {
        var out: [FormDifference] = []
        var i = 0, j = 0
        func closeGap(before nextA: Int, _ nextB: Int) {
            let gapA = tablesA[i..<nextA], gapB = tablesB[j..<nextB]
            if gapA.count == gapB.count {
                for (x, y) in zip(gapA, gapB) { out += compareTable(x, in: a, y, in: b) }
            } else {
                out += gapA.map { .table(a.number(of: $0), .onlyInFirst) }
                out += gapB.map { .table(b.number(of: $0), .onlyInSecond) }
            }
        }
        for (x, y) in counterparts(tablesA, in: a, tablesB, in: b) {
            closeGap(before: x, y)
            out += compareTable(tablesA[x], in: a, tablesB[y], in: b)
            (i, j) = (x + 1, y + 1)
        }
        closeGap(before: tablesA.count, tablesB.count)
        return out
    }

    /// Pairs as many tables that share a cell text as possible, then those
    /// that share the most, then empty tables with the same layout. With equal
    /// counts, order stands unless it leaves more tables without anything in
    /// common: repeated blocks may hold the same values in another order.
    private static func counterparts(_ tablesA: [Int], in a: FormCopy, _ tablesB: [Int], in b: FormCopy) -> [(Int, Int)] {
        guard !tablesA.isEmpty, !tablesB.isEmpty, tablesA.count + tablesB.count > 2 else { return [] }
        guard tablesA.count <= maxTablePairs / tablesB.count else {
            return (0..<min(tablesA.count, tablesB.count)).map { ($0, $0) }
        }
        let outlinesA = tablesA.map { Outline($0, in: a) }, outlinesB = tablesB.map { Outline($0, in: b) }
        // One equal cell outweighs any number of tables that only look alike,
        // and one more pair with an equal cell any number of equal cells.
        let equalCell = min(tablesA.count, tablesB.count) + 1
        let sharingPair = equalCell * (outlinesA.reduce(1) { $0 + $1.cellCount })
        func scored(_ x: Outline, _ y: Outline) -> Int {
            let equal = x.equalCells(y)
            return equal > 0 ? sharingPair + equal * equalCell : (x.looksLike(y) ? 1 : 0)
        }
        // best[i][j]: the highest score when pairing tables i... with j... in order.
        var best = [[Int]](repeating: [Int](repeating: 0, count: tablesB.count + 1), count: tablesA.count + 1)
        var score = best
        for i in tablesA.indices.reversed() {
            for j in tablesB.indices.reversed() {
                score[i][j] = scored(outlinesA[i], outlinesB[j])
                best[i][j] = max(best[i + 1][j], best[i][j + 1], score[i][j] + best[i + 1][j + 1])
            }
        }
        if tablesA.count == tablesB.count {
            let sharingInOrder = tablesA.indices.filter { score[$0][$0] >= sharingPair }.count
            if best[0][0] / sharingPair <= sharingInOrder { return tablesA.indices.map { ($0, $0) } }
        }
        var pairs: [(Int, Int)] = []
        var i = 0, j = 0
        while i < tablesA.count, j < tablesB.count {
            if score[i][j] > 0, best[i][j] == score[i][j] + best[i + 1][j + 1] {
                pairs.append((i, j))
                (i, j) = (i + 1, j + 1)
            } else if best[i][j] == best[i + 1][j] {
                i += 1
            } else {
                j += 1
            }
        }
        return pairs
    }

    /// A table's layout and cell texts, for finding its counterpart.
    private struct Outline {
        /// The cells' grid positions, or why the grid cannot be read.
        private let layout: [String]
        private let texts: [String]
        /// Texts of the cells of nested tables: a layout table has no others.
        private let nested: [String: Int]

        init(_ table: Int, in copy: FormCopy) {
            var nested: [String: Int] = [:]
            var pending = copy.tables(nestedIn: table)
            while let inner = pending.popLast() {
                pending += copy.tables(nestedIn: inner)
                for cell in (try? readGrid(inner, in: copy.index).get())?.cells ?? [] {
                    nested[CellContent(of: cell.tc, in: copy).text, default: 0] += 1
                }
            }
            self.nested = nested.filter { !Self.isBlank($0.key) }
            switch readGrid(table, in: copy.index) {
            case .success(let grid):
                layout = grid.cells.map(\.label)
                texts = grid.cells.map { CellContent(of: $0.tc, in: copy).text }
            case .failure(let error):
                layout = [error.detail]
                texts = []
            }
        }

        var cellCount: Int { texts.count + nested.values.reduce(0, +) }

        /// Cells with the same text: at the same place when the layouts
        /// agree, anywhere when they do not (a row may have been added).
        func equalCells(_ other: Outline) -> Int {
            let own = layout == other.layout
                ? zip(texts, other.texts).filter { $0 == $1 && !Self.isBlank($0) }.count
                : Self.common(Self.counted(texts), Self.counted(other.texts))
            return own + Self.common(nested, other.nested)
        }

        /// The same layout, with nothing written in at least one of the two.
        func looksLike(_ other: Outline) -> Bool {
            layout == other.layout && (isEmpty || other.isEmpty)
        }

        private var isEmpty: Bool { nested.isEmpty && texts.allSatisfy(Self.isBlank) }

        private static func counted(_ texts: [String]) -> [String: Int] {
            Dictionary(texts.filter { !isBlank($0) }.map { ($0, 1) }, uniquingKeysWith: +)
        }

        private static func common(_ a: [String: Int], _ b: [String: Int]) -> Int {
            a.reduce(0) { $0 + min($1.value, b[$1.key] ?? 0) }
        }

        private static func isBlank(_ text: String) -> Bool { text.allSatisfy(\.isWhitespace) }
    }

    // MARK: Comparing two tables

    private static func compareTable(_ tableA: Int, in a: FormCopy, _ tableB: Int, in b: FormCopy) -> [FormDifference] {
        let number = a.number(of: tableA)
        // Tables nested in a pair that does not line up still pair in order.
        func mismatch(_ reason: TableMismatch) -> [FormDifference] {
            [.table(number, reason)]
                + compareTables(a.tables(nestedIn: tableA), in: a, b.tables(nestedIn: tableB), in: b)
        }
        let gridA: TableGrid, gridB: TableGrid
        switch (readGrid(tableA, in: a.index), readGrid(tableB, in: b.index)) {
        case (.success(let x), .success(let y)): (gridA, gridB) = (x, y)
        case (let x, let y): return mismatch(.unreadable(first: x.failureDetail, second: y.failureDetail))
        }
        guard gridA.rowCount == gridB.rowCount, gridA.columnCount == gridB.columnCount else {
            return mismatch(.size(firstRows: gridA.rowCount, firstColumns: gridA.columnCount,
                                  secondRows: gridB.rowCount, secondColumns: gridB.columnCount))
        }
        let labelsA = gridA.cells.map(\.label), labelsB = gridB.cells.map(\.label)
        guard labelsA == labelsB else {
            let (setA, setB) = (Set(labelsA), Set(labelsB))
            return mismatch(.mergedCells(first: labelsA.filter { !setB.contains($0) },
                                         second: labelsB.filter { !setA.contains($0) }))
        }

        var out: [FormDifference] = []
        var nested: [FormDifference] = []
        for (cellA, cellB) in zip(gridA.cells, gridB.cells) {
            let position = CellPosition.cell(table: number, rows: cellA.rows, columns: cellA.columns)
            let contentA = CellContent(of: cellA.tc, in: a), contentB = CellContent(of: cellB.tc, in: b)
            if contentA.text != contentB.text {
                out.append(.text(position, first: contentA.text, second: contentB.text))
            }
            nested += compareTables(a.tables(inCell: cellA.tc), in: a, b.tables(inCell: cellB.tc), in: b)
            guard contentA.isMarked || contentB.isMarked else { continue }
            let alignment = CellContent.align(contentA, contentB)
            func marks(_ mark: KeyPath<CellContent.Unit, String?>,
                       _ make: (CellPosition, [FormattedText], [FormattedText]) -> FormDifference) {
                let onlyA = contentA.spans(of: mark, notIn: contentB, alignment: alignment.first)
                let onlyB = contentB.spans(of: mark, notIn: contentA, alignment: alignment.second)
                if !onlyA.isEmpty || !onlyB.isEmpty { out.append(make(position, onlyA, onlyB)) }
            }
            marks(\.highlight) { .highlight($0, first: $1, second: $2) }
            marks(\.shading) { .shading($0, first: $1, second: $2) }
            // A symbol on one side only is already a text difference.
            let fonts = CellContent.changedSymbolFonts(contentA, contentB, alignment: alignment.first)
            if !fonts.first.isEmpty { out.append(.symbolFont(position, first: fonts.first, second: fonts.second)) }
        }
        // Equal cells imply equal continuation cells, so these pair up too.
        for (cellA, cellB) in zip(gridA.continuations, gridB.continuations) {
            let textA = CellContent(of: cellA.tc, in: a).text, textB = CellContent(of: cellB.tc, in: b).text
            if textA != textB {
                out.append(.hiddenText(.cell(table: number, rows: cellA.rows, columns: cellA.columns),
                                       first: textA, second: textB))
            }
            nested += compareTables(a.tables(inCell: cellA.tc), in: a, b.tables(inCell: cellB.tc), in: b)
        }
        return out + nested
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
}

private extension Result where Failure == TableGrid.Unreadable {
    var failureDetail: String? {
        if case .failure(let error) = self { return error.detail }
        return nil
    }
}

/// One copy's parsed parts and its tables, grouped by what they sit in.
private struct FormCopy {
    let index: XMLTagIndex
    var numbering: NumberingLevels?
    private(set) var topLevelTables: [Int] = []
    private var numbers: [Int: Int] = [:]
    private var byCell: [Int: [Int]] = [:]
    private var byTable: [Int: [Int]] = [:]

    init(_ input: FormComparisonInput) throws {
        index = try XMLTagIndex(input.documentXML)
        guard let root = index.tags.first?.name, root == "w:document" else {
            throw FormComparisonError.notAWordDocument(root: index.tags.first?.name)
        }
        numbering = FormClassifier.numberingLevels(input.numberingXML)
        for (k, table) in index.elements(named: "w:tbl").enumerated() {
            numbers[table] = k + 1
            // Counted, so numbers agree with the classifier, but not compared.
            if index.ancestor(of: table, named: "w:txbxContent") != nil { continue }
            if let outer = index.ancestor(of: table, named: "w:tbl") {
                byTable[outer, default: []].append(table)
                if let cell = index.ancestor(of: table, named: "w:tc") { byCell[cell, default: []].append(table) }
            } else {
                topLevelTables.append(table)
            }
        }
    }

    func number(of table: Int) -> Int { numbers[table] ?? 0 }
    /// Tables directly inside one cell, or anywhere directly inside a table.
    func tables(inCell tc: Int) -> [Int] { byCell[tc] ?? [] }
    func tables(nestedIn table: Int) -> [Int] { byTable[table] ?? [] }
}

/// The text of one cell's own paragraphs (not of nested tables or text
/// boxes), character by character with the marks each one carries, so how the
/// text is split into runs makes no difference.
private struct CellContent {
    struct Unit {
        let scalar: Unicode.Scalar
        var highlight: String?
        var shading: String?
        /// Only for `w:sym`, where the font decides what the code draws.
        var symbolFont: String?
    }

    private var units: [Unit] = []
    var text: String { Self.string(units[...]) }
    var isMarked: Bool { units.contains { $0.highlight != nil || $0.shading != nil || $0.symbolFont != nil } }

    init(of tc: Int, in copy: FormCopy) {
        let index = copy.index
        let paragraphs = FormOperations.flattenBlocks(index.children(of: tc), in: index)
            .filter { index.tags[$0].name == "w:p" }
        var separator = ""
        // A paragraph whose mark is deleted or moved away joins the next one.
        var isJoined = false
        for p in paragraphs {
            let paragraphStart = units.count
            append(separator)
            let mark = index.child(of: p, named: "w:pPr").flatMap { index.child(of: $0, named: "w:rPr") }
            // A box is often the list bullet; a `%1` level is a generated number.
            if !isJoined, let reference = FormLocator.ownNumbering(of: p, in: index),
               let bullet = copy.numbering?.levelText(numId: reference.numId, ilvl: reference.ilvl),
               !bullet.contains("%") {
                let start = units.count
                append(bullet)
                // A bullet is drawn like its paragraph mark.
                if let mark { format(from: start, as: mark, in: index) }
            }
            let runStart = units.count
            for run in index.descendants(of: p)
            where ["w:r", "m:r"].contains(index.tags[run].name) && Self.isCurrent(run, in: p, index) {
                let start = units.count
                appendText(of: run, in: index)
                if let rPr = index.child(of: run, named: "w:rPr") { format(from: start, as: rPr, in: index) }
            }
            // Without its mark and its text, nothing of the paragraph is left.
            let isMarkGone = mark.map { index.child(of: $0, named: "w:del") ?? index.child(of: $0, named: "w:moveFrom") } ?? nil != nil
            if isMarkGone, units.count == runStart {
                units.removeSubrange(paragraphStart...)
            } else {
                separator = isMarkGone ? "" : "\n"
                isJoined = isMarkGone
            }
        }
    }

    private mutating func format(from start: Int, as rPr: Int, in index: XMLTagIndex) {
        guard start < units.count else { return }
        let highlight = Self.highlight(in: rPr, index), shading = Self.shading(in: rPr, index)
        for u in start..<units.count {
            units[u].highlight = highlight
            units[u].shading = shading
        }
    }

    /// False for a run of a text box, for one a tracked change deleted or
    /// moved away, and for the alternative Word keeps beside a fallback.
    private static func isCurrent(_ run: Int, in p: Int, _ index: XMLTagIndex) -> Bool {
        var current = index.tags[run].parent
        while let element = current, element != p {
            switch index.tags[element].name {
            case "w:p", "w:del", "w:moveFrom": return false
            case "mc:Choice":
                if let parent = index.tags[element].parent, index.child(of: parent, named: "mc:Fallback") != nil { return false }
            default: break
            }
            current = index.tags[element].parent
        }
        return current == p
    }

    private mutating func append(_ string: String, symbolFont: String? = nil) {
        units += string.unicodeScalars.map { Unit(scalar: $0, symbolFont: symbolFont) }
    }

    private mutating func appendText(of container: Int, in index: XMLTagIndex) {
        for child in index.children(of: container) {
            switch index.tags[child].name {
            case "w:t", "m:t": append(index.text(of: child))
            case "w:tab": append("\t")
            case "w:br", "w:cr": append("\n")
            case "w:noBreakHyphen": append("\u{2011}")
            case "w:sym":
                // A ticked box is often a symbol-font character with no w:t.
                if let code = index.attribute("w:char", of: child).flatMap({ UInt32($0, radix: 16) }),
                   let scalar = Unicode.Scalar(code) {
                    append(String(scalar), symbolFont: index.attribute("w:font", of: child) ?? "")
                }
            case "w:fldChar":
                if let data = index.child(of: child, named: "w:ffData") { append(Self.fieldState(data, index)) }
            case "mc:AlternateContent":
                // Emoji and some symbols: the fallback holds plain text.
                if let branch = index.child(of: child, named: "mc:Fallback") ?? index.child(of: child, named: "mc:Choice") {
                    appendText(of: branch, in: index)
                }
            default: break
            }
        }
    }

    /// What a legacy checkbox or dropdown shows. A text field's value is
    /// ordinary run text.
    private static func fieldState(_ data: Int, _ index: XMLTagIndex) -> String {
        if let box = index.child(of: data, named: "w:checkBox") {
            guard let state = index.child(of: box, named: "w:checked") ?? index.child(of: box, named: "w:default") else { return "☐" }
            return ["0", "false", "off"].contains(index.attribute("w:val", of: state) ?? "1") ? "☐" : "☒"
        }
        if let list = index.child(of: data, named: "w:ddList") {
            let entries = index.children(of: list).filter { index.tags[$0].name == "w:listEntry" }
            let choice = index.child(of: list, named: "w:result") ?? index.child(of: list, named: "w:default")
            let k = choice.flatMap { index.attribute("w:val", of: $0) }.flatMap { Int($0) } ?? 0
            return entries.indices.contains(k) ? index.attribute("w:val", of: entries[k]) ?? "" : ""
        }
        return ""
    }

    private static func highlight(in rPr: Int, _ index: XMLTagIndex) -> String? {
        guard let element = index.child(of: rPr, named: "w:highlight"),
              let value = index.attribute("w:val", of: element), value != "none" else { return nil }
        return value
    }

    /// nil when the shading draws nothing: no pattern over an automatic fill.
    private static func shading(in rPr: Int, _ index: XMLTagIndex) -> String? {
        guard let element = index.child(of: rPr, named: "w:shd") else { return nil }
        func color(_ plain: String, theme: String) -> String {
            if let name = index.attribute("w:\(theme)", of: element) {
                let tint = index.attribute("w:\(theme)Tint", of: element).map { "+tint\($0.uppercased())" } ?? ""
                let shade = index.attribute("w:\(theme)Shade", of: element).map { "+shade\($0.uppercased())" } ?? ""
                return name + tint + shade
            }
            let value = index.attribute(plain, of: element)?.uppercased() ?? "AUTO"
            return value == "AUTO" ? "auto" : value
        }
        let pattern = index.attribute("w:val", of: element) ?? "clear"
        let fill = color("w:fill", theme: "themeFill")
        switch pattern {
        case "nil": return nil
        case "clear": return fill == "auto" ? nil : "clear/\(fill)"
        default:
            // Unlike the fill's, the pattern colour's tint and shade are
            // `w:themeTint` and `w:themeShade`.
            var ink = color("w:color", theme: "themeColor")
            if index.attribute("w:themeColor", of: element) != nil {
                if let tint = index.attribute("w:themeTint", of: element) { ink += "+tint\(tint.uppercased())" }
                if let shade = index.attribute("w:themeShade", of: element) { ink += "+shade\(shade.uppercased())" }
            }
            return "\(pattern)/\(fill)/\(ink)"
        }
    }

    // MARK: Comparing marks

    /// Most character pairs the middle of two different texts is aligned over.
    /// Beyond it the middle counts as having no counterpart, so its marks are
    /// reported rather than dropped.
    private static let maxAlignedPairs = 1_000_000

    /// For each character, its counterpart in the other cell: the same
    /// position when the texts are equal, otherwise the common start and end
    /// and the longest common subsequence between them.
    static func align(_ a: CellContent, _ b: CellContent) -> (first: [Int?], second: [Int?]) {
        var first = [Int?](repeating: nil, count: a.units.count)
        var second = [Int?](repeating: nil, count: b.units.count)
        func pair(_ i: Int, _ j: Int) { first[i] = j; second[j] = i }
        func same(_ i: Int, _ j: Int) -> Bool { a.units[i].scalar == b.units[j].scalar }

        var start = 0, endA = a.units.count, endB = b.units.count
        while start < endA, start < endB, same(start, start) { pair(start, start); start += 1 }
        while endA > start, endB > start, same(endA - 1, endB - 1) { endA -= 1; endB -= 1; pair(endA, endB) }
        let rows = endA - start, columns = endB - start
        guard rows > 0, columns > 0, rows <= maxAlignedPairs / columns else { return (first, second) }

        var longest = [Int32](repeating: 0, count: (rows + 1) * (columns + 1))
        func at(_ i: Int, _ j: Int) -> Int { i * (columns + 1) + j }
        for i in (0..<rows).reversed() {
            for j in (0..<columns).reversed() {
                longest[at(i, j)] = same(start + i, start + j)
                    ? longest[at(i + 1, j + 1)] + 1
                    : max(longest[at(i + 1, j)], longest[at(i, j + 1)])
            }
        }
        var i = 0, j = 0
        while i < rows, j < columns {
            if same(start + i, start + j) {
                pair(start + i, start + j)
                i += 1
                j += 1
            } else if longest[at(i + 1, j)] >= longest[at(i, j + 1)] {
                i += 1
            } else {
                j += 1
            }
        }
        return (first, second)
    }

    /// The stretches carrying a mark that the other cell does not have there.
    /// Between two aligned characters the texts differ, but a field shaded in
    /// both copies is part of the form whatever was written in it: when both
    /// sides show the same marks in the same order, nothing is reported. That
    /// says nothing about a stretch too long to align, which may hold equal
    /// characters marked in different places, so its marks are reported.
    func spans(of mark: KeyPath<Unit, String?>, notIn other: CellContent, alignment: [Int?]) -> [FormattedText] {
        var isOnlyHere = [Bool](repeating: false, count: units.count)
        var u = 0
        while u < units.count {
            if let v = alignment[u] {
                isOnlyHere[u] = units[u][keyPath: mark] != other.units[v][keyPath: mark]
                u += 1
                continue
            }
            let start = u
            while u < units.count, alignment[u] == nil { u += 1 }
            // An aligned neighbour marked alike on both sides counts too: text
            // added inside or at the edge of a shaded field is still that field.
            func isAlike(_ i: Int) -> Bool {
                guard units.indices.contains(i), let v = alignment[i] else { return false }
                return units[i][keyPath: mark] == other.units[v][keyPath: mark]
            }
            let lower = isAlike(start - 1) ? 1 : 0, upper = isAlike(u) ? 1 : 0
            let otherStart = start > 0 ? alignment[start - 1]! + 1 : 0
            let otherEnd = u < units.count ? alignment[u]! : other.units.count
            let isAligned = otherStart == otherEnd || u - start <= Self.maxAlignedPairs / (otherEnd - otherStart)
            let isSame = isAligned && sequence(of: mark, in: (start - lower)..<(u + upper))
                == other.sequence(of: mark, in: (otherStart - lower)..<(otherEnd + upper))
            for i in start..<u { isOnlyHere[i] = !isSame }
        }
        return spans { isOnlyHere[$0] ? units[$0][keyPath: mark] : nil }
    }

    /// The marks along a stretch, each listed once per run of characters.
    private func sequence(of mark: KeyPath<Unit, String?>, in range: Range<Int>) -> [String?] {
        units[range].reduce(into: []) { out, unit in
            if out.isEmpty || out[out.count - 1] != unit[keyPath: mark] { out.append(unit[keyPath: mark]) }
        }
    }

    static func changedSymbolFonts(_ a: CellContent, _ b: CellContent,
                                   alignment: [Int?]) -> (first: [FormattedText], second: [FormattedText]) {
        var changedA = Set<Int>(), changedB = Set<Int>()
        for (u, v) in alignment.enumerated() {
            guard let v, a.units[u].symbolFont != b.units[v].symbolFont else { continue }
            changedA.insert(u)
            changedB.insert(v)
        }
        return (a.spans { changedA.contains($0) ? a.units[$0].symbolFont ?? "" : nil },
                b.spans { changedB.contains($0) ? b.units[$0].symbolFont ?? "" : nil })
    }

    /// Groups neighbouring characters that `value` gives the same non-nil value.
    private func spans(_ value: (Int) -> String?) -> [FormattedText] {
        var out: [FormattedText] = []
        var start = 0
        var open: String?
        for u in 0...units.count {
            let next = u < units.count ? value(u) : nil
            guard next != open else { continue }
            if let open { out.append(FormattedText(value: open, text: Self.string(units[start..<u]))) }
            start = u
            open = next
        }
        return out
    }

    private static func string(_ units: ArraySlice<Unit>) -> String {
        var view = String.UnicodeScalarView()
        view.append(contentsOf: units.lazy.map(\.scalar))
        return String(view)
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
