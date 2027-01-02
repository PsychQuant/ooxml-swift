import Foundation

/// 表格 (Table) - Word 文件中的表格結構
public struct Table: Equatable {
    /// PsychQuant/ooxml-swift#133: which body block this value was read as
    /// (stamped by `DocxReader`, carried by copies). Not part of `==`.
    internal var bodySourceIdentity = BodySourceIdentity()
    /// v0.31.1+ (Spectra `sibling-types-tree-projection-impl`,
    /// `word-aligned-state-sync` Phase 1 task 2.3): when non-nil, this Table
    /// is a tree-backed view over the wrapped `<w:tbl>` element. Getters walk
    /// `xmlNode.children` at access time; setters are Phase 1 ghost-writes to
    /// the legacy buffer below (proper tree-mutating routing arrives with the
    /// op-log path in Phase 2). When nil (legacy detached mode), getters /
    /// setters operate on the stored properties below. `XmlNode` is a class,
    /// so two value-copies of the same tree-backed Table share the same
    /// underlying tree state.
    public var xmlNode: XmlNode?

    /// Legacy stored backing for `rows` used in detached mode.
    /// In tree-backed mode the public `rows` accessor walks `xmlNode.children`
    /// instead and this buffer is ignored. Renamed from the previous public
    /// `rows` stored property in v0.31.1 (`sibling-types-tree-projection-impl`).
    internal var _legacyRows: [TableRow] = []
    /// Where the elements between the rows stand that the model has no form
    /// for; nil when there are none (PsychQuant/ooxml-swift#45).
    internal var _rowPlaces: [TablePlace]?
    /// The `w:tblGrid` read from the file when the first row does not give it;
    /// nil otherwise. See `gridWidths`.
    internal var _gridAsRead: TableGridAsRead?
    /// See `Paragraph.isReadInFull`.
    internal var isReadInFull = false
    public var properties: TableProperties

    /// v0.17.0+ (#49): conditional formatting blocks (firstRow / lastRow / banded etc.)
    /// emitted as `<w:tblStylePr w:type="...">` inside `<w:tblPr>`.
    public var conditionalStyles: [TableConditionalStyle] = []

    /// v0.17.0+ (#49): explicit `<w:tblInd>` table-level left indent (twips).
    public var tableIndent: Int?

    /// v0.17.0+ (#49): explicit table layout mode (`<w:tblLayout w:type>`).
    /// nil means inherit from parent / default.
    public var explicitLayout: TableLayout?

    /// Typed values projected from the source `<w:tblPr>`. Keeping this
    /// checkpoint lets unrelated mutations continue to emit the preserved
    /// source XML, while an explicit table-property mutation replaces only
    /// the corresponding raw child.
    internal var sourcePropertyProjection: TableSourcePropertyProjection?

    public init(rows: [TableRow] = [], properties: TableProperties = TableProperties()) {
        self._legacyRows = rows
        self.properties = properties
    }

    /// 便利初始化器：建立指定行列的空表格
    ///
    /// PsychQuant/ooxml-swift#180: builds ONE blank row's cells array and
    /// shares it (via `Array`'s copy-on-write semantics) across every row,
    /// instead of calling `TableCell()` `rowCount * columnCount` times into
    /// `rowCount` separate freshly-allocated arrays. `TableRow.init(cells:)`
    /// does a plain assignment (no defensive copy), so all `rowCount` rows
    /// retain the SAME underlying `[TableCell]` buffer until a specific
    /// row's cells are individually replaced. Combined with `TableCell`'s
    /// own shared default paragraph (see `TableCell.defaultParagraphs`), a
    /// freshly-built blank table's cell storage is a small, mostly-shared
    /// footprint independent of `rowCount * columnCount` — the exact
    /// "shared defaults" fix #180 asked for.
    public init(rowCount: Int, columnCount: Int, properties: TableProperties = TableProperties()) {
        self.properties = properties
        let blankRowCells = (0..<columnCount).map { _ in TableCell() }
        self._legacyRows = (0..<rowCount).map { _ in TableRow(cells: blankRowCells) }
    }

    /// v0.31.1+ Tree-backed initializer. Wraps an existing `<w:tbl>` xmlNode
    /// so getters walk its children and setters mutate the tree directly.
    ///
    /// The legacy stored fields (`_legacyRows`, `properties`,
    /// `conditionalStyles`, `tableIndent`, `explicitLayout`) are initialized
    /// to their empty defaults; in tree-backed mode they are shadowed by
    /// computed accessors that read from `xmlNode.children`. Callers MUST
    /// NOT rely on those stored fields when `xmlNode != nil`.
    ///
    /// Semantic validation (asserting the node is a `<w:tbl>` element) is
    /// left to callers; this initializer accepts any element xmlNode so
    /// unit tests can synthesize fixtures without paying the schema-check
    /// cost.
    public init(xmlNode: XmlNode) {
        self.xmlNode = xmlNode
        self.properties = TableProperties()
    }

    /// v0.31.1+ Mode-aware view of `<w:tr>` rows.
    ///
    /// - Tree-backed: walks `xmlNode.children` at every access and returns
    ///   one `TableRow(xmlNode:)` per `<w:tr>` direct child in document
    ///   order. No caching — re-walks on every access so direct tree
    ///   mutations are observable immediately.
    /// - Detached: returns the legacy stored buffer.
    ///
    /// Setter writes to `_legacyRows` in both modes (Phase 1 ghost-write
    /// per Decision 4 of `sibling-types-tree-projection-impl`). In
    /// tree-backed mode the write is not visible through the getter;
    /// proper tree-mutating routing arrives with the op-log path in
    /// Phase 2.
    ///
    /// PsychQuant/ooxml-swift#250, #244: a table that `DocxReader` connected
    /// to its node returns the rows it read as long as nobody edited the node,
    /// and a write lets go of the node (`xmlNode` and `id` become nil).
    public var rows: [TableRow] {
        get {
            guard let node = xmlNode, !storedFieldsMatchNode else { return _legacyRows }
            return node.children.compactMap { child -> TableRow? in
                guard child.kind == .element, child.localName == "tr" else { return nil }
                return TableRow(xmlNode: child)
            }
        }
        set {
            _ = detachFromNode()
            _rowPlaces = reordered(_rowPlaces, isItem: { $0 == .item }, adding: .item, from: _legacyRows, to: newValue)
            _legacyRows = newValue
        }
    }

    /// Whether the stored fields say what `xmlNode` says.
    internal var storedFieldsMatchNode: Bool {
        guard isReadInFull, let node = xmlNode else { return false }
        return node.isAsRead
    }

    /// See `Paragraph.detachFromNode()`.
    internal mutating func detachFromNode() -> Bool {
        guard storedFieldsMatchNode else { return false }
        xmlNode = nil
        return true
    }

    /// v0.31.1+ Stable identifier for this table.
    ///
    /// - Tree-backed: returns `xmlNode.stableID` if any OOXML stable-ID
    ///   attribute is present; otherwise falls back to `"lib:<UUID>"` when
    ///   the reader assigned a library-generated UUID; otherwise `nil`.
    /// - Detached (legacy): always returns `nil`.
    ///
    /// Note: `<w:tbl>` does not natively carry `w14:paraId`; its stable IDs
    /// come from `w:id` (revision tracking), `r:id` (relationship), or the
    /// `lib:` UUID fallback assigned by the reader.
    public var id: String? {
        guard let node = xmlNode else { return nil }
        if let stable = node.stableID { return stable }
        if let lib = node.libraryUUID { return "lib:\(lib.uuidString)" }
        return nil
    }

    /// 取得表格純文字
    public func getText() -> String {
        return rows.map { row in
            row.cells.map { cell in
                cell.getText()
            }.joined(separator: "\t")
        }.joined(separator: "\n")
    }

}

// MARK: - Equatable (mode-aware identity vs content)

extension Table {
    /// v0.31.1+ Custom Equatable replacing auto-synthesized conformance per
    /// `sibling-types-tree-projection-impl` Decision 5.
    ///
    /// Behavior depends on the storage mode of both sides:
    ///
    /// 1. **Both tree-backed**: identity equality on the wrapped `xmlNode`
    ///    reference (`===`). Op-log addresses tables by id (== identity);
    ///    content equality on different elements would silently merge log
    ///    entries that target different tables.
    /// 2. **Both detached**: content equality across the legacy stored
    ///    fields, preserving pre-v0.31.1 auto-synthesized behavior.
    /// 3. **Mixed (one tree-backed, one detached)**: always `false`. The
    ///    two storage modes are not interchangeable; comparing across them
    ///    is almost certainly a caller mistake worth surfacing.
    public static func == (lhs: Table, rhs: Table) -> Bool {
        switch (lhs.xmlNode, rhs.xmlNode) {
        case let (a?, b?):
            return a === b
        case (nil, nil):
            return contentEquals(lhs, rhs)
        default:
            return false
        }
    }

    /// Detached-mode content equality across all legacy stored fields.
    /// Mirrors what auto-synthesized `Equatable` would have compared.
    private static func contentEquals(_ lhs: Table, _ rhs: Table) -> Bool {
        return lhs._legacyRows == rhs._legacyRows
            && lhs.properties == rhs.properties
            && lhs.conditionalStyles == rhs.conditionalStyles
            && lhs.tableIndent == rhs.tableIndent
            && lhs.explicitLayout == rhs.explicitLayout
            && lhs.sourcePropertyProjection == rhs.sourcePropertyProjection
    }
}

// MARK: - Table Row

/// 表格行
public struct TableRow: Equatable {
    /// v0.31.1+ Tree-backed view marker; see `Table.xmlNode` for the same
    /// contract.
    public var xmlNode: XmlNode?

    /// Legacy stored backing for `cells` used in detached mode.
    /// In tree-backed mode the public `cells` accessor walks
    /// `xmlNode.children` instead and this buffer is ignored.
    internal var _legacyCells: [TableCell] = []
    /// As `Table._rowPlaces`, for the cells of the row.
    internal var _cellPlaces: [TablePlace]?
    public var properties: TableRowProperties

    public init(cells: [TableCell] = [], properties: TableRowProperties = TableRowProperties()) {
        self._legacyCells = cells
        self.properties = properties
    }

    /// v0.31.1+ Tree-backed initializer wrapping an existing `<w:tr>` xmlNode.
    /// Legacy stored fields (`_legacyCells`, `properties`) initialize to
    /// their empty defaults; in tree-backed mode they are shadowed by the
    /// computed `cells` accessor.
    public init(xmlNode: XmlNode) {
        self.xmlNode = xmlNode
        self.properties = TableRowProperties()
    }

    /// v0.31.1+ Mode-aware view of `<w:tc>` cells.
    ///
    /// - Tree-backed: walks `xmlNode.children` at every access and returns
    ///   one `TableCell(xmlNode:)` per `<w:tc>` direct child in document
    ///   order.
    /// - Detached: returns the legacy stored buffer.
    ///
    /// Setter writes to `_legacyCells` in both modes (Phase 1 ghost-write).
    public var cells: [TableCell] {
        get {
            guard let node = xmlNode else { return _legacyCells }
            return node.children.compactMap { child -> TableCell? in
                guard child.kind == .element, child.localName == "tc" else { return nil }
                return TableCell(xmlNode: child)
            }
        }
        set {
            _cellPlaces = reordered(_cellPlaces, isItem: { $0 == .item }, adding: .item, from: _legacyCells, to: newValue)
            _legacyCells = newValue
        }
    }

    /// v0.31.1+ Stable identifier for this row. Same fallback chain as
    /// `Table.id`: `xmlNode.stableID` → `"lib:<UUID>"` → nil.
    public var id: String? {
        guard let node = xmlNode else { return nil }
        if let stable = node.stableID { return stable }
        if let lib = node.libraryUUID { return "lib:\(lib.uuidString)" }
        return nil
    }
}

extension TableRow {
    /// v0.31.1+ Custom Equatable replacing auto-synthesized conformance per
    /// `sibling-types-tree-projection-impl` Decision 5.
    public static func == (lhs: TableRow, rhs: TableRow) -> Bool {
        switch (lhs.xmlNode, rhs.xmlNode) {
        case let (a?, b?):
            return a === b
        case (nil, nil):
            return contentEquals(lhs, rhs)
        default:
            return false
        }
    }

    private static func contentEquals(_ lhs: TableRow, _ rhs: TableRow) -> Bool {
        return lhs._legacyCells == rhs._legacyCells
            && lhs.properties == rhs.properties
    }
}

/// 表格行屬性
public struct TableRowProperties: Equatable {
    public var height: Int?                // 行高 (twips)
    public var heightRule: HeightRule?     // 行高規則
    public var isHeader: Bool = false      // 是否為表頭行（每頁重複）
    public var cantSplit: Bool = false     // 禁止跨頁分割

    /// che-word-mcp#224(b): row-level horizontal justification
    /// (`<w:trPr><w:jc>`, ECMA-376 Part 1 `CT_TrPrBase`). Distinct from a
    /// cell's own content alignment — this controls where an
    /// under-page-width row sits relative to the margins. The model had no
    /// field for this at all, so every save silently dropped it, not just
    /// on the row being edited (see `DocxWriter.writeAllParts`'s
    /// mark-dirty-then-rewrite-the-whole-part mechanism). Reuses the same
    /// `Alignment` enum `TableProperties.alignment` already reuses for the
    /// table-level `<w:tblPr><w:jc>` sibling, for consistency.
    public var justification: Alignment?

    /// che-word-mcp#224(b) follow-up: `<w:trPr><w:hidden/>` (ECMA-376 Part 1
    /// `CT_TrPrBase`) — the same bare-boolean shape as `isHeader`/`cantSplit`
    /// above. Found while auditing `<w:trPr>`'s other children for the same
    /// kind of gap; low-risk enough to fix in the same pass.
    public var hidden: Bool = false

    /// PsychQuant/ooxml-swift#184: `<w:trPr>` children the typed model has no
    /// field for — `w:cnfStyle` (conditional formatting), `w:divId`,
    /// `w:gridBefore`/`w:gridAfter` + `w:wBefore`/`w:wAfter` (space before/
    /// after the row's grid columns), `w:tblCellSpacing` (row-level cell
    /// spacing override), and the row's own tracked-revision markers
    /// (`w:ins`/`w:del`/`w:trPrChange`). Captured verbatim by
    /// `DocxReader.parseTableRowProperties` (same "if not typed, preserve as
    /// raw" principle as `ParagraphProperties.rawChildren` / `Run
    /// .rawElements`) and re-emitted by `TableRow.toXML()`.
    ///
    /// Why this exists: any typed edit anywhere in the document marks
    /// `word/document.xml` dirty, and `DocxWriter` then regenerates the
    /// WHOLE part from the typed model — including rows the edit never
    /// touched. Before this field, any `<w:trPr>` child outside the typed
    /// vocabulary above silently vanished from EVERY row in the document,
    /// not just the one being edited.
    ///
    /// Internal (not public) — same access level as `TableProperties
    /// .rawChildren`, so callers cannot use this as an unchecked raw-XML
    /// injection surface; the fields above (`justification`, `hidden`, …)
    /// are the supported typed surface for `<w:trPr>`.
    internal var rawChildren: [RawElement] = []

    public init() {}
}

extension TableRowProperties {
    /// PsychQuant/ooxml-swift#184: ECMA-376 `CT_TrPr` child schema order —
    /// `EG_TrPrBase` (an unbounded choice, so practically any order
    /// validates, but real Word output — and every other canonical-order
    /// table in this codebase, e.g. `ParagraphProperties
    /// .canonicalPPrPosition` / `SectionProperties`'s `AG_SectPrAttributes`
    /// ordering — follows this declaration order) followed by the fixed
    /// trailing sequence `ins`, `del`, `trPrChange`.
    internal static let canonicalTrPrPosition: [String: Int] = [
        "cnfStyle": 0, "divId": 1, "gridBefore": 2, "gridAfter": 3,
        "wBefore": 4, "wAfter": 5, "cantSplit": 6, "trHeight": 7,
        "tblHeader": 8, "tblCellSpacing": 9, "jc": 10, "hidden": 11,
        "ins": 12, "del": 13, "trPrChange": 14,
    ]

    /// Position for a raw child whose element name is outside the known
    /// `CT_TrPr` vocabulary (should not occur per schema — every legal
    /// `<w:trPr>` child is one of the 15 names above — but handled
    /// defensively rather than crashing): placed after every known element,
    /// in capture order.
    internal static let unknownBasePosition = 1000
}

/// 行高規則
public enum HeightRule: String, Codable {
    case auto = "auto"
    case exact = "exact"
    case atLeast = "atLeast"
}

extension RawElement {
    /// Whether the element has a `<w:p>` in it.
    var holdsAParagraph: Bool {
        ["<w:p>", "<w:p ", "<w:p/>"].contains { xml.contains($0) }
    }

    /// Whether a cell may end with the element: it holds a paragraph, and the
    /// last block in it is not a table, whose cells have paragraphs of their own.
    var canEndACell: Bool {
        guard holdsAParagraph else { return false }
        var rest = Substring(xml)
        while let end = ["</w:sdtContent>", "</w:sdt>", "</w:customXml>"].first(where: { rest.hasSuffix($0) }) {
            rest = rest.dropLast(end.count)
        }
        return !rest.hasSuffix("</w:tbl>")
    }
}

extension Table {
    /// The raw elements kept between its rows, cells and blocks, without those
    /// of nested tables.
    var ownRawBlocks: [RawElement] {
        func raw(_ places: [TablePlace]?) -> [RawElement] {
            (places ?? []).compactMap { if case .raw(let element) = $0 { return element } else { return nil } }
        }
        return raw(_rowPlaces) + rows.flatMap { row in
            raw(row._cellPlaces) + row.cells.flatMap { cell in
                (cell._blockOrder ?? []).compactMap { kind in
                    if case .raw(let element) = kind { return element } else { return nil }
                }
            }
        }
    }

    /// Applies `edit` to every raw element kept in the table, in its nested
    /// tables too; an element goes when it returns nil. Returns whether
    /// anything changed.
    mutating func editRawBlocks(_ edit: (RawElement) throws -> RawElement?) rethrows -> Bool {
        var rows = self.rows
        var changed = false
        for r in rows.indices {
            var cells = rows[r].cells
            var rowChanged = false
            for c in cells.indices {
                if try cells[c].editRawBlocks(edit) { rowChanged = true }
                var nested = cells[c].nestedTables
                var nestedChanged = false
                for t in nested.indices where try nested[t].editRawBlocks(edit) { nestedChanged = true }
                if nestedChanged { cells[c].nestedTables = nested; rowChanged = true }
            }
            if rowChanged { rows[r].cells = cells }
            if let places = try rows[r]._cellPlaces?.edited(edit) { rows[r]._cellPlaces = places; rowChanged = true }
            changed = changed || rowChanged
        }
        if changed { self.rows = rows }
        if let places = try _rowPlaces?.edited(edit) {
            _ = detachFromNode()
            _rowPlaces = places
            changed = true
        }
        return changed
    }
}

extension Array where Element == TablePlace {
    /// Nil when `edit` changes nothing.
    fileprivate func edited(_ edit: (RawElement) throws -> RawElement?) rethrows -> [TablePlace]? {
        var changed = false
        let result = try compactMap { place -> TablePlace? in
            guard case .raw(let element) = place else { return place }
            let new = try edit(element)
            if new != element { changed = true }
            return new.map { .raw($0) }
        }
        return changed ? result : nil
    }
}

// MARK: - Table Cell

/// PsychQuant/ooxml-swift#248: the kind of one block child of a `<w:tc>`.
/// See `TableCell._blockOrder`.
internal enum CellBlockKind: Equatable {
    case paragraph
    case table
    /// A block without a typed form in a cell (a content control, a bookmark
    /// marker, …), written back as it was read (PsychQuant/ooxml-swift#45).
    case raw(RawElement)
    /// The paragraph the reader gives a cell whose own paragraphs are all
    /// inside raw blocks. Written only once it holds something.
    case addedParagraph

    var isParagraph: Bool { self == .paragraph || self == .addedParagraph }
}

/// A place among the rows of a table or the cells of a row: a row or cell the
/// model has, or an element it has no form for, such as a content control
/// around a row or a cell (PsychQuant/ooxml-swift#45).
internal enum TablePlace: Equatable {
    case item
    case raw(RawElement)

    /// The raw elements before each item, and after the last one under the
    /// number of items; nil when `places` does not describe `count` items.
    static func rawXML(_ places: [TablePlace]?, count: Int) -> [Int: String]? {
        guard let places else { return nil }
        var result: [Int: String] = [:]
        var item = 0
        for place in places {
            switch place {
            case .item: item += 1
            case .raw(let element): result[item, default: ""] += element.xml
            }
        }
        return item == count ? result : nil
    }

    /// The places among the children of `node`; nil when it has nothing else
    /// than `item` elements and its properties (`known`).
    static func places(in node: XmlNode, item: String, known: Set<String>) -> [TablePlace]? {
        var places: [TablePlace] = []
        var hasRaw = false
        for child in node.children where child.kind == .element && !known.contains(child.localName) {
            if child.localName == item { places.append(.item); continue }
            places.append(.raw(RawElement(name: child.localName, xml: child.inlineSourceXML)))
            hasRaw = true
        }
        return hasRaw ? places : nil
    }

    static let knownInTable: Set<String> = ["tblPr", "tblGrid"]
    static let knownInRow: Set<String> = ["trPr", "tblPrEx"]
}

/// PsychQuant/ooxml-swift#252: `order` after its items (the places for which
/// `isItem` is true) change from `old` to `new`. What the two arrays have in
/// common at the start and at the end keeps its place. New items go where the
/// ones they replace stood, otherwise right before the item that follows them
/// in `new`, or at the end when none does.
private func reordered<Place, Item: Equatable>(
    _ order: [Place]?, isItem: (Place) -> Bool, adding item: Place, from old: [Item], to new: [Item]
) -> [Place]? {
    guard let order, old.count != new.count else { return order }
    let places = order.indices.filter { isItem(order[$0]) }
    guard places.count == old.count else { return nil }
    let shorter = min(old.count, new.count)
    var start = 0
    while start < shorter, old[start] == new[start] { start += 1 }
    var end = 0
    while end < shorter - start, old[old.count - 1 - end] == new[new.count - 1 - end] { end += 1 }
    let removed = Set(places[start..<(old.count - end)])
    let added = [Place](repeating: item, count: new.count - end - start)
    let target = start < places.count ? places[start] : order.count
    var result: [Place] = []
    for index in order.indices {
        if index == target { result += added }
        if !removed.contains(index) { result.append(order[index]) }
    }
    if target == order.count { result += added }
    return result
}

/// 表格儲存格
public struct TableCell: Equatable {
    /// v0.31.1+ Tree-backed view marker; see `Table.xmlNode` for the same
    /// contract.
    public var xmlNode: XmlNode?

    /// Legacy stored backing for `paragraphs` used in detached mode.
    /// In tree-backed mode the public `paragraphs` accessor walks
    /// `xmlNode.children` instead and this buffer is ignored.
    internal var _legacyParagraphs: [Paragraph] = []
    public var properties: TableCellProperties

    /// Legacy stored backing for `nestedTables` used in detached mode.
    /// In tree-backed mode the public `nestedTables` accessor walks
    /// `xmlNode.children` instead and this buffer is ignored.
    ///
    /// v0.17.0+ (#49): nested tables inside this cell (depth-limited to 5
    /// at parser layer per design.md decision 1). Distinct from `paragraphs`
    /// so the writer can emit `<w:tbl>` siblings of `<w:p>` correctly.
    internal var _legacyNestedTables: [Table] = []

    /// PsychQuant/ooxml-swift#248: which KINDS of block child this cell held
    /// when it was read, in document order. Only the shape, not the values.
    ///
    /// `paragraphs` and `nestedTables` are two arrays, so between them they
    /// cannot say whether a paragraph came before or after a table. The
    /// reader used to drop that at parse time and the writer emitted every
    /// paragraph, then every table: `A, table, B, C` came back as
    /// `A, B, C, table, <w:p/>`.
    ///
    /// Kinds rather than values, on purpose. Swift routes an in-place
    /// mutation (`cell.paragraphs[i] = p`) through the `paragraphs` setter,
    /// so a record that had to be invalidated on every write would be lost
    /// to the many call sites that edit a paragraph in place. A record of
    /// kinds stays valid across those writes.
    ///
    /// A write that changes how many paragraphs or nested tables the cell
    /// holds changes the record with them (#252): the `paragraphs` and
    /// `nestedTables` setters compare the two arrays and add or remove the
    /// places of the blocks that came or went. Comparing counts at emit time
    /// alone is not enough — removing one paragraph and adding another
    /// brings the count back while the record describes a cell that no
    /// longer exists. `toXML(depth:)` still checks the counts before using
    /// the record, as a second guard.
    ///
    /// One write it cannot see: replacing the whole array with another of
    /// the SAME length. That is indistinguishable from an in-place edit, so
    /// the new paragraphs take the positions the old ones had.
    ///
    /// `nil`: no order was recorded (a cell built by a caller). Not part of
    /// `==`, so a caller-built cell still equals the same content read from
    /// a file.
    internal var _blockOrder: [CellBlockKind]?

    /// PsychQuant/ooxml-swift#180: shared default backing for the
    /// placeholder paragraph an empty `TableCell()` needs (OOXML requires
    /// every `<w:tc>` have at least one `<w:p>`). `Array` is copy-on-write,
    /// so every `TableCell()` constructed via `init()` below points at this
    /// SAME underlying heap buffer — retained, not copied — until some
    /// specific cell's paragraphs are actually replaced (`paragraphs =`
    /// fully replaces `_legacyParagraphs`, so even that doesn't force a
    /// copy of the shared buffer; it just stops referencing it). A blank
    /// `Table(rowCount:columnCount:)` template therefore pays for this one
    /// array ONCE for the whole table, not once per cell.
    private static let defaultParagraphs: [Paragraph] = [Paragraph()]

    public init() {
        self._legacyParagraphs = Self.defaultParagraphs
        self.properties = TableCellProperties()
    }

    public init(paragraphs: [Paragraph], properties: TableCellProperties = TableCellProperties()) {
        self._legacyParagraphs = paragraphs.isEmpty ? [Paragraph()] : paragraphs
        self.properties = properties
    }

    /// 便利初始化器：用文字建立儲存格
    public init(text: String) {
        self._legacyParagraphs = [Paragraph(text: text)]
        self.properties = TableCellProperties()
    }

    /// v0.31.1+ Tree-backed initializer wrapping an existing `<w:tc>` xmlNode.
    /// Legacy stored fields (`_legacyParagraphs`, `properties`,
    /// `_legacyNestedTables`) initialize to their empty defaults; in
    /// tree-backed mode they are shadowed by the computed `paragraphs` /
    /// `nestedTables` accessors.
    public init(xmlNode: XmlNode) {
        self.xmlNode = xmlNode
        self.properties = TableCellProperties()
    }

    /// v0.31.1+ Mode-aware view of `<w:p>` paragraphs.
    ///
    /// - Tree-backed: walks `xmlNode.children` at every access and returns
    ///   one `Paragraph(xmlNode:)` per `<w:p>` direct child in document
    ///   order. The returned `Paragraph` values are themselves tree-backed
    ///   (uses the v0.31.0 `Paragraph(xmlNode:)` constructor).
    /// - Detached: returns the legacy stored buffer.
    ///
    /// Setter writes to `_legacyParagraphs` in both modes (Phase 1
    /// ghost-write).
    public var paragraphs: [Paragraph] {
        get {
            guard let node = xmlNode else { return _legacyParagraphs }
            return node.children.compactMap { child -> Paragraph? in
                guard child.kind == .element, child.localName == "p" else { return nil }
                return Paragraph(xmlNode: child)
            }
        }
        set {
            // #248: a write that changes how many paragraphs the cell holds
            // changes the order record with them. See `_blockOrder`.
            _blockOrder = reordered(
                _blockOrder, isItem: \.isParagraph, adding: .paragraph, from: _legacyParagraphs, to: newValue)
            _legacyParagraphs = newValue
        }
    }

    /// v0.31.1+ Mode-aware view of `<w:tbl>` nested tables.
    ///
    /// - Tree-backed: walks `xmlNode.children` at every access and returns
    ///   one `Table(xmlNode:)` per `<w:tbl>` direct child in document
    ///   order.
    /// - Detached: returns the legacy stored buffer.
    ///
    /// Setter writes to `_legacyNestedTables` in both modes (Phase 1
    /// ghost-write).
    public var nestedTables: [Table] {
        get {
            guard let node = xmlNode else { return _legacyNestedTables }
            return node.children.compactMap { child -> Table? in
                guard child.kind == .element, child.localName == "tbl" else { return nil }
                return Table(xmlNode: child)
            }
        }
        set {
            // #248: same rule as the `paragraphs` setter.
            _blockOrder = reordered(
                _blockOrder, isItem: { $0 == .table }, adding: .table, from: _legacyNestedTables, to: newValue)
            _legacyNestedTables = newValue
        }
    }

    /// v0.31.1+ Stable identifier for this cell. Same fallback chain as
    /// `Table.id`: `xmlNode.stableID` → `"lib:<UUID>"` → nil.
    public var id: String? {
        guard let node = xmlNode else { return nil }
        if let stable = node.stableID { return stable }
        if let lib = node.libraryUUID { return "lib:\(lib.uuidString)" }
        return nil
    }

    /// 取得儲存格純文字
    public func getText() -> String {
        return paragraphs.map { $0.getText() }.joined(separator: "\n")
    }
}

extension TableCell {
    /// v0.31.1+ Custom Equatable replacing auto-synthesized conformance per
    /// `sibling-types-tree-projection-impl` Decision 5.
    public static func == (lhs: TableCell, rhs: TableCell) -> Bool {
        switch (lhs.xmlNode, rhs.xmlNode) {
        case let (a?, b?):
            return a === b
        case (nil, nil):
            return contentEquals(lhs, rhs)
        default:
            return false
        }
    }

    private static func contentEquals(_ lhs: TableCell, _ rhs: TableCell) -> Bool {
        return lhs._legacyParagraphs == rhs._legacyParagraphs
            && lhs.properties == rhs.properties
            && lhs._legacyNestedTables == rhs._legacyNestedTables
    }
}

/// 表格儲存格屬性
public struct TableCellProperties: Equatable {
    public var width: Int?                     // 寬度 (twips)
    public var widthType: WidthType?           // 寬度類型
    public var verticalAlignment: CellVerticalAlignment?
    public var gridSpan: Int?                  // 水平合併（跨幾欄）
    public var verticalMerge: VerticalMerge?   // 垂直合併
    public var borders: CellBorders?           // 邊框
    public var shading: CellShading?           // 底色

    /// #101: cell-level margins (`<w:tcMar>`). Reuses `TableCellMargins`, the
    /// same four-twips shape already backing the table-level `<w:tblCellMar>`.
    public var margins: TableCellMargins?      // 儲存格邊距

    /// The cell's tracked changes as read: `w:cellIns`, `w:cellDel`,
    /// `w:cellMerge` and `w:tcPrChange` (PsychQuant/che-word-mcp#323).
    internal var revisionMarkup: [RawElement] = []

    public init() {}
}

/// 寬度類型
public enum WidthType: String, Codable {
    case auto = "auto"
    case dxa = "dxa"        // twips
    case pct = "pct"        // 百分比 (50 = 50%)
    case nil_ = "nil"       // 無寬度
}

/// 儲存格垂直對齊
public enum CellVerticalAlignment: String, Codable {
    case top = "top"
    case center = "center"
    case bottom = "bottom"
}

/// 垂直合併
public enum VerticalMerge: String, Codable {
    case restart = "restart"    // 合併的第一個儲存格
    case `continue` = "continue" // 被合併的儲存格
}

/// 儲存格邊框
public struct CellBorders: Equatable {
    public var top: Border?
    public var bottom: Border?
    public var left: Border?
    public var right: Border?

    /// #99: inside borders. Unusual at cell level — they are normally a
    /// table-level property — but `CT_TcBorders` allows them and Word emits
    /// them, and having no field to hold them meant the reader could not keep
    /// them and the writer could not put them back.
    public var insideH: Border?
    public var insideV: Border?

    /// v0.17.0+ (#49): diagonal borders.
    /// `tl2br` = top-left to bottom-right (`<w:tl2br>`)
    /// `tr2bl` = top-right to bottom-left (`<w:tr2bl>`)
    public var tl2br: Border?
    public var tr2bl: Border?

    public init(top: Border? = nil, bottom: Border? = nil, left: Border? = nil, right: Border? = nil,
                insideH: Border? = nil, insideV: Border? = nil,
                tl2br: Border? = nil, tr2bl: Border? = nil) {
        self.insideH = insideH
        self.insideV = insideV
        self.top = top
        self.bottom = bottom
        self.left = left
        self.right = right
        self.tl2br = tl2br
        self.tr2bl = tr2bl
    }

    /// 便利方法：建立四邊相同邊框
    public static func all(_ border: Border) -> CellBorders {
        CellBorders(top: border, bottom: border, left: border, right: border)
    }
}

/// 邊框
public struct Border: Equatable {
    public var style: BorderStyle
    public var size: Int           // 1/8 點
    public var color: String       // RGB hex

    public init(style: BorderStyle = .single, size: Int = 4, color: String = "000000") {
        self.style = style
        self.size = size
        self.color = color
    }
}

/// 邊框樣式
public enum BorderStyle: String, Codable {
    case single = "single"
    case double = "double"
    case dotted = "dotted"
    case dashed = "dashed"
    case thick = "thick"
    case nil_ = "nil"           // 無邊框
}

/// 儲存格底色（`CT_Shd`——同一結構也供段落底色 `ParagraphShading` 使用）
public struct CellShading: Equatable {
    public var fill: String            // 背景色 RGB hex
    public var color: String?          // 前景色（用於圖案）
    public var pattern: ShadingPattern?

    /// PsychQuant/ooxml-swift#179: `CT_Shd` 的 theme 系列屬性。`themeColor`／
    /// `themeTint`／`themeShade` 對應前景色（`color`）的主題色版本；
    /// `themeFill`／`themeFillTint`／`themeFillShade` 對應背景色（`fill`）。
    /// #179 落地時只有段落底色（`parseParagraphShading`）讀寫這六個欄位；
    /// #188 補上表格儲存格底色的讀取路徑（`parseTableCellProperties`），兩條
    /// 路徑現在都會填入這些欄位。
    public var themeColor: String?
    public var themeTint: String?
    public var themeShade: String?
    public var themeFill: String?
    public var themeFillTint: String?
    public var themeFillShade: String?

    public init(fill: String, color: String? = nil, pattern: ShadingPattern? = nil,
                themeColor: String? = nil, themeTint: String? = nil, themeShade: String? = nil,
                themeFill: String? = nil, themeFillTint: String? = nil, themeFillShade: String? = nil) {
        self.fill = fill
        self.color = color
        self.pattern = pattern
        self.themeColor = themeColor
        self.themeTint = themeTint
        self.themeShade = themeShade
        self.themeFill = themeFill
        self.themeFillTint = themeFillTint
        self.themeFillShade = themeFillShade
    }

    /// 便利方法：純色背景
    public static func solid(_ color: String) -> CellShading {
        CellShading(fill: color, pattern: .clear)
    }

    /// 產生 XML 字串（供段落屬性使用）
    public func toXML() -> String {
        // v0.19.5+ (#56 R5 P0 #3): caller-controlled fill / color routed
        // through escapeXMLAttribute (MCP `set_paragraph_shading`,
        // `set_table_conditional_style`).
        var attrs = ["w:fill=\"\(escapeXMLAttribute(fill))\""]

        if let pattern = pattern {
            attrs.insert("w:val=\"\(pattern.rawValue)\"", at: 0)
        } else {
            attrs.insert("w:val=\"clear\"", at: 0)
        }

        if let color = color {
            attrs.append("w:color=\"\(escapeXMLAttribute(color))\"")
        }
        // PsychQuant/ooxml-swift#179.
        if let themeColor = themeColor { attrs.append("w:themeColor=\"\(escapeXMLAttribute(themeColor))\"") }
        if let themeTint = themeTint { attrs.append("w:themeTint=\"\(escapeXMLAttribute(themeTint))\"") }
        if let themeShade = themeShade { attrs.append("w:themeShade=\"\(escapeXMLAttribute(themeShade))\"") }
        if let themeFill = themeFill { attrs.append("w:themeFill=\"\(escapeXMLAttribute(themeFill))\"") }
        if let themeFillTint = themeFillTint { attrs.append("w:themeFillTint=\"\(escapeXMLAttribute(themeFillTint))\"") }
        if let themeFillShade = themeFillShade { attrs.append("w:themeFillShade=\"\(escapeXMLAttribute(themeFillShade))\"") }

        return "<w:shd \(attrs.joined(separator: " "))/>"
    }
}

/// 底色圖案
public enum ShadingPattern: String, Codable {
    case clear = "clear"
    case solid = "solid"
    case horzStripe = "horzStripe"
    case vertStripe = "vertStripe"
    case diagStripe = "diagStripe"
}

// MARK: - Table Properties

/// 表格屬性
public struct TableProperties: Equatable {
    public var width: Int?                     // 表格寬度
    public var widthType: WidthType?
    public var alignment: Alignment?           // 表格對齊
    public var borders: TableBorders?          // 表格邊框
    public var cellMargins: TableCellMargins?  // 預設儲存格邊距
    public var layout: TableLayout?            // 版面配置

    /// Complete source-loaded `<w:tblPr>` children. This is internal so
    /// callers cannot use it as an unchecked raw-XML injection surface.
    internal var rawChildren: [PreservedTableProperty] = []

    /// Namespace declarations that were in scope below the document root.
    /// The document root itself is preserved separately by `DocxReader`.
    internal var inScopeNamespaces: [String: String] = [:]

    /// Expanded names (`namespaceURI\0localName`) named by an in-scope
    /// `mc:ProcessContent` declaration. These are the only foreign wrappers
    /// whose descendants participate in typed table-property replacement;
    /// every other vendor element remains opaque pass-through content.
    internal var processContentCarrierNames: Set<String> = []

    /// Attributes carried by the source `<w:tblPr>` wrapper itself (for
    /// example a local `mc:Ignorable`). Namespace declarations are represented
    /// by `inScopeNamespaces` because Foundation exposes them separately.
    internal var wrapperAttributes: [String: String] = [:]

    /// Snapshot of the typed projection at read time. See `rawChildren`.
    internal var sourceProjection: TablePropertiesSourceProjection?

    public init() {}
}

internal let wordprocessingMLNamespace =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

/// Whether `uri` names WordprocessingML: the Transitional namespace
/// (`wordprocessingMLNamespace`) or the Strict one (ISO/IEC 29500-1).
///
/// A lookup by namespace has to accept both. A Strict document binds `w:` to
/// the Strict URI, so comparing with the Transitional URI alone finds none of
/// its elements or attributes.
internal func isWordprocessingMLNamespace(_ uri: String?) -> Bool {
    guard let uri else { return false }
    return PackageInspector.wordprocessingNamespaces.contains(uri)
}

internal struct PreservedTableProperty: Equatable {
    let qualifiedName: String
    let localName: String
    let namespaceURI: String?
    let styleProjectionIndex: Int?
    let representedStyleTypes: Set<String>
    let slotPosition: Int
    let sourceOrder: Int
    let representedWMLNames: Set<String>
    /// Namespace bindings actually used by the preserved subtree. Capturing
    /// them from the parsed DOM supports the full XML NCName character set
    /// without guessing prefixes from serialized text.
    let namespaceBindings: [String: String]
    let xml: String

    var isWordprocessingML: Bool {
        isWordprocessingMLNamespace(namespaceURI)
            || (namespaceURI == nil && qualifiedName.hasPrefix("w:"))
    }
}

internal struct TablePropertiesSourceProjection: Equatable {
    let width: Int?
    let widthType: WidthType?
    let alignment: Alignment?
    let borders: TableBorders?
    let cellMargins: TableCellMargins?
    let layout: TableLayout?
}

internal struct TableSourcePropertyProjection: Equatable {
    let tableIndent: Int?
    let explicitLayout: TableLayout?
    let conditionalStyles: [TableConditionalStyle]
}

/// 表格邊框
public struct TableBorders: Equatable {
    public var top: Border?
    public var bottom: Border?
    public var left: Border?
    public var right: Border?
    public var insideH: Border?    // 內部水平線
    public var insideV: Border?    // 內部垂直線

    public init() {}

    /// 便利方法：建立全邊框
    public static func all(_ border: Border) -> TableBorders {
        var borders = TableBorders()
        borders.top = border
        borders.bottom = border
        borders.left = border
        borders.right = border
        borders.insideH = border
        borders.insideV = border
        return borders
    }
}

/// 表格儲存格邊距
public struct TableCellMargins: Equatable {
    public var top: Int?
    public var bottom: Int?
    public var left: Int?
    public var right: Int?

    public init(top: Int? = nil, bottom: Int? = nil, left: Int? = nil, right: Int? = nil) {
        self.top = top
        self.bottom = bottom
        self.left = left
        self.right = right
    }

    /// 便利方法：四邊相同邊距
    public static func all(_ margin: Int) -> TableCellMargins {
        TableCellMargins(top: margin, bottom: margin, left: margin, right: margin)
    }
}

/// 表格版面配置
public enum TableLayout: String, Codable {
    case fixed = "fixed"        // 固定欄寬
    case autofit = "autofit"    // 自動調整
}

// MARK: - v0.17.0+ (#49) Conditional Formatting

/// `<w:tblStylePr w:type>` discriminator — region of the table that the
/// formatting applies to.
public enum TableConditionalStyleType: String, Codable {
    case firstRow = "firstRow"
    case lastRow = "lastRow"
    case firstCol = "firstCol"
    case lastCol = "lastCol"
    case bandedRows = "band1Horz"   // OOXML uses band1Horz for odd rows
    case bandedCols = "band1Vert"   // OOXML uses band1Vert for odd cols
    case neCell = "neCell"
    case nwCell = "nwCell"
    case seCell = "seCell"
    case swCell = "swCell"
}

/// Properties applied to a conditional formatting region. Sparse — only
/// non-nil fields are emitted.
public struct TableConditionalStyleProperties: Equatable {
    public var bold: Bool?
    public var italic: Bool?
    public var color: String?           // RGB hex
    public var backgroundColor: String? // RGB hex (becomes `<w:shd>`)
    public var fontSize: Int?           // 半點 (half-points) — caller passes pt*2

    public init(
        bold: Bool? = nil,
        italic: Bool? = nil,
        color: String? = nil,
        backgroundColor: String? = nil,
        fontSize: Int? = nil
    ) {
        self.bold = bold
        self.italic = italic
        self.color = color
        self.backgroundColor = backgroundColor
        self.fontSize = fontSize
    }
}

/// One `<w:tblStylePr>` block: which region + the formatting to apply.
public struct TableConditionalStyle: Equatable {
    public var type: TableConditionalStyleType
    public var properties: TableConditionalStyleProperties

    public init(type: TableConditionalStyleType, properties: TableConditionalStyleProperties) {
        self.type = type
        self.properties = properties
    }

    /// Render to OOXML `<w:tblStylePr>` block.
    func toXML() -> String {
        var rPrParts: [String] = []
        if let bold = properties.bold {
            rPrParts.append(bold ? "<w:b/>" : "<w:b w:val=\"0\"/>")
        }
        if let italic = properties.italic {
            rPrParts.append(italic ? "<w:i/>" : "<w:i w:val=\"0\"/>")
        }
        if let c = properties.color {
            rPrParts.append("<w:color w:val=\"\(escapeXMLAttribute(c))\"/>")
        }
        if let sz = properties.fontSize {
            rPrParts.append("<w:sz w:val=\"\(sz)\"/>")
        }

        var tcPrParts: [String] = []
        if let bg = properties.backgroundColor {
            tcPrParts.append("<w:shd w:val=\"clear\" w:fill=\"\(escapeXMLAttribute(bg))\"/>")
        }

        var xml = "<w:tblStylePr w:type=\"\(type.rawValue)\">"
        if !rPrParts.isEmpty {
            xml += "<w:rPr>" + rPrParts.joined() + "</w:rPr>"
        }
        if !tcPrParts.isEmpty {
            xml += "<w:tcPr>" + tcPrParts.joined() + "</w:tcPr>"
        }
        xml += "</w:tblStylePr>"
        return xml
    }
}

// MARK: - XML 生成

extension Table {
    /// PsychQuant/ooxml-swift#195: hostile/pathological-input guard for
    /// nested-table serialization, mirroring the two depth guards that
    /// already exist on the READ side of this exact codebase —
    /// `DocxReader.MAX_TABLE_NEST_DEPTH` (5, enforced by
    /// `DocxReader.parseTable`) and `XmlTreeReader.Parser.maxElementDepth`
    /// (1024, added specifically to fix an earlier "unbounded recursion was
    /// an uncatchable stack overflow" finding in the raw-XML tree reader).
    ///
    /// The WRITE side (`Table.toXML()` → `TableRow.toXML()` →
    /// `TableCell.toXML()` → nested `Table.toXML()` …) had no equivalent
    /// bound at all: a table built purely through the public struct API
    /// (`TableCell.nestedTables` has no depth validation whatsoever — it is
    /// a plain array setter) or reached via a tree-mutation path that
    /// bypasses `DocxReader.parseTable`'s check (e.g. a live `XmlNode` tree
    /// edited directly, then re-typed via `resyncBodyFromDocumentTree()`,
    /// which constructs `Table(xmlNode:)` values with no depth check either)
    /// could recurse arbitrarily deep and exhaust the call stack —
    /// EXC_BAD_ACCESS in debug, or a very long, low-CPU stall in release
    /// while a huge string keeps growing one nested `<w:tbl>` at a time
    /// before the crash finally surfaces.
    ///
    /// R2 correction (PsychQuant/ooxml-swift#195): the R1 value (64, then
    /// 20) was calibrated against `table.toXML()` called directly on an
    /// 8MB thread — che-word-mcp's actual document saves run on Swift
    /// concurrency's cooperative-pool worker threads, whose stack is far
    /// smaller (measured/assumed ≈512KB, not 8MB), AND the real crash goes
    /// through the FULL `DocxWriter.write(_:to:)` path (which adds its own
    /// baseline frames — zip, styles/settings/relationships writers — on
    /// top of the table recursion). Measured on THIS repro
    /// (`update_cell` on a table with source-positioned paragraphs, full
    /// `DocxWriter.write` on a `Thread` with an explicit `stackSize`,
    /// `-Onone` debug build):
    ///
    /// | depth | crash threshold (highest KB that still crashes) | first safe KB |
    /// |------:|---------------------------------------------------:|--------------:|
    /// | 1     | 160                                                 | 192           |
    /// | 5     | 208                                                 | 212           |
    /// | 10    | 288                                                 | 292           |
    /// | 20    | 416                                                 | 448           |
    ///
    /// (Base overhead — everything in `DocxWriter.write` that isn't table
    /// recursion — accounts for the ~160-190KB floor even at depth 1; the
    /// per-level marginal cost after the R2 frame-splitting fixes below is
    /// roughly 8-13KB, down from ~118KB/level measured before those fixes.)
    ///
    /// 10 keeps the safe-KB point (~292KB) at <60% of the assumed 512KB
    /// production stack — i.e. >40% margin — while still doubling the
    /// reader's own practical ceiling (5). 20 also technically still fits
    /// (safe at 448KB) but leaves only ~12% margin under 512KB, which is
    /// too thin given "512KB" is itself an estimate, not a value read from
    /// the actual che-word-mcp process. Every legitimately nested document
    /// this library can currently produce or read (capped at depth 5 by
    /// the reader) serializes exactly as before (see
    /// `Issue195TwoLevelNestedTableCrashTests` for round-trip coverage up
    /// to 3 levels); only genuinely pathological depth (>10) is affected,
    /// and it now degrades by truncating the excess nesting instead of
    /// crashing the whole process (and, with it, every other open
    /// document's unsaved edits — che-word-mcp's session model holds
    /// multiple open documents in one process).
    ///
    /// R2 frame-splitting (what actually bought the >10x per-level
    /// reduction, from ~118KB/level down to ~8-13KB/level): the crash
    /// report's faulting frame was `___chkstk_darwin ← Paragraph
    /// .toXMLSortedByPosition()` — the sorted-by-position paragraph emit
    /// path (taken by every normally-parsed paragraph: `DocxReader`
    /// assigns every run a source `position ≥ 1`) had ~15 `for` loops, a
    /// tagged-union positioned-entries array, and a nested grouping loop
    /// all declared in ONE `-Onone` function frame, which does not shrink
    /// as loop variables go dead. Splitting it into five `@inline(never)`
    /// helpers (`pPrBlockXML`, `sortByPositionPreContentXML`,
    /// `sortByPositionEntries`, `emitSortedPositionedEntries`,
    /// `sortByPositionPostContentXML`) — each freed before the next
    /// runs — helped, but `TableCell.toXML(depth:)` holding a full
    /// `Paragraph?` (a ~25-stored-property struct) as `trailingParagraph`
    /// ACROSS the recursive `for nested in nestedTables` call was the
    /// larger single contributor: that local (and the sibling
    /// `bodyParagraphs`/`para` locals) stayed allocated on every
    /// currently-open level's frame for the entire remaining depth of the
    /// recursion. Moving that work into `bodyAndTrailingParagraphXML`,
    /// which renders to `String`s and returns before the recursive call
    /// begins, removed the large struct from the per-level carried state
    /// entirely. `Table.toXML(depth:)`'s `tblGridXML` extraction is the
    /// same pattern for the (smaller) `firstRow`/`cell` locals.
    static let maxSerializationDepth = 10

    /// This table's own maximum nesting depth: 0 if it has no nested
    /// tables, else `1 + ` the deepest of its nested tables' own measured
    /// depths. Mirrors `toXML(depth:)`'s counting convention exactly (a
    /// table one level nested inside a cell measures 1, not 0), so a
    /// result greater than `maxSerializationDepth` is precisely the
    /// condition `toXML(depth:)`'s guard (`depth + 1 <= maxSerializationDepth`)
    /// would truncate on.
    ///
    /// PsychQuant/ooxml-swift#196: used by the pre-write depth scan
    /// (`DocxWriter`'s `validateTableNestingDepthBeforeWrite`) so a
    /// document containing a table built purely through the public struct
    /// API (bypassing `DocxReader.parseTable`'s own, separate depth guard)
    /// is refused with a named error BEFORE any bytes are written, instead
    /// of `toXML(depth:)` silently dropping the excess nesting while
    /// `DocxWriter.write` still reports success.
    func measuredNestingDepth() -> Int {
        var maxDepth = 0
        for row in rows {
            for cell in row.cells {
                for nested in cell.nestedTables {
                    maxDepth = max(maxDepth, 1 + nested.measuredNestingDepth())
                }
            }
        }
        return maxDepth
    }

    /// 轉換為 OOXML XML 字串
    public func toXML() -> String {
        toXML(depth: 0)
    }

    /// Depth-tracked implementation. `depth` is 0 for a body-level table, 1
    /// for a table nested one level inside a cell, and so on — mirrors
    /// `DocxReader.parseTable(..., depth:)`'s counting convention. Not
    /// public: depth-tracking is an internal recursion-safety detail, not
    /// part of the table's XML-generation contract.
    func toXML(depth: Int) -> String {
        var xml = "<w:tbl>"

        // Table Properties (extended in v0.17.0+ to inject tblInd / explicit
        // layout / conditional styles into the existing tblPr block)
        xml += extendedTablePropertiesXML()

        // Table Grid (欄位定義). PsychQuant/ooxml-swift#195 R2: rendered by
        // a separate `@inline(never)` helper rather than inline here — in a
        // `-Onone` build, `firstRow: TableRow` and `cell: TableCell` (both
        // multi-field structs) would otherwise sit in THIS function's frame
        // for the entire `for row in rows` recursion below, even though
        // they are dead the moment this block finishes. See the same
        // pattern (and its measured effect) in `TableCell.toXML(depth:)`'s
        // `bodyAndTrailingParagraphXML`.
        let rows = self.rows
        xml += Self.tblGridXML(gridWidths(firstRowCells: rows.first?.cells ?? []))

        // Rows
        let raw = rawXMLBetweenRows(count: rows.count)
        for index in rows.indices {
            xml += raw?[index] ?? ""
            xml += rows[index].toXML(depth: depth)
        }
        xml += raw?[rows.count] ?? ""

        xml += "</w:tbl>"
        return xml
    }

    @inline(never)
    private func rawXMLBetweenRows(count: Int) -> [Int: String]? {
        let places = xmlNode != nil && !storedFieldsMatchNode
            ? TablePlace.places(in: xmlNode!, item: "tr", known: TablePlace.knownInTable) : _rowPlaces
        return TablePlace.rawXML(places, count: count)
    }

    /// `@inline(never)`: PsychQuant/ooxml-swift#195 R2 — see the doc
    /// comment on the call site above.
    @inline(never)
    private static func tblGridXML(_ widths: [Int]) -> String {
        var xml = "<w:tblGrid>"
        for width in widths {
            xml += "<w:gridCol w:w=\"\(width)\"/>"
        }
        xml += "</w:tblGrid>"
        return xml
    }
}

/// The columns a table had in the file, and the widths of the cells of its
/// first row then.
internal struct TableGridAsRead: Equatable {
    let columns: [Int]
    let firstRow: [Int]
}

extension Table {
    /// The widths of the columns. The cells of the first row give them, which
    /// is wrong when a cell spans columns or stands in a content control (#45),
    /// so the columns read from the file stay until that row changes.
    fileprivate func gridWidths(firstRowCells: [TableCell]) -> [Int] {
        let widths = firstRowCells.map { $0.properties.width ?? 2000 }
        if let read = _gridAsRead, read.firstRow == widths { return read.columns }
        return widths
    }

    /// Notes the columns of the file, if the first row does not give them.
    internal mutating func noteGrid(_ columns: [Int]) {
        let widths = (_legacyRows.first?._legacyCells ?? []).map { $0.properties.width ?? 2000 }
        _gridAsRead = columns.isEmpty || columns == widths ? nil : TableGridAsRead(columns: columns, firstRow: widths)
    }

    /// v0.17.0+ (#49): emit Table-level extensions through the same canonical
    /// slot pipeline as `TableProperties`. Keeping one serializer is important:
    /// string-injecting before the first `</w:tblPr>` can target the nested
    /// revision snapshot inside `<w:tblPrChange>` and breaks CT_TblPr ordering.
    func extendedTablePropertiesXML() -> String {
        properties.toXML(
            tableIndent: tableIndent,
            explicitLayout: explicitLayout,
            conditionalStyles: conditionalStyles,
            tableSource: sourcePropertyProjection)
    }
}

extension TableProperties {
    /// CT_TblPr canonical child ordering. Unknown extension children stay
    /// after the standard property set but before `tblPrChange`.
    internal static let canonicalPosition: [String: Int] = [
        "tblStyle": 10,
        "tblpPr": 20,
        "tblOverlap": 30,
        "bidiVisual": 40,
        "tblStyleRowBandSize": 50,
        "tblStyleColBandSize": 60,
        "tblW": 70,
        "jc": 80,
        "tblCellSpacing": 90,
        "tblInd": 100,
        "tblBorders": 110,
        "shd": 120,
        "tblLayout": 130,
        "tblCellMar": 140,
        "tblLook": 150,
        "tblCaption": 160,
        "tblDescription": 170,
        "tblStylePr": 800,
        "tblPrChange": 1_000,
    ]

    public func toXML() -> String {
        toXML(
            tableIndent: nil,
            explicitLayout: nil,
            conditionalStyles: [],
            tableSource: nil)
    }

    internal func toXML(
        tableIndent: Int?,
        explicitLayout: TableLayout?,
        conditionalStyles: [TableConditionalStyle],
        tableSource: TableSourcePropertyProjection?
    ) -> String {
        var slots: [(position: Int, order: Int, sequence: Int, xml: String)] = []
        var order = 0
        func add(_ name: String, _ xml: String, preferredOrder: Int? = nil) {
            slots.append((
                Self.canonicalPosition[name] ?? 900,
                preferredOrder ?? order,
                order,
                xml))
            order += 1
        }
        func add(position: Int, _ xml: String) {
            slots.append((position, order, order, xml))
            order += 1
        }

        func sourceOrder(forWMLName name: String) -> Int? {
            rawChildren.first {
                ($0.isWordprocessingML && $0.localName == name)
                    || $0.representedWMLNames.contains(name)
            }?.sourceOrder
        }

        let widthChanged = sourceProjection.map {
            width != $0.width || widthType != $0.widthType
        } ?? (width != nil)
        if widthChanged, let width = width {
            let type = widthType?.rawValue ?? "dxa"
            add(
                "tblW",
                "<w:tblW w:w=\"\(width)\" w:type=\"\(type)\"/>",
                preferredOrder: sourceOrder(forWMLName: "tblW"))
        }

        let alignmentChanged = sourceProjection.map {
            alignment != $0.alignment
        } ?? (alignment != nil)
        if alignmentChanged, let alignment = alignment {
            add(
                "jc",
                "<w:jc w:val=\"\(alignment.rawValue)\"/>",
                preferredOrder: sourceOrder(forWMLName: "jc"))
        }

        // `explicitLayout` is the legacy table-level API. On a parsed table it
        // overrides the source projection only when the caller changed it.
        let explicitLayoutChanged = tableSource.map {
            explicitLayout != $0.explicitLayout
        } ?? (explicitLayout != nil && layout == nil)
        let emittedLayout = explicitLayoutChanged ? explicitLayout : layout
        let layoutChanged = explicitLayoutChanged || (sourceProjection.map {
            layout != $0.layout
        } ?? (layout != nil))
        if layoutChanged, let emittedLayout {
            add(
                "tblLayout",
                "<w:tblLayout w:type=\"\(emittedLayout.rawValue)\"/>",
                preferredOrder: sourceOrder(forWMLName: "tblLayout"))
        }

        let bordersChanged = sourceProjection.map {
            borders != $0.borders
        } ?? (borders != nil)
        if bordersChanged, let borders = borders {
            add(
                "tblBorders",
                borders.toXML(),
                preferredOrder: sourceOrder(forWMLName: "tblBorders"))
        }

        let marginsChanged = sourceProjection.map {
            cellMargins != $0.cellMargins
        } ?? (cellMargins != nil)
        if marginsChanged, let margins = cellMargins {
            var marginXML = "<w:tblCellMar>"
            if let top = margins.top { marginXML += "<w:top w:w=\"\(top)\" w:type=\"dxa\"/>" }
            if let bottom = margins.bottom { marginXML += "<w:bottom w:w=\"\(bottom)\" w:type=\"dxa\"/>" }
            if let left = margins.left { marginXML += "<w:left w:w=\"\(left)\" w:type=\"dxa\"/>" }
            if let right = margins.right { marginXML += "<w:right w:w=\"\(right)\" w:type=\"dxa\"/>" }
            marginXML += "</w:tblCellMar>"
            add(
                "tblCellMar",
                marginXML,
                preferredOrder: sourceOrder(forWMLName: "tblCellMar"))
        }

        let indentChanged = tableSource.map {
            tableIndent != $0.tableIndent
        } ?? (tableIndent != nil)
        if indentChanged, let tableIndent {
            add(
                "tblInd",
                "<w:tblInd w:w=\"\(tableIndent)\" w:type=\"dxa\"/>",
                preferredOrder: sourceOrder(forWMLName: "tblInd"))
        }

        let sourceStyles = tableSource?.conditionalStyles ?? []
        let styleCount = max(sourceStyles.count, conditionalStyles.count)
        let changedStyleIndices = Set((0..<styleCount).filter { index in
            let source = sourceStyles.indices.contains(index) ? sourceStyles[index] : nil
            let current = conditionalStyles.indices.contains(index) ? conditionalStyles[index] : nil
            if tableSource == nil { return current != nil }
            return source != current
        })
        let changedStyleTypes = Set(changedStyleIndices.flatMap { index -> [String] in
            var types: [String] = []
            if sourceStyles.indices.contains(index) {
                types.append(sourceStyles[index].type.rawValue)
            }
            if conditionalStyles.indices.contains(index) {
                types.append(conditionalStyles[index].type.rawValue)
            }
            return types
        })
        var styleRawByIndex: [Int: PreservedTableProperty] = [:]
        var styleCarrierOrderByType: [String: Int] = [:]
        for raw in rawChildren {
            if let index = raw.styleProjectionIndex, styleRawByIndex[index] == nil {
                styleRawByIndex[index] = raw
            }
            for type in raw.representedStyleTypes
            where styleCarrierOrderByType[type] == nil {
                styleCarrierOrderByType[type] = raw.sourceOrder
            }
        }
        for (index, style) in conditionalStyles.enumerated()
        where changedStyleIndices.contains(index) {
            add(
                "tblStylePr",
                style.toXML(),
                preferredOrder: styleRawByIndex[index]?.sourceOrder
                    ?? styleCarrierOrderByType[style.type.rawValue]
                    ?? (rawChildren.count + index))
        }

        let replacedWMLNames = Set([
            widthChanged ? "tblW" : nil,
            alignmentChanged ? "jc" : nil,
            layoutChanged ? "tblLayout" : nil,
            bordersChanged ? "tblBorders" : nil,
            marginsChanged ? "tblCellMar" : nil,
            indentChanged ? "tblInd" : nil,
        ].compactMap { $0 })
        for raw in rawChildren {
            let carrierStyleCollision = !raw.representedStyleTypes
                .isDisjoint(with: changedStyleTypes)
            var carrierCollisions = raw.representedWMLNames.intersection(replacedWMLNames)
            if carrierStyleCollision { carrierCollisions.insert("tblStylePr") }
            if !carrierCollisions.isEmpty {
                if let rewritten = rewrittenMarkupCompatibilityCarrier(
                    raw.xml,
                    namespaceBindings: raw.namespaceBindings,
                    removingWMLProperties: carrierCollisions,
                    removingStyleTypes: changedStyleTypes
                ) {
                    guard rewritten.hasPayload else { continue }
                    var remainingNames = raw.representedWMLNames
                        .subtracting(carrierCollisions)
                    if !raw.representedStyleTypes
                        .subtracting(changedStyleTypes).isEmpty {
                        remainingNames.insert("tblStylePr")
                    }
                    let remainingPosition = remainingNames.compactMap {
                        Self.canonicalPosition[$0]
                    }.min() ?? raw.slotPosition
                    slots.append((remainingPosition, raw.sourceOrder, order, rewritten.xml))
                    order += 1
                } else {
                    // A valid source carrier should always parse with the
                    // captured namespace closure. If platform XML behavior
                    // nevertheless rejects it, preserve the source instead of
                    // silently dropping unrelated table properties.
                    slots.append((raw.slotPosition, raw.sourceOrder, order, raw.xml))
                    order += 1
                }
                continue
            }
            guard !(raw.isWordprocessingML && replacedWMLNames.contains(raw.localName)) else {
                continue
            }
            if raw.isWordprocessingML,
               raw.localName == "tblStylePr",
               let index = raw.styleProjectionIndex,
               changedStyleIndices.contains(index) {
                continue
            }
            slots.append((raw.slotPosition, raw.sourceOrder, order, raw.xml))
            order += 1
        }

        slots.sort {
            if $0.position != $1.position { return $0.position < $1.position }
            if $0.order != $1.order { return $0.order < $1.order }
            return $0.sequence < $1.sequence
        }
        let namespaceXML = inScopeNamespaces
            .filter { $0.key != "w" && $0.key != "xml" }
            .sorted { $0.key < $1.key }
            .map { prefix, uri in
                let name = prefix.isEmpty ? "xmlns" : "xmlns:\(prefix)"
                return " \(name)=\"\(escapeXMLAttribute(uri))\""
            }
            .joined()
        let attributeXML = wrapperAttributes
            .sorted { $0.key < $1.key }
            .map { name, value in
                " \(name)=\"\(escapeXMLAttribute(value))\""
            }
            .joined()
        return "<w:tblPr\(namespaceXML)\(attributeXML)>"
            + slots.map(\.xml).joined() + "</w:tblPr>"
    }

    /// Remove only the typed property being replaced from a multi-property
    /// markup-compatibility carrier. Dropping the whole `AlternateContent`
    /// would also erase unrelated properties carried by the same branches.
    /// The rewrite and payload check share one DOM parse so work stays linear
    /// in the size of the carrier rather than parsing each fragment twice.
    private func rewrittenMarkupCompatibilityCarrier(
        _ xml: String,
        namespaceBindings: [String: String],
        removingWMLProperties names: Set<String>,
        removingStyleTypes styleTypes: Set<String>
    ) -> (xml: String, hasPayload: Bool)? {
        let declarations = carrierNamespaceDeclarations(namespaceBindings)
        let wrapped = "<__tblPrCarrier \(declarations)>"
            + xml + "</__tblPrCarrier>"
        guard XMLDocument.reads(wrapped),
              let document = try? XMLDocument(
                data: Data(wrapped.utf8), options: [.nodePreserveAll]),
              let root = document.rootElement() else { return nil }

        let mcNamespace =
            "http://schemas.openxmlformats.org/markup-compatibility/2006"
        func expandedNameKey(namespaceURI: String?, localName: String) -> String {
            (namespaceURI ?? "") + "\u{0}" + localName
        }
        func isMarkupCompatibilityCarrier(_ element: XMLElement) -> Bool {
            if element.uri == mcNamespace,
               let localName = element.localName,
               ["AlternateContent", "Choice", "Fallback"].contains(localName) {
                return true
            }
            return false
        }
        func lexicalContext(
            for element: XMLElement,
            namespaces inheritedNamespaces: [String: String],
            processContent inheritedProcessContent: Set<String>
        ) -> (namespaces: [String: String], processContent: Set<String>) {
            var namespaces = inheritedNamespaces
            for namespace in element.namespaces ?? [] {
                namespaces[namespace.name ?? ""] = namespace.stringValue ?? ""
            }
            var processContent = inheritedProcessContent
            for attribute in element.attributes ?? []
            where attribute.uri == mcNamespace && attribute.localName == "ProcessContent" {
                for token in (attribute.stringValue ?? "")
                    .split(whereSeparator: \.isWhitespace).map(String.init) {
                    let pieces = token.split(separator: ":", maxSplits: 1).map(String.init)
                    let prefix = pieces.count == 2 ? pieces[0] : ""
                    let localName = pieces.count == 2 ? pieces[1] : pieces[0]
                    processContent.insert(expandedNameKey(
                        namespaceURI: namespaces[prefix], localName: localName))
                }
            }
            return (namespaces, processContent)
        }
        func isTraversableCarrier(
            _ element: XMLElement,
            processContent: Set<String>
        ) -> Bool {
            if isMarkupCompatibilityCarrier(element) { return true }
            guard let localName = element.localName else { return false }
            return processContent.contains(expandedNameKey(
                namespaceURI: element.uri, localName: localName))
        }
        func wordAttributeValue(_ element: XMLElement, localName: String) -> String? {
            (element.attributes ?? []).first { attribute in
                guard attribute.localName == localName else { return false }
                return isWordprocessingMLNamespace(attribute.uri)
                    || (attribute.uri == nil
                        && attribute.name?.hasPrefix("w:") == true)
            }?.stringValue
        }
        func removeMatches(
            from element: XMLElement,
            namespaces inheritedNamespaces: [String: String],
            processContent inheritedProcessContent: Set<String>
        ) {
            let context = lexicalContext(
                for: element,
                namespaces: inheritedNamespaces,
                processContent: inheritedProcessContent)
            for case let child as XMLElement in element.children ?? [] {
                if isWordprocessingMLNamespace(child.uri),
                   let localName = child.localName,
                   Self.canonicalPosition[localName] != nil {
                    if localName == "tblStylePr" {
                        if let type = wordAttributeValue(child, localName: "type"),
                           styleTypes.contains(type) {
                            child.detach()
                        }
                    } else if names.contains(localName) {
                        child.detach()
                    }
                    continue
                }
                if isTraversableCarrier(child, processContent: context.processContent) {
                    removeMatches(
                        from: child,
                        namespaces: context.namespaces,
                        processContent: context.processContent)
                }
            }
        }
        removeMatches(
            from: root,
            namespaces: namespaceBindings,
            processContent: processContentCarrierNames)
        func hasPayload(
            _ element: XMLElement,
            namespaces inheritedNamespaces: [String: String],
            processContent inheritedProcessContent: Set<String>
        ) -> Bool {
            let context = lexicalContext(
                for: element,
                namespaces: inheritedNamespaces,
                processContent: inheritedProcessContent)
            for case let child as XMLElement in element.children ?? [] {
                if isTraversableCarrier(child, processContent: context.processContent) {
                    if hasPayload(
                        child,
                        namespaces: context.namespaces,
                        processContent: context.processContent) { return true }
                } else {
                    return true
                }
            }
            return false
        }
        let rewritten = (root.children ?? [])
            .compactMap { ($0 as? XMLElement)?.xmlString }.joined()
        return (rewritten, hasPayload(
            root,
            namespaces: namespaceBindings,
            processContent: processContentCarrierNames))
    }

    /// Supply only namespace declarations that the Reader observed on names
    /// inside this carrier. This avoids both ASCII-only lexical heuristics and
    /// multiplying unrelated document-root declarations by every table.
    private func carrierNamespaceDeclarations(
        _ namespaceBindings: [String: String]
    ) -> String {
        namespaceBindings.filter { $0.key != "xml" }.sorted { $0.key < $1.key }.map { prefix, uri in
            let name = prefix.isEmpty ? "xmlns" : "xmlns:\(prefix)"
            return "\(name)=\"\(escapeXMLAttribute(uri))\""
        }.joined(separator: " ")
    }

}

extension TableBorders {
    public func toXML() -> String {
        var parts: [String] = ["<w:tblBorders>"]

        if let top = top { parts.append(top.toXML(name: "top")) }
        if let bottom = bottom { parts.append(bottom.toXML(name: "bottom")) }
        if let left = left { parts.append(left.toXML(name: "left")) }
        if let right = right { parts.append(right.toXML(name: "right")) }
        if let insideH = insideH { parts.append(insideH.toXML(name: "insideH")) }
        if let insideV = insideV { parts.append(insideV.toXML(name: "insideV")) }

        parts.append("</w:tblBorders>")
        return parts.joined()
    }
}

extension Border {
    public func toXML(name: String) -> String {
        // v0.19.5+ (#56 R5 P0 #3): caller-controlled color routed through escape.
        return "<w:\(name) w:val=\"\(style.rawValue)\" w:sz=\"\(size)\" w:color=\"\(escapeXMLAttribute(color))\"/>"
    }
}

extension TableRow {
    public func toXML() -> String {
        toXML(depth: 0)
    }

    /// See `Table.toXML(depth:)` — same depth-tracking contract
    /// (PsychQuant/ooxml-swift#195).
    func toXML(depth: Int) -> String {
        var xml = "<w:tr>"
        xml += TableRow.trPrXML(for: properties)

        // Cells
        let cells = self.cells
        let raw = rawXMLBetweenCells(count: cells.count)
        for index in cells.indices {
            xml += raw?[index] ?? ""
            xml += cells[index].toXML(depth: depth)
        }
        xml += raw?[cells.count] ?? ""

        xml += "</w:tr>"
        return xml
    }

    @inline(never)
    private func rawXMLBetweenCells(count: Int) -> [Int: String]? {
        let places = xmlNode.map { TablePlace.places(in: $0, item: "tc", known: TablePlace.knownInRow) } ?? _cellPlaces
        return TablePlace.rawXML(places, count: count)
    }

    /// Builds the `<w:trPr>…</w:trPr>` block (or `""` when the row has no
    /// row properties at all — matches pre-#184 behavior exactly for the
    /// common case).
    ///
    /// PsychQuant/ooxml-swift#184: typed fields and `rawChildren` (unmodeled
    /// `<w:trPr>` children — `cnfStyle`, `divId`, `gridBefore`/`gridAfter`,
    /// `wBefore`/`wAfter`, `tblCellSpacing`, `ins`/`del`/`trPrChange`) are
    /// collected into one `(position, sequence, xml)` list and sorted by
    /// `CT_TrPr` schema position, so a raw child that schema-precedes a
    /// typed field (e.g. a source `<w:cnfStyle>` before `<w:jc>`) is
    /// re-emitted before it rather than always trailing.
    ///
    /// `@inline(never)`: PsychQuant/ooxml-swift#195 R2 — `TableRow.toXML(depth:)`
    /// is on the recursive nested-table serialization path (`Table` →
    /// `TableRow` → `TableCell` → nested `Table`); a debug (`-Onone`) build
    /// never inlines regardless, but keeping this a real, separate stack
    /// frame (rather than local state inside `toXML(depth:)` itself) avoids
    /// growing that already-large per-level frame. See `Table
    /// .maxSerializationDepth`'s doc comment for the measurements this
    /// guards against.
    @inline(never)
    private static func trPrXML(for properties: TableRowProperties) -> String {
        guard properties.height != nil || properties.isHeader || properties.cantSplit
            || properties.justification != nil || properties.hidden
            || !properties.rawChildren.isEmpty else { return "" }

        var slots: [(position: Int, sequence: Int, xml: String)] = []
        func add(_ name: String, _ xml: String) {
            slots.append((TableRowProperties.canonicalTrPrPosition[name]!, slots.count, xml))
        }
        if let height = properties.height {
            // che-word-mcp#224(b): `heightRule == nil` now omits `w:hRule`
            // entirely instead of manufacturing `w:hRule="auto"`. OOXML's own
            // default for the attribute is already "auto" (ECMA-376 Part 1's
            // `w:trHeight` definition), so this changes no document's
            // rendered behavior — it only stops a save from adding an
            // attribute that was never in the source to every row a
            // mutation didn't otherwise touch. An explicitly-set `.auto` is
            // unaffected; only *absence* of a rule is suppressed.
            if let rule = properties.heightRule?.rawValue {
                add("trHeight", "<w:trHeight w:val=\"\(height)\" w:hRule=\"\(rule)\"/>")
            } else {
                add("trHeight", "<w:trHeight w:val=\"\(height)\"/>")
            }
        }
        if properties.isHeader {
            add("tblHeader", "<w:tblHeader/>")
        }
        if properties.cantSplit {
            add("cantSplit", "<w:cantSplit/>")
        }
        if let justification = properties.justification {
            add("jc", "<w:jc w:val=\"\(justification.rawValue)\"/>")
        }
        if properties.hidden {
            add("hidden", "<w:hidden/>")
        }
        for (index, raw) in properties.rawChildren.enumerated() {
            let position = TableRowProperties.canonicalTrPrPosition[raw.name]
                ?? (TableRowProperties.unknownBasePosition + index)
            slots.append((position, slots.count, raw.xml))
        }
        slots.sort { $0.position != $1.position ? $0.position < $1.position : $0.sequence < $1.sequence }
        var xml = "<w:trPr>"
        for slot in slots { xml += slot.xml }
        xml += "</w:trPr>"
        return xml
    }
}

extension TableCell {
    public func toXML() -> String {
        toXML(depth: 0)
    }

    /// See `Table.toXML(depth:)` — same depth-tracking contract
    /// (PsychQuant/ooxml-swift#195). `depth` here is the depth of THIS
    /// cell's OWN enclosing table (0 = body-level); nested tables recurse
    /// with `depth + 1`.
    func toXML(depth: Int) -> String {
        var xml = "<w:tc>"

        // Cell Properties
        xml += properties.toXML()

        // PsychQuant/ooxml-swift#248: when the cell knows the order its
        // blocks were read in, emit them in that order. Otherwise — a cell
        // built by a caller, or one whose paragraphs or nested tables were
        // added or removed since it was read — emit the previous shape:
        // every paragraph, every nested table, then a trailing paragraph.
        //
        // Both paths live in their own functions so that THIS frame, which
        // stays open across the recursion into nested tables, holds nothing
        // but strings (#195).
        if let order = usableBlockOrder() {
            xml += orderedBlocksXML(order, depth: depth)
        } else {
            xml += flattenedBlocksXML(depth: depth)
        }

        xml += "</w:tc>"
        return xml
    }

    /// The shape a cell had before PsychQuant/ooxml-swift#248, kept for
    /// cells with no usable order record: every paragraph, every nested
    /// table, then a trailing paragraph.
    private func flattenedBlocksXML(depth: Int) -> String {
        var xml = ""

        // PsychQuant/ooxml-swift#195 R2: `bodyAndTrailingParagraphXML` used
        // to be inlined here, holding `bodyParagraphs: [Paragraph]` and a
        // full `trailingParagraph: Paragraph?` (Paragraph has ~25 stored
        // properties — a sizeable struct) as LOCALS of THIS function, for
        // its entire duration. In a `-Onone` (debug) build a function's
        // frame is sized for every local declared anywhere in its body and
        // does not shrink as loop variables go dead, so those Paragraph-sized
        // slots stayed allocated on the stack for the ENTIRE
        // `for nested in nestedTables` recursion below — i.e., on every
        // currently-open level's frame, all the way down. Moving the
        // paragraph work into its own `@inline(never)` helper that returns
        // already-rendered STRINGS confines those Paragraph-sized locals to
        // a frame that is freed before the recursive call below ever runs,
        // and shrinks what THIS function carries across the recursive
        // boundary to two Strings. Measured contribution: see the R2
        // section of the fix report (this was the single largest per-level
        // stack-depth reduction of the whole investigation).
        let (bodyXML, trailingXML) = Self.bodyAndTrailingParagraphXML(
            paragraphs, hasNestedTables: !nestedTables.isEmpty)
        xml += bodyXML

        // v0.17.0+ (#49): nested tables emit as siblings of paragraphs.
        // PsychQuant/ooxml-swift#195: tables reached here can come from a
        // path that never went through `DocxReader.parseTable`'s
        // `MAX_TABLE_NEST_DEPTH` check (a table built purely via the public
        // struct API, or re-typed from a live `XmlNode` tree by
        // `resyncBodyFromDocumentTree()`), so this recursion has no upstream
        // depth guarantee of its own. Stop descending past
        // `Table.maxSerializationDepth` — dropping the excess nesting is a
        // far better failure mode than an uncontrolled stack overflow that
        // crashes (or hangs) the whole process, taking every other open
        // document's unsaved edits down with it.
        for nested in nestedTables {
            guard depth + 1 <= Table.maxSerializationDepth else { continue }
            xml += nested.toXML(depth: depth + 1)
        }

        // OOXML requires the cell to end with a paragraph after a nested table
        // (Word silently appends one if missing). Re-emit the reused trailing
        // placeholder if we found one above; otherwise synthesize a fresh one.
        if !nestedTables.isEmpty {
            xml += trailingXML ?? Paragraph().toXML()
        }

        return xml
    }

    /// PsychQuant/ooxml-swift#248: the order to emit this cell's blocks in,
    /// or `nil` when the cell has no record that still describes it.
    ///
    /// A tree-backed cell reads the order from its node, the same children
    /// its `paragraphs` and `nestedTables` views are derived from, so the
    /// two cannot disagree. A detached cell uses the order recorded when it
    /// was read, and only while that record accounts for exactly the
    /// paragraphs and nested tables the cell holds now.
    private func usableBlockOrder() -> [CellBlockKind]? {
        if let node = xmlNode {
            return node.children.compactMap { child -> CellBlockKind? in
                guard child.kind == .element else { return nil }
                switch child.localName {
                case "p": return .paragraph
                case "tbl": return .table
                case "tcPr": return nil
                default: return .raw(RawElement(name: child.localName, xml: child.inlineSourceXML))
                }
            }
        }
        guard let order = _blockOrder else { return nil }
        var paragraphCount = 0
        var tableCount = 0
        for kind in order {
            switch kind {
            case .paragraph, .addedParagraph: paragraphCount += 1
            case .table: tableCount += 1
            case .raw: break
            }
        }
        guard paragraphCount == _legacyParagraphs.count, tableCount == _legacyNestedTables.count else {
            return nil
        }
        return order
    }

    /// This cell's blocks in the order they are written.
    var orderedBlocks: [BodyChild] {
        guard let order = usableBlockOrder() else {
            return paragraphs.map { .paragraph($0) } + nestedTables.map { .table($0) }
        }
        var paragraphsLeft = paragraphs[...]
        var tablesLeft = nestedTables[...]
        return order.compactMap { kind in
            switch kind {
            case .paragraph, .addedParagraph: return paragraphsLeft.popFirst().map { .paragraph($0) }
            case .table: return tablesLeft.popFirst().map { .table($0) }
            case .raw(let element): return .rawBlockElement(element)
            }
        }
    }

    /// Whether another paragraph stands right after the paragraph at `index`,
    /// with no nested table or content control between them.
    func isFollowedByParagraph(_ index: Int) -> Bool {
        guard let recorded = usableBlockOrder() else { return index + 1 < paragraphs.count }
        let order = recorded.filter { kind in
            if case .raw(let element) = kind { return !InlineFragmentReader.markers.contains(element.name) }
            return true
        }
        let places = order.indices.filter { order[$0].isParagraph }
        return index + 1 < places.count && places[index + 1] == places[index] + 1
    }

    /// Replaces the cell's content, keeping the order of `blocks` when the
    /// cell has a record of it.
    mutating func setOrderedBlocks(_ blocks: [BodyChild]) {
        var order: [CellBlockKind] = []
        var newParagraphs: [Paragraph] = []
        var newTables: [Table] = []
        for block in blocks {
            switch block {
            case .paragraph(let paragraph):
                newParagraphs.append(paragraph)
                order.append(.paragraph)
            case .table(let table):
                newTables.append(table)
                order.append(.table)
            case .rawBlockElement(let element):
                order.append(.raw(element))
            case .contentControl, .bookmarkMarker:
                break
            }
        }
        let hasRecord = usableBlockOrder() != nil
        if _blockOrder?.contains(.addedParagraph) == true, newParagraphs == [Paragraph()],
           let place = order.firstIndex(of: .paragraph) {
            order[place] = .addedParagraph
        }
        paragraphs = newParagraphs
        nestedTables = newTables
        _blockOrder = hasRecord ? order : nil
    }

    /// Whether the cell, read from a file, has blocks without a typed form.
    var hasRawBlocks: Bool {
        xmlNode == nil && _blockOrder?.contains { if case .raw = $0 { return true } else { return false } } == true
    }

    /// Applies `edit` to every raw block of the cell; a block goes when it
    /// returns nil. Returns whether anything changed.
    mutating func editRawBlocks(_ edit: (RawElement) throws -> RawElement?) rethrows -> Bool {
        guard let order = _blockOrder else { return false }
        var changed = false
        let edited = try order.compactMap { kind -> CellBlockKind? in
            guard case .raw(let element) = kind else { return kind }
            let new = try edit(element)
            if new != element { changed = true }
            return new.map { .raw($0) }
        }
        if changed { _blockOrder = edited }
        return changed
    }

    /// PsychQuant/ooxml-swift#248: this cell's paragraphs and nested tables
    /// interleaved as `order` says, ending with a paragraph.
    ///
    /// Keeps the PsychQuant/ooxml-swift#195 arrangement. The paragraphs are
    /// rendered to strings by `paragraphXMLStrings` (`@inline(never)`)
    /// BEFORE the loop that recurses into nested tables, so nothing
    /// `Paragraph`-sized sits in a frame that stays open across that
    /// recursion; and the recursion stops at `Table.maxSerializationDepth`.
    private func orderedBlocksXML(_ order: [CellBlockKind], depth: Int) -> String {
        let paragraphXML = Self.paragraphXMLStrings(paragraphs)
        let tables = nestedTables
        var xml = ""
        var nextParagraph = 0
        var nextTable = 0
        var endsWithParagraph = false
        for kind in order {
            switch kind {
            case .raw(let element):
                xml += element.xml
                // A content control that ends with a paragraph ends the cell
                // like the paragraph itself; a marker changes nothing.
                if element.holdsAParagraph { endsWithParagraph = element.canEndACell }
            case .addedParagraph:
                let paragraph = paragraphXML[nextParagraph]
                nextParagraph += 1
                if paragraph == Self.emptyParagraphXML() { continue }
                xml += paragraph
                endsWithParagraph = true
            case .paragraph:
                xml += paragraphXML[nextParagraph]
                nextParagraph += 1
                endsWithParagraph = true
            case .table:
                let index = nextTable
                nextTable += 1
                // Same guard, same reason as the fallback path in
                // `toXML(depth:)` (#195): drop nesting past the limit
                // rather than overflow the stack.
                guard depth + 1 <= Table.maxSerializationDepth else { continue }
                xml += tables[index].toXML(depth: depth + 1)
                endsWithParagraph = false
            }
        }
        // `<w:tc>` must end with a paragraph. One is added only when the
        // cell does not already end with one, and the next read records it,
        // so this cannot grow the cell save after save (#155).
        if !endsWithParagraph { xml += Self.emptyParagraphXML() }
        return xml
    }

    /// `@inline(never)`: PsychQuant/ooxml-swift#195 R2 — see
    /// `orderedBlocksXML`.
    @inline(never)
    private static func paragraphXMLStrings(_ paragraphs: [Paragraph]) -> [String] {
        paragraphs.map { $0.toXML() }
    }

    /// `@inline(never)`: same reason as `paragraphXMLStrings`.
    @inline(never)
    private static func emptyParagraphXML() -> String {
        Paragraph().toXML()
    }

    /// PsychQuant/ooxml-swift#155: this model emits ALL `paragraphs`
    /// before ALL `nestedTables` regardless of their relative order in
    /// the source — it does not track "paragraph N came after table M".
    /// The trailing-paragraph append below used to be unconditional
    /// ("if there's a nested table, append one"), with no check for
    /// whether `paragraphs` already ended in one. Consequence: a source
    /// cell parsed as `[P0, Pempty]` + `[T]` (the OOXML-required trailing
    /// paragraph already present, now merged into the ordinary
    /// `paragraphs` list by the reader) re-emitted as `P0, Pempty, T,
    /// <freshly appended Pempty>` — the ORIGINAL trailing paragraph is
    /// now misplaced BEFORE the table, and a brand-new one is appended
    /// after it. Re-parsing that output repeats the same misclassification
    /// and appends yet another — +1 paragraph per nested-table cell, per
    /// save, unbounded.
    ///
    /// Fix: if the cell already ends with a run-less paragraph, treat it
    /// as the existing trailing placeholder and re-use it (move it after
    /// the nested tables) instead of leaving it in place AND synthesizing
    /// a new one. This makes repeated saves idempotent (paragraph count
    /// stops moving). Trade-off: a genuinely run-less-but-styled
    /// paragraph that happens to sit last (before the table) gets moved
    /// to trail the table instead — accepted per the issue's own framing
    /// of this as a bounded, local fix.
    ///
    /// PsychQuant/ooxml-swift#248: a cell read from a file now records the
    /// order of its blocks and is emitted by `orderedBlocksXML` instead, so
    /// this helper only serves cells with no usable record (see
    /// `flattenedBlocksXML`).
    ///
    /// Returns the rendered body-paragraph XML and, separately, the
    /// rendered trailing-placeholder XML (already a `String`, not a
    /// `Paragraph` — see the caller's PsychQuant/ooxml-swift#195 R2 comment
    /// for why that representation matters here).
    ///
    /// `@inline(never)`: PsychQuant/ooxml-swift#195 R2 — see the doc
    /// comment on the call site in `toXML(depth:)`.
    @inline(never)
    private static func bodyAndTrailingParagraphXML(
        _ paragraphs: [Paragraph], hasNestedTables: Bool
    ) -> (bodyXML: String, trailingXML: String?) {
        var bodyParagraphs = paragraphs
        var trailingXML: String?
        if hasNestedTables, let last = bodyParagraphs.last, last.runs.isEmpty {
            trailingXML = bodyParagraphs.removeLast().toXML()
        }

        // Paragraphs (每個儲存格至少需要一個段落)
        var xml = ""
        if bodyParagraphs.isEmpty, trailingXML == nil {
            xml += Paragraph().toXML()
        } else {
            for para in bodyParagraphs {
                xml += para.toXML()
            }
        }
        return (xml, trailingXML)
    }
}

extension TableCellProperties {
    public func toXML() -> String {
        var parts: [String] = ["<w:tcPr>"]

        // 寬度
        if let width = width {
            let type = widthType?.rawValue ?? "dxa"
            parts.append("<w:tcW w:w=\"\(width)\" w:type=\"\(type)\"/>")
        }

        // 水平合併
        if let gridSpan = gridSpan, gridSpan > 1 {
            parts.append("<w:gridSpan w:val=\"\(gridSpan)\"/>")
        }

        // 垂直合併
        //
        // che-word-mcp#185: `.continue` writes back as the bare
        // self-closing form (no `w:val`) rather than `w:val="continue"`.
        // OOXML treats the two as identical (absence of `w:val` implies
        // "continue" per ECMA-376 Part 1's `w:vMerge` definition), and the bare form is what
        // real documents already carry — emitting it unchanged keeps a
        // save from producing a byte diff on every continuation cell the
        // edit never touched. `.restart` has no implied default and must
        // always be explicit.
        if let vMerge = verticalMerge {
            switch vMerge {
            case .continue:
                parts.append("<w:vMerge/>")
            case .restart:
                parts.append("<w:vMerge w:val=\"\(vMerge.rawValue)\"/>")
            }
        }

        // 邊框
        if let borders = borders {
            // #99: emission follows the CT_TcBorders xsd:sequence —
            // top, start|left, bottom, end|right, insideH, insideV, tl2br, tr2bl.
            // It previously emitted top, bottom, left, right: every edge was
            // present, so nothing looked lost, but the output was
            // schema-invalid. Word tolerates it, which is what let it stand.
            parts.append("<w:tcBorders>")
            if let top = borders.top { parts.append(top.toXML(name: "top")) }
            if let left = borders.left { parts.append(left.toXML(name: "left")) }
            if let bottom = borders.bottom { parts.append(bottom.toXML(name: "bottom")) }
            if let right = borders.right { parts.append(right.toXML(name: "right")) }
            if let insideH = borders.insideH { parts.append(insideH.toXML(name: "insideH")) }
            if let insideV = borders.insideV { parts.append(insideV.toXML(name: "insideV")) }
            // v0.17.0+ (#49): diagonal borders
            if let tl2br = borders.tl2br { parts.append(tl2br.toXML(name: "tl2br")) }
            if let tr2bl = borders.tr2bl { parts.append(tr2bl.toXML(name: "tr2bl")) }
            parts.append("</w:tcBorders>")
        }

        // 底色
        if let shading = shading {
            // v0.19.5+ (#56 R5 P0 #3): caller-controlled fill / color routed
            // through escape (MCP `set_paragraph_shading` for cell shading).
            var attrs = "w:fill=\"\(escapeXMLAttribute(shading.fill))\""
            if let color = shading.color { attrs += " w:color=\"\(escapeXMLAttribute(color))\"" }
            if let pattern = shading.pattern { attrs += " w:val=\"\(pattern.rawValue)\"" }
            // PsychQuant/ooxml-swift#188: the six `w:theme*` attributes
            // `CellShading` gained in #179 — read side fixed alongside this
            // (`DocxReader.parseTableCellProperties`); appended here so a
            // theme-colored cell background round-trips.
            if let themeColor = shading.themeColor { attrs += " w:themeColor=\"\(escapeXMLAttribute(themeColor))\"" }
            if let themeTint = shading.themeTint { attrs += " w:themeTint=\"\(escapeXMLAttribute(themeTint))\"" }
            if let themeShade = shading.themeShade { attrs += " w:themeShade=\"\(escapeXMLAttribute(themeShade))\"" }
            if let themeFill = shading.themeFill { attrs += " w:themeFill=\"\(escapeXMLAttribute(themeFill))\"" }
            if let themeFillTint = shading.themeFillTint { attrs += " w:themeFillTint=\"\(escapeXMLAttribute(themeFillTint))\"" }
            if let themeFillShade = shading.themeFillShade { attrs += " w:themeFillShade=\"\(escapeXMLAttribute(themeFillShade))\"" }
            parts.append("<w:shd \(attrs)/>")
        }

        // 儲存格邊距（#101）
        if let margins = margins {
            parts.append("<w:tcMar>")
            if let top = margins.top { parts.append("<w:top w:w=\"\(top)\" w:type=\"dxa\"/>") }
            if let left = margins.left { parts.append("<w:left w:w=\"\(left)\" w:type=\"dxa\"/>") }
            if let bottom = margins.bottom { parts.append("<w:bottom w:w=\"\(bottom)\" w:type=\"dxa\"/>") }
            if let right = margins.right { parts.append("<w:right w:w=\"\(right)\" w:type=\"dxa\"/>") }
            parts.append("</w:tcMar>")
        }

        // 垂直對齊
        //
        // #101: `vAlign` used to be emitted here-ward of `tcBorders` / `shd`,
        // which already violated the `CT_TcPr` sequence:
        //   cnfStyle → tcW → gridSpan → hMerge → vMerge → tcBorders → shd →
        //   noWrap → tcMar → textDirection → tcFitText → vAlign → hideMark
        // `tcMar`'s slot sits between `shd` and `vAlign`, so it could not be
        // inserted correctly without moving `vAlign` to where the schema puts
        // it. Previously invisible because `vAlign` is usually nil.
        if let vAlign = verticalAlignment {
            parts.append("<w:vAlign w:val=\"\(vAlign.rawValue)\"/>")
        }

        // The last children of CT_TcPr.
        for raw in revisionMarkup where raw.name != "tcPrChange" { parts.append(raw.xml) }
        for raw in revisionMarkup where raw.name == "tcPrChange" { parts.append(raw.xml) }

        parts.append("</w:tcPr>")
        return parts.joined()
    }
}
