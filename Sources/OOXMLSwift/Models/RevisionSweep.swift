import Foundation

/// Accepts or rejects every tracked change below a list of blocks, in one
/// pass (PsychQuant/ooxml-swift#233). Besides the revisions of runs and
/// paragraphs it resolves the structural ones (PsychQuant/che-word-mcp#323):
/// paragraph marks, table rows, and the records of earlier table, row, cell
/// and section formatting.
///
/// What it cannot resolve without guessing keeps its markup, so the caller can
/// report it.
struct RevisionSweep {
    let accepting: Bool
    /// When set, resolves nothing but the moved paragraph marks with these ids.
    var onlyMovedMarks: Set<Int>?
    private(set) var changed = false

    init(accepting: Bool, onlyMovedMarks: Set<Int>? = nil) {
        self.accepting = accepting
        self.onlyMovedMarks = onlyMovedMarks
    }

    /// The track-change children of a paragraph mark's `<w:rPr>`.
    static let markNames: Set<String> = ["ins", "del", "moveFrom", "moveTo"]

    // A debug build keeps every local on the stack for the whole call, on every
    // open nesting level (#153, #195). So what runs between `resolve` and
    // itself holds no block or paragraph; the `@inline(never)` helpers that do
    // never recurse.

    /// `keepsAParagraph`: the container needs a paragraph (a cell, a header, a
    /// note).
    mutating func resolve(_ children: inout [BodyChild], keepsAParagraph: Bool) {
        var emptied: Set<Int> = []
        for i in children.indices {
            if var table = Self.table(at: i, in: children) {
                let earlier = changed
                changed = false
                if resolveTable(&table) { emptied.insert(i) }
                if changed { Self.store(table, at: i, in: &children) }
                changed = changed || earlier
            } else if var inner = Self.controlContent(at: i, in: children) {
                resolve(&inner, keepsAParagraph: keepsAParagraph)
                if changed { Self.storeControlContent(inner, at: i, in: &children) }
            }
        }
        if !emptied.isEmpty { Self.remove(emptied, from: &children) }
        resolveBlocks(&children, keepsAParagraph: keepsAParagraph)
    }

    @inline(never)
    private static func table(at index: Int, in children: [BodyChild]) -> Table? {
        guard case .table(let table) = children[index] else { return nil }
        return table
    }

    @inline(never)
    private static func store(_ table: Table, at index: Int, in children: inout [BodyChild]) {
        children[index] = .table(table)
    }

    @inline(never)
    private static func controlContent(at index: Int, in children: [BodyChild]) -> [BodyChild]? {
        guard case .contentControl(_, let inner) = children[index] else { return nil }
        return inner
    }

    @inline(never)
    private static func storeControlContent(_ inner: [BodyChild], at index: Int, in children: inout [BodyChild]) {
        guard case .contentControl(let control, _) = children[index] else { return }
        children[index] = .contentControl(control, children: inner)
    }

    @inline(never)
    private static func remove(_ indices: Set<Int>, from children: inout [BodyChild]) {
        children = children.enumerated().filter { !indices.contains($0.offset) }.map(\.element)
    }

    /// The blocks that contain no others: paragraphs and raw elements.
    @inline(never)
    private mutating func resolveBlocks(_ children: inout [BodyChild], keepsAParagraph: Bool) {
        var items = children
        var result: [BodyChild] = []
        result.reserveCapacity(items.count)
        var paragraphsLeft = items.reduce(0) { count, child in
            if case .paragraph = child { return count + 1 }
            return count
        }
        for i in items.indices {
            switch items[i] {
            case .paragraph:
                if resolveParagraph(at: i, in: &items, after: result.last(where: Self.isBlock),
                                    isOnly: paragraphsLeft == 1, keepsAParagraph: keepsAParagraph) {
                    paragraphsLeft -= 1
                    changed = true
                    continue
                }
            case .rawBlockElement(let raw):
                guard onlyMovedMarks == nil, RevisionMarkup.mayHold(raw.xml) else { break }
                let xml = RevisionMarkup.resolved(raw.xml, accepting: accepting)
                guard xml != raw.xml else { break }
                changed = true
                if xml.isEmpty { continue }
                items[i] = .rawBlockElement(RawElement(name: raw.name, xml: xml))
            case .table, .contentControl, .bookmarkMarker:
                break
            }
            result.append(items[i])
        }
        if changed { children = result }
    }

    private static func isBlock(_ child: BodyChild) -> Bool {
        switch child {
        case .paragraph, .table, .contentControl: return true
        case .bookmarkMarker, .rawBlockElement: return false
        }
    }

    // MARK: - Paragraphs

    private enum MarkFate {
        /// The mark carries no change, or keeps one that stays.
        case none
        /// The mark stays; its change is resolved.
        case stays
        /// The mark goes: the paragraph joins the next one.
        case goes
    }

    /// Resolves the paragraph at `index`. Returns true when it is gone.
    @inline(never)
    private mutating func resolveParagraph(
        at index: Int, in items: inout [BodyChild], after previous: BodyChild?,
        isOnly: Bool, keepsAParagraph: Bool
    ) -> Bool {
        guard case .paragraph(var original) = items[index] else { return false }
        // A tree-backed paragraph is resolved through its stored fields. One
        // whose node was edited is saved from the node, so it keeps its changes.
        guard original.xmlNode == nil || original.detachFromNode() else { return false }
        var paragraph = original
        if onlyMovedMarks == nil {
            paragraph.resolveRevisions(accepting: accepting)
            paragraph.resolveRawRevisions(accepting: accepting)
        }
        switch fate(of: original) {
        case .none:
            break
        case .stays:
            paragraph.removeMarkRevisions()
        case .goes:
            var rest = WordDocument.droppingTransientMarkers(paragraph)
            rest.removeMarkRevisions()
            // An insertion made by this library or typed by the reader follows
            // the rules of `rejectRevision`.
            let removed = original.markRevisionId != nil && !accepting
                ? dissolveInsertedMark(rest, at: index, in: &items, isOnly: isOnly, keepsAParagraph: keepsAParagraph)
                : dissolve(rest, at: index, in: &items, after: previous, isOnly: isOnly, keepsAParagraph: keepsAParagraph)
            switch removed {
            case true?:
                return true
            case false?:
                paragraph = rest
            case nil:
                // Not resolvable: the mark keeps its change, and with a typed
                // one the text inserted under the same id.
                if onlyMovedMarks == nil, let id = original.markRevisionId, !accepting {
                    paragraph = original
                    paragraph.resolveRevisions(accepting: accepting, except: id)
                    paragraph.resolveRawRevisions(accepting: accepting)
                }
            }
        }
        if paragraph != original {
            items[index] = .paragraph(paragraph)
            changed = true
        }
        return false
    }

    private func fate(of paragraph: Paragraph) -> MarkFate {
        var types: [RevisionType] = []
        for raw in paragraph.properties.markRunProperties?.rawChildren ?? [] {
            guard Self.markNames.contains(raw.name), let type = RevisionType(rawValue: raw.name) else { continue }
            if let onlyMovedMarks {
                guard type == .moveFrom || type == .moveTo,
                      let id = RevisionMarkup.attribute("w:id", in: raw.xml).flatMap({ Int($0) }),
                      onlyMovedMarks.contains(id) else { continue }
            }
            types.append(type)
        }
        if onlyMovedMarks == nil, let id = paragraph.markRevisionId {
            types.append(paragraph.revisions.first { $0.id == id }?.type ?? .insertion)
        }
        guard !types.isEmpty else { return .none }
        return types.contains { accepting ? $0.isRemoval : $0.isAddition } ? .goes : .stays
    }

    /// A rejected inserted mark: true when the paragraph is gone, false when
    /// it stays empty, nil when `rejectRevision` would refuse.
    private func dissolveInsertedMark(
        _ rest: Paragraph, at index: Int, in items: inout [BodyChild], isOnly: Bool, keepsAParagraph: Bool
    ) -> Bool? {
        guard !rest.hasNonRunContent else { return nil }
        if WordDocument.nothingLeft(rest) { return !(keepsAParagraph && isOnly) }
        guard items.indices.contains(index + 1), case .paragraph(var next) = items[index + 1],
              WordDocument.canJoin(rest, into: next) else { return nil }
        WordDocument.join(rest, into: &next)
        items[index + 1] = .paragraph(next)
        return true
    }

    /// An accepted deletion of a mark (or a move of one): its content joins
    /// the following paragraph (ECMA-376 Part 1, 17.13.5.15). Where the two
    /// paragraphs differ in formatting the standard does not say which one
    /// wins, so only an empty paragraph, or one formatted like the next, is
    /// joined. The only paragraph of a cell keeps its mark. Same results as
    /// `dissolveInsertedMark`.
    private func dissolve(
        _ rest: Paragraph, at index: Int, in items: inout [BodyChild], after previous: BodyChild?,
        isOnly: Bool, keepsAParagraph: Bool
    ) -> Bool? {
        guard rest.properties.sectionBreak == nil else { return nil }
        if WordDocument.nothingLeft(rest) {
            if keepsAParagraph, isOnly { return false }
            switch items[(index + 1)...].first(where: Self.isBlock) {
            case .paragraph?: return true
            case .table?:
                // Two tables with nothing between them read as one.
                if case .table? = previous { return nil }
                return true
            default: return nil
            }
        }
        guard items.indices.contains(index + 1), case .paragraph(var next) = items[index + 1],
              WordDocument.canJoin(rest, into: next),
              rest.properties.withoutMarkFormatting.toXML() == next.properties.withoutMarkFormatting.toXML()
        else { return nil }
        WordDocument.join(rest, into: &next)
        items[index + 1] = .paragraph(next)
        return true
    }

    // MARK: - Tables

    /// Returns true when no row is left, so the table goes.
    private mutating func resolveTable(_ table: inout Table) -> Bool {
        // As for a paragraph, see `resolveParagraph`.
        guard table.xmlNode == nil || table.detachFromNode() else { return false }
        if onlyMovedMarks == nil, table.editRawBlocks({ raw in
            guard RevisionMarkup.mayHold(raw.xml) else { return raw }
            let xml = RevisionMarkup.resolved(raw.xml, accepting: accepting)
            return xml.isEmpty ? nil : RawElement(name: raw.name, xml: xml)
        }) { changed = true }
        var rows = table.rows
        if onlyMovedMarks == nil, resolveProperties(of: &table, rows: &rows) { return true }
        for r in rows.indices {
            var cells = rows[r].cells
            for c in cells.indices { resolveCell(&cells[c]) }
            rows[r].cells = cells
        }
        table.rows = rows
        return false
    }

    /// Resolves the changes of the table, its rows and its cells themselves.
    /// Returns true when no row is left.
    @inline(never)
    private mutating func resolveProperties(of table: inout Table, rows: inout [TableRow]) -> Bool {
        if accepting, table.properties.rawChildren.contains(where: { $0.localName == "tblPrChange" }) {
            table.properties.rawChildren.removeAll { $0.localName == "tblPrChange" }
            changed = true
        }
        let goes = removableRows(rows)
        if !goes.isEmpty {
            changed = true
            rows = rows.enumerated().filter { !goes.contains($0.offset) }.map(\.element)
            if rows.isEmpty { return true }
        }
        let inRow: Set<String> = accepting ? ["ins", "trPrChange"] : ["del"]
        let inCell: Set<String> = accepting ? ["cellIns", "tcPrChange"] : ["cellDel"]
        for r in rows.indices {
            if rows[r].properties.rawChildren.contains(where: { inRow.contains($0.name) }) {
                rows[r].properties.rawChildren.removeAll { inRow.contains($0.name) }
                changed = true
            }
            guard rows[r].cells.contains(where: { !$0.properties.revisionMarkup.isEmpty }) else { continue }
            var cells = rows[r].cells
            for c in cells.indices where cells[c].properties.revisionMarkup.contains(where: { inCell.contains($0.name) }) {
                cells[c].properties.revisionMarkup.removeAll { inCell.contains($0.name) }
                changed = true
            }
            rows[r].cells = cells
        }
        return false
    }

    private var removedRowMark: String { accepting ? "del" : "ins" }

    /// Rows whose tracked deletion is accepted or insertion rejected. A row
    /// that starts a vertical merge a remaining row continues is left out: the
    /// merge would lose its content, and what Word does there is not known.
    private func removableRows(_ rows: [TableRow]) -> Set<Int> {
        var goes = Set(rows.indices.filter { r in
            rows[r].properties.rawChildren.contains { $0.name == removedRowMark }
        })
        for r in goes.sorted(by: >) {
            let starts = Self.gridColumns(of: rows[r], merge: .restart)
            guard !starts.isEmpty, let next = rows.indices.first(where: { $0 > r && !goes.contains($0) }) else { continue }
            if !starts.isDisjoint(with: Self.gridColumns(of: rows[next], merge: .continue)) { goes.remove(r) }
        }
        return goes
    }

    private static func gridColumns(of row: TableRow, merge: VerticalMerge) -> Set<Int> {
        var column = 0
        var found: Set<Int> = []
        for cell in row.cells {
            if cell.properties.verticalMerge == merge { found.insert(column) }
            column += max(cell.properties.gridSpan ?? 1, 1)
        }
        return found
    }

    private mutating func resolveCell(_ cell: inout TableCell) {
        guard cell.xmlNode == nil else { return }
        var inner = RevisionSweep(accepting: accepting, onlyMovedMarks: onlyMovedMarks)
        var blocks = cell.orderedBlocks
        inner.resolve(&blocks, keepsAParagraph: true)
        guard inner.changed else { return }
        changed = true
        cell.setOrderedBlocks(blocks)
    }
}

extension Paragraph {
    /// Drops the change of the paragraph mark, typed or raw.
    fileprivate mutating func removeMarkRevisions() {
        if let id = markRevisionId {
            markRevisionId = nil
            revisions.removeAll { $0.id == id }
        }
        properties.markRunProperties?.removeRawChildren(named: RevisionSweep.markNames)
    }
}

extension ParagraphProperties {
    fileprivate var withoutMarkFormatting: ParagraphProperties {
        var result = self
        result.markRunProperties = nil
        return result
    }
}
