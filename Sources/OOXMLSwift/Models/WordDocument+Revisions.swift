import Foundation

// Accept all / reject all, tracked moves, and the count of what is left.

extension WordDocument {

    // MARK: - All revisions

    /// Accepts or rejects everything in one pass over each part
    /// (PsychQuant/ooxml-swift#233).
    mutating func resolveAllRevisions(accepting: Bool) throws {
        var failedIds: [Int] = []
        // Revisions built directly through the model have no markers; each is
        // found by its recorded index and text.
        for revision in revisions.revisions.reversed() where !revision.isAnchored {
            guard revisions.revisions.contains(where: { $0.id == revision.id && !$0.isAnchored }) else { continue }
            do {
                if accepting {
                    try acceptRevision(revisionId: revision.id)
                } else {
                    try rejectRevision(revisionId: revision.id)
                }
            } catch {
                failedIds.append(revision.id)
            }
        }

        func sweep(_ children: inout [BodyChild], keepsAParagraph: Bool = true) -> Bool {
            var sweep = RevisionSweep(accepting: accepting)
            sweep.resolve(&children, keepsAParagraph: keepsAParagraph)
            return sweep.changed
        }
        var bodyChanged = sweep(&body.children, keepsAParagraph: false)
        if accepting {
            if let section = sectionProperties.withoutChangeRecord() {
                sectionProperties = section
                bodyChanged = true
            }
            if rewriteBlocksWithUnreadChangeRecords() { bodyChanged = true }
        }
        if bodyChanged { markTypedDirty(DocumentWalker.bodyPartKey) }
        for i in headers.indices where sweep(&headers[i].bodyChildren) {
            markTypedDirty(DocumentWalker.headerPartKey(for: headers[i]))
        }
        for i in footers.indices where sweep(&footers[i].bodyChildren) {
            markTypedDirty(DocumentWalker.footerPartKey(for: footers[i]))
        }
        for i in footnotes.footnotes.indices where sweep(&footnotes.footnotes[i].bodyChildren) {
            markTypedDirty(DocumentWalker.footnotesPartKey)
        }
        for i in endnotes.endnotes.indices where sweep(&endnotes.endnotes[i].bodyChildren) {
            markTypedDirty(DocumentWalker.endnotesPartKey)
        }

        let left = revisionMarkup()
        let leftIds = Set(left.map(\.id))
        let failed = Set(failedIds)
        revisions.revisions.removeAll {
            $0.isAnchored ? !leftIds.contains($0.id) : !failed.contains($0.id)
        }
        if !left.isEmpty || !failedIds.isEmpty {
            throw RevisionError.partialFailure(failedIds + leftIds.subtracting(failedIds).sorted())
        }
    }

    /// How many elements of each kind record a tracked change in the document
    /// as it would be saved now, by local name (`ins`, `del`, `rPrChange`,
    /// `trPrChange`, …), in the body, headers, footers, footnotes and endnotes.
    ///
    /// `getRevisionsFull()` lists the revisions of text and formatting only.
    /// This also counts inserted and deleted paragraph marks, table rows and
    /// cells, so it tells whether accepting or rejecting everything left
    /// anything behind (PsychQuant/che-word-mcp#323).
    public func revisionMarkupCounts() -> [String: Int] {
        revisionMarkup().reduce(into: [:]) { $0[$1.name, default: 0] += 1 }
    }

    private typealias Markup = (name: String, id: Int)

    private func revisionMarkup() -> [Markup] {
        var found: [Markup] = []
        let base = bodySourceBaseline
        for child in body.children {
            let xml = (try? DocxWriter.xmlForBodyChild(child)) ?? ""
            // A block that has not changed is saved as it was read, with what
            // the model does not hold.
            if let base, let index = base.index(of: child) {
                let inSource = Self.revisionMarkup(in: base.bodyChildren[base.blockNodeIndex[index]])
                if !inSource.isEmpty, (try? DocxWriter.xmlForBodyChild(base.snapshot[index])) == xml {
                    found += inSource
                    continue
                }
            }
            found += RevisionMarkup.elements(in: xml)
        }
        found += RevisionMarkup.elements(in: sectionProperties.toXML())
        func add(_ children: [BodyChild]) {
            for child in children {
                found += RevisionMarkup.elements(in: (try? DocxWriter.xmlForBodyChild(child)) ?? "")
            }
        }
        headers.forEach { add($0.bodyChildren) }
        footers.forEach { add($0.bodyChildren) }
        footnotes.footnotes.forEach { add($0.bodyChildren) }
        endnotes.endnotes.forEach { add($0.bodyChildren) }
        return found
    }

    private static func revisionMarkup(in node: XmlNode) -> [Markup] {
        guard node.kind == .element else { return [] }
        var found: [Markup] = []
        if node.prefix == "w", RevisionMarkup.isRevision(node.localName) {
            let id = node.attributes.first { $0.prefix == "w" && $0.localName == "id" }?.value
            found.append((node.localName, id.flatMap { Int($0) } ?? 0))
        }
        for child in node.children { found += revisionMarkup(in: child) }
        return found
    }

    /// A block saved as it was read keeps the records of earlier formatting
    /// that the model never read (`w:tblGridChange`, …). Accepting drops them
    /// by writing such a block from the model, as any edit in it would.
    private mutating func rewriteBlocksWithUnreadChangeRecords() -> Bool {
        guard let base = bodySourceBaseline else { return false }
        var rewritten = false
        for i in body.children.indices {
            guard let index = base.index(of: body.children[i]) else { continue }
            let node = base.bodyChildren[base.blockNodeIndex[index]]
            // A block edited through its node is saved from the node: the model
            // has no more than its text.
            guard !node.hasDirtyNode else { continue }
            let names = Self.revisionMarkup(in: node).map(\.name)
            guard !names.isEmpty, names.allSatisfy({ $0.hasSuffix("Change") }) else { continue }
            body.children[i].bodySourceIdentity = BodySourceIdentity()
            rewritten = true
        }
        return rewritten
    }

    /// Why revision `id` of the body cannot be resolved: its block was edited
    /// through its XML tree and is saved from there, so a change of the typed
    /// model would be reported and not happen.
    func treeEditBlocker(ofRevision id: Int) -> String? {
        func holds(_ node: XmlNode) -> Bool {
            Self.revisionMarkup(in: node).contains { $0.id == id }
        }
        for child in body.children {
            let node: XmlNode?
            switch child {
            case .paragraph(let paragraph): node = paragraph.storedFieldsMatchNode ? nil : paragraph.xmlNode
            case .table(let table): node = table.storedFieldsMatchNode ? nil : table.xmlNode
            case .contentControl, .bookmarkMarker, .rawBlockElement: node = nil
            }
            if let node, holds(node) {
                return "revision \(id) is in a block that was edited through its XML tree; save and read the document again to resolve it"
            }
        }
        return nil
    }

    // MARK: - Tracked moves

    /// The two halves of a tracked move (PsychQuant/che-word-mcp#289).
    struct TrackedMove {
        let source: RevisionSource
        /// Revisions of the moved text, in both halves.
        var ids: [Int] = []
        /// The name of the move's ranges, when the file has them.
        var rangeName: String?
        /// Ids of the range markers and of the moved paragraph marks.
        var rangeIds: Set<String> = []
        var markIds: Set<Int> = []
    }

    /// The move that revision `id` belongs to, or nil when it is no move.
    /// Word ties the halves together by the name of their ranges; without
    /// ranges (moves this library writes), the other half is the one revision
    /// of the opposite kind with the same author, date and text.
    func move(containing id: Int) -> TrackedMove? {
        guard let revision = revisions.revisions.first(where: { $0.id == id }),
              revision.type == .moveFrom || revision.type == .moveTo else { return nil }
        var scan = MoveRangeScan()
        scan.read(partChildren(of: revision.source))
        if let name = scan.revisionIds.first(where: { $0.value.contains(id) })?.key {
            let known = Set(revisions.revisions.map(\.id))
            return TrackedMove(
                source: revision.source, ids: (scan.revisionIds[name] ?? []).filter { known.contains($0) },
                rangeName: name, rangeIds: scan.rangeIds[name] ?? [], markIds: scan.markIds[name] ?? [])
        }
        let inRanges = Set(scan.revisionIds.values.joined())
        let opposite: RevisionType = revision.type == .moveFrom ? .moveTo : .moveFrom
        let text = revision.content ?? ""
        let candidates = revisions.revisions.filter {
            $0.type == opposite && $0.source == revision.source && $0.author == revision.author
                && $0.date == revision.date && $0.content == text && !text.isEmpty && !inRanges.contains($0.id)
        }
        let neighbour = revision.type == .moveFrom ? id + 1 : id - 1
        let partner = candidates.first { $0.id == neighbour } ?? (candidates.count == 1 ? candidates[0] : nil)
        return TrackedMove(source: revision.source, ids: [id] + (partner.map { [$0.id] } ?? []))
    }

    private func partChildren(of source: RevisionSource) -> [BodyChild] {
        switch source {
        case .body: return body.children
        case .header(let id): return headers.first { $0.id == id }?.bodyChildren ?? []
        case .footer(let id): return footers.first { $0.id == id }?.bodyChildren ?? []
        case .footnote(let id): return footnotes.footnotes.first { $0.id == id }?.bodyChildren ?? []
        case .endnote(let id): return endnotes.endnotes.first { $0.id == id }?.bodyChildren ?? []
        }
    }

    /// Ends the ranges of `move` and resolves its paragraph marks. Called
    /// after its revisions are resolved.
    mutating func finish(_ move: TrackedMove, accepting: Bool) {
        guard !move.rangeIds.isEmpty || !move.markIds.isEmpty else { return }
        let changed = withPartChildren(move.source) { children -> Bool in
            var remover = MoveRangeRemover(ids: move.rangeIds)
            BodyChildWalker.walk(&children, visitor: &remover)
            children.removeAll { child in
                guard case .rawBlockElement(let raw) = child else { return false }
                return remover.isMarker(name: raw.name, xml: raw.xml)
            }
            Self.removeMarkersInTables(&children, remover)
            var sweep = RevisionSweep(accepting: accepting, onlyMovedMarks: move.markIds)
            if !move.markIds.isEmpty {
                var isBody = false
                if case .body = move.source { isBody = true }
                sweep.resolve(&children, keepsAParagraph: !isBody)
            }
            return true
        }
        if let changed { markTypedDirty(changed.1) }
    }
}

extension WordDocument {
    /// The markers that stand between the blocks of a cell.
    fileprivate static func removeMarkersInTables(_ children: inout [BodyChild], _ remover: MoveRangeRemover) {
        for index in children.indices {
            switch children[index] {
            case .table(var table):
                guard table.xmlNode == nil || table.storedFieldsMatchNode,
                      table.editRawBlocks({ remover.isMarker(name: $0.name, xml: $0.xml) ? nil : $0 }) else { continue }
                children[index] = .table(table)
            case .contentControl(let control, var inner):
                removeMarkersInTables(&inner, remover)
                children[index] = .contentControl(control, children: inner)
            case .paragraph, .bookmarkMarker, .rawBlockElement:
                continue
            }
        }
    }
}

extension BodySourceBaseline {
    /// Which block as read `child` is, if it is one.
    func index(of child: BodyChild) -> Int? {
        let identity = child.bodySourceIdentity
        guard identity.generation == generation, snapshot.indices.contains(identity.index) else { return nil }
        return identity.index
    }
}

/// Reads which revisions, range markers and paragraph marks belong to each
/// named move range, in document order.
private struct MoveRangeScan: BodyChildVisitor {
    /// By the name of the range.
    private(set) var revisionIds: [String: [Int]] = [:]
    private(set) var rangeIds: [String: Set<String>] = [:]
    private(set) var markIds: [String: Set<Int>] = [:]
    /// Open ranges: marker id → name, by kind.
    private var open: [RevisionType: [String: String]] = [:]

    var initialState: Void { () }

    mutating func read(_ children: [BodyChild]) { BodyChildWalker.walk(children, visitor: &self) }

    mutating func visitSkippedBodyChild(_ child: inout BodyChild, state: inout Void) {
        if case .rawBlockElement(let raw) = child { readMarker(name: raw.name, xml: raw.xml) }
    }

    mutating func visitParagraph(_ paragraph: inout Paragraph, state: inout Void) {
        enum Event {
            case child(UnrecognizedChild)
            case revision(Int, RevisionType)
        }
        var events = paragraph.unrecognizedChildren.map { (position: $0.position ?? 0, event: Event.child($0)) }
        for run in paragraph.runs {
            guard let id = run.revisionId, let type = paragraph.revisions.first(where: { $0.id == id })?.type,
                  type == .moveFrom || type == .moveTo else { continue }
            events.append((run.position ?? 0, .revision(id, type)))
        }
        for (_, event) in events.sorted(by: { $0.position < $1.position }) {
            switch event {
            case .revision(let id, let type):
                note(id, type)
            case .child(let child):
                if let type = RevisionType(rawValue: child.name), type == .moveFrom || type == .moveTo,
                   let id = RevisionMarkup.attribute("w:id", in: child.rawXML).flatMap({ Int($0) }) {
                    note(id, type)
                } else {
                    readMarker(name: child.name, xml: child.rawXML)
                }
            }
        }
        for raw in paragraph.properties.markRunProperties?.rawChildren ?? [] {
            guard let type = RevisionType(rawValue: raw.name),
                  let id = RevisionMarkup.attribute("w:id", in: raw.xml).flatMap({ Int($0) }) else { continue }
            for name in (open[type] ?? [:]).values { markIds[name, default: []].insert(id) }
        }
    }

    private mutating func note(_ id: Int, _ type: RevisionType) {
        for name in (open[type] ?? [:]).values where revisionIds[name]?.contains(id) != true {
            revisionIds[name, default: []].append(id)
        }
    }

    private mutating func readMarker(name: String, xml: String) {
        guard RevisionMarkup.moveRangeMarkers.contains(name),
              let id = RevisionMarkup.attribute("w:id", in: xml) else { return }
        let type: RevisionType = name.hasPrefix("moveFrom") ? .moveFrom : .moveTo
        if name.hasSuffix("Start") {
            guard let rangeName = RevisionMarkup.attribute("w:name", in: xml) else { return }
            open[type, default: [:]][id] = rangeName
            rangeIds[rangeName, default: []].insert("\(type.rawValue) \(id)")
        } else {
            open[type]?[id] = nil
        }
    }
}

/// Removes the markers of the given move ranges from every paragraph.
private struct MoveRangeRemover: BodyChildVisitor {
    /// `<kind> <id>`, as `MoveRangeScan` writes them: ids are only unique
    /// within one kind.
    let ids: Set<String>

    var initialState: Void { () }

    func isMarker(name: String, xml: String) -> Bool {
        guard RevisionMarkup.moveRangeMarkers.contains(name),
              let id = RevisionMarkup.attribute("w:id", in: xml) else { return false }
        return ids.contains("\(name.hasPrefix("moveFrom") ? "moveFrom" : "moveTo") \(id)")
    }

    mutating func visitParagraph(_ paragraph: inout Paragraph, state: inout Void) {
        guard paragraph.unrecognizedChildren.contains(where: { isMarker(name: $0.name, xml: $0.rawXML) }) else { return }
        paragraph.unrecognizedChildren.removeAll { isMarker(name: $0.name, xml: $0.rawXML) }
    }
}
