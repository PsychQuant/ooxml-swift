import Foundation

// PsychQuant/ooxml-swift#133 (Decision (B), 2026-11-09): tree-level
// surgery for typed-dirty saves of `word/document.xml`.
//
// A typed mutator marks the whole part typed-dirty, and the writer used to
// re-serialize every body block from the typed model. The typed model loses
// shapes the reader never modelled (#133: math inside text-box runs,
// whitespace-only text, nested-table order, paragraph-level `sectPr`, …), so
// one edit damaged blocks nobody touched. Reading and writing the live tree
// is byte-exact, so the writer now keeps the source bytes of every block that
// is still the block it was read as, and re-serializes only the others.
//
// "Still the block it was read as" takes two checks:
// - identity: the reader stamps each block value with where it was read
//   (`BodySourceIdentity`). Copies of the value carry the stamp; values built
//   anew do not. Content alone cannot do this: typed-equal blocks with
//   different source bytes would lend each other their bytes, and a block
//   edited into the same text as a deleted one would take the deleted
//   block's bytes (verify R1).
// - no change: the block's typed serialization equals the one it had when
//   read. Comparing serializations rather than `==` keeps a field missing
//   from a hand-written `==` from turning an edit into a silent no-op.
// Whenever either check fails or is in doubt, the block is rewritten from the
// typed model, which is what the writer did for every block before.

/// Where a body block value was read: the reading it came from and its index
/// in the body as read. Copies of the value carry it. It is not part of `==`
/// (two values compare equal whatever their identities), so it never changes
/// what the typed model considers equal.
struct BodySourceIdentity: Equatable {
    var generation: UInt64?
    var index = 0

    static func == (lhs: BodySourceIdentity, rhs: BodySourceIdentity) -> Bool { true }
}

extension BodyChild {
    /// The identity `DocxReader` stamped on this block's value.
    var bodySourceIdentity: BodySourceIdentity {
        get {
            switch self {
            case .paragraph(let p): return p.bodySourceIdentity
            case .table(let t): return t.bodySourceIdentity
            case .contentControl(let c, _): return c.bodySourceIdentity
            case .bookmarkMarker(let m): return m.bodySourceIdentity
            case .rawBlockElement(let r): return r.bodySourceIdentity
            }
        }
        set {
            switch self {
            case .paragraph(var p): p.bodySourceIdentity = newValue; self = .paragraph(p)
            case .table(var t): t.bodySourceIdentity = newValue; self = .table(t)
            case .contentControl(var c, let children):
                c.bodySourceIdentity = newValue; self = .contentControl(c, children: children)
            case .bookmarkMarker(var m): m.bodySourceIdentity = newValue; self = .bookmarkMarker(m)
            case .rawBlockElement(var r): r.bodySourceIdentity = newValue; self = .rawBlockElement(r)
            }
        }
    }
}

extension BodyChild {
    /// This block, just read from `node` or from a copy of it, with `node` as
    /// its node if it is a paragraph or a table.
    func connected(to node: XmlNode) -> BodyChild {
        switch self {
        case .paragraph(var paragraph):
            paragraph.xmlNode = node
            paragraph.isReadInFull = true
            return .paragraph(paragraph)
        case .table(var table):
            table.xmlNode = node
            table.isReadInFull = true
            return .table(table)
        case .contentControl, .bookmarkMarker, .rawBlockElement:
            return self
        }
    }
}

/// The body of `word/document.xml` as `DocxReader` read it.
struct BodySourceBaseline {
    /// Identifies this reading; a block stamped by another reading (a value
    /// taken from another document) never counts as one of these blocks.
    let generation: UInt64
    /// Root and body of the tree at read time.
    let root: XmlNode
    let body: XmlNode
    /// The part as read, and the `xmlns:*` declarations of its root element.
    let sourceBytes: Data
    let rootBindings: [String: String]
    /// `body.children` at read time, in order, and where each stands in
    /// `sourceBytes`. Kept apart from the live tree, which an op may change or
    /// replace: the typed blocks still say where they were read (#241).
    let bodyChildren: [XmlNode]
    let ranges: [Range<Int>]
    /// For each block in `snapshot`, its index in `bodyChildren`.
    let blockNodeIndex: [Int]
    /// `document.body.children` at read time.
    let snapshot: [BodyChild]
    /// Index in `snapshot` by the identity of the block's node.
    private let indexByNode: [ObjectIdentifier: Int]
    /// `document.sectionProperties` at read time.
    let sectionProperties: SectionProperties
    /// `document.documentRootAttributes` at read time. Surgery keeps the
    /// source root start tag, so a change to these attributes falls back to
    /// the full writer, which rebuilds the tag from them.
    let rootAttributes: [String: String]

    /// Stamp every body block with its identity and record the baseline.
    /// The document gets no baseline (so surgery never applies) when the
    /// typed body and the tree's body do not line up one to one.
    static func install(on document: inout WordDocument) {
        guard let (root, body, index) = pairing(document),
              let bytes = document.xmlTrees["word/document.xml"]?.sourceBytes, !bytes.isEmpty,
              root.sourceRange != nil, !body.children.isEmpty,
              case let ranges = body.children.compactMap(\.sourceRange), ranges.count == body.children.count
        else {
            document.bodySourceBaseline = nil
            return
        }
        let generation = UInt64.random(in: 1...UInt64.max)
        for k in document.body.children.indices {
            document.body.children[k].bodySourceIdentity = BodySourceIdentity(generation: generation, index: k)
        }
        document.bodySourceBaseline = BodySourceBaseline(
            generation: generation, root: root, body: body, sourceBytes: bytes,
            rootBindings: Dictionary(
                root.attributes.filter { $0.prefix == "xmlns" }.map { ($0.localName, $0.value) },
                uniquingKeysWith: { first, _ in first }),
            bodyChildren: body.children, ranges: ranges,
            blockNodeIndex: index, snapshot: document.body.children,
            indexByNode: Dictionary(uniqueKeysWithValues: index.enumerated().map {
                (ObjectIdentifier(body.children[$1]), $0)
            }),
            sectionProperties: document.sectionProperties,
            rootAttributes: document.documentRootAttributes)
    }

    /// The block read from `node`; nil when `node` is not one of the nodes that
    /// were read.
    func blockIndex(of node: XmlNode) -> Int? {
        indexByNode[ObjectIdentifier(node)]
    }

    /// The tree's root and body and, for each typed block, the index of its
    /// node among the body's children, paired by the rules of
    /// `DocxReader.parseBodyChildren`. Nil when they do not line up.
    private static func pairing(_ document: WordDocument) -> (XmlNode, XmlNode, [Int])? {
        guard let tree = document.xmlTrees["word/document.xml"],
              let bodyAt = tree.root.children.firstIndex(where: { $0.kind == .element && $0.localName == "body" })
        else { return nil }
        // The reader takes the first `body` element in document order.
        guard !tree.root.children[..<bodyAt].contains(where: containsBody) else { return nil }
        let body = tree.root.children[bodyAt]
        let children = body.children
        let elements = children.indices.filter { children[$0].kind == .element }
        // The reader takes the last body-level `sectPr`, and the splice puts
        // new trailing blocks before it: require at most one, at the end.
        let sections = elements.filter { children[$0].localName == "sectPr" }
        guard sections.count <= 1, sections.allSatisfy({ $0 == elements.last }) else { return nil }
        var index: [Int] = []
        for i in elements {
            let node = children[i]
            switch node.localName {
            case "sectPr":
                continue
            case "bookmarkStart", "bookmarkEnd":
                // The reader keeps a body-level bookmark marker only when its
                // `w:id` is an integer.
                guard let id = node.attributes.first(where: { $0.prefix == "w" && $0.localName == "id" })?.value,
                      Int(id) != nil else { continue }
                index.append(i)
            default:
                index.append(i)
            }
        }
        let blocks = document.body.children
        guard index.count == blocks.count else { return nil }
        for (k, i) in index.enumerated() where !kindMatches(children[i].localName, blocks[k]) {
            return nil
        }
        return (tree.root, body, index)
    }

    private static func containsBody(_ node: XmlNode) -> Bool {
        node.kind == .element && (node.localName == "body" || node.children.contains(where: containsBody))
    }

    private static func kindMatches(_ localName: String, _ block: BodyChild) -> Bool {
        switch (localName, block) {
        case ("p", .paragraph), ("tbl", .table), ("sdt", .contentControl),
             ("bookmarkStart", .bookmarkMarker), ("bookmarkEnd", .bookmarkMarker):
            return true
        case (_, .rawBlockElement):
            return !["p", "tbl", "sdt", "bookmarkStart", "bookmarkEnd", "sectPr"].contains(localName)
        default:
            return false
        }
    }
}

enum BodySurgery {

    /// `word/document.xml` with only the changed blocks rewritten, or nil when
    /// surgery does not apply (no baseline, the tree was changed somewhere
    /// the typed blocks do not cover, the root attributes changed, a block
    /// cannot be serialized, or a rewritten block uses a namespace prefix with
    /// no known URI). Nil means: use the full typed serializer.
    ///
    /// A block whose node was changed is rewritten, and so are the section
    /// properties. What an op did to the live
    /// tree otherwise is of no concern here: the typed model is what gets
    /// written, with or without surgery (#241).
    static func surgicalDocumentXML(_ document: WordDocument) throws -> Data? {
        guard let base = document.bodySourceBaseline,
              document.xmlTrees["word/document.xml"] != nil,
              document.documentRootAttributes == base.rootAttributes
        else { return nil }
        let blocks = Set(base.blockNodeIndex)
        var sectionNodeChanged = false
        for (i, node) in base.bodyChildren.enumerated() where !blocks.contains(i) && node.hasDirtyNode {
            guard node.localName == "sectPr" else { return nil }
            sectionNodeChanged = true
        }
        for node in base.root.children where node !== base.body && node.hasDirtyNode { return nil }

        // Typed serializations of the current blocks and of the section
        // properties. A block that cannot be serialized leaves the decision
        // to the full writer (which reports it).
        let current = document.body.children
        let after: [String]
        let sectionBefore: String
        let sectionAfter: String
        do {
            let live = document.xmlTrees["word/document.xml"]
            let liveNodes = Set((live?.body?.children ?? []).map { ObjectIdentifier($0) })
            after = try current.map { block in
                if let xml = try treeEditedXML(block, base) { return xml }
                if let live, let xml = try operationXML(block, live, liveNodes) { return xml }
                return try DocxWriter.xmlForBodyChild(block)
            }
            sectionBefore = base.sectionProperties.toXML()
            sectionAfter = document.sectionProperties.toXML()
        } catch {
            return nil
        }
        guard let matched = keptBlocks(current, after, base) else { return nil }

        func fragment(_ xml: String) -> Data? {
            repairNamespaces(xml, rootBindings: base.rootBindings).map { Data($0.utf8) }
        }

        let bytes = base.sourceBytes
        let nodes = base.bodyChildren
        let ranges = base.ranges
        var blockAt: [Int: Int] = [:]
        for (k, i) in base.blockNodeIndex.enumerated() { blockAt[i] = k }
        // For each block as read, the current index of the first kept block
        // at or after it (`after.count` when none). The blocks that replace a
        // removed or rewritten block are written where it stood, so siblings
        // the typed model does not see (comments, unpaired bookmarks) keep
        // their place relative to them.
        var nextKept = [Int](repeating: after.count, count: base.snapshot.count + 1)
        for k in base.snapshot.indices.reversed() {
            nextKept[k] = matched[k] ?? nextKept[k + 1]
        }
        let lastMatchedNode = base.blockNodeIndex.indices.last(where: { matched[$0] != nil })
            .map { base.blockNodeIndex[$0] } ?? -1
        let sectionChanged = sectionNodeChanged || sectionBefore != sectionAfter
        var sectionWritten = false

        // span(i): node i's bytes plus whatever the source holds between it
        // and the node before, so untouched stretches reproduce the source.
        func span(_ i: Int) -> Data {
            let start = i == 0 ? ranges[0].lowerBound : ranges[i - 1].upperBound
            return bytes.subdata(in: start..<ranges[i].upperBound)
        }

        var out = bytes.subdata(in: 0..<ranges[0].lowerBound)
        var nextCurrent = 0
        func emitCurrent(upTo end: Int) -> Bool {
            while nextCurrent < end {
                guard let data = fragment(after[nextCurrent]) else { return false }
                out.append(data)
                nextCurrent += 1
            }
            return true
        }

        for i in nodes.indices {
            if let k = blockAt[i] {
                guard let c = matched[k] else {
                    // Removed or rewritten: what replaces it goes here.
                    guard emitCurrent(upTo: nextKept[k]) else { return nil }
                    continue
                }
                // Kept blocks come in order; anything else would re-emit
                // blocks, so fall back instead.
                guard c >= nextCurrent, emitCurrent(upTo: c) else { return nil }
                out.append(span(i))
                nextCurrent = c + 1
                continue
            }
            let node = nodes[i]
            let isSection = node.kind == .element && node.localName == "sectPr"
            if isSection, i > lastMatchedNode, !sectionWritten {
                // Blocks added after the last kept block go before the
                // body-level section properties.
                guard emitCurrent(upTo: after.count) else { return nil }
            }
            if isSection, sectionChanged, !sectionWritten {
                let start = i == 0 ? ranges[0].lowerBound : ranges[i - 1].upperBound
                out.append(bytes.subdata(in: start..<ranges[i].lowerBound))
                guard let data = fragment(sectionAfter) else { return nil }
                out.append(data)
                sectionWritten = true
                continue
            }
            if isSection { sectionWritten = true }
            out.append(span(i))
        }
        guard emitCurrent(upTo: after.count) else { return nil }
        if sectionChanged, !sectionWritten {
            guard let data = fragment(sectionAfter) else { return nil }
            out.append(data)
        }
        out.append(bytes.subdata(in: ranges[ranges.count - 1].upperBound..<bytes.count))
        return out
    }

    /// The node of a tree-backed block that was changed through its node only,
    /// written as the tree writer would (#250). The typed view of such a block
    /// has the text of its runs and nothing else. Nil for any other block, and
    /// when the edit replaced the whole content of a paragraph, its `w:pPr`
    /// included: the typed model still has those properties.
    private static func treeEditedXML(_ block: BodyChild, _ base: BodySourceBaseline) throws -> String? {
        let id = block.bodySourceIdentity
        guard id.generation == base.generation, base.snapshot.indices.contains(id.index) else { return nil }
        let node = base.bodyChildren[base.blockNodeIndex[id.index]]
        switch block {
        case .paragraph(let paragraph) where paragraph.xmlNode === node:
            guard paragraph.properties == ParagraphProperties()
                    || node.children.contains(where: { $0.kind == .element && $0.localName == "pPr" }) else { return nil }
        case .table(let table) where table.xmlNode === node: break
        default: return nil
        }
        // The block as read shares the node, so a difference is a typed edit.
        guard node.hasDirtyNode,
              try DocxWriter.xmlForBodyChild(block) == DocxWriter.xmlForBodyChild(base.snapshot[id.index]) else { return nil }
        return String(decoding: try XmlTreeWriter.serialize(node, sourceBytes: base.sourceBytes), as: UTF8.self)
    }

    /// The node of a paragraph or table that an operation changed or made
    /// (`resyncBodyFromDocumentTree`), written as the tree writer would (#106).
    /// The typed view of such a block has the text of its runs and nothing
    /// else, and its `runs` are written to the node. Nil for any other block,
    /// and for one whose typed fields say something the node does not.
    private static func operationXML(_ block: BodyChild, _ live: XmlTree, _ liveNodes: Set<ObjectIdentifier>) throws -> String? {
        let node: XmlNode
        let fromNode: BodyChild
        switch block {
        case .paragraph(let paragraph):
            guard let its = paragraph.xmlNode, !paragraph.isReadInFull else { return nil }
            (node, fromNode) = (its, .paragraph(Paragraph(xmlNode: its)))
        case .table(let table):
            guard let its = table.xmlNode, !table.isReadInFull else { return nil }
            (node, fromNode) = (its, .table(Table(xmlNode: its)))
        default: return nil
        }
        guard liveNodes.contains(ObjectIdentifier(node)),
              try DocxWriter.xmlForBodyChild(block) == DocxWriter.xmlForBodyChild(fromNode) else { return nil }
        return String(decoding: try XmlTreeWriter.serialize(node, sourceBytes: live.sourceBytes), as: UTF8.self)
    }

    /// For each block as read, the index of the current block that is still
    /// that block, or nil when it was removed or must be rewritten. A current
    /// block is still block k when it carries this reading's identity k and
    /// its typed serialization is unchanged and its node was not changed (the
    /// block as read shares the node, so it would show the change too). When two current blocks qualify
    /// for the same k (an unchanged copy next to the original), they cannot
    /// be told apart, so both are rewritten. Kept blocks must stay in source
    /// order: the longest run in order is kept and a moved block is rewritten.
    /// Nil when a block as read cannot be serialized.
    static func keptBlocks(_ current: [BodyChild], _ after: [String], _ base: BodySourceBaseline) -> [Int?]? {
        var before: [Int: String] = [:]
        var candidates: [Int: [Int]] = [:]
        for (c, block) in current.enumerated() {
            let id = block.bodySourceIdentity
            guard id.generation == base.generation, base.snapshot.indices.contains(id.index),
                  !base.bodyChildren[base.blockNodeIndex[id.index]].hasDirtyNode else { continue }
            if before[id.index] == nil {
                guard let xml = try? DocxWriter.xmlForBodyChild(base.snapshot[id.index]) else { return nil }
                before[id.index] = xml
            }
            if after[c] == before[id.index] { candidates[id.index, default: []].append(c) }
        }
        let pairs = candidates.compactMap { k, cs in cs.count == 1 ? (k, cs[0]) : nil }
            .sorted { $0.1 < $1.1 }
        var matched = [Int?](repeating: nil, count: base.snapshot.count)
        for (k, c) in longestIncreasing(pairs) { matched[k] = c }
        return matched
    }

    /// The longest subsequence of `pairs` (read index, current index), sorted
    /// by current index, whose read indices also increase.
    static func longestIncreasing(_ pairs: [(Int, Int)]) -> [(Int, Int)] {
        var tails: [Int] = []
        var previous = [Int](repeating: -1, count: pairs.count)
        for (i, pair) in pairs.enumerated() {
            var lo = 0, hi = tails.count
            while lo < hi {
                let mid = (lo + hi) / 2
                if pairs[tails[mid]].0 < pair.0 { lo = mid + 1 } else { hi = mid }
            }
            if lo > 0 { previous[i] = tails[lo - 1] }
            if lo == tails.count { tails.append(i) } else { tails[lo] = i }
        }
        var out: [(Int, Int)] = []
        var i = tails.last ?? -1
        while i >= 0 {
            out.append(pairs[i])
            i = previous[i]
        }
        return out.reversed()
    }

    /// The typed serialization of one block, with an `xmlns:*` declaration
    /// added to its first start tag for every prefix it uses that neither the
    /// block itself nor the document root binds. A prefix the root binds keeps
    /// the root's URI (in a Strict document `w` stays Strict), as when the
    /// full typed writer wrote the block. Nil when a prefix has no known URI.
    static func repairNamespaces(_ xml: String, rootBindings: [String: String]) -> String? {
        var decls = WordDocument.standardWordNamespaces
        for (k, v) in rootBindings { decls[k] = v }
        decls["xml"] = nil
        let header = decls.keys.sorted().map { "xmlns:\($0)=\"\(decls[$0]!)\"" }.joined(separator: " ")
        guard let parsed = try? XmlTreeReader.parse(Data(("<w:graft \(header)>" + xml + "</w:graft>").utf8)) else {
            return nil
        }
        let elements = parsed.root.children.filter { $0.kind == .element }
        var unbound = Set<String>()
        for element in elements { unbound.formUnion(unboundPrefixes(element, scope: [])) }
        var needed: [(String, String)] = []
        for prefix in unbound.sorted() where rootBindings[prefix] == nil {
            guard let uri = WordDocument.standardWordNamespaces[prefix] else { return nil }
            needed.append((prefix, uri))
        }
        guard !needed.isEmpty else { return xml }
        // One block serializes to one element; anything else cannot be
        // repaired by editing a single start tag.
        guard elements.count == 1, xml.first == "<" else { return nil }
        guard let nameEnd = xml.dropFirst().firstIndex(where: { $0 == "/" || $0 == ">" || $0.isXMLWhitespace })
        else { return nil }
        let addition = needed.map { " xmlns:\($0.0)=\"\($0.1)\"" }.joined()
        return String(xml[..<nameEnd]) + addition + String(xml[nameEnd...])
    }

    /// Prefixes an element subtree uses on element and attribute names that no
    /// `xmlns:*` declaration within the subtree binds where they are used
    /// (`xmlns` itself and the reserved `xml` prefix excluded).
    static func unboundPrefixes(_ node: XmlNode, scope: Set<String>) -> Set<String> {
        guard node.kind == .element else { return [] }
        var scope = scope
        for a in node.attributes where a.prefix == "xmlns" { scope.insert(a.localName) }
        var out = Set<String>()
        if let p = node.prefix, !p.isEmpty, p != "xml", !scope.contains(p) { out.insert(p) }
        for a in node.attributes {
            if let p = a.prefix, !p.isEmpty, p != "xmlns", p != "xml", !scope.contains(p) { out.insert(p) }
        }
        for child in node.children { out.formUnion(unboundPrefixes(child, scope: scope)) }
        return out
    }
}
