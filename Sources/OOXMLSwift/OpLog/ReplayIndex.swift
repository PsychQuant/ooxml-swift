// ReplayIndex.swift
// What a batch of operations already knows about the parts it is changing, so
// that no operation searches a whole part for it again (#288).

/// Which element carries each `w14:paraId`, and where the next block goes in
/// the main document's body. Kept up to date while operations are applied.
///
/// It only answers where the answer is the one `OperationReducer` would find:
/// an id carried by more than one element is left to
/// `OperationReducer.partContaining` and `findNode`, whose order decides.
struct ReplayIndex {

    /// nil until first needed, and again after a change that may have added,
    /// moved or removed an id.
    private var places: [String: (part: String, node: XmlNode)?]?

    /// `OperationReducer.blockEnd` of the main document's body.
    private var bodyEnd: Int?

    mutating func invalidate() {
        places = nil
        bodyEnd = nil
    }

    /// The paragraph `target` names, or nil when it does not name exactly one
    /// element by `w14:paraId`.
    mutating func place(of target: ElementID,
                        in trees: [String: XmlTree]) -> (part: String, node: XmlNode)? {
        guard target.raw.hasPrefix(Self.prefix) else { return nil }
        if places == nil {
            places = [:]
            for (part, tree) in trees { add(tree.root, part: part) }
        }
        return places?[target.raw] ?? nil
    }

    /// Where an operation without a container adds its block in `body`.
    mutating func end(ofBody body: XmlNode) -> Int {
        let end = bodyEnd ?? OperationReducer.blockEnd(of: body)
        bodyEnd = end
        return end
    }

    /// The target of an operation that replaces one paragraph's content.
    static func contentTarget(of operation: Operation) -> ElementID? {
        switch operation {
        case .setRuns(let target, _), .setParagraphContent(let target, _): return target
        default: return nil
        }
    }

    /// Whether `operation` adds one block at the end of the main document.
    static func appendsToBody(_ operation: Operation) -> Bool {
        switch operation {
        case .appendParagraph(nil, _), .appendTable(nil, _), .appendBlockMarker: return true
        default: return false
        }
    }

    /// Call after an operation has been applied to `tree`. `replaced` is the
    /// paragraph whose content it replaced, when `place(of:in:)` found it, and
    /// `hadNestedIDs` is `hasNestedIDs` of that paragraph before.
    mutating func update(after operation: Operation, part: String, tree: XmlTree,
                         replaced: XmlNode?, hadNestedIDs: Bool) {
        if Self.appendsToBody(operation) {
            guard let body = tree.body, let end = bodyEnd, end < body.children.count else {
                return invalidate()
            }
            bodyEnd = end + 1
            if places != nil { add(body.children[end], part: part) }
            return
        }
        switch operation {
        case .setRuns, .setParagraphContent:
            // The body keeps its children. Ids go or come only with nested
            // paragraphs, such as a text box in one of the runs.
            guard let replaced, !hadNestedIDs, !Self.hasNestedIDs(replaced) else {
                places = nil
                return
            }
        case .setSectionProperties:
            bodyEnd = nil
        case .addRelationship, .defineStyle:
            return   // these touch neither
        default:
            invalidate()
        }
    }

    /// Whether anything inside `node` carries a `w14:paraId`: a text box in one
    /// of its runs, for example.
    static func hasNestedIDs(_ node: XmlNode) -> Bool {
        node.children.contains { identifier(of: $0) != nil || hasNestedIDs($0) }
    }

    private static let prefix = "w14:paraId="

    /// The id `findNode` compares, when it is a `w14:paraId`.
    private static func identifier(of node: XmlNode) -> String? {
        guard let id = node.stableID, id.hasPrefix(prefix) else { return nil }
        return id
    }

    private mutating func add(_ node: XmlNode, part: String) {
        if let id = Self.identifier(of: node) {
            let isFirst = places?[id] == nil
            // `.some(nil)`: more than one element carries it.
            places?[id] = .some(isFirst ? (part, node) : nil)
        }
        for child in node.children { add(child, part: part) }
    }
}

extension XmlTree {
    /// `<w:body>` of a main document part.
    var body: XmlNode? {
        root.children.first { $0.kind == .element && $0.localName == "body" }
    }
}
