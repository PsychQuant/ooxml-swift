// ReplayIndex.swift
// What a batch of operations already knows about the parts it is changing, so
// that no operation searches a whole part for it again (#288).

/// Which element carries each `w14:paraId` and each id that operations gave a
/// run, and where the next block goes in the main document's body. Kept up to
/// date while operations are applied.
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

    /// The element `target` names, or nil when it does not name exactly one
    /// element by one of these ids.
    mutating func place(of target: ElementID,
                        in trees: [String: XmlTree]) -> (part: String, node: XmlNode)? {
        guard Self.isIndexed(target.raw) else { return nil }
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

    /// The target of an operation that `OperationReducer.apply` can be given
    /// the element for.
    static func contentTarget(of operation: Operation) -> ElementID? {
        switch operation {
        case .setRuns(let target, _), .setParagraphContent(let target, _),
             .insertTab(let target), .insertBreak(let target), .insertNoBreakHyphen(let target): return target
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

    /// Call before an operation is applied to `target`, the element that
    /// `place(of:in:)` found for it.
    mutating func prepare(for operation: Operation, target: XmlNode?) {
        switch operation {
        case .setRuns, .setParagraphContent:
            // An id that more than one element carried stays one to search for.
            func forget(_ node: XmlNode) {
                if let id = Self.identifier(of: node), (places?[id] ?? nil) != nil { places?[id] = nil }
                node.children.forEach(forget)
            }
            target?.children.forEach(forget)
        default: break
        }
    }

    /// Call after an operation has been applied to `tree`, with the `target`
    /// of `prepare(for:target:)`.
    mutating func update(after operation: Operation, part: String, tree: XmlTree, target: XmlNode?) {
        if Self.appendsToBody(operation) {
            guard let body = tree.body, let end = bodyEnd, end < body.children.count else {
                return invalidate()
            }
            let block = body.children[end]
            bodyEnd = block.kind == .element && block.localName == "sectPr" ? end : end + 1
            if places != nil { add(body.children[end], part: part) }
            return
        }
        switch operation {
        case .setRuns, .setParagraphContent:
            // The body keeps its children.
            guard let target else {
                places = nil
                return
            }
            if places != nil { for child in target.children { add(child, part: part) } }
        case .setSectionProperties:
            bodyEnd = nil
        case .addRelationship, .defineStyle, .insertTab, .insertBreak, .insertNoBreakHyphen:
            return   // these touch neither
        default:
            invalidate()
        }
    }

    /// The two kinds of id of which `findNode` takes the first match.
    private static func isIndexed(_ id: String) -> Bool { id.hasPrefix("w14:paraId=") || id.hasPrefix("lib:") }

    /// The id `findNode` compares, when it is one of those.
    private static func identifier(of node: XmlNode) -> String? {
        guard let id = ElementID(node: node)?.raw, isIndexed(id) else { return nil }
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
