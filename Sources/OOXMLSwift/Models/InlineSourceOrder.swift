import Foundation

// Source order that the typed model has no room for, recorded by
// `DocxReader` for `Paragraph.inlineFragments()` (PsychQuant/ooxml-swift#290).
//
// None of it takes part in `==`. Only the order of a run's children is used
// for writing (PsychQuant/che-word-mcp#297). Each record keeps a
// copy of the values it describes and is used only while the model still
// holds those values, so an edit makes it void instead of wrong.

/// Order of a run's children. `Run` joins every `w:t` into `text` and keeps
/// the other elements in `rawElements`, so `a<w:br/>bc` and `ab<w:br/>c` look
/// alike. Recorded only when the children are not in the order in which `Run`
/// is written.
final class RunContentOrder {
    enum Item: Equatable {
        case text(String)
        /// The run's `drawing`.
        case drawing
        /// Index into the run's `rawElements`.
        case rawElement(Int)
        /// A `w:delText` whose whitespace-only text its raw copy has lost.
        case deletedText(String)
        /// An element that `Run` does not hold as such.
        case xml(name: String, String)
    }

    let items: [Item]
    /// The source of the run's `drawing`, which says more than the typed value:
    /// cropping, effects, text wrapping, the other pictures of a group.
    private let drawingXML: String?
    private let text: String
    private let rawElements: [RawElement]?
    private let rawXML: String?
    private let drawing: Drawing?

    init(items: [Item], run: Run, drawingXML: String? = nil) {
        self.items = items
        self.drawingXML = drawingXML
        text = run.text
        rawElements = run.rawElements
        rawXML = run.rawXML
        drawing = run.drawing
    }

    func describes(_ run: Run) -> Bool {
        text == run.text && rawElements == run.rawElements
            && rawXML == run.rawXML && drawing == run.drawing
    }

    /// The source of `drawing`, as long as it is the one that was read.
    func source(of drawing: Drawing?) -> String? {
        drawing == self.drawing ? drawingXML : nil
    }

    /// The order of the children of `run`, or nil when it cannot be told any
    /// more. After an edit of the text alone, a run that has its text in one
    /// place still has it there.
    func items(for run: Run) -> [Item]? {
        if describes(run) { return items }
        guard rawElements == run.rawElements, rawXML == run.rawXML, drawing == run.drawing else { return nil }
        let texts = items.indices.filter { index in
            if case .text = items[index] { return true }
            return false
        }
        guard texts.count == 1 else { return nil }
        var edited = items
        edited[texts[0]] = .text(run.text)
        if run.text.isEmpty { edited.remove(at: texts[0]) }
        return edited
    }

    /// The order in which `run` is written without one.
    static func written(_ run: Run) -> [Item] {
        if let rawXML = run.rawXML ?? run.properties.rawXML { return [.xml(name: "r", rawXML)] }
        var items: [Item] = []
        if run.drawing != nil { items.append(.drawing) }
        if !run.text.isEmpty { items.append(.text(run.text)) }
        items += (run.rawElements ?? []).indices.map { .rawElement($0) }
        return items
    }
}

extension Run {
    /// `drawing` is the first picture of a group or a text box: written as such
    /// it would stand for all of it.
    var isDrawingPartOfMore: Bool {
        guard drawing != nil else { return false }
        return contentOrder?.items(for: self)?.contains { item in
            if case .xml("drawing", _) = item { return true }
            return false
        } ?? false
    }
}

/// All children of a `w:fldSimple` that has more than runs: `FieldSimple`
/// keeps only the runs.
final class FieldSimpleContent {
    let children: [HyperlinkChild]

    init(children: [HyperlinkChild]) { self.children = children }

    func describes(_ field: FieldSimple) -> Bool {
        field.runs == children.compactMap { child in
            if case .run(let run) = child { return run }
            return nil
        }
    }
}

/// Where the nested controls of a content control sit in its `content`.
final class ContentControlOrder {
    /// `content`, cut at each nested control: one piece more than there are
    /// children.
    let pieces: [String]

    init(pieces: [String]) { self.pieces = pieces }

    func describes(_ control: ContentControl) -> Bool {
        control.children.count == pieces.count - 1 && control.content == pieces.joined()
    }

    /// The order once the nested control at `index` is gone: the others stay
    /// where they stood.
    func removing(_ index: Int) -> ContentControlOrder {
        var rest = pieces
        rest[index] += rest.remove(at: index + 1)
        return ContentControlOrder(pieces: rest)
    }

    /// The order for `content` after an edit that kept its top-level elements,
    /// such as a replaced text; nil when their number changed.
    func following(_ content: String) -> ContentControlOrder? {
        let counts = pieces.map { SDTContentLevel.elements(of: $0)?.count ?? 0 }
        guard let elements = SDTContentLevel.elements(of: content), elements.count == counts.reduce(0, +),
              elements.joined() == content else { return nil }
        var rest = elements[...]
        return ContentControlOrder(pieces: counts.map { count in
            defer { rest = rest.dropFirst(count) }
            return rest.prefix(count).joined()
        })
    }
}

/// What the raw XML parts of a paragraph do not say themselves.
final class RawInlineNotes {
    /// Raw fragment → the same fragment with its whitespace-only texts, which
    /// Foundation dropped when the fragment was captured. Fragments that
    /// differ only in that whitespace share the first entry.
    let restoredXML: [String: String]
    /// Relationship id → target, for hyperlinks inside raw fragments.
    let hyperlinkTargets: [String: String]

    init(restoredXML: [String: String], hyperlinkTargets: [String: String]) {
        self.restoredXML = restoredXML
        self.hyperlinkTargets = hyperlinkTargets
    }
}
