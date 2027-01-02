import Foundation

/// Flattens a paragraph into `InlineFragment`s (PsychQuant/ooxml-swift#290).
///
/// Two sources feed one walker: the typed collections, merged by `position`
/// in the writer's order, and raw XML, parsed on demand. Fields built from
/// `w:fldChar` can span both, so their state lives in the walker.
struct InlineFragmentReader {
    /// Elements and complex fields nested deeper than this are reported as
    /// `.unsupported` instead of being read, so a crafted file cannot
    /// exhaust the stack or the memory.
    private static let maximumDepth = 64

    private var fragments: [InlineFragment] = []
    private var containers: [InlineContainer] = []
    private var revisions: [InlineRevision] = []
    /// `index` of each open complex field, innermost last.
    private var openFields: [Int] = []
    /// Fields opened inside the innermost of `openFields` and not read,
    /// because there were `maximumDepth` already.
    private var skippedFields = 0
    /// Instructions of complex fields by container `index`. They are complete
    /// only after the fragments inside the field were collected.
    private var instructions: [Int: String] = [:]
    private var nextContainerIndex = 0
    private var depth = 0
    /// Whether text may be joined to the previous fragment: it may within one
    /// run, not across runs.
    private var joinsText = false
    /// Annotation of the run being read, for its text.
    private var semantic: SemanticAnnotation?

    private let view: RevisionView
    private let notes: RawInlineNotes?
    private let hyperlinkURLs: [String: String]

    private init(_ paragraph: Paragraph, view: RevisionView) {
        self.view = view
        notes = paragraph.rawInlineNotes
        var urls = paragraph.rawInlineNotes?.hyperlinkTargets ?? [:]
        for hyperlink in paragraph.hyperlinks {
            if let id = hyperlink.relationshipId, let url = hyperlink.url { urls[id] = url }
        }
        hyperlinkURLs = urls
    }

    /// All fragments, whether or not they are visible in `view`; it decides
    /// which parts make up the instruction of a complex field.
    static func fragments(of paragraph: Paragraph, view: RevisionView) -> [InlineFragment] {
        var reader = InlineFragmentReader(paragraph, view: view)
        if paragraph.hasPageBreak { reader.append(.lineBreak(.page), nil) }
        if let node = paragraph.xmlNode {
            // Tree-backed: the tree is current and holds everything.
            reader.read(xml: node.inlineSourceXML, name: "p")
        } else {
            for item in items(of: paragraph) { reader.read(item, in: paragraph) }
        }
        return reader.finish()
    }

    private mutating func finish() -> [InlineFragment] {
        guard !instructions.isEmpty else { return fragments }
        // Neighbours mostly have the same containers; let them share the array.
        var previous: (read: [InlineContainer], finished: [InlineContainer]) = ([], [])
        for fragment in fragments.indices {
            let read = fragments[fragment].containers
            if read != previous.read {
                previous = (read, read.map { container in
                    guard case .field(_, let part) = container.kind,
                          let instruction = instructions[container.index] else { return container }
                    return InlineContainer(kind: .field(instruction: instruction, part: part), index: container.index)
                })
            }
            fragments[fragment].containers = previous.finished
        }
        return fragments
    }

    // MARK: - Paragraph mark

    static func markRevisions(of paragraph: Paragraph) -> [InlineRevision] {
        if let node = paragraph.xmlNode {
            let mark = InlineSourceNode.parse(node.inlineSourceXML)?.first?.child("pPr")?.child("rPr")
            return (mark?.children ?? []).compactMap(revision(from:))
        }
        var result: [InlineRevision] = []
        if let id = paragraph.markRevisionId {
            let typed = paragraph.revisions.first { $0.id == id && $0.type == .insertion }
                ?? paragraph.revisions.first { $0.id == id }
            if let typed { result.append(revision(from: typed)) }
        }
        for raw in paragraph.properties.markRunProperties?.rawChildren ?? []
        where revisionTypes[raw.name] != nil {
            result += (InlineSourceNode.parse(raw.xml) ?? []).compactMap(revision(from:))
        }
        return result
    }

    // MARK: - Typed model

    private enum Item {
        case run(Run)
        case hyperlink(Hyperlink)
        case field(FieldSimple)
        case contentControl(ContentControl)
        case raw(name: String, xml: String)
        case reference(InlineReferenceKind, Int)
    }

    /// The paragraph's children in the order `Paragraph.toXML()` writes them.
    /// Markers without content are left out.
    private static func items(of paragraph: Paragraph) -> [Item] {
        var entries: [(position: Int, item: Item)] = []
        func add<T>(_ values: [T], _ position: (T) -> Int?, _ item: (T) -> Item) {
            entries += values.map { (position($0) ?? 0, item($0)) }
        }
        let runs = { add(paragraph.runs, \.position) { .run($0) } }
        let controls = { add(paragraph.contentControls, \.position) { .contentControl($0) } }
        // Unpositioned entries follow in the order they are listed here, and
        // the writer's two paths differ on these two.
        if paragraph.hasSourcePositionedChildren {
            controls()
            runs()
        } else {
            runs()
            controls()
        }
        add(paragraph.hyperlinks, \.position) { .hyperlink($0) }
        add(paragraph.fieldSimples, \.position) { .field($0) }
        add(paragraph.alternateContents, \.position) { .raw(name: "AlternateContent", xml: $0.rawXML) }
        add(paragraph.smartTags, \.position) { .raw(name: "smartTag", xml: $0.rawXML) }
        add(paragraph.customXmlBlocks, \.position) { .raw(name: "customXml", xml: $0.rawXML) }
        add(paragraph.bidiOverrides, \.position) { .raw(name: $0.element.rawValue, xml: $0.rawXML) }
        add(paragraph.unrecognizedChildren, \.position) { .raw(name: $0.name, xml: $0.rawXML) }
        add(paragraph.footnoteIds, { paragraph.notePositions.footnotes[$0] }) { .reference(.footnote, $0) }
        add(paragraph.endnoteIds, { paragraph.notePositions.endnotes[$0] }) { .reference(.endnote, $0) }

        // Not `sort`: it is not guaranteed to keep the runs of one `w:ins`,
        // which share a position, in order.
        let positioned = entries.enumerated().filter { $0.element.position > 0 }
            .sorted { ($0.element.position, $0.offset) < ($1.element.position, $1.offset) }
            .map(\.element.item)
        return positioned
            + entries.filter { $0.position <= 0 }.map(\.item)
    }

    private mutating func read(_ item: Item, in paragraph: Paragraph) {
        switch item {
        case .run(let run):
            // Same lookup as the writer: a run whose revision is not listed
            // is written, and read, as plain content.
            let revision = run.revisionId.flatMap { id in
                paragraph.revisions.first { $0.id == id }.map(Self.revision(from:))
            }
            if let revision { revisions.append(revision) }
            read(run)
            if revision != nil { revisions.removeLast() }

        case .hyperlink(let hyperlink):
            within(.hyperlink(
                relationshipId: hyperlink.relationshipId, anchor: hyperlink.anchor,
                url: hyperlink.url, tooltip: hyperlink.tooltip
            )) { reader in
                let typedRuns = hyperlink.children.compactMap { child -> Run? in
                    if case .run(let run) = child { return run }
                    return nil
                }
                if typedRuns == hyperlink.runs {
                    reader.read(hyperlink.children)
                } else {
                    // `runs` was edited: the writer puts it before the rest.
                    hyperlink.runs.forEach { reader.read($0) }
                    reader.read(hyperlink.children.filter {
                        if case .rawXML = $0 { return true }
                        return false
                    })
                }
            }

        case .field(let field):
            within(.field(instruction: field.instr, part: .result)) { reader in
                if let content = field.content, content.describes(field) {
                    reader.read(content.children)
                } else {
                    field.runs.forEach { reader.read($0) }
                }
            }

        case .contentControl(let control):
            read(control)

        case .raw(let name, let xml):
            read(xml: xml, name: name)

        case .reference(let kind, let id):
            append(.reference(kind, id: id), nil)
        }
    }

    private mutating func read(_ children: [HyperlinkChild]) {
        for child in children {
            switch child {
            case .run(let run): read(run)
            case .rawXML(let xml): read(xml: xml, name: "hyperlink")
            }
        }
    }

    private mutating func read(_ control: ContentControl) {
        within(Self.containerKind(of: control.sdt)) { reader in
            if let order = control.contentOrder, order.describes(control) {
                for (index, piece) in order.pieces.enumerated() {
                    reader.read(xml: piece, name: "sdtContent")
                    if index < control.children.count { reader.read(control.children[index]) }
                }
                return
            }
            // `content` can also be plain text set through the API.
            if let nodes = reader.nodes(in: control.content), !nodes.isEmpty {
                reader.read(nodes, nil)
            } else {
                reader.appendText(control.content, nil)
            }
            control.children.forEach { reader.read($0) }
        }
    }

    private mutating func read(_ run: Run) {
        joinsText = false
        if let node = run.xmlNode {
            read(xml: node.inlineSourceXML, name: "r")
            return
        }
        switch run.semantic?.type {
        case .formula, .image: break
        default: semantic = run.semantic
        }
        defer { semantic = nil }
        let formatting = run.properties
        let order = run.contentOrder.flatMap { $0.describes(run) ? $0.items : nil }
        for item in order ?? RunContentOrder.written(run) {
            switch item {
            case .text(let text), .deletedText(let text):
                appendText(text, formatting)
            case .drawing:
                if let drawing = run.drawing { append(.drawing(drawing), formatting) }
            case .rawElement(let index):
                if let element = run.rawElements?[index] { read(element, formatting) }
            case .xml(let name, let xml):
                read(xml: xml, name: name, formatting)
            }
        }
        joinsText = false
    }

    private mutating func read(_ element: RawElement, _ formatting: RunProperties) {
        // These are in nearly every document; skip the XML parser for them.
        switch element.xml {
        case "<w:tab/>", "<w:tab></w:tab>": append(.tab, formatting)
        case "<w:br/>", "<w:br></w:br>": append(.lineBreak(.line), formatting)
        case "<w:lastRenderedPageBreak/>", "<w:lastRenderedPageBreak></w:lastRenderedPageBreak>": break
        default: read(xml: element.xml, name: element.name, formatting)
        }
    }

    // MARK: - Raw XML

    private mutating func read(xml: String, name: String, _ formatting: RunProperties? = nil) {
        guard !xml.isEmpty else { return }
        guard let nodes = nodes(in: xml), !nodes.isEmpty else {
            append(.unsupported(name: name, xml: xml), formatting)
            return
        }
        read(nodes, formatting)
    }

    private func nodes(in xml: String) -> [InlineSourceNode]? {
        InlineSourceNode.parse(notes?.restoredXML[xml] ?? xml)
    }

    private mutating func read(_ nodes: [InlineSourceNode], _ formatting: RunProperties?) {
        for node in nodes { read(node, formatting) }
    }

    /// Elements that mark a place or the end of a range, inside a paragraph
    /// or between paragraphs.
    static let markers: Set<String> = [
        "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
        "permStart", "permEnd", "proofErr",
        "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
        "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd",
        "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd",
        "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
    ]

    /// Elements without content, see `Paragraph.inlineFragments()`.
    private static let ignoredWordElements = markers.union([
        "pPr", "rPr", "sdtPr", "sdtEndPr", "smartTagPr", "customXmlPr", "fldData", "lastRenderedPageBreak",
        "footnoteRef", "endnoteRef", "annotationRef", "separator", "continuationSeparator",
    ])

    private mutating func read(_ node: InlineSourceNode, _ formatting: RunProperties?) {
        guard depth < Self.maximumDepth else {
            append(.unsupported(name: node.name, xml: node.xml), formatting)
            return
        }
        depth += 1
        defer { depth -= 1 }

        switch (node.namespace, node.name) {
        case (.math, "oMath"), (.math, "oMathPara"):
            append(.formula(xml: node.xml, isDisplay: node.name == "oMathPara"), formatting)
        case (.compatibility, "AlternateContent"):
            readAlternateContent(node, formatting)
        case (.word, let name) where Self.ignoredWordElements.contains(name):
            break
        case (.word, _):
            readWordElement(node, formatting)
        default:
            append(.unsupported(name: node.name, xml: node.xml), formatting)
        }
    }

    private mutating func readWordElement(_ node: InlineSourceNode, _ formatting: RunProperties?) {
        switch node.name {
        // Containers
        case "p", "sdtContent", "smartTag", "customXml", "dir", "bdo":
            read(node.children, formatting)
        case "r":
            joinsText = false
            read(node.children, node.child("rPr").map { DocxReader.parseRunProperties(from: $0.element) }
                ?? RunProperties())
            joinsText = false
        case "ins", "del", "moveFrom", "moveTo":
            let enclosing = revisions
            if let revision = Self.revision(from: node) { revisions.append(revision) }
            read(node.children, formatting)
            revisions = enclosing
        case "hyperlink":
            let id = node.attribute("id")
            within(.hyperlink(
                relationshipId: id, anchor: node.attribute("anchor"),
                url: id.flatMap { hyperlinkURLs[$0] }, tooltip: node.attribute("tooltip")
            )) { $0.read(node.children, formatting) }
        case "sdt":
            within(Self.containerKind(of: SDTParser.parseSdtPr(from: node.element))) {
                $0.read(node.children, formatting)
            }
        case "fldSimple":
            within(.field(instruction: node.attribute("instr") ?? "", part: .result)) {
                $0.read(node.children, formatting)
            }
        case "ruby":
            let annotation = Self.text(in: node.child("rt"))
            within(.ruby(annotation: annotation)) {
                $0.read(node.child("rubyBase")?.children ?? [], formatting)
            }

        // Run content
        case "t", "delText":
            appendText(node.text, formatting)
        case "noBreakHyphen":
            appendText("\u{2011}", formatting)
        case "softHyphen":
            appendText("\u{00AD}", formatting)
        case "tab", "ptab":
            append(.tab, formatting)
        case "br":
            switch node.attribute("type") {
            case "page": append(.lineBreak(.page), formatting)
            case "column": append(.lineBreak(.column), formatting)
            default: append(.lineBreak(.line), formatting)
            }
        case "cr":
            append(.lineBreak(.line), formatting)
        case "sym":
            append(.symbol(font: node.attribute("font"), code: node.attribute("char")), formatting)
        case "footnoteReference":
            append(.reference(.footnote, id: node.attribute("id").flatMap(Int.init)), formatting)
        case "endnoteReference":
            append(.reference(.endnote, id: node.attribute("id").flatMap(Int.init)), formatting)
        case "commentReference":
            append(.reference(.comment, id: node.attribute("id").flatMap(Int.init)), formatting)
        case "fldChar":
            readFieldCharacter(node, formatting)
        case "instrText", "delInstrText":
            // An edited instruction has a deleted and an inserted part.
            if let field = openFields.last, skippedFields == 0, view.shows(revisions) {
                instructions[field, default: ""] += node.text
            }
            append(.fieldCode(node.text), formatting)
        case "drawing":
            if DocxReader.isPicture(node.element), let drawing = try? DocxReader.parseDrawing(from: node.element, relationships: RelationshipsCollection()) {
                append(.drawing(drawing), formatting)
            } else {
                append(.unsupported(name: node.name, xml: node.xml), formatting)
            }
        default:
            append(.unsupported(name: node.name, xml: node.xml), formatting)
        }
    }

    private mutating func readAlternateContent(_ node: InlineSourceNode, _ formatting: RunProperties?) {
        let branches = node.children.filter { $0.name == "Choice" } + node.children.filter { $0.name == "Fallback" }
        // A branch that cannot be read completely is undone.
        let start = fragments.count
        let before = (containers, openFields, skippedFields, instructions, nextContainerIndex)
        for branch in branches {
            joinsText = false
            read(branch.children, formatting)
            let isComplete = !fragments[start...].contains {
                if case .unsupported = $0.content { return true }
                return false
            }
            if isComplete { return }
            fragments.removeSubrange(start...)
            (containers, openFields, skippedFields, instructions, nextContainerIndex) = before
        }
        append(.unsupported(name: node.name, xml: node.xml), formatting)
    }

    private mutating func readFieldCharacter(_ node: InlineSourceNode, _ formatting: RunProperties?) {
        switch node.attribute("fldCharType") {
        case "begin":
            guard openFields.count < Self.maximumDepth else {
                skippedFields += 1
                append(.unsupported(name: node.name, xml: node.xml), formatting)
                return
            }
            openFields.append(nextContainerIndex)
            instructions[nextContainerIndex] = ""
            open(.field(instruction: "", part: .instruction))
        case "separate":
            guard skippedFields == 0, let field = openFields.last,
                  let position = containers.firstIndex(where: { $0.index == field }) else { return }
            containers[position].kind = .field(instruction: "", part: .result)
        case "end":
            guard skippedFields == 0 else {
                skippedFields -= 1
                return
            }
            guard let field = openFields.popLast() else { return }
            containers.removeAll { $0.index == field }
        default:
            break
        }
    }

    // MARK: - Output

    private mutating func open(_ kind: InlineContainer.Kind) {
        containers.append(InlineContainer(kind: kind, index: nextContainerIndex))
        nextContainerIndex += 1
    }

    /// Runs `body` inside a container. A complex field may start or end in
    /// `body`, so the container is closed by index, not by position.
    private mutating func within(_ kind: InlineContainer.Kind, _ body: (inout InlineFragmentReader) -> Void) {
        let index = nextContainerIndex
        open(kind)
        body(&self)
        containers.removeAll { $0.index == index }
    }

    private mutating func append(_ content: InlineFragment.Content, _ formatting: RunProperties?) {
        fragments.append(InlineFragment(
            content: content, formatting: formatting, containers: containers, revisions: revisions))
        joinsText = false
    }

    private mutating func appendText(_ text: String, _ formatting: RunProperties?) {
        guard !text.isEmpty else { return }
        if joinsText, let last = fragments.last, case .text(let previous) = last.content,
           last.containers == containers, last.revisions == revisions {
            fragments[fragments.count - 1].content = .text(previous + text)
        } else {
            append(.text(text), formatting)
            fragments[fragments.count - 1].semantic = semantic
        }
        joinsText = true
    }

    private static func text(in node: InlineSourceNode?) -> String {
        guard let node else { return "" }
        return node.text + node.children.map { text(in: $0) }.joined()
    }

    // MARK: - Conversions

    private static let revisionTypes: [String: RevisionType] = [
        "ins": .insertion, "del": .deletion, "moveFrom": .moveFrom, "moveTo": .moveTo,
    ]

    private static let dateFormatter = ISO8601DateFormatter()

    private static func revision(from node: InlineSourceNode) -> InlineRevision? {
        guard node.namespace == .word, let type = revisionTypes[node.name] else { return nil }
        return InlineRevision(
            type: type,
            author: node.attribute("author"),
            date: node.attribute("date").flatMap(dateFormatter.date(from:)),
            id: node.attribute("id").flatMap(Int.init)
        )
    }

    private static func revision(from revision: Revision) -> InlineRevision {
        InlineRevision(type: revision.type, author: revision.author, date: revision.date, id: revision.id)
    }

    private static func containerKind(of sdt: StructuredDocumentTag) -> InlineContainer.Kind {
        .contentControl(id: sdt.id, tag: sdt.tag, alias: sdt.alias, type: sdt.type)
    }
}
