import Foundation

/// PsychQuant/ooxml-swift#245: what a delete call takes out of the document,
/// named by what the text says about it.
enum BodyReference: Equatable {
    case footnote(Int)
    case endnote(Int)
    case comment(Int)
    /// The relationship id of a picture.
    case image(String)
    /// The relationship id of a header or footer.
    case headerFooter(String)

    /// A string that raw XML with this reference always holds.
    fileprivate var marker: String {
        switch self {
        case .footnote: return "footnoteReference"
        case .endnote: return "endnoteReference"
        case .comment: return "comment"
        case .image(let id): return escapeXMLAttribute(id)
        case .headerFooter: return "erReference"
        }
    }

    /// Whether `node` itself is the reference.
    fileprivate func matches(_ node: XmlNode) -> Bool {
        guard node.kind == .element else { return false }
        func isWord(_ names: [String], id: Int) -> Bool {
            names.contains(node.localName) && Int(node.attributeValue(prefix: "w", localName: "id") ?? "") == id
        }
        switch self {
        case .footnote(let id): return isWord(["footnoteReference"], id: id)
        case .endnote(let id): return isWord(["endnoteReference"], id: id)
        case .comment(let id):
            return isWord(["commentReference", "commentRangeStart", "commentRangeEnd"], id: id)
        case .image(let id):
            // Relationship ids are unique in a part, so any use of this one is
            // a use of the picture.
            return node.attributes.contains { $0.prefix == "r" && $0.value == id }
        case .headerFooter(let id):
            return ["headerReference", "footerReference"].contains(node.localName)
                && node.attributeValue(prefix: "r", localName: "id") == id
        }
    }
}

/// Takes a `BodyReference` out of typed body content. Each function says
/// whether it changed anything; a throw leaves the caller's copy to be thrown
/// away, so callers work on a copy.
enum BodyReferenceRemoval {

    /// Removes `reference` from `children`, at any depth. A block that is
    /// still connected to its tree node lets go of it when it changes. Throws
    /// when a block has the reference and cannot be edited.
    static func remove(_ reference: BodyReference, from children: inout [BodyChild]) throws -> Bool {
        var changed = false
        var emptied = false
        for index in children.indices {
            switch children[index] {
            case .paragraph(let paragraph):
                guard let edited = try removing(reference, from: paragraph) else { continue }
                children[index] = .paragraph(edited)
            case .table(let table):
                guard let edited = try removing(reference, from: table) else { continue }
                children[index] = .table(edited)
            case .contentControl(let control, var inner):
                guard try remove(reference, from: &inner) else { continue }
                children[index] = .contentControl(control, children: inner)
            case .bookmarkMarker:
                continue
            case .rawBlockElement(let element):
                guard let xml = try removing(reference, from: element.xml) else { continue }
                children[index] = .rawBlockElement(RawElement(name: element.name, xml: xml))
                if xml.isEmpty { emptied = true }
            }
            changed = true
        }
        if emptied {
            children.removeAll {
                guard case .rawBlockElement(let element) = $0 else { return false }
                return element.xml.isEmpty
            }
        }
        return changed
    }

    private static func refuse(_ what: String) -> WordError {
        .invalidFormat("\(what); nothing was deleted (PsychQuant/ooxml-swift#245)")
    }

    static func contains(_ reference: BodyReference, in node: XmlNode) -> Bool {
        reference.matches(node) || node.children.contains { contains(reference, in: $0) }
    }

    /// Throws when something in `node` uses the reference in a way that cannot
    /// be taken out by itself.
    static func checkRemovable(_ reference: BodyReference, in node: XmlNode) throws {
        var cuts: [Range<Int>] = []
        try collect(reference, in: node, ancestors: [], into: &cuts)
    }

    @inline(never)
    private static func removing(_ reference: BodyReference, from table: Table) throws -> Table? {
        var table = table
        if let node = table.xmlNode, !table.detachFromNode() {
            guard contains(reference, in: node) else { return nil }
            throw refuse("A table that refers to it is edited through its XML tree")
        }
        var changed = try table.editRawBlocks { element in
            guard let xml = try removing(reference, from: element.xml) else { return element }
            return xml.isEmpty ? nil : RawElement(name: element.name, xml: xml)
        }
        var rows = table.rows
        for r in rows.indices {
            var cells = rows[r].cells
            var rowChanged = false
            for c in cells.indices {
                var paragraphs = cells[c].paragraphs
                var hit = false
                for p in paragraphs.indices {
                    guard let edited = try removing(reference, from: paragraphs[p]) else { continue }
                    paragraphs[p] = edited
                    hit = true
                }
                if hit { cells[c].paragraphs = paragraphs }
                var tables = cells[c].nestedTables
                var tableHit = false
                for t in tables.indices {
                    guard let edited = try removing(reference, from: tables[t]) else { continue }
                    tables[t] = edited
                    tableHit = true
                }
                if tableHit { cells[c].nestedTables = tables }
                rowChanged = rowChanged || hit || tableHit
            }
            if rowChanged {
                rows[r].cells = cells
                changed = true
            }
        }
        guard changed else { return nil }
        table.rows = rows
        return table
    }

    @inline(never)
    private static func removing(_ reference: BodyReference, from source: Paragraph) throws -> Paragraph? {
        var paragraph = source
        if let node = paragraph.xmlNode, !paragraph.detachFromNode() {
            guard contains(reference, in: node) else { return nil }
            throw refuse("A paragraph that refers to it is edited through its XML tree")
        }
        var changed = false

        switch reference {
        case .footnote(let id):
            if paragraph.footnoteIds.contains(id) { paragraph.footnoteIds.removeAll { $0 == id }; changed = true }
        case .endnote(let id):
            if paragraph.endnoteIds.contains(id) { paragraph.endnoteIds.removeAll { $0 == id }; changed = true }
        case .comment(let id):
            if paragraph.sessionCommentIds.contains(id) { paragraph.sessionCommentIds.removeAll { $0 == id }; changed = true }
            if paragraph.commentRangeMarkers.contains(where: { $0.id == id }) {
                paragraph.commentRangeMarkers.removeAll { $0.id == id }
                changed = true
            }
        case .image:
            break
        case .headerFooter(let id):
            if var section = paragraph.properties.sourceSection?.section, section.removeHeaderFooterReference(id) {
                paragraph.properties.sourceSection = SourceSectionBox(section)
                changed = true
            }
            // Runs and what stands between them never refer to a header.
            return changed ? paragraph : nil
        }

        if let runs = try removing(reference, from: paragraph.runs) { paragraph.runs = runs; changed = true }
        for i in paragraph.hyperlinks.indices {
            guard let edited = try removing(reference, from: paragraph.hyperlinks[i]) else { continue }
            paragraph.hyperlinks[i] = edited
            changed = true
        }
        for i in paragraph.fieldSimples.indices {
            guard let runs = try removing(reference, from: paragraph.fieldSimples[i].runs) else { continue }
            paragraph.fieldSimples[i].runs = runs
            changed = true
        }
        for i in paragraph.contentControls.indices {
            guard let edited = try removing(reference, from: paragraph.contentControls[i]) else { continue }
            paragraph.contentControls[i] = edited
            changed = true
        }
        for i in paragraph.alternateContents.indices {
            let old = paragraph.alternateContents[i]
            guard let xml = try removing(reference, from: old.rawXML) else { continue }
            let runs = try removing(reference, from: old.fallbackRuns) ?? old.fallbackRuns
            var new = AlternateContent(rawXML: xml, fallbackRuns: runs, position: old.position)
            // A pending edit of these runs is still one the writer refuses.
            if old.fallbackRunsModified { new.fallbackRuns = runs }
            paragraph.alternateContents[i] = new
            changed = true
        }
        for i in paragraph.smartTags.indices {
            guard let xml = try removing(reference, from: paragraph.smartTags[i].rawXML) else { continue }
            paragraph.smartTags[i].rawXML = xml
            changed = true
        }
        for i in paragraph.customXmlBlocks.indices {
            guard let xml = try removing(reference, from: paragraph.customXmlBlocks[i].rawXML) else { continue }
            paragraph.customXmlBlocks[i].rawXML = xml
            changed = true
        }
        for i in paragraph.bidiOverrides.indices {
            guard let xml = try removing(reference, from: paragraph.bidiOverrides[i].rawXML) else { continue }
            paragraph.bidiOverrides[i].rawXML = xml
            changed = true
        }
        for i in paragraph.unrecognizedChildren.indices {
            guard let xml = try removing(reference, from: paragraph.unrecognizedChildren[i].rawXML) else { continue }
            paragraph.unrecognizedChildren[i].rawXML = xml
            changed = true
        }
        paragraph.unrecognizedChildren.removeAll { $0.rawXML.isEmpty }
        return changed ? paragraph : nil
    }

    /// The runs without the reference, nil when none has it. A run that held
    /// nothing else goes too.
    private static func removing(_ reference: BodyReference, from runs: [Run]) throws -> [Run]? {
        var changed = false
        var kept: [Run] = []
        for run in runs {
            guard let edited = try removing(reference, from: run) else { kept.append(run); continue }
            changed = true
            let holdsNothing = edited.text.isEmpty && edited.drawing == nil && (edited.rawXML ?? "").isEmpty
                && edited.rawElements == nil && edited.properties.rawXML == nil
                && (edited.contentOrder?.items(for: edited) ?? []).isEmpty
            if !holdsNothing { kept.append(edited) }
        }
        return changed ? kept : nil
    }

    @inline(never)
    private static func removing(_ reference: BodyReference, from source: Run) throws -> Run? {
        var run = source
        var changed = false
        // The children in the order they are written, a drawing with its source.
        var drawingXML = run.contentOrder?.source(of: run.drawing)
        let order = run.contentOrder?.items(for: run)
        var items = order ?? []
        for i in items.indices {
            guard case .xml(let name, let raw) = items[i], run.rawXML == nil,
                  let xml = try removing(reference, from: raw) else { continue }
            items[i] = .xml(name: name, xml)
            changed = true
        }
        if let raw = drawingXML, let xml = try removing(reference, from: raw) {
            drawingXML = xml.isEmpty ? nil : xml
            if xml.isEmpty { run.drawing = nil }
            changed = true
        }
        if case .image(let id) = reference, run.drawing?.imageId == id {
            run.drawing = nil
            drawingXML = nil
            changed = true
        }
        if let raw = run.rawXML, let xml = try removing(reference, from: raw) {
            run.rawXML = xml
            changed = true
        }
        if let raw = run.properties.rawXML, let xml = try removing(reference, from: raw) {
            run.properties.rawXML = xml.isEmpty ? nil : xml
            changed = true
        }
        if let elements = run.rawElements {
            var kept: [RawElement] = []
            var places: [Int: Int] = [:]
            var hit = false
            for (index, element) in elements.enumerated() {
                let xml = try removing(reference, from: element.xml)
                hit = hit || xml != nil
                if xml?.isEmpty == true { continue }
                places[index] = kept.count
                kept.append(xml.map { RawElement(name: element.name, xml: $0) } ?? element)
            }
            if hit {
                run.rawElements = kept.isEmpty ? nil : kept
                items = items.compactMap { item in
                    guard case .rawElement(let index) = item else { return item }
                    return places[index].map { .rawElement($0) }
                }
                changed = true
            }
        }
        guard changed else { return nil }
        if order != nil || drawingXML != nil {
            if order == nil { items = RunContentOrder.written(run) }
            items.removeAll { item in
                if case .xml(_, "") = item { return true }
                return item == .drawing && run.drawing == nil
            }
            run.contentOrder = RunContentOrder(items: items, run: run, drawingXML: drawingXML)
        }
        return run
    }

    private static func removing(_ reference: BodyReference, from source: Hyperlink) throws -> Hyperlink? {
        var link = source
        var changed = false
        // `runs` and the runs of `children` are two views of the same runs.
        if let runs = try removing(reference, from: link.runs) { link.runs = runs; changed = true }
        var children: [HyperlinkChild] = []
        var hit = false
        for child in link.children {
            switch child {
            case .run(let run):
                if let runs = try removing(reference, from: [run]) {
                    children += runs.map { .run($0) }
                    hit = true
                } else {
                    children.append(child)
                }
            case .rawXML(let raw):
                if let xml = try removing(reference, from: raw) {
                    if !xml.isEmpty { children.append(.rawXML(xml)) }
                    hit = true
                } else {
                    children.append(child)
                }
            }
        }
        if hit { link.children = children; changed = true }
        return changed ? link : nil
    }

    private static func removing(_ reference: BodyReference, from source: ContentControl) throws -> ContentControl? {
        var control = source
        var changed = false
        if ContentControl.isXML(control.content), let xml = try removing(reference, from: control.content) {
            if let order = control.contentOrder, order.describes(control) {
                control.contentOrder = ContentControlOrder(
                    pieces: try order.pieces.map { try removing(reference, from: $0) ?? $0 })
            }
            control.content = xml
            changed = true
        }
        for i in control.children.indices {
            guard let edited = try removing(reference, from: control.children[i]) else { continue }
            control.children[i] = edited
            changed = true
        }
        return changed ? control : nil
    }

    // MARK: - Raw XML

    /// `fragment` without the reference, every other byte as it was; nil when
    /// it has none.
    static func removing(_ reference: BodyReference, from fragment: String) throws -> String? {
        guard fragment.contains(reference.marker) else { return nil }
        guard let tree = try? XmlTreeReader.parse(Data("<x>\(fragment)</x>".utf8)) else {
            throw refuse("XML that may refer to it cannot be read")
        }
        var cuts: [Range<Int>] = []
        try collect(reference, in: tree.root, ancestors: [], into: &cuts)
        guard !cuts.isEmpty else { return nil }
        var out = Data()
        var position = "<x>".utf8.count
        for cut in cuts.sorted(by: { $0.lowerBound < $1.lowerBound }) where cut.lowerBound >= position {
            out += tree.sourceBytes[position..<cut.lowerBound]
            position = cut.upperBound
        }
        out += tree.sourceBytes[position..<(tree.sourceBytes.count - "</x>".utf8.count)]
        return String(decoding: out, as: UTF8.self)
    }

    private static func collect(
        _ reference: BodyReference, in node: XmlNode, ancestors: [XmlNode], into cuts: inout [Range<Int>]
    ) throws {
        if reference.matches(node) {
            let target: XmlNode
            if case .image = reference {
                target = try picture(holding: node, ancestors: ancestors)
            } else if let run = ancestors.last, run.localName == "r",
                      run.children.allSatisfy({ $0 === node || $0.kind != .element || $0.localName == "rPr" }) {
                target = run
            } else {
                target = node
            }
            if let range = target.sourceRange { cuts.append(range) }
            return
        }
        for child in node.children {
            try collect(reference, in: child, ancestors: ancestors + [node], into: &cuts)
        }
    }

    /// The `w:drawing` or `w:pict` that is nothing but this picture. A picture
    /// that is one of several in a group, the fill of a shape or the preview
    /// of an object has none: taking the drawing out would take the rest too.
    private static func picture(holding node: XmlNode, ancestors: [XmlNode]) throws -> XmlNode {
        func count(_ names: [String], in node: XmlNode) -> Int {
            (names.contains(node.localName) ? 1 : 0) + node.children.reduce(0) { $0 + count(names, in: $1) }
        }
        let holder = ancestors.last { ["drawing", "pict", "object"].contains($0.localName) }
        if let holder, holder.localName != "object", ["blip", "svgBlip", "imagedata"].contains(node.localName),
           count(["txbxContent", "wsp", "wgp", "wpc"], in: holder) == 0,
           count([holder.localName == "pict" ? "imagedata" : "pic"], in: holder) == 1 {
            return holder
        }
        throw refuse("The picture is part of a larger drawing or an object")
    }
}

extension SectionProperties {
    /// Takes out every header and footer reference to `id`. The section then
    /// uses what the section before it has. False when there was none.
    mutating func removeHeaderFooterReference(_ id: String) -> Bool {
        let before = (headerReference, footerReference)
        let beforeTypes = [headerReferences, footerReferences]
        if headerReference == id { headerReference = nil }
        if footerReference == id { footerReference = nil }
        headerReferences.remove(id)
        footerReferences.remove(id)
        return before != (headerReference, footerReference) || beforeTypes != [headerReferences, footerReferences]
    }
}

private extension HeaderFooterReferences {
    mutating func remove(_ id: String) {
        if defaultRef == id { defaultRef = nil }
        if firstRef == id { firstRef = nil }
        if evenRef == id { evenRef = nil }
    }
}
