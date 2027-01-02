import Foundation

// Track-change markup in XML text: what is there (PsychQuant/che-word-mcp#323)
// and what accepting or rejecting makes of markup the model keeps raw.

enum RevisionMarkup {
    /// Every element that records a tracked change. The ends of move ranges
    /// and the ranges around custom XML are not counted.
    static func elements(in xml: String) -> [(name: String, id: Int)] {
        guard mayHold(xml) else { return [] }
        let source = xml as NSString
        return pattern.matches(in: xml, range: NSRange(location: 0, length: source.length)).map { match in
            (source.substring(with: match.range(at: 1)),
             attribute("w:id", in: source.substring(with: match.range)).flatMap { Int($0) } ?? 0)
        }
    }

    /// The local names `elements(in:)` looks for.
    static func isRevision(_ localName: String) -> Bool {
        names.contains(localName) || localName.hasSuffix("Change")
    }

    private static let names: Set<String> = [
        "ins", "del", "moveFrom", "moveTo", "moveFromRangeStart", "moveToRangeStart",
        "cellIns", "cellDel", "cellMerge",
    ]
    private static let pattern = try! NSRegularExpression(
        pattern: #"<w:(ins|del|moveFrom|moveTo|moveFromRangeStart|moveToRangeStart|cellIns|cellDel|cellMerge|[A-Za-z]+Change)(?=[\s/>])[^>]*"#)

    static let moveRangeMarkers: Set<String> = [
        "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
    ]

    /// Cheap test that lets almost all text skip the scanners below.
    static func mayHold(_ xml: String) -> Bool {
        ["<w:ins", "<w:del", "<w:move", "<w:cell", "Change"].contains { xml.contains($0) }
    }

    /// The value of `name` in the first start tag of `xml`.
    static func attribute(_ name: String, in xml: String) -> String? {
        let tag = xml.prefix { $0 != ">" }
        for quote in ["\"", "'"] {
            guard let start = tag.range(of: " \(name)=\(quote)") else { continue }
            return String(tag[start.upperBound...].prefix { String($0) != quote })
        }
        return nil
    }

    /// `xml` with its tracked changes accepted or rejected: wrappers opened or
    /// dropped with their content, and, when accepting, the records of
    /// earlier formatting removed. What needs more than the element itself
    /// stays: a deleted paragraph mark or table row, and formatting to
    /// restore.
    static func resolved(_ xml: String, accepting: Bool) -> String {
        guard mayHold(xml) else { return xml }
        let opened: Set<String> = accepting ? ["w:ins", "w:moveTo"] : ["w:del", "w:moveFrom"]
        let dropped: Set<String> = accepting ? ["w:del", "w:moveFrom"] : ["w:ins", "w:moveTo"]
        var out = ""
        var from = xml.startIndex
        var scanner = MarkupScanner(xml)
        while let tag = scanner.next() {
            let name = String(tag.name)
            let isChange = name.hasPrefix("w:") && name.hasSuffix("Change")
            var replacement = ""
            var end = tag.end
            if opened.contains(name) || moveRangeMarkers.contains(String(name.dropFirst(2))) {
                // Only the tag goes.
            } else if dropped.contains(name) || (accepting && isChange) {
                if !tag.selfClosing {
                    guard let close = closing(tag, in: xml) else { continue }
                    if !isChange, close.range.lowerBound == tag.end { continue }
                    end = close.end
                } else if !isChange {
                    continue
                }
            } else if !accepting, let restored = restoredName[name] {
                replacement = xml[tag.range].replacingOccurrences(of: name, with: restored)
            } else {
                continue
            }
            out += xml[from..<tag.range.lowerBound] + replacement
            from = end
            scanner.move(to: end)
        }
        return out + xml[from...]
    }

    /// Text and field codes of a rejected deletion, in their live elements.
    private static let restoredName = ["w:delText": "w:t", "w:delInstrText": "w:instrText"]

    static func restoringDeletedText(in xml: String) -> String {
        var out = xml
        for (deleted, live) in restoredName {
            out = out.replacingOccurrences(of: "<\(deleted) ", with: "<\(live) ")
                .replacingOccurrences(of: "<\(deleted)>", with: "<\(live)>")
                .replacingOccurrences(of: "<\(deleted)/>", with: "<\(live)/>")
                .replacingOccurrences(of: "</\(deleted)>", with: "</\(live)>")
        }
        return out
    }

    /// The end tag of `tag`.
    private static func closing(_ tag: MarkupScanner.Tag, in xml: String) -> MarkupScanner.Tag? {
        var scanner = MarkupScanner(xml, in: tag.end..<xml.endIndex)
        var depth = 1
        while let next = scanner.next() {
            guard next.name == tag.name else { continue }
            switch next.kind {
            case .open: depth += 1
            case .close: depth -= 1
            case .empty: break
            }
            if depth == 0 { return next }
        }
        return nil
    }
}

extension RevisionType {
    /// Content that is there only if the change is accepted.
    var isAddition: Bool { self == .insertion || self == .moveTo }
    /// Content that is there only if the change is rejected.
    var isRemoval: Bool { self == .deletion || self == .moveFrom }
}

extension Run {
    /// PsychQuant/che-word-mcp#291: a deletion read from a file keeps its text
    /// as raw `<w:delText>`, which is only valid inside `<w:del>`. Turns it
    /// back into the run's text, in place, and a deleted field code into a
    /// live one.
    mutating func restoreDeletedText() {
        guard let raw = rawElements,
              raw.contains(where: { $0.name == "delText" || $0.name == "delInstrText" }) else { return }
        var items: [RunContentOrder.Item] = []
        var kept: [RawElement] = []
        var allText = ""
        func add(_ text: String) {
            allText += text
            if case .text(let previous)? = items.last {
                items[items.count - 1] = .text(previous + text)
            } else if !text.isEmpty {
                items.append(.text(text))
            }
        }
        for item in contentOrder?.items(for: self) ?? RunContentOrder.written(self) {
            switch item {
            case .text(let text), .deletedText(let text):
                add(text)
            case .rawElement(let index) where raw[index].name == "delText":
                add(InlineSourceNode.parse(raw[index].xml)?.first?.text ?? "")
            case .rawElement(let index):
                var element = raw[index]
                if element.name == "delInstrText" {
                    element = RawElement(
                        name: "instrText", xml: RevisionMarkup.restoringDeletedText(in: element.xml))
                }
                items.append(.rawElement(kept.count))
                kept.append(element)
            case .drawing, .xml:
                items.append(item)
            }
        }
        text = allText
        rawElements = kept.isEmpty ? nil : kept
        let drawingXML = contentOrder?.source(of: drawing)
        contentOrder = items == RunContentOrder.written(self) && drawingXML == nil
            ? nil : RunContentOrder(items: items, run: self, drawingXML: drawingXML)
    }

    /// Resolves what the run keeps raw: the earlier formatting of a run whose
    /// change is not typed (in a hyperlink or field), and text boxes.
    mutating func resolveRawRevisions(accepting: Bool) {
        properties.resolveRawFormatChange(accepting: accepting)
        let items = contentOrder?.items(for: self)
        let drawingXML = contentOrder?.source(of: drawing)
        var sources = (rawElements ?? []).map(\.xml) + [drawingXML ?? ""]
        for case .xml(_, let xml) in items ?? [] { sources.append(xml) }
        guard sources.contains(where: RevisionMarkup.mayHold) else { return }
        rawElements = rawElements?.map {
            RawElement(name: $0.name, xml: RevisionMarkup.resolved($0.xml, accepting: accepting))
        }
        guard items != nil || drawingXML != nil else { return }
        let resolved = (items ?? RunContentOrder.written(self)).map { item -> RunContentOrder.Item in
            guard case .xml(let name, let xml) = item else { return item }
            return .xml(name: name, RevisionMarkup.resolved(xml, accepting: accepting))
        }
        contentOrder = RunContentOrder(
            items: resolved, run: self,
            drawingXML: drawingXML.map { RevisionMarkup.resolved($0, accepting: accepting) })
    }
}

extension RunProperties {
    /// Accepting drops a raw `<w:rPrChange>`; rejecting brings back the
    /// formatting it holds.
    mutating func resolveRawFormatChange(accepting: Bool) {
        guard let change = rawChildren?.first(where: { $0.name == "rPrChange" }) else { return }
        guard !accepting else { return removeRawChildren(named: ["rPrChange"]) }
        guard let node = InlineSourceNode.parse(change.xml)?.first else { return }
        let marks = rawChildren?.filter { RevisionSweep.markNames.contains($0.name) } ?? []
        var previous = node.child("rPr").map { DocxReader.parseRunProperties(from: $0.element) } ?? RunProperties()
        if !marks.isEmpty { previous.rawChildren = marks + (previous.rawChildren ?? []) }
        self = previous
    }
}

extension ParagraphProperties {
    /// These properties after the change recorded as `previous` is rejected.
    /// `w:pPrChange` holds neither the paragraph mark's formatting nor a
    /// section break, so both stay.
    func reverting(to previous: ParagraphProperties) -> ParagraphProperties {
        var result = previous
        result.markRunProperties = markRunProperties
        result.sectionBreak = sectionBreak
        result.sourceSection = sourceSection
        return result
    }
}

extension Paragraph {
    /// Accepts or rejects the revisions of this paragraph's runs, formatting
    /// and paragraph mark: all of them, or only `target`, or all but
    /// `skipped`. What a rejected mark does to the paragraph itself is up to
    /// the caller.
    mutating func resolveRevisions(accepting: Bool, only target: Revision? = nil, except skipped: Int? = nil) {
        var known: [Int: Revision] = [:]
        for revision in revisions where known[revision.id] == nil { known[revision.id] = revision }
        if let target { known = [target.id: known[target.id] ?? target] }
        if let skipped { known[skipped] = nil }
        guard !known.isEmpty else { return }

        var resolvedRuns: [Run] = []
        var changed = false
        for var run in runs {
            if let id = run.revisionId, let type = known[id]?.type {
                changed = true
                if accepting ? type.isRemoval : type.isAddition { continue }
                run.revisionId = nil
                if type == .deletion { run.restoreDeletedText() }
            }
            if let id = run.formatChangeRevisionId, let revision = known[id] {
                changed = true
                run.formatChangeRevisionId = nil
                // PsychQuant/che-word-mcp#288: back to the earlier formatting.
                if !accepting, let previous = revision.previousFormat { run.properties = previous }
            }
            resolvedRuns.append(run)
        }
        if changed { runs = resolvedRuns }
        if let id = paragraphFormatChangeRevisionId, known[id] != nil {
            if !accepting, let previous = previousProperties { properties = properties.reverting(to: previous) }
            paragraphFormatChangeRevisionId = nil
            previousProperties = nil
        }
        if accepting, let id = markRevisionId, known[id] != nil { markRevisionId = nil }
        revisions.removeAll { known[$0.id] != nil }
    }

    /// Resolves the tracked changes this paragraph keeps as raw XML.
    mutating func resolveRawRevisions(accepting: Bool) {
        func resolved(_ xml: String) -> String { RevisionMarkup.resolved(xml, accepting: accepting) }

        if runs.contains(where: { ($0.properties.rawChildren ?? $0.rawElements) != nil || $0.contentOrder != nil }) {
            runs = runs.map { run in
                var run = run
                run.resolveRawRevisions(accepting: accepting)
                return run
            }
        }
        properties.markRunProperties?.resolveRawFormatChange(accepting: accepting)
        if accepting { properties.sourceSection = properties.sourceSection?.withoutChangeRecord() }
        for i in hyperlinks.indices {
            for j in hyperlinks[i].runs.indices { hyperlinks[i].runs[j].resolveRawRevisions(accepting: accepting) }
            for j in hyperlinks[i].children.indices {
                switch hyperlinks[i].children[j] {
                case .run(var run):
                    run.resolveRawRevisions(accepting: accepting)
                    hyperlinks[i].children[j] = .run(run)
                case .rawXML(let xml):
                    hyperlinks[i].children[j] = .rawXML(resolved(xml))
                }
            }
        }
        for i in fieldSimples.indices {
            for j in fieldSimples[i].runs.indices {
                fieldSimples[i].runs[j].resolveRawRevisions(accepting: accepting)
            }
        }
        for i in smartTags.indices { smartTags[i].rawXML = resolved(smartTags[i].rawXML) }
        for i in customXmlBlocks.indices { customXmlBlocks[i].rawXML = resolved(customXmlBlocks[i].rawXML) }
        for i in bidiOverrides.indices { bidiOverrides[i].rawXML = resolved(bidiOverrides[i].rawXML) }
        for i in contentControls.indices { contentControls[i].resolveRawRevisions(accepting: accepting) }
        unrecognizedChildren = unrecognizedChildren.compactMap { child in
            let xml = resolved(child.rawXML)
            guard xml != child.rawXML else { return child }
            guard !xml.isEmpty else { return nil }
            let isWrapper = ["ins", "del", "moveFrom", "moveTo"].contains(child.name)
            return UnrecognizedChild(name: isWrapper ? "raw" : child.name, rawXML: xml, position: child.position)
        }
    }
}

extension ContentControl {
    mutating func resolveRawRevisions(accepting: Bool) {
        let resolved = RevisionMarkup.resolved(content, accepting: accepting)
        if resolved != content {
            let order = contentOrder.flatMap { $0.describes(self) ? $0 : nil }
            content = resolved
            contentOrder = order?.following(resolved)
        }
        for i in children.indices { children[i].resolveRawRevisions(accepting: accepting) }
    }
}

extension SourceSectionBox {
    func withoutChangeRecord() -> SourceSectionBox {
        guard let stripped = section.withoutChangeRecord() else { return self }
        return SourceSectionBox(stripped)
    }
}

extension SectionProperties {
    /// These properties without their `<w:sectPrChange>`; nil when they have
    /// none.
    func withoutChangeRecord() -> SectionProperties? {
        guard let source, source.children.contains(where: { $0.name == "sectPrChange" }) else { return nil }
        var result = self
        result.source = SectionSource(
            children: source.children.filter { $0.name != "sectPrChange" },
            typedAtRead: source.typedAtRead, namespaceAttributes: source.namespaceAttributes)
        return result
    }
}
