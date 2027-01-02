// RawChannelSlotSurgery.swift
// raw-channel-slot-support (#171) — run-level text substitution inside a
// carried word/document.xml part.
//
// A document whose main part fails the DSL upgrade rides the raw channel as
// one `.carryPart` op; no paragraph-level ops exist, so DSL and op-level
// slots cannot reach its paragraphs. This surgery locates a paragraph by
// `w14:paraId` inside the carried XML string, extracts its visible text (the
// slot default), and — only when the substituted value differs from the
// current text (identity shortcut) — replaces the paragraph's children with a
// single run carrying the dominant text run's rPr (a blank of three or more
// spaces inside the value can become a run of its own, macdoc#343). Everything
// outside the
// designated paragraph stays byte-identical, so an all-default execution
// reproduces the reference byte-equal and the existing Stage B acceptance
// applies unchanged.
//
// Location is STRUCTURE-AWARE, never bare token search (verify round 1):
// `w14:paraId` legitimately appears on `<w:tr>` elements and inside `<w:t>`
// text content, `<w:p>` nests through `<w:txbxContent>`, and `>` may occur
// inside quoted attribute values. Everything here reads tags through
// `MarkupScanner`, which walks the XML once — quote-aware inside tags,
// skipping comments/CDATA/PIs (#258). `locate` tracks `<w:p>` nesting depth
// and recognizes the paraId only as an attribute of a `<w:p>` opening tag. Import re-applies every designation guard and
// verifies post-surgery well-formedness: a silently unfilled or corrupted
// official form is worse than a loud stop.

import Foundation

enum RawChannelSlotSurgery {

    /// Where a designated paraId lives, per structure-aware scan.
    enum Location {
        case unique(ParagraphSpan)
        case duplicate(count: Int)
        case notOnParagraph(carrier: String)
        case absent
    }

    /// A located `<w:p …>…</w:p>` (or self-closing `<w:p …/>`) element.
    struct ParagraphSpan {
        /// Full element range, opening `<` through closing `>`.
        let range: Range<String.Index>
        /// Index just past the opening tag's `>`.
        let contentStart: String.Index
        let selfClosing: Bool
    }

    /// The carried `word/document.xml` content, if the log rides the raw
    /// channel for its main part.
    static func documentCarryXML(log: OperationLog) -> String? {
        for entry in log.entries {
            if case .carryPart(let path, let xml) = entry.op, path == "word/document.xml" {
                return xml
            }
        }
        return nil
    }

    /// Structure-aware location of the paraId. Exactly one `<w:p>` carrier →
    /// `.unique`; several → `.duplicate`; carried only by non-paragraph
    /// elements → `.notOnParagraph` (first carrier name); otherwise `.absent`
    /// (occurrences inside text content or attribute values of the SEARCHED
    /// token never anchor — only opening-tag attributes are consulted).
    static func locate(paraId: String, in xml: String) -> Location {
        var paragraphSpans: [ParagraphSpan] = []
        var otherCarrier: String? = nil
        // Open `<w:p>` elements awaiting their close: (element start, content start).
        var openParagraphs: [(start: String.Index, contentStart: String.Index, isTarget: Bool)] = []

        var scanner = MarkupScanner(xml)
        while let tag = scanner.next() {
            if tag.kind == .close {
                if tag.name == "w:p", let open = openParagraphs.popLast(), open.isTarget {
                    paragraphSpans.append(ParagraphSpan(
                        range: open.start..<tag.end,
                        contentStart: open.contentStart,
                        selfClosing: false))
                }
                continue
            }
            let carries = attributeValue(named: "w14:paraId",
                                         inTag: xml[tag.attrStart..<tag.gtIndex]) == paraId
            if tag.name == "w:p" {
                if tag.selfClosing {
                    if carries {
                        paragraphSpans.append(ParagraphSpan(
                            range: tag.range, contentStart: tag.end, selfClosing: true))
                    }
                } else {
                    openParagraphs.append((start: tag.range.lowerBound, contentStart: tag.end, isTarget: carries))
                }
            } else if carries, otherCarrier == nil {
                otherCarrier = String(tag.name)
            }
        }

        switch paragraphSpans.count {
        case 0: return otherCarrier.map { .notOnParagraph(carrier: $0) } ?? .absent
        case 1: return .unique(paragraphSpans[0])
        default: return .duplicate(count: paragraphSpans.count)
        }
    }

    /// The paragraph's visible text: every `<w:t>` / `<w:t …>` element's
    /// content, concatenated and XML-unescaped (named entities AND numeric
    /// character references).
    static func paragraphText(in span: ParagraphSpan, xml: String) -> String {
        guard !span.selfClosing else { return "" }
        return collectTextElements(in: String(xml[span.contentStart..<span.range.upperBound]))
    }

    /// Rebuilds the paragraph with its text replaced: the opening tag and the
    /// (depth-aware) `<w:pPr>` block are preserved verbatim, the remaining
    /// children are replaced by a single run carrying the dominant text run's
    /// `<w:rPr>` and one `<w:t xml:space="preserve">` element, or by several
    /// runs when the value keeps an underlined blank (`runs(for:)`). Values
    /// with a line break, a tab or a character forbidden by XML 1.0 are
    /// refused.
    static func substituted(span: ParagraphSpan, xml: String,
                            value: String, slotName: String) throws -> String {
        try requireWritable(value, slotName: slotName)
        let (openingTag, content) = parts(of: span, in: xml)
        if let reason = refusalToReplace(content) {
            throw TranscodeError.rawSlotExecutionFailure(name: slotName, reason: reason)
        }
        let pPr = leadingPropertiesBlock(name: "w:pPr", in: content)
        return openingTag + pPr + runs(for: value, format: runFormat(of: content)) + "</w:p>"
    }

    /// The paragraph's opening tag and its content. A self-closing `<w:p …/>`
    /// reopens as `<w:p …>`.
    static func parts(of span: ParagraphSpan, in xml: String) -> (openingTag: String, content: String) {
        if span.selfClosing {
            var tag = String(xml[span.range])
            if let slash = tag.range(of: "/>", options: .backwards) {
                tag.replaceSubrange(slash.lowerBound..<tag.endIndex, with: ">")
            }
            return (tag, "")
        }
        // The closing tag may have whitespace in it, so its length is not fixed.
        let contentEnd = xml.utf8[span.contentStart..<span.range.upperBound].lastIndex(of: UInt8(ascii: "<"))
            ?? span.range.upperBound
        return (String(xml[span.range.lowerBound..<span.contentStart]),
                String(xml[span.contentStart..<contentEnd]))
    }

    /// The format new text in this paragraph takes. A paragraph with no run at
    /// all (an official form's blank field) takes the paragraph mark's rPr —
    /// what Word gives text typed into an empty paragraph (macdoc#199). With
    /// runs, the dominant-run rule stands.
    static func runFormat(of content: String) -> RunFormat {
        RunFormat(textRuns(in: content)) ?? RunFormat(
            text: paragraphMarkRunProperties(pPr: leadingPropertiesBlock(name: "w:pPr", in: content)),
            blank: nil)
    }

    /// Rewrites the carried document.xml for each raw-channel slot. Import
    /// re-applies every designation guard (stale directive, duplicate,
    /// non-paragraph carrier, missing binding → loud failure) and, when any
    /// substitution happened, verifies the resulting part is well-formed XML
    /// before letting it into the log. Values equal to the paragraph's
    /// current text leave the XML untouched (identity shortcut).
    static func apply(_ log: OperationLog,
                      rawSlots: [RawSlot],
                      bindings: [String: SlotValue]) throws -> OperationLog {
        let rawSlots = rawSlots.sorted { $0.paraId < $1.paraId }
        var paraIds = GeneratedParaIds(log: log)
        var rebuilt = OperationLog()
        var sawDocumentCarry = false
        for entry in log.entries {
            var op = entry.op
            if case .carryPart(let path, var xml) = op, path == "word/document.xml" {
                sawDocumentCarry = true
                var didSubstitute = false
                // Preflight against the ORIGINAL XML: locate every slot first
                // and refuse overlapping designated spans (an outer paragraph
                // and one nested in its w:txbxContent). Substituting one would
                // silently discard or orphan the other, and which one survives
                // would depend on arbitrary paraId sort order (verify round 2).
                var spans: [(paraId: String, name: String, span: ParagraphSpan)] = []
                for slot in rawSlots {
                    if case .unique(let span) = locate(paraId: slot.paraId, in: xml) {
                        spans.append((slot.paraId, slot.name, span))
                    }
                }
                for a in spans.indices {
                    for b in spans.indices where b > a {
                        let (x, y) = (spans[a], spans[b])
                        if x.span.range.overlaps(y.span.range) {
                            throw TranscodeError.rawSlotExecutionFailure(
                                name: x.name,
                                reason: "designated paragraphs \(x.paraId) and \(y.paraId) overlap (one is nested inside the other) — refusing: substituting one would silently discard the other")
                        }
                    }
                }
                // Ranges invalidate after each replacement — re-locate per slot.
                for slot in rawSlots {
                    let (name, paraId) = (slot.name, slot.paraId)
                    guard let value = bindings[name] else {
                        throw TranscodeError.rawSlotExecutionFailure(
                            name: name,
                            reason: "no call-site binding for slot '\(name)' (paraId \(paraId))")
                    }
                    switch locate(paraId: paraId, in: xml) {
                    case .unique(let span):
                        guard let replacement = try replacement(
                            for: slot, span: span, xml: xml, value: value, paraIds: &paraIds)
                        else { continue }
                        xml.replaceSubrange(span.range, with: replacement)
                        didSubstitute = true
                    case .duplicate(let count):
                        throw TranscodeError.rawSlotExecutionFailure(
                            name: name,
                            reason: "paraId \(paraId) is carried by \(count) <w:p> elements — refusing to guess")
                    case .notOnParagraph(let carrier):
                        throw TranscodeError.rawSlotExecutionFailure(
                            name: name,
                            reason: "paraId \(paraId) is carried by <\(carrier)>, not a paragraph")
                    case .absent:
                        throw TranscodeError.rawSlotExecutionFailure(
                            name: name,
                            reason: "paraId \(paraId) not found in the carried document.xml (stale directive?)")
                    }
                }
                if didSubstitute {
                    let parser = XMLParser(data: Data(xml.utf8))
                    guard parser.parseWholeDocument() else {
                        // PsychQuant/ooxml-swift#150: `XMLParser`'s own error
                        // text is appended verbatim by nothing else in this
                        // repo's hardening — the entry-name/relationship-id
                        // escaping (`ZipHelper.displayName`) doesn't cover a
                        // parser's OWN error description, which is unbounded
                        // and can span many lines (a `substituted(value:)`
                        // that reintroduces something libxml2 rejects, e.g.
                        // thousands of invalid character references, can make
                        // `parserError`'s description thousands of characters
                        // and thousands of lines long). Routed through the
                        // same escaping/length cap as attacker-controlled zip
                        // entry names, rather than appended as-is.
                        let errorText = parser.parserError.map { ZipHelper.displayName(String(describing: $0)) } ?? "unknown parser error"
                        throw TranscodeError.rawSlotExecutionFailure(
                            name: rawSlots.first?.name ?? "?",
                            reason: "post-surgery well-formedness check failed: \(errorText)")
                    }
                }
                op = .carryPart(partPath: path, xml: xml)
            }
            rebuilt.append(op, source: entry.source, opID: entry.opID, at: entry.timestamp)
        }
        // A raw directive with no carried document.xml to act on is the
        // fail-silent class this change eliminates: refuse, never no-op.
        if !rawSlots.isEmpty, !sawDocumentCarry {
            let name = rawSlots.first?.name ?? "?"
            throw TranscodeError.rawSlotExecutionFailure(
                name: name,
                reason: "script declares // @slot-raw directives but carries no word/document.xml part")
        }
        return rebuilt
    }

    /// The designated paragraph with `value` filled in, or nil when the value
    /// is what the paragraph already says and nothing may change.
    private static func replacement(
        for slot: RawSlot, span: ParagraphSpan, xml: String, value: SlotValue,
        paraIds: inout GeneratedParaIds
    ) throws -> String? {
        switch (slot.extent, value) {
        case (.paragraph, .text(let text)):
            if SlotValue.isSame(paragraphText(in: span, xml: xml), text) { return nil }
            return try substituted(span: span, xml: xml, value: text, slotName: slot.name)
        case (.after(let label), .text(let text)):
            return try substituted(span: span, xml: xml, after: label, value: text, slotName: slot.name)
        case (.list, .list(let texts)):
            return try expanded(span: span, xml: xml, slot: slot, texts: texts, paraIds: &paraIds)
        case (.paragraph, .list), (.after, .list), (.list, .text):
            throw TranscodeError.rawSlotExecutionFailure(
                name: slot.name,
                reason: "slot '\(slot.name)' takes \(slot.extent == .list ? "a list of strings" : "one string")")
        }
    }

    // MARK: - tag scanning internals

    /// The tag at `lt`, which must be the `<` of one.
    static func scanTag(in xml: String, from lt: String.Index) -> MarkupScanner.Tag? {
        var scanner = MarkupScanner(xml, in: lt..<xml.endIndex)
        return scanner.next()
    }

    /// The value of an attribute inside an opening tag's attribute region:
    /// the name must be preceded by whitespace and followed by (optional
    /// whitespace) `=` (optional whitespace) quoted value. Quote-aware so a
    /// VALUE containing the attribute-name text never matches.
    static func attributeValue(named attrName: String, inTag attrs: Substring) -> String? {
        // By scalar: a quote or a space before a combining mark is part of a
        // Character with it (#258).
        let scalars = attrs.unicodeScalars
        var j = scalars.startIndex
        func skipWhitespace() {
            while j < scalars.endIndex, scalars[j].isXMLWhitespace { j = scalars.index(after: j) }
        }
        while j < scalars.endIndex {
            skipWhitespace()
            guard j < scalars.endIndex, scalars[j] != "/" else { return nil }
            // Read attribute name.
            let nameStart = j
            while j < scalars.endIndex, !scalars[j].isXMLWhitespace, scalars[j] != "=" {
                j = scalars.index(after: j)
            }
            let name = attrs[nameStart..<j]
            skipWhitespace()
            guard j < scalars.endIndex, scalars[j] == "=" else { continue }
            j = scalars.index(after: j)
            skipWhitespace()
            guard j < scalars.endIndex, scalars[j] == "\"" || scalars[j] == "'" else { return nil }
            let q = scalars[j]
            let valueStart = scalars.index(after: j)
            guard let valueEnd = scalars[valueStart...].firstIndex(of: q) else { return nil }
            if name == attrName[...] {
                return String(attrs[valueStart..<valueEnd])
            }
            j = scalars.index(after: valueEnd)
        }
        return nil
    }

    // MARK: - fragment internals (operate on a single paragraph's content)

    private static func runBlock(rPr: String, text: String) -> String {
        "<w:r>" + rPr + "<w:t xml:space=\"preserve\">" + escaped(text) + "</w:t></w:r>"
    }

    /// The runs that write `value` in `format`. Three or more U+0020 in a row
    /// that do not start the paragraph are a blank still to be filled in, and
    /// become a run of their own in the template's blank format (macdoc#343);
    /// spaces at the start of the paragraph are an indent. Without a blank
    /// format the value is one run.
    static func runs(for value: String, format: RunFormat, startsParagraph: Bool = true) -> String {
        guard let blank = format.blank else { return runBlock(rPr: format.text, text: value) }
        var out = ""
        var text = ""
        // The template's `w:rPrChange`, if any, stays on the first text run
        // only: its `w:id` must not repeat.
        func endText() {
            guard !text.isEmpty else { return }
            out += runBlock(rPr: out.isEmpty
                                ? format.text : removingChildren(of: format.text, named: ["w:rPrChange"]),
                            text: text)
            text = ""
        }
        // By Unicode scalar: a space followed by a combining mark is one
        // Character that is not a space.
        var spaces = 0
        func endSpaces() {
            guard spaces > 0 else { return }
            let run = String(repeating: " ", count: spaces)
            if spaces >= 3, !(startsParagraph && out.isEmpty && text.isEmpty) {
                endText()
                out += runBlock(rPr: blank, text: run)
            } else {
                text += run
            }
            spaces = 0
        }
        for scalar in value.unicodeScalars {
            if scalar == " " { spaces += 1; continue }
            endSpaces()
            text.unicodeScalars.append(scalar)
        }
        endSpaces()
        // An empty value still writes its run, so the paragraph keeps the
        // format for whoever types into it.
        endText()
        return out.isEmpty ? runBlock(rPr: format.text, text: "") : out
    }

    /// The leading properties block (`<w:pPr>…</w:pPr>`) of the paragraph
    /// content, depth-aware: `w:pPrChange` nests another `w:pPr` inside, so
    /// the close is found by depth counting, never first-match.
    static func leadingPropertiesBlock(name: String, in content: String) -> String {
        // Whitespace, comments and processing instructions may come first.
        guard let first = scanTag(in: content, from: content.startIndex), first.name == name[...],
              let span = elementSpan(name: name, openingAt: first.range.lowerBound, in: content)
        else { return "" }
        return String(content[span])
    }

    /// Depth-aware element span: from the opening `<name…>` at `start` to the
    /// matching `</name>` (or the end of a self-closing tag), counting nested
    /// same-name elements.
    static func elementSpan(name: String, openingAt start: String.Index,
                                    in content: String) -> Range<String.Index>? {
        var scanner = MarkupScanner(content, in: start..<content.endIndex)
        guard let firstTag = scanner.next() else { return nil }
        if firstTag.selfClosing { return start..<firstTag.end }
        var depth = 1
        while let tag = scanner.next() {
            guard tag.name == name[...] else { continue }
            switch tag.kind {
            case .open: depth += 1
            case .close: depth -= 1
            case .empty: break
            }
            if depth == 0 { return start..<tag.end }
        }
        return nil
    }

    /// One run of a paragraph: where it is, its visible text and its
    /// `<w:rPr>` block ("" when it has none).
    struct TextRun {
        let range: Range<String.Index>
        let text: String
        let rPr: String
    }

    /// The `<w:rPr>` blocks a substituted value is written with.
    struct RunFormat {
        /// For the value's text.
        let text: String
        /// For a blank left inside the value; nil when the template has no
        /// underlined blank.
        let blank: String?

        init(text: String, blank: String?) {
            self.text = text
            self.blank = blank
        }

        /// Chosen from the replaced runs; nil when there are none, so the
        /// caller can tell "no run" apart from "a run without rPr" (#199).
        ///
        /// The text takes the format of the run with the longest text (ties:
        /// first) among the runs with something visible in them. An official
        /// form marks the place to fill in with a long run of underlined
        /// spaces, or of `_` or `＿`: its underline is the look of the blank, not of
        /// the label beside it (macdoc#343). When every run is such a blank
        /// the longest one is used, and nothing is set apart from it.
        init?(_ runs: [TextRun]) {
            guard let longest = Self.longest(runs) else { return nil }
            guard let visible = Self.longest(runs.filter { !Self.isBlank($0.text) }) else {
                self.init(text: longest.rPr, blank: nil)
                return
            }
            let underlined = runs.filter {
                !$0.text.isEmpty && $0.text.allSatisfy(\.isWhitespace)
                    && RawChannelSlotSurgery.hasUnderline(rPr: $0.rPr)
            }
            self.init(text: visible.rPr, blank: Self.longest(underlined).map {
                RawChannelSlotSurgery.removingChildren(of: $0.rPr, named: ["w:rPrChange"])
            })
        }

        private static func longest(_ runs: [TextRun]) -> TextRun? {
            // `max(by:)` returns the last of equal elements; ties go to the first.
            runs.reduce(nil) { best, run in
                guard let best, run.text.count <= best.text.count else { return run }
                return best
            }
        }

        private static func isBlank(_ text: String) -> Bool {
            text.allSatisfy { $0.isWhitespace || $0 == "_" || $0 == "＿" }
        }
    }

    /// Every run anywhere inside the paragraph content, in document order.
    /// Runs nested in inline wrappers (`w:hyperlink`, `w:sdt`, `w:fldSimple`)
    /// count — an official form's only formatted run often lives there (verify
    /// round 2 N2). Span boundaries are depth-aware (`w:rPrChange` nests
    /// `w:rPr`).
    static func textRuns(in content: String) -> [TextRun] {
        var found: [TextRun] = []
        var scanner = MarkupScanner(content)
        while let tag = scanner.next() {
            guard tag.name == "w:r", tag.kind == .open else { continue }
            guard let span = elementSpan(name: "w:r", openingAt: tag.range.lowerBound, in: content) else { break }
            let run = String(content[span])
            // `w:rPr` counts only as the first child.
            let rPr = childElements(of: run).first.flatMap { $0.name == "w:rPr" ? String(run[$0.range]) : nil }
            found.append(TextRun(range: span, text: collectTextElements(in: run), rPr: rPr ?? ""))
            scanner.move(to: span.upperBound)
        }
        return found
    }

    /// Whether an `<w:rPr>` block underlines its run: a `w:u` of its own with
    /// a value other than `none`. One inside `w:rPrChange` is the run's former
    /// formatting.
    private static func hasUnderline(rPr: String) -> Bool {
        childElements(of: rPr).contains { child in
            guard child.name == "w:u",
                  let tag = scanTag(in: rPr, from: child.range.lowerBound),
                  // Without a value it says nothing, as the reader takes it too.
                  let value = attributeValue(named: "w:val", inTag: rPr[tag.attrStart..<tag.gtIndex])
            else { return false }
            return value != "none"
        }
    }

    /// The direct child elements of the element that starts `fragment`, in
    /// document order.
    static func childElements(
        of fragment: String
    ) -> [(name: String, range: Range<String.Index>)] {
        guard !fragment.isEmpty, let outer = scanTag(in: fragment, from: fragment.startIndex),
              !outer.selfClosing else { return [] }
        return siblingElements(in: fragment, from: outer.end)
    }

    /// The elements that follow each other from `start` to the end of the
    /// fragment, or to the closing tag of the element around them.
    static func siblingElements(
        in fragment: String, from start: String.Index
    ) -> [(name: String, range: Range<String.Index>)] {
        var elements: [(name: String, range: Range<String.Index>)] = []
        var scanner = MarkupScanner(fragment, in: start..<fragment.endIndex)
        while let tag = scanner.next(), tag.kind != .close {
            let name = String(tag.name)
            guard let span = elementSpan(name: name, openingAt: tag.range.lowerBound, in: fragment) else { break }
            elements.append((name, span))
            scanner.move(to: span.upperBound)
        }
        return elements
    }

    /// The paragraph mark's run properties (`<w:pPr><w:rPr>`) as a run's
    /// `<w:rPr>`. The mark's `w:ins` / `w:del` / `w:moveFrom` / `w:moveTo`
    /// record revisions *of the mark*, and its `w:rPrChange` is the mark's
    /// formatting history — none of them describe a run, and the run-level
    /// schema does not allow the first four, so they are dropped.
    private static func paragraphMarkRunProperties(pPr: String) -> String {
        // Only a direct child of the outer `w:pPr` is the mark's rPr: a nested
        // snapshot (e.g. inside a non-conforming `w:pPrChange`) is not.
        guard let mark = childElements(of: pPr).first(where: { $0.name == "w:rPr" }) else { return "" }
        var rPr = String(pPr[mark.range])
        rPr = removingChildren(of: rPr, named: markRevisions)
        return childElements(of: rPr).isEmpty ? "" : rPr   // nothing to inherit
    }

    /// The children of a paragraph mark's `<w:rPr>` that record revisions of
    /// the mark.
    static let markRevisions: Set<String> = ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]

    /// The element that starts `fragment` without its direct children of these
    /// names.
    static func removingChildren(of fragment: String, named names: Set<String>) -> String {
        var out = fragment
        for child in childElements(of: fragment).reversed() where names.contains(child.name) {
            out.removeSubrange(child.range)
        }
        return out
    }

    /// Where one `<w:t>` element is, with the range of its content.
    struct TextElement {
        let range: Range<String.Index>
        let content: Range<String.Index>
    }

    /// Every `<w:t>` element of a fragment, at any depth. A self-closing one
    /// has no text and is left out.
    static func textElements(in fragment: String) -> [TextElement] {
        var elements: [TextElement] = []
        var open: MarkupScanner.Tag?
        var scanner = MarkupScanner(fragment)
        while let tag = scanner.next() {
            guard tag.name == "w:t" else { continue }
            if let started = open, tag.kind == .close {
                elements.append(TextElement(range: started.range.lowerBound..<tag.end,
                                            content: started.end..<tag.range.lowerBound))
                open = nil
            } else if open == nil, tag.kind == .open {
                open = tag
            }
        }
        return elements
    }

    /// Concatenated, unescaped `<w:t>` content of a fragment.
    private static func collectTextElements(in fragment: String) -> String {
        var out = String.UnicodeScalarView()
        for element in textElements(in: fragment) {
            out.append(contentsOf: decoded(fragment[element.content]).map(\.scalar))
        }
        return String(out)
    }

    // MARK: - escaping

    /// Refuses a slot value that one paragraph's text cannot hold: a line
    /// break or a tab (macdoc#325), and the characters XML 1.0 forbids (they
    /// cannot be represented in a well-formed part, even escaped).
    static func requireWritable(_ value: String, slotName: String) throws {
        if let problem = SlotValue.problem(in: value) {
            throw TranscodeError.rawSlotExecutionFailure(name: slotName, reason: problem)
        }
    }

    /// Escapes text for text-node position.
    private static func escaped(_ text: String) -> String {
        // By scalar: one of these before a combining mark is part of a
        // Character with it.
        var out = String.UnicodeScalarView()
        for scalar in text.unicodeScalars {
            switch scalar {
            case "&": out.append(contentsOf: "&amp;".unicodeScalars)
            case "<": out.append(contentsOf: "&lt;".unicodeScalars)
            case ">": out.append(contentsOf: "&gt;".unicodeScalars)
            default: out.append(scalar)
            }
        }
        return String(out)
    }

    /// Single-pass entity decoding: the five named entities plus numeric
    /// character references (`&#dd;` / `&#xhh;`). A decoded `&` is never
    /// re-scanned, so `&amp;#65;` correctly yields the literal `&#65;`. Each
    /// scalar comes with the end of what it was written as. A CDATA section
    /// stands for its characters as they are; a comment or processing
    /// instruction stands for nothing (#258).
    static func decoded(_ raw: Substring) -> [(scalar: Unicode.Scalar, end: String.Index)] {
        var out: [(scalar: Unicode.Scalar, end: String.Index)] = []
        let scalars = raw.unicodeScalars
        var i = scalars.startIndex
        while i < scalars.endIndex {
            if scalars[i] == "<",
               let end = MarkupScanner.endOfSkipped(at: i, in: raw.base, limit: raw.endIndex) {
                if let text = MarkupScanner.cdataText(raw.base[i..<end]) {
                    for index in text.unicodeScalars.indices {
                        out.append((scalars[index], scalars.index(after: index)))
                    }
                }
                i = end
                continue
            }
            let next = scalars.index(after: i)
            if scalars[i] == "&", let semicolon = scalars[next...].firstIndex(of: ";"),
               let scalar = entity(String(scalars[next..<semicolon])) {
                i = scalars.index(after: semicolon)
                out.append((scalar, i))
            } else {
                out.append((scalars[i], next))
                i = next
            }
        }
        return out
    }

    private static func entity(_ name: String) -> Unicode.Scalar? {
        switch name {
        case "amp": return "&"
        case "lt": return "<"
        case "gt": return ">"
        case "quot": return "\""
        case "apos": return "'"
        default:
            guard name.hasPrefix("#") else { return nil }
            let digits = name.dropFirst()
            let value = digits.hasPrefix("x") || digits.hasPrefix("X")
                ? UInt32(digits.dropFirst(), radix: 16) : UInt32(digits)
            return value.flatMap(Unicode.Scalar.init)
        }
    }
}
