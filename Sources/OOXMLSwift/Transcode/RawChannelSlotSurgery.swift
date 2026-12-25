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
// inside quoted attribute values. The scanner below walks the XML once —
// quote-aware inside tags, skipping comments/CDATA/PIs, tracking `<w:p>`
// nesting depth — and recognizes the paraId only as an attribute of a
// `<w:p>` opening tag. Import re-applies every designation guard and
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

        var i = xml.startIndex
        while i < xml.endIndex, let lt = xml[i...].firstIndex(of: "<") {
            let after = xml.index(after: lt)
            guard after < xml.endIndex else { break }
            if xml[lt...].hasPrefix("<!--") {
                i = skipPast("-->", from: lt, in: xml); continue
            }
            if xml[lt...].hasPrefix("<![CDATA[") {
                i = skipPast("]]>", from: lt, in: xml); continue
            }
            if xml[lt...].hasPrefix("<?") {
                i = skipPast("?>", from: lt, in: xml); continue
            }
            if xml[lt...].hasPrefix("<!") {   // DOCTYPE etc — not in OOXML parts, skip tag
                i = skipPast(">", from: lt, in: xml); continue
            }
            if xml[after] == "/" {
                // Closing tag.
                let nameStart = xml.index(after: after)
                let name = tagName(in: xml, from: nameStart)
                guard let gt = xml[nameStart...].firstIndex(of: ">") else { break }
                let closeEnd = xml.index(after: gt)
                if name == "w:p", let open = openParagraphs.popLast() {
                    if open.isTarget {
                        paragraphSpans.append(ParagraphSpan(
                            range: open.start..<closeEnd,
                            contentStart: open.contentStart,
                            selfClosing: false))
                    }
                }
                i = closeEnd
                continue
            }
            // Opening tag: read name, then scan attributes quote-aware.
            let name = tagName(in: xml, from: after)
            guard let tag = scanTag(in: xml, from: lt) else { break }
            let carries = attributeValue(named: "w14:paraId",
                                         inTag: xml[tag.attrStart..<tag.gtIndex]) == paraId
            if name == "w:p" {
                if tag.selfClosing {
                    if carries {
                        paragraphSpans.append(ParagraphSpan(
                            range: lt..<tag.end, contentStart: tag.end, selfClosing: true))
                    }
                } else {
                    openParagraphs.append((start: lt, contentStart: tag.end, isTarget: carries))
                }
            } else if carries, otherCarrier == nil {
                otherCarrier = String(name)
            }
            i = tag.end
        }

        switch paragraphSpans.count {
        case 0: return otherCarrier.map { .notOnParagraph(carrier: $0) } ?? .absent
        case 1: return .unique(paragraphSpans[0])
        default: return .duplicate(count: paragraphSpans.count)
        }
    }

    /// The paragraph's visible text: every `<w:t>` / `<w:t …>` element's
    /// content, concatenated and XML-unescaped (named entities AND numeric
    /// character references). `<w:t` is matched strictly (next char `>` or
    /// space) so `<w:tab/>` and friends never match.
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
        let fragment = String(xml[span.range])
        let openingTag: String
        if span.selfClosing {
            // `<w:p …/>` reopens as `<w:p …>`.
            var tag = fragment
            if let slash = tag.range(of: "/>", options: .backwards) {
                tag.replaceSubrange(slash.lowerBound..<tag.endIndex, with: ">")
            }
            openingTag = tag
            return openingTag + runBlock(rPr: "", text: value) + "</w:p>"
        }
        let contentOffset = xml.distance(from: span.range.lowerBound, to: span.contentStart)
        let tagEnd = fragment.index(fragment.startIndex, offsetBy: contentOffset)
        openingTag = String(fragment[..<tagEnd])
        let content = String(fragment[tagEnd..<fragment.index(fragment.endIndex, offsetBy: -"</w:p>".count)])
        let pPr = leadingPropertiesBlock(name: "w:pPr", in: content)
        // A paragraph with no run at all (an official form's blank field)
        // takes the paragraph mark's rPr — what Word gives text typed into an
        // empty paragraph (macdoc#199). With runs, the dominant-run rule stands.
        let format = RunFormat(textRuns(in: content))
            ?? RunFormat(text: paragraphMarkRunProperties(pPr: pPr), blank: nil)
        return openingTag + pPr + runs(for: value, format: format) + "</w:p>"
    }

    /// Rewrites the carried document.xml for each raw-channel slot. Import
    /// re-applies every designation guard (stale directive, duplicate,
    /// non-paragraph carrier, missing binding → loud failure) and, when any
    /// substitution happened, verifies the resulting part is well-formed XML
    /// before letting it into the log. Values equal to the paragraph's
    /// current text leave the XML untouched (identity shortcut).
    static func apply(_ log: OperationLog,
                      rawSlots: [String: String],
                      bindings: [String: String]) throws -> OperationLog {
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
                for paraId in rawSlots.keys.sorted() {
                    if case .unique(let span) = locate(paraId: paraId, in: xml) {
                        spans.append((paraId, rawSlots[paraId]!, span))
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
                for paraId in rawSlots.keys.sorted() {
                    let name = rawSlots[paraId]!
                    guard let value = bindings[name] else {
                        throw TranscodeError.rawSlotExecutionFailure(
                            name: name,
                            reason: "no call-site binding for slot '\(name)' (paraId \(paraId))")
                    }
                    switch locate(paraId: paraId, in: xml) {
                    case .unique(let span):
                        if paragraphText(in: span, xml: xml) == value { continue }
                        let replacement = try substituted(
                            span: span, xml: xml, value: value, slotName: name)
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
                    guard parser.parse() else {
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
                            name: rawSlots.keys.sorted().first.flatMap { rawSlots[$0] } ?? "?",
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
            let name = rawSlots.keys.sorted().first.flatMap { rawSlots[$0] } ?? "?"
            throw TranscodeError.rawSlotExecutionFailure(
                name: name,
                reason: "script declares // @slot-raw directives but carries no word/document.xml part")
        }
        return rebuilt
    }

    // MARK: - tag scanning internals

    private struct TagScan {
        /// Index just past the closing `>`.
        let end: String.Index
        /// Index of the `>` itself.
        let gtIndex: String.Index
        /// Start of the attribute region (just past the tag name).
        let attrStart: String.Index
        let selfClosing: Bool
    }

    /// Reads an element name starting at `start` (first char after `<` or
    /// `</`): letters/digits/`:`/`_`/`-`/`.` per XML Name (ASCII subset —
    /// OOXML names are ASCII).
    private static func tagName(in xml: String, from start: String.Index) -> Substring {
        var j = start
        while j < xml.endIndex {
            let c = xml[j]
            if c == " " || c == "\t" || c == "\n" || c == "\r" || c == ">" || c == "/" { break }
            j = xml.index(after: j)
        }
        return xml[start..<j]
    }

    /// Scans an opening tag starting at its `<`, quote-aware, so `>` inside a
    /// quoted attribute value never terminates the tag.
    private static func scanTag(in xml: String, from lt: String.Index) -> TagScan? {
        let nameStart = xml.index(after: lt)
        let name = tagName(in: xml, from: nameStart)
        var j = xml.index(nameStart, offsetBy: name.count, limitedBy: xml.endIndex) ?? xml.endIndex
        let attrStart = j
        var quote: Character? = nil
        var lastNonQuoteChar: Character = " "
        while j < xml.endIndex {
            let c = xml[j]
            if let q = quote {
                if c == q { quote = nil }
            } else if c == "\"" || c == "'" {
                quote = c
            } else if c == ">" {
                let selfClosing = lastNonQuoteChar == "/"
                return TagScan(end: xml.index(after: j), gtIndex: j,
                               attrStart: attrStart, selfClosing: selfClosing)
            }
            if quote == nil { lastNonQuoteChar = c }
            j = xml.index(after: j)
        }
        return nil
    }

    /// The value of an attribute inside an opening tag's attribute region:
    /// the name must be preceded by whitespace and followed by (optional
    /// whitespace) `=` (optional whitespace) quoted value. Quote-aware so a
    /// VALUE containing the attribute-name text never matches.
    private static func attributeValue(named attrName: String, inTag attrs: Substring) -> String? {
        var j = attrs.startIndex
        while j < attrs.endIndex {
            // Skip whitespace.
            while j < attrs.endIndex, isXMLWhitespace(attrs[j]) { j = attrs.index(after: j) }
            guard j < attrs.endIndex, attrs[j] != "/" else { return nil }
            // Read attribute name.
            let nameStart = j
            while j < attrs.endIndex, !isXMLWhitespace(attrs[j]), attrs[j] != "=" {
                j = attrs.index(after: j)
            }
            let name = attrs[nameStart..<j]
            // Skip whitespace, expect '='.
            while j < attrs.endIndex, isXMLWhitespace(attrs[j]) { j = attrs.index(after: j) }
            guard j < attrs.endIndex, attrs[j] == "=" else { continue }
            j = attrs.index(after: j)
            while j < attrs.endIndex, isXMLWhitespace(attrs[j]) { j = attrs.index(after: j) }
            guard j < attrs.endIndex, attrs[j] == "\"" || attrs[j] == "'" else { return nil }
            let q = attrs[j]
            let valueStart = attrs.index(after: j)
            guard let valueEnd = attrs[valueStart...].firstIndex(of: q) else { return nil }
            if name == attrName[...] {
                return String(attrs[valueStart..<valueEnd])
            }
            j = attrs.index(after: valueEnd)
        }
        return nil
    }

    private static func isXMLWhitespace(_ c: Character) -> Bool {
        c == " " || c == "\t" || c == "\n" || c == "\r"
    }

    private static func skipPast(_ marker: String, from: String.Index, in xml: String) -> String.Index {
        guard let r = xml.range(of: marker, range: from..<xml.endIndex) else { return xml.endIndex }
        return r.upperBound
    }

    // MARK: - fragment internals (operate on a single paragraph's content)

    private static func runBlock(rPr: String, text: String) -> String {
        "<w:r>" + rPr + "<w:t xml:space=\"preserve\">" + escaped(text) + "</w:t></w:r>"
    }

    /// The runs that write `value` in `format`. Three or more U+0020 in a row
    /// that do not start the value are a blank still to be filled in, and
    /// become a run of their own in the template's blank format (macdoc#343);
    /// spaces at the start are an indent. Without a blank format the value is
    /// one run.
    static func runs(for value: String, format: RunFormat) -> String {
        guard let blank = format.blank else { return runBlock(rPr: format.text, text: value) }
        var out = ""
        var text = ""
        // By Unicode scalar: a space followed by a combining mark is one
        // Character that is not a space.
        var spaces = 0
        func endSpaces() {
            guard spaces > 0 else { return }
            let run = String(repeating: " ", count: spaces)
            if spaces >= 3, !(out.isEmpty && text.isEmpty) {
                if !text.isEmpty { out += runBlock(rPr: format.text, text: text) }
                text = ""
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
        if !text.isEmpty || out.isEmpty { out += runBlock(rPr: format.text, text: text) }
        return out
    }

    /// The leading properties block (`<w:pPr>…</w:pPr>`) of the paragraph
    /// content, depth-aware: `w:pPrChange` nests another `w:pPr` inside, so
    /// the close is found by depth counting, never first-match.
    private static func leadingPropertiesBlock(name: String, in content: String) -> String {
        var i = content.startIndex
        // Skip whitespace between the opening tag and the first child.
        while i < content.endIndex, isXMLWhitespace(content[i]) { i = content.index(after: i) }
        guard content[i...].hasPrefix("<\(name)") else { return "" }
        let afterName = content.index(i, offsetBy: name.count + 1)
        guard afterName < content.endIndex else { return "" }
        let next = content[afterName]
        guard next == ">" || next == "/" || isXMLWhitespace(next) else { return "" }
        guard let span = elementSpan(name: name, openingAt: i, in: content) else { return "" }
        return String(content[span])
    }

    /// Depth-aware element span: from the opening `<name…>` at `start` to the
    /// matching `</name>` (or the end of a self-closing tag), counting nested
    /// same-name elements.
    private static func elementSpan(name: String, openingAt start: String.Index,
                                    in content: String) -> Range<String.Index>? {
        guard let firstTag = scanTag(in: content, from: start) else { return nil }
        if firstTag.selfClosing { return start..<firstTag.end }
        var depth = 1
        var i = firstTag.end
        while i < content.endIndex, let lt = content[i...].firstIndex(of: "<") {
            if content[lt...].hasPrefix("<!--") { i = skipPast("-->", from: lt, in: content); continue }
            let after = content.index(after: lt)
            guard after < content.endIndex else { return nil }
            if content[after] == "/" {
                let nameStart = content.index(after: after)
                if content[nameStart...].hasPrefix("\(name)>") {
                    depth -= 1
                    let closeEnd = content.index(nameStart, offsetBy: name.count + 1)
                    if depth == 0 { return start..<closeEnd }
                    i = closeEnd
                    continue
                }
                guard let gt = content[after...].firstIndex(of: ">") else { return nil }
                i = content.index(after: gt)
                continue
            }
            let tagNameHere = tagName(in: content, from: after)
            guard let tag = scanTag(in: content, from: lt) else { return nil }
            if tagNameHere == name[...], !tag.selfClosing { depth += 1 }
            i = tag.end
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
        /// spaces, or of `_`: its underline is the look of the blank, not of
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
            self.init(text: visible.rPr, blank: Self.longest(underlined)?.rPr)
        }

        private static func longest(_ runs: [TextRun]) -> TextRun? {
            // `max(by:)` returns the last of equal elements; ties go to the first.
            runs.reduce(nil) { best, run in
                guard let best, run.text.count <= best.text.count else { return run }
                return best
            }
        }

        private static func isBlank(_ text: String) -> Bool {
            text.allSatisfy { $0.isWhitespace || $0 == "_" }
        }
    }

    /// Every run anywhere inside the paragraph content, in document order.
    /// Runs nested in inline wrappers (`w:hyperlink`, `w:sdt`, `w:fldSimple`)
    /// count — an official form's only formatted run often lives there (verify
    /// round 2 N2). Span boundaries are depth-aware (`w:rPrChange` nests
    /// `w:rPr`).
    static func textRuns(in content: String) -> [TextRun] {
        var found: [TextRun] = []
        var i = content.startIndex
        while i < content.endIndex, let open = content.range(of: "<w:r", range: i..<content.endIndex) {
            i = open.upperBound
            guard open.upperBound < content.endIndex else { break }
            let next = content[open.upperBound]
            guard next == ">" || next == " " else { continue }
            guard let tag = scanTag(in: content, from: open.lowerBound) else { break }
            if tag.selfClosing { i = tag.end; continue }
            guard let runSpan = elementSpan(name: "w:r", openingAt: open.lowerBound, in: content) else { break }
            var rPr = ""
            var k = tag.end
            while k < runSpan.upperBound, isXMLWhitespace(content[k]) {
                k = content.index(after: k)
            }
            if content[k...].hasPrefix("<w:rPr"),
               let rPrSpan = elementSpan(name: "w:rPr", openingAt: k, in: content),
               rPrSpan.upperBound <= runSpan.upperBound {
                rPr = String(content[rPrSpan])
            }
            found.append(TextRun(range: runSpan,
                                 text: collectTextElements(in: String(content[runSpan])),
                                 rPr: rPr))
            i = runSpan.upperBound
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
                  let value = attributeValue(named: "w:val", inTag: rPr[tag.attrStart..<tag.gtIndex])
            else { return false }
            return value != "none"
        }
    }

    /// The direct child elements of the element that starts `fragment`, in
    /// document order.
    private static func childElements(
        of fragment: String
    ) -> [(name: String, range: Range<String.Index>)] {
        guard !fragment.isEmpty, let outer = scanTag(in: fragment, from: fragment.startIndex),
              !outer.selfClosing else { return [] }
        var children: [(name: String, range: Range<String.Index>)] = []
        var i = outer.end
        while i < fragment.endIndex, let lt = fragment[i...].firstIndex(of: "<") {
            if fragment[lt...].hasPrefix("<!--") { i = skipPast("-->", from: lt, in: fragment); continue }
            let after = fragment.index(after: lt)
            guard after < fragment.endIndex, fragment[after] != "/" else { break }   // the closing tag
            let name = String(tagName(in: fragment, from: after))
            guard let span = elementSpan(name: name, openingAt: lt, in: fragment) else { break }
            children.append((name, span))
            i = span.upperBound
        }
        return children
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
        if rPr.hasSuffix("/>") { return "" }   // `<w:rPr/>`: nothing to inherit
        for element in ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"] {
            rPr = removingElements(named: element, from: rPr)
        }
        return rPr == "<w:rPr></w:rPr>" ? "" : rPr
    }

    /// Every `<name …/>` or `<name …>…</name>` element removed from `xml`
    /// (depth-aware, quote-aware via `elementSpan`).
    private static func removingElements(named name: String, from xml: String) -> String {
        var out = xml
        var search = out.startIndex
        while let open = out.range(of: "<\(name)", range: search..<out.endIndex) {
            guard open.upperBound < out.endIndex else { break }
            let next = out[open.upperBound]
            guard next == ">" || next == "/" || isXMLWhitespace(next),
                  let span = elementSpan(name: name, openingAt: open.lowerBound, in: out) else {
                search = open.upperBound; continue
            }
            let offset = out.distance(from: out.startIndex, to: span.lowerBound)
            out.removeSubrange(span)
            search = out.index(out.startIndex, offsetBy: offset)
        }
        return out
    }

    /// Concatenated, unescaped `<w:t>` content of a fragment. `<w:t` matched
    /// strictly (next char `>` or space).
    private static func collectTextElements(in fragment: String) -> String {
        var out = ""
        var search = fragment.startIndex
        while let open = fragment.range(of: "<w:t", range: search..<fragment.endIndex) {
            search = open.upperBound
            guard open.upperBound < fragment.endIndex else { break }
            let next = fragment[open.upperBound]
            guard next == ">" || next == " " else { continue }
            guard let tagEnd = fragment[open.upperBound...].firstIndex(of: ">") else { break }
            if fragment[fragment.index(before: tagEnd)] == "/" {
                search = fragment.index(after: tagEnd); continue
            }
            let contentStart = fragment.index(after: tagEnd)
            guard let close = fragment.range(of: "</w:t>", range: contentStart..<fragment.endIndex) else { break }
            out += xmlUnescape(String(fragment[contentStart..<close.lowerBound]))
            search = close.upperBound
        }
        return out
    }

    // MARK: - escaping

    /// Refuses a slot value that one paragraph's text cannot hold: a line
    /// break or a tab (macdoc#325), and the characters XML 1.0 forbids (they
    /// cannot be represented in a well-formed part, even escaped).
    static func requireWritable(_ value: String, slotName: String) throws {
        if let problem = SlotValue.problem(in: value) {
            throw TranscodeError.rawSlotExecutionFailure(name: slotName, reason: problem)
        }
        for scalar in value.unicodeScalars {
            let v = scalar.value
            let legal = (v >= 0x20 && v <= 0xD7FF)
                || (v >= 0xE000 && v <= 0xFFFD)
                || (v >= 0x10000 && v <= 0x10FFFF)
            guard legal else {
                throw TranscodeError.rawSlotExecutionFailure(
                    name: slotName,
                    reason: "value contains a character forbidden by XML 1.0 (U+\(String(v, radix: 16, uppercase: true)))")
            }
        }
    }

    /// Escapes text for text-node position.
    private static func escaped(_ text: String) -> String {
        text.replacingOccurrences(of: "&", with: "&amp;")
            .replacingOccurrences(of: "<", with: "&lt;")
            .replacingOccurrences(of: ">", with: "&gt;")
    }

    /// Single-pass entity decoding: the five named entities plus numeric
    /// character references (`&#dd;` / `&#xhh;`). A decoded `&` is never
    /// re-scanned, so `&amp;#65;` correctly yields the literal `&#65;`.
    private static func xmlUnescape(_ s: String) -> String {
        guard s.contains("&") else { return s }
        var out = ""
        var i = s.startIndex
        while i < s.endIndex {
            let c = s[i]
            guard c == "&" else { out.append(c); i = s.index(after: i); continue }
            guard let semi = s[i...].firstIndex(of: ";") else { out.append(c); i = s.index(after: i); continue }
            let entity = s[s.index(after: i)..<semi]
            var decoded: String? = nil
            switch entity {
            case "amp": decoded = "&"
            case "lt": decoded = "<"
            case "gt": decoded = ">"
            case "quot": decoded = "\""
            case "apos": decoded = "'"
            default:
                if entity.hasPrefix("#x") || entity.hasPrefix("#X") {
                    if let v = UInt32(entity.dropFirst(2), radix: 16), let sc = Unicode.Scalar(v) {
                        decoded = String(Character(sc))
                    }
                } else if entity.hasPrefix("#") {
                    if let v = UInt32(entity.dropFirst()), let sc = Unicode.Scalar(v) {
                        decoded = String(Character(sc))
                    }
                }
            }
            if let d = decoded {
                out += d
                i = s.index(after: semi)
            } else {
                out.append(c)
                i = s.index(after: i)
            }
        }
        return out
    }
}
