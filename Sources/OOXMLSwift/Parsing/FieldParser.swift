import Foundation

// MARK: - FieldParser (v0.10.0)
//
// Read-side inverse of `FieldCode.toFieldXML()`. Given a `Paragraph`, walks
// its runs looking for `<w:fldChar>` begin/separate/end spans (inside
// `Run.rawXML`) and parses the instrText into typed `FieldCode` values.
//
// The emit side produces a 5-run structure:
//   <w:r><w:fldChar w:fldCharType="begin"/></w:r>
//   <w:r><w:instrText xml:space="preserve"> SEQ Figure ... </w:instrText></w:r>
//   <w:r><w:fldChar w:fldCharType="separate"/></w:r>
//   <w:r><w:t>cached</w:t></w:r>
//   <w:r><w:fldChar w:fldCharType="end"/></w:r>
//
// Per v2.0.0 convention, che-word-mcp writes this entire 5-run block into a
// single `Run.rawXML`. FieldParser accepts both forms:
//   (a) the 5 runs as 5 separate elements in `paragraph.runs`, OR
//   (b) one run whose `rawXML` contains the full 5-run block.
//
// PsychQuant/ooxml-swift#26: the same scan also covers the runs of a
// `<w:hyperlink>` and of an `<mc:AlternateContent>` fallback, `<w:fldSimple>`
// and inline content controls; `ParsedField.location` tells them apart.

/// Value layer for a parsed field — one case per recognized `FieldCode` type
/// plus `.unknown` for graceful fallback.
public enum ParsedFieldValue {
    case sequence(SequenceField)
    case styleRef(StyleRefField)
    case reference(ReferenceField)
    /// Fallback for field grammars that no registered parser recognized.
    /// Preserves the raw instrText so round-trip `toFieldXML()` reemits it intact.
    case unknown(instrText: String)
}

extension ParsedFieldValue: Equatable {
    public static func == (lhs: ParsedFieldValue, rhs: ParsedFieldValue) -> Bool {
        switch (lhs, rhs) {
        case let (.sequence(a), .sequence(b)):
            return a.identifier == b.identifier && a.format == b.format
                && a.resetLevel == b.resetLevel && a.hideResult == b.hideResult
        case let (.styleRef(a), .styleRef(b)):
            return a.headingLevel == b.headingLevel
                && a.suppressNonDelimiter == b.suppressNonDelimiter
                && a.insertPositionBeforeRef == b.insertPositionBeforeRef
        case let (.reference(a), .reference(b)):
            return a.type == b.type && a.bookmarkName == b.bookmarkName
                && a.includeAboveBelow == b.includeAboveBelow
                && a.createHyperlink == b.createHyperlink
        case let (.unknown(a), .unknown(b)):
            return a == b
        default:
            return false
        }
    }
}

/// Where in its paragraph a parsed field lives (PsychQuant/ooxml-swift#26).
///
/// A field's runs are not always direct children of `<w:p>`. The run indices
/// of a `ParsedField` are relative to the run array its location names, so a
/// caller that rewrites runs MUST check the location first: only
/// `.paragraphRun` indices point into `Paragraph.runs`.
public enum ParsedFieldLocation: Equatable {
    /// Direct `<w:r>` children of the paragraph. Run indices point into
    /// `Paragraph.runs`.
    case paragraphRun
    /// Runs inside `<w:hyperlink>`. Run indices point into
    /// `Paragraph.hyperlinks[hyperlinkIndex].runs`.
    case hyperlinkRun(hyperlinkIndex: Int)
    /// A `<w:fldSimple>`: `Paragraph.fieldSimples[index]`. The field has no
    /// `fldChar` runs, so `startRunIdx` and `endRunIdx` are `-1`;
    /// `cachedResultRunIdx` points into `fieldSimples[index].runs` (the
    /// rendered result), `nil` when no run there carries text.
    case fieldSimple(index: Int)
    /// Runs inside the `<mc:Fallback>` of an `<mc:AlternateContent>`. Run
    /// indices point into
    /// `Paragraph.alternateContents[alternateContentIndex].fallbackRuns`.
    /// `<mc:Choice>` is not parsed: it renders the same content, and
    /// reporting both branches would count one field twice.
    case alternateContentFallbackRun(alternateContentIndex: Int)
    /// Inside the inline content control `Paragraph.contentControls[index]`,
    /// or inside a content control nested in it. The content is stored as an
    /// XML string, not as runs, so `startRunIdx` and `endRunIdx` are `-1` and
    /// `cachedResultRunIdx` is `nil`.
    case contentControl(index: Int)
}

/// One recognized field span inside a paragraph, with run-index location info
/// so CRUD tools can modify specific runs.
public struct ParsedField: Equatable {
    public static func == (lhs: ParsedField, rhs: ParsedField) -> Bool {
        lhs.startRunIdx == rhs.startRunIdx
            && lhs.endRunIdx == rhs.endRunIdx
            && lhs.cachedResultRunIdx == rhs.cachedResultRunIdx
            && lhs.instrText == rhs.instrText
            && lhs.field == rhs.field
            && lhs.location == rhs.location
    }

    /// Index of the run containing `<w:fldChar fldCharType="begin">`, in the
    /// run array named by `location` (`-1` where the location has none).
    public let startRunIdx: Int
    /// Index of the run containing `<w:fldChar fldCharType="end">`, in the
    /// run array named by `location` (`-1` where the location has none).
    public let endRunIdx: Int
    /// Index of the run containing `<w:t>cached</w:t>` between separate and
    /// end, in the run array named by `location`.
    /// May be `nil` if the field has no cached result run.
    public let cachedResultRunIdx: Int?
    /// Raw instrText string (without the enclosing `<w:instrText>` tags).
    public let instrText: String
    /// Parsed field value, dispatched from instrText.
    public let field: ParsedFieldValue
    /// Which part of the paragraph holds this field, and therefore which run
    /// array the three indices above refer to.
    public let location: ParsedFieldLocation

    public init(
        startRunIdx: Int,
        endRunIdx: Int,
        cachedResultRunIdx: Int?,
        instrText: String,
        field: ParsedFieldValue,
        location: ParsedFieldLocation = .paragraphRun
    ) {
        self.startRunIdx = startRunIdx
        self.endRunIdx = endRunIdx
        self.cachedResultRunIdx = cachedResultRunIdx
        self.instrText = instrText
        self.field = field
        self.location = location
    }
}

public enum FieldParser {

    /// Parse all field spans in the given paragraph. Returns one
    /// `ParsedField` per recognized field. Unknown field types produce
    /// `.unknown(instrText:)` cases — callers never lose data.
    ///
    /// Besides the paragraph's direct runs, fields are reported from the four
    /// places a field's runs can sit one level down (PsychQuant/ooxml-swift#26):
    /// `<w:hyperlink>` runs, `<w:fldSimple>`, the `<mc:Fallback>` runs of
    /// `<mc:AlternateContent>` and inline content controls (`<w:sdt>`).
    /// `ParsedField.location` says which; the run indices of a field are
    /// relative to that location's run array (see `ParsedFieldLocation`).
    ///
    /// Order, two cases. In both, the direct-run fields are found by walking
    /// `Paragraph.runs` in array order.
    /// - The paragraph has no hyperlink, no `fldSimple`, no AlternateContent
    ///   and no inline content control: the direct-run fields are returned
    ///   as found, in `Paragraph.runs` array order (the pre-#26 result).
    ///   `DocxReader` appends runs in source order, so for a paragraph as
    ///   read this is also the order `Paragraph.toXML()` emits. The two can
    ///   differ once a caller inserts or moves runs: the writer emits a run
    ///   that has no source position after the positioned ones, wherever it
    ///   sits in the array.
    /// - The paragraph has at least one of those four containers, with or
    ///   without a field in it: the order `Paragraph.toXML()` emits the
    ///   children. Children the reader gave a source position come first, by
    ///   position; children built through the API (no position) follow. A
    ///   direct-run field sits where its `begin` run does. Fields inside one
    ///   container keep their order in it. One exception: children of
    ///   different kinds that share one position (the reader never produces
    ///   that) are not guaranteed to come in the writer's order.
    ///
    /// Two-phase scan of each run array (PsychQuant/che-word-mcp#271):
    /// - **Phase 1 (baked form)**: scan runs whose rawXML contains BOTH
    ///   `"fldChar"` AND `"instrText"` — this is the v2.0.0 convention where
    ///   `wrapCaptionSequenceFields` and `Field.toFieldXML()` produce a single
    ///   `Run.rawXML` carrying all 5 fldChar elements as nested `<w:r>` blocks.
    /// - **Phase 2 (canonical 5-run form)**: if Phase 1 finds nothing, walk the
    ///   runs as a state machine looking for the disk/native-Word emission form
    ///   where each fldChar element lives in its own `<w:r>`. DocxReader
    ///   produces this form when re-reading any docx (including our own
    ///   `wrapCaptionSequenceFields` output after Writer→Reader roundtrip).
    public static func parse(paragraph: Paragraph) -> [ParsedField] {
        let runs = paragraph.runs
        let directFields = parseRuns(runs, location: .paragraphRun)

        // Nothing but direct runs: the common case, and the pre-#26 result.
        if paragraph.hyperlinks.isEmpty, paragraph.fieldSimples.isEmpty,
           paragraph.alternateContents.isEmpty, paragraph.contentControls.isEmpty {
            return directFields
        }

        // One entry per paragraph child that holds fields, with the child's
        // source position. A direct-run field sits where its begin run does.
        typealias Surface = (position: Int?, fields: [ParsedField])
        let directSurfaces: [Surface] = directFields.map { field in
            (runs.indices.contains(field.startRunIdx) ? runs[field.startRunIdx].position : nil, [field])
        }
        let controlSurfaces: [Surface] = paragraph.contentControls.enumerated().map { index, control in
            (control.position, parseContentControl(control, location: .contentControl(index: index)))
        }

        // Children without a source position are emitted after the positioned
        // ones, in this fixed order; content controls go ahead of the runs
        // only on the writer's sort-by-position path.
        var surfaces: [Surface] = []
        let controlsFirst = paragraph.hasSourcePositionedChildren
        if controlsFirst { surfaces += controlSurfaces }
        surfaces += directSurfaces
        if !controlsFirst { surfaces += controlSurfaces }
        for (index, hyperlink) in paragraph.hyperlinks.enumerated() {
            surfaces.append((
                hyperlink.position,
                parseRuns(hyperlink.runs, location: .hyperlinkRun(hyperlinkIndex: index))
            ))
        }
        for (index, fieldSimple) in paragraph.fieldSimples.enumerated() {
            surfaces.append((fieldSimple.position, [ParsedField(
                startRunIdx: -1,
                endRunIdx: -1,
                cachedResultRunIdx: fieldSimple.runs.firstIndex(where: { !$0.text.isEmpty }),
                instrText: fieldSimple.instr,
                field: dispatchParse(instrText: fieldSimple.instr),
                location: .fieldSimple(index: index)
            )]))
        }
        for (index, alternateContent) in paragraph.alternateContents.enumerated() {
            surfaces.append((
                alternateContent.position,
                parseRuns(
                    alternateContent.fallbackRuns,
                    location: .alternateContentFallbackRun(alternateContentIndex: index)
                )
            ))
        }

        // Positioned children by position, the rest after them; ties keep the
        // order above (the offset makes the sort stable).
        func sortKey(_ position: Int?) -> Int {
            guard let position, position > 0 else { return Int.max }
            return position
        }
        return surfaces.enumerated()
            .filter { !$0.element.fields.isEmpty }
            .sorted { lhs, rhs in
                let (l, r) = (sortKey(lhs.element.position), sortKey(rhs.element.position))
                return l != r ? l < r : lhs.offset < rhs.offset
            }
            .flatMap { $0.element.fields }
    }

    /// Fields of one run array — the paragraph's own runs, or the runs of a
    /// hyperlink / AlternateContent fallback. Indices in the result are
    /// relative to `runs`.
    private static func parseRuns(_ runs: [Run], location: ParsedFieldLocation) -> [ParsedField] {
        var result: [ParsedField] = []

        for (runIdx, run) in runs.enumerated() {
            guard let rawXML = run.rawXML else { continue }
            // Phase 1 marker: BOTH fldChar AND instrText in the same rawXML
            // means this run carries a baked-form 5-run block.
            guard rawXML.contains("fldChar"), rawXML.contains("instrText") else { continue }

            let fields = parseFieldsInRawXML(rawXML, atRunIdx: runIdx, location: location)
            result.append(contentsOf: fields)
        }

        // Phase 2: canonical form fallback when Phase 1 found nothing.
        // (Mixed forms — some baked, some canonical — are not supported because
        // they would require the canonical scanner to skip ranges already
        // claimed by Phase 1. No real-world producer mixes the two in a single
        // run array; documenting the assumption is sufficient.)
        if result.isEmpty {
            result.append(contentsOf: parseFiveRunSpan(runs: runs, location: location))
        }

        return result
    }

    /// Fields inside an inline content control: its content is stored as an
    /// XML string, scanned by `parseFieldsInContentControlXML`. Fields of
    /// nested content controls follow the control's own (the model does not
    /// keep their order relative to the surrounding content) and report the
    /// same top-level `location`.
    private static func parseContentControl(
        _ control: ContentControl,
        location: ParsedFieldLocation
    ) -> [ParsedField] {
        var result: [ParsedField] = []
        if control.content.contains("instrText") {
            result = parseFieldsInContentControlXML(control.content, location: location)
        }
        for child in control.children {
            result.append(contentsOf: parseContentControl(child, location: location))
        }
        return result
    }

    /// `<w:instrText …>…</w:instrText>`; capture group 1 is the instruction
    /// text. The opening tag is the element name followed by `>` or by
    /// whitespace and attributes, and it must not end in `/>`: a self-closing
    /// `<w:instrText/>` holds no text, and a longer name (`<w:instrTextFoo>`)
    /// is another element. The earlier `<w:instrText[^>]*>` opened a match on
    /// both and then ran on to the next `</w:instrText>`, taking everything
    /// in between as the instruction.
    private static let instrTextElementPattern = #"<w:instrText(?:\s[^>]*)?(?<!/)>(.*?)</w:instrText>"#

    /// Fields in the content of an inline content control. The content is
    /// the control's runs as one XML string and, unlike a baked run, it can
    /// come straight from a source file, where one instruction can be split
    /// over several `<w:instrText>` runs. So the pieces are grouped per field:
    /// - every `<w:instrText>` between a `fldCharType="begin"` and its
    ///   matching `"end"` belongs to that field; the pieces are joined in
    ///   order into one instruction. A field nested in that span is a field
    ///   of its own, and its pieces do not join the outer instruction.
    /// - a `<w:instrText>` that no such span encloses is reported by itself,
    ///   one result per element (the baked-run rule). That includes the
    ///   pieces after a `begin` whose `end` is not in this content.
    ///
    /// Results are in document order; a grouped field sits where its `begin`
    /// does. There are no runs to index: `-1` / `-1` / `nil`.
    private static func parseFieldsInContentControlXML(
        _ xml: String,
        location: ParsedFieldLocation
    ) -> [ParsedField] {
        fieldsInXML(xml).map { field in
            ParsedField(
                startRunIdx: -1,
                endRunIdx: -1,
                cachedResultRunIdx: nil,
                instrText: field.instrText,
                field: dispatchParse(instrText: field.instrText),
                location: location
            )
        }
    }

    /// One field of an XML string, see `parseFieldsInContentControlXML`.
    private struct XMLField {
        /// Where it is reported, in UTF-16 units.
        var offset: Int
        var instrText: String
        /// The text of each `<w:t>` between its `separate` and its `end`, a
        /// nested field's own left out.
        var results: [NSRange] = []
    }

    /// The text `escaped` stands for in XML.
    private static func plainText(_ escaped: Substring) -> String {
        guard escaped.contains("&") else { return String(escaped) }
        let tree = try? XmlTreeReader.parse(Data("<x>\(escaped)</x>".utf8))
        return tree?.root.children.map(\.textContent).joined() ?? String(escaped)
    }

    /// The SEQ fields in raw XML: their names and instructions. `simpleOnly`
    /// leaves out the ones made of `w:fldChar`.
    static func sequences(inXML xml: String, simpleOnly: Bool = false) -> [(identifier: String, instrText: String)] {
        guard xml.contains("SEQ") else { return [] }
        let all = NSRange(xml.startIndex..., in: xml)
        let simple = simpleFieldPattern.matches(in: xml, options: [], range: all).compactMap { match in
            Range(match.range(at: 1), in: xml).map { plainText(xml[$0]) }
        }
        let instructions: [String] = (simpleOnly ? [] : fieldsInXML(xml).map(\.instrText)) + simple
        return instructions.compactMap { instruction in
            guard case .sequence(let sequence) = dispatchParse(instrText: instruction) else { return nil }
            return (sequence.identifier, instruction)
        }
    }

    /// Group 1: the instruction of a `<w:fldSimple>`.
    private static let simpleFieldPattern = try! NSRegularExpression(
        pattern: #"<w:fldSimple\s[^>]*?\bw:instr="([^"]*)""#)

    private static func fieldsInXML(_ xml: String) -> [XMLField] {
        // Group 1: the kind of a `<w:fldChar>`. Group 2: the text of one
        // `<w:instrText>` element. Group 3: the text of one `<w:t>`.
        let tokenPattern = #"<w:fldChar\s[^>]*?fldCharType="(begin|separate|end)"|"# + instrTextElementPattern
            + #"|<w:t(?:\s[^>]*)?(?<!/)>([^<]*)</w:t>"#
        guard let regex = try? NSRegularExpression(pattern: tokenPattern, options: [.dotMatchesLineSeparators]) else {
            return []
        }

        struct Span {
            var offset: Int
            var pieces: [XMLField] = []
            var isSeparated = false
            var results: [NSRange] = []
        }
        var found: [XMLField] = []
        // Fields begun and not yet ended, innermost last.
        var open: [Span] = []

        for match in regex.matches(in: xml, options: [], range: NSRange(xml.startIndex..., in: xml)) {
            if let kindRange = Range(match.range(at: 1), in: xml) {
                switch xml[kindRange] {
                case "begin":
                    open.append(Span(offset: match.range.location))
                case "separate":
                    if !open.isEmpty { open[open.count - 1].isSeparated = true }
                default:
                    if let span = open.popLast(), !span.pieces.isEmpty {
                        found.append(XMLField(
                            offset: span.offset,
                            instrText: span.pieces.map(\.instrText).joined(),
                            results: span.results))
                    }
                }
            } else if let textRange = Range(match.range(at: 2), in: xml) {
                let piece = XMLField(offset: match.range.location, instrText: plainText(xml[textRange]))
                if open.isEmpty {
                    found.append(piece)
                } else {
                    open[open.count - 1].pieces.append(piece)
                }
            } else if let span = open.last, span.isSeparated {
                open[open.count - 1].results.append(match.range(at: 3))
            }
        }
        // A `begin` with no `end` here is not a span: one result per piece.
        for span in open {
            found.append(contentsOf: span.pieces)
        }
        return found.sorted { $0.offset < $1.offset }
    }

    // MARK: Writing results (for `WordDocument.updateAllFields`, #26)

    /// `xml` with new results for the fields that `results` names by their
    /// place in the order the parser reports them. A result split over several
    /// `<w:t>` goes into the first one. `failed` names the fields without a
    /// result text to replace.
    private static func xml(
        _ xml: String, settingResults results: [Int: String]
    ) -> (xml: String, failed: [Int]) {
        let fields = fieldsInXML(xml)
        var edits: [(range: NSRange, text: String)] = []
        var failed: [Int] = []
        for (ordinal, text) in results {
            guard fields.indices.contains(ordinal), !fields[ordinal].results.isEmpty else {
                failed.append(ordinal)
                continue
            }
            for (index, range) in fields[ordinal].results.enumerated() {
                edits.append((range, index == 0 ? text.xmlEscaped(.text) : ""))
            }
        }
        var rewritten = xml
        for edit in edits.sorted(by: { $0.range.location > $1.range.location }) {
            guard let range = Range(edit.range, in: rewritten) else { return (xml, Array(results.keys)) }
            rewritten.replaceSubrange(range, with: edit.text)
        }
        return (rewritten, failed.sorted())
    }

    /// Set results in an inline content control and the controls nested in
    /// it. `results` is keyed by the place of a field among those reported
    /// for the control; `ordinal` counts them along, in the same order as
    /// `parseContentControl`. Returns the keys that could not be written.
    static func setResults(
        _ results: [Int: String], in control: inout ContentControl, ordinal: inout Int
    ) -> [Int] {
        var failed: [Int] = []
        if control.content.contains("instrText") {
            let first = ordinal
            ordinal += fieldsInXML(control.content).count
            let own = results.filter { (first..<ordinal).contains($0.key) }
            let rewritten = xml(control.content, settingResults: Dictionary(
                uniqueKeysWithValues: own.map { ($0.key - first, $0.value) }))
            failed += rewritten.failed.map { $0 + first }
            if rewritten.xml != control.content {
                // Nested controls stay where they stand in the content.
                let order = control.contentOrder.flatMap { $0.describes(control) ? $0 : nil }
                control.content = rewritten.xml
                control.contentOrder = order?.following(rewritten.xml)
            }
        }
        for index in control.children.indices {
            failed += setResults(results, in: &control.children[index], ordinal: &ordinal)
        }
        return failed
    }

    /// The raw XML of an `mc:AlternateContent` with new results in its
    /// fallback, and in its choices where those hold the same fields: the
    /// choice is what Word shows. `instructions` are those reported for the
    /// typed fallback runs. `nil` when the raw fallback does not match them;
    /// `failed` names the fields without a result there.
    static func alternateContentXML(
        _ rawXML: String, instructions: [String], settingResults results: [Int: String]
    ) -> (xml: String, failed: [Int])? {
        guard let fallback = rawXML.range(of: "<mc:Fallback") else { return nil }
        let before = String(rawXML[..<fallback.lowerBound])
        let inside = String(rawXML[fallback.lowerBound...])
        guard fieldsInXML(inside).map(\.instrText) == instructions else { return nil }
        let newInside = xml(inside, settingResults: results)
        // Each choice by itself; what stands outside them holds no fields.
        var newBefore = ""
        for (index, part) in before.components(separatedBy: "<mc:Choice").enumerated() {
            let sameFields = fieldsInXML(part).map(\.instrText) == instructions
            newBefore += (index == 0 ? "" : "<mc:Choice")
                + (sameFields ? xml(part, settingResults: results).xml : part)
        }
        return (newBefore + newInside.xml, newInside.failed)
    }

    /// Phase-2 walker: detect SEQ fields emitted as 5 separate `<w:r>` runs
    /// (begin / instrText / separate / cachedValue / end). State machine
    /// resets on out-of-order patterns to be robust against malformed
    /// paragraphs. A truncated span that reaches paragraph end without a
    /// closing `fldCharType="end"` is discarded and emits no `ParsedField`.
    private static func parseFiveRunSpan(runs: [Run], location: ParsedFieldLocation) -> [ParsedField] {
        // State of an in-progress field span as we walk the runs.
        struct InProgress {
            var beginRunIdx: Int
            var instrText: String?
            var separateRunIdx: Int?
            var cachedRunIdx: Int?
        }

        var result: [ParsedField] = []
        var current: InProgress?

        // Reusable instrText extractor: matches `<w:instrText[ ...]>...</w:instrText>`
        // anywhere in the run's rawXML and returns the inner content. A
        // self-closing `<w:instrText/>` is not a match (see the pattern).
        let instrTextRegex = try? NSRegularExpression(
            pattern: instrTextElementPattern,
            options: [.dotMatchesLineSeparators]
        )

        func extractInstrText(in fragment: String) -> String? {
            guard let regex = instrTextRegex else { return nil }
            let nsRange = NSRange(fragment.startIndex..., in: fragment)
            guard let match = regex.firstMatch(in: fragment, options: [], range: nsRange),
                  match.numberOfRanges >= 2,
                  let innerRange = Range(match.range(at: 1), in: fragment) else { return nil }
            return plainText(fragment[innerRange])
        }

        struct RunSignals {
            var hasFldCharBegin = false
            var hasFldCharSeparate = false
            var hasFldCharEnd = false
            var hasInstrText = false
            var hasText = false
            var instrText: String?
        }

        // Probe a single run for fldChar/instrText fragments. DocxReader stores
        // unrecognized run children (including `<w:fldChar>` and
        // `<w:instrText>`) in `Run.rawElements` (NOT `Run.rawXML`). Native-Word
        // 5-run paragraphs constructed by hand may instead embed the fragment
        // directly in `Run.rawXML`. Scan both surfaces once without joining
        // them into a transient per-run string (#32).
        func scanFragment(_ fragment: String, into signals: inout RunSignals) {
            if !signals.hasFldCharBegin {
                signals.hasFldCharBegin = fragment.contains("fldCharType=\"begin\"")
            }
            if !signals.hasFldCharSeparate {
                signals.hasFldCharSeparate = fragment.contains("fldCharType=\"separate\"")
            }
            if !signals.hasFldCharEnd {
                signals.hasFldCharEnd = fragment.contains("fldCharType=\"end\"")
            }
            if !signals.hasInstrText {
                signals.hasInstrText = fragment.contains("<w:instrText")
            }
            if signals.instrText == nil {
                signals.instrText = extractInstrText(in: fragment)
            }
            if !signals.hasText {
                signals.hasText = fragment.contains("<w:t")
            }
        }

        func scanRun(_ run: Run) -> RunSignals {
            var signals = RunSignals()
            if let rawXML = run.rawXML {
                scanFragment(rawXML, into: &signals)
            }
            if let elems = run.rawElements {
                for elem in elems {
                    scanFragment(elem.xml, into: &signals)
                }
            }
            if !signals.hasText,
               run.rawXML == nil,
               (run.rawElements?.isEmpty ?? true),
               !run.text.isEmpty {
                signals.hasText = true
            }
            return signals
        }

        for (idx, run) in runs.enumerated() {
            let signals = scanRun(run)
            // Caption text runs (only `<w:t>`) carry no fldChar/instrText
            // signal. Treat them as neutral — they neither advance nor reset
            // the in-progress span (caption text interleaved with fldChar runs
            // is normal). But a run with `<w:t>` text right after `separate`
            // IS the cached value, so check that case below.

            // fldChar begin: start (or restart) a span
            if signals.hasFldCharBegin {
                current = InProgress(beginRunIdx: idx, instrText: nil,
                                     separateRunIdx: nil, cachedRunIdx: nil)
                continue
            }

            // instrText: capture content into in-progress span. Word splits an
            // instruction over several runs after an edit in the field code.
            if signals.hasInstrText, var span = current {
                if let extracted = signals.instrText {
                    span.instrText = (span.instrText ?? "") + extracted
                    current = span
                }
                continue
            }

            // fldChar separate: mark separator position
            if signals.hasFldCharSeparate, var span = current {
                span.separateRunIdx = idx
                current = span
                continue
            }

            // First text-bearing run after `separate`: capture cached result
            // run index. Native Word emits the cached value as `<w:t>1</w:t>`
            // in its own run between separate and end. After roundtrip,
            // DocxReader exposes that text via `Run.text` (rawXML is nil for
            // this run because `<w:t>` is in `recognizedRunChildren`).
            if let span = current, span.separateRunIdx != nil, span.cachedRunIdx == nil,
               signals.hasText {
                var updated = span
                updated.cachedRunIdx = idx
                current = updated
                continue
            }

            // fldChar end: emit span and reset
            if signals.hasFldCharEnd, let span = current {
                if let instrText = span.instrText {
                    let parsedValue = dispatchParse(instrText: instrText)
                    result.append(ParsedField(
                        startRunIdx: span.beginRunIdx,
                        endRunIdx: idx,
                        cachedResultRunIdx: span.cachedRunIdx,
                        instrText: instrText,
                        field: parsedValue,
                        location: location
                    ))
                }
                current = nil
                continue
            }
        }

        return result
    }

    /// Extract field spans from a single Run.rawXML containing one or more
    /// embedded 5-run field blocks. All parsed fields report the same runIdx
    /// (they're logically inside that one run).
    private static func parseFieldsInRawXML(
        _ rawXML: String,
        atRunIdx runIdx: Int,
        location: ParsedFieldLocation
    ) -> [ParsedField] {
        var results: [ParsedField] = []

        // Scan for <w:instrText ...>...</w:instrText> occurrences.
        // Each one corresponds to one field span (begin → separate → end).
        guard let regex = try? NSRegularExpression(pattern: instrTextElementPattern, options: [.dotMatchesLineSeparators]) else {
            return []
        }
        let nsRange = NSRange(rawXML.startIndex..., in: rawXML)
        let matches = regex.matches(in: rawXML, options: [], range: nsRange)

        for match in matches {
            guard match.numberOfRanges >= 2,
                  let innerRange = Range(match.range(at: 1), in: rawXML) else { continue }
            let instrText = plainText(rawXML[innerRange])
            let parsedValue = dispatchParse(instrText: instrText)

            // Try to extract cached result from the following <w:t>...</w:t> between
            // this instrText and the next <w:fldChar end> or next field block.
            let cachedResult = extractCachedResult(afterInstrTextRange: match.range(at: 0), in: rawXML)
            _ = cachedResult  // Currently unused — preserved for future round-trip fidelity

            results.append(ParsedField(
                startRunIdx: runIdx,
                endRunIdx: runIdx,
                cachedResultRunIdx: runIdx,  // Same run — rawXML-embedded form
                instrText: instrText,
                field: parsedValue,
                location: location
            ))
        }

        return results
    }

    /// Extract `<w:t>...</w:t>` text between given instrText range and next fldChar end or field.
    private static func extractCachedResult(afterInstrTextRange instrRange: NSRange, in rawXML: String) -> String? {
        let searchStart = instrRange.location + instrRange.length
        guard searchStart < rawXML.count else { return nil }
        let searchNSRange = NSRange(location: searchStart, length: rawXML.count - searchStart)
        let pattern = #"<w:fldChar[^/]*fldCharType="separate"[^/]*/>\s*<w:r[^>]*>\s*<w:t[^>]*>(.*?)</w:t>"#
        guard let regex = try? NSRegularExpression(pattern: pattern, options: [.dotMatchesLineSeparators]) else {
            return nil
        }
        if let match = regex.firstMatch(in: rawXML, options: [], range: searchNSRange),
           match.numberOfRanges >= 2,
           let innerRange = Range(match.range(at: 1), in: rawXML) {
            return String(rawXML[innerRange])
        }
        return nil
    }

    /// Cascading dispatch: try each registered parser in turn, fall back to unknown.
    private static func dispatchParse(instrText: String) -> ParsedFieldValue {
        if let f = SequenceField.parse(instrText: instrText) { return .sequence(f) }
        if let f = StyleRefField.parse(instrText: instrText) { return .styleRef(f) }
        if let f = ReferenceField.parse(instrText: instrText) { return .reference(f) }
        return .unknown(instrText: instrText)
    }
}
