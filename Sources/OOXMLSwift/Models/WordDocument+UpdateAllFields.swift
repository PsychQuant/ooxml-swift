import Foundation

// MARK: - WordDocument.updateAllFields (v0.10.0)
//
// F9-equivalent SEQ counter recomputation across body / headers / footers /
// footnotes / endnotes. Walks every paragraph, runs `FieldParser.parse`, then
// for each `.sequence(SequenceField)` field maintains a per-identifier counter
// (reset at heading boundaries when the SEQ's resetLevel matches the heading
// level). Non-SEQ fields are preserved verbatim.
//
// Return value: dictionary mapping SEQ identifier to final counter value.
// Callers learn which identifiers were updated.

/// A SEQ field that `WordDocument.updateAllFields` could not give its number:
/// the document still shows the old one (#56).
public struct StaleFieldResult: Equatable, Sendable {
    /// The name of the sequence, such as `Figure`.
    public let identifier: String
    /// The instruction of the field, such as `SEQ Figure \\* ARABIC`.
    public let instruction: String
    /// Whether the field was counted. One in XML the library keeps without
    /// reading it is not, so the numbers after it are too low.
    public let isCounted: Bool
    /// What happened, for a log or a person.
    public let message: String

    fileprivate init(_ field: ParsedField, in place: String) {
        if case .sequence(let sequence) = field.field { identifier = sequence.identifier } else { identifier = "" }
        instruction = field.instrText
        isCounted = true
        message = "the number of a SEQ field could not be written into \(place) and may be stale (\(field.instrText))"
    }

    fileprivate init(uncounted identifier: String, _ instruction: String) {
        self.identifier = identifier
        self.instruction = instruction
        isCounted = false
        message = "a SEQ field is in content that is kept as it was read, so it is neither counted nor renumbered (\(instruction))"
    }
}

extension WordDocument {

    /// Recompute SEQ field cached results across the entire document.
    /// Non-SEQ fields (IF, DATE, PAGE, REF, etc.) are preserved verbatim.
    ///
    /// **#42 fix (v0.13.4+)**: only marks `modifiedParts` for containers
    /// where a SEQ field was actually rewritten. Previously we unconditionally
    /// inserted every header/footer/footnote/endnote path, which triggered
    /// overlay-mode re-emission via the typed `Header.toXML()` / `Footer.toXML()`
    /// — those serializers only know about typed `paragraphs[]` and silently
    /// strip VML watermarks, drawings, and any non-paragraph raw XML.
    /// Honest dirty-bit propagation prevents that data loss.
    ///
    /// **Counter scope (v0.13.5+ documentation, #54 sub-finding #8)**: SEQ
    /// counters are global across body / headers / footers / footnotes /
    /// endnotes. Body containing 3 `SEQ Figure` followed by header with 1
    /// `SEQ Figure` will give the header `Figure 4`, not `Figure 1`. This
    /// differs from Word F9 which isolates counters per section. Acceptable
    /// for current callers (document workflow uses distinct identifiers
    /// per running header). If section-isolated counters are needed later,
    /// add an `isolatePerContainer: Bool = false` parameter — out of scope
    /// for this version.
    /// v0.14.0+ (#52): `isolatePerContainer` opt-in flag. When `false`
    /// (default), preserves prior global-counter-sharing behavior. When `true`,
    /// each container family (body / each header / each footer / footnotes
    /// collection / endnotes collection) maintains independent SEQ counter
    /// dicts — body's `Figure 3` does NOT increment header's `Figure` counter.
    /// Returned dict reflects body's final counter state (per spec scenario);
    /// per-container final values are reflected in the SEQ runs' rawXML.
    ///
    /// The full semantics of the flag (what is isolated, what the return value
    /// holds in each mode, how heading resets behave in containers) are written
    /// up in `references/updateAllFields-isolation.md` (#47).
    ///
    /// **Paragraph-level containers (#26)**: a SEQ inside a hyperlink, a
    /// `fldSimple`, an AlternateContent fallback or an inline content control
    /// is counted in document order and rewritten like one whose runs are
    /// direct children of the paragraph. An AlternateContent counts once; its
    /// choices get the same numbers when they hold the same fields. Not
    /// covered: a `fldSimple` inside a hyperlink or a content control; it is
    /// reported to `onStaleResult`.
    ///
    /// **A result that could not be written (#56)**: the document keeps the old
    /// text. `onStaleResult` is called for each such field; without it a warning
    /// goes to standard error.
    @discardableResult
    public mutating func updateAllFields(
        isolatePerContainer: Bool = false, onStaleResult: ((StaleFieldResult) -> Void)? = nil
    ) -> [String: Int] {
        let report = onStaleResult ?? { stale in
            FileHandle.standardError.write(Data("Warning: updateAllFields: \(stale.message)\n".utf8))
        }
        var counters: [String: Int] = [:]
        // heading-reset state: for each level N (1-9), how many times we've
        // seen a heading at that level. When a SEQ with resetLevel=N is
        // encountered, if the recorded heading count differs from the counter
        // set at last reset for that identifier, we reset.
        var lastResetHeadingCount: [String: Int] = [:]  // identifier -> heading count at last reset
        var currentHeadingCount: [Int: Int] = [:]  // heading level -> times seen

        // Body — recursive walker.
        //
        // v0.21.9+ (PsychQuant/che-word-mcp#268): pre-fix only the `.paragraph`
        // case was processed at body top-level; `.table` and `.contentControl`
        // were silently skipped so SEQ fields anchored inside table cells or
        // block-level SDTs never updated. Now we recurse into both, mirroring
        // the recursion pattern established by `findBodyChildContainingText`
        // (#220, v0.20.6).
        //
        // Heading-count semantics: only top-level direct `.paragraph` body
        // children count toward `currentHeadingCount` (chapter-reset).
        // Headings nested inside tables / SDTs do NOT increment. Rationale:
        // document workflows put chapter headings at body top level; SDT/table
        // -internal headings are rare and would create false resets.
        var bodyDirty = false
        for i in 0..<body.children.count {
            if walkAndProcessBodyChildForFields(
                &body.children[i],
                counters: &counters,
                lastResetHeadingCount: &lastResetHeadingCount,
                currentHeadingCount: &currentHeadingCount,
                isTopLevel: true,
                report: report
            ) {
                bodyDirty = true
            }
        }

        // Capture body's final counter state for return (per spec contract).
        // Per-container counter snapshots are NOT in the return value;
        // callers inspecting per-container values inspect SEQ runs' rawXML.
        let bodyCounters = counters

        // Headers — per-header dirty bit. Under isolation, each header gets
        // a fresh counter dict (independent of body and other headers).
        //
        // #25 (v0.22.x+): containers iterate `bodyChildren` (canonical storage)
        // through `walkAndProcessBodyChildForFields`, the same recursive walker
        // body uses. This picks up SEQ inside header table cells / footer SDT
        // children / etc. Previously the container loops iterated the legacy
        // `.paragraphs` flat-view computed property, which silently dropped
        // `.table` and `.contentControl` BodyChild siblings.
        //
        // `isTopLevel: false` for all container walks (matches body-side
        // semantic at line ~64: SDT/table-internal headings don't reset
        // chapter counters; same logic applies to container-internal headings).
        // Each header and each footer gets a fresh `containerHeadingCount`
        // dict; the footnotes and the endnotes use one per family (see the
        // two seeds below). Headers/footers may have their own outline that
        // must not pollute body's chapter counter.
        var dirtyHeaderFiles: Set<String> = []
        for i in 0..<headers.count {
            var headerCounters: [String: Int] = isolatePerContainer ? [:] : counters
            var headerLastReset: [String: Int] = isolatePerContainer ? [:] : lastResetHeadingCount
            // #25 P1 fix: in shared-counter mode (isolatePerContainer=false), seed with body's
            // current heading count so SEQ resetLevel comparisons (currentCount vs lastReset)
            // don't false-reset. In isolation mode, fresh `[:]` is correct (containers are
            // independent of body's outline).
            //
            // #49: this dict is a read-only seed. The walker takes it `inout` only
            // because body and containers share one signature; with `isTopLevel: false`
            // (every container walk) the walker never writes to it, so it never feeds
            // body's count and never changes between container children. It matters
            // only for the resetLevel comparison inside `processParagraph`.
            var containerHeadingCount: [Int: Int] = isolatePerContainer ? [:] : currentHeadingCount
            var headerDirty = false
            for j in 0..<headers[i].bodyChildren.count {
                if walkAndProcessBodyChildForFields(
                    &headers[i].bodyChildren[j],
                    counters: &headerCounters,
                    lastResetHeadingCount: &headerLastReset,
                    currentHeadingCount: &containerHeadingCount,
                    isTopLevel: false,
                    report: report
                ) {
                    headerDirty = true
                }
            }
            if !isolatePerContainer {
                counters = headerCounters
                lastResetHeadingCount = headerLastReset
            }
            if headerDirty { dirtyHeaderFiles.insert(headers[i].fileName) }
        }

        // Footers — same isolation + walker pattern as headers (#25).
        var dirtyFooterFiles: Set<String> = []
        for i in 0..<footers.count {
            var footerCounters: [String: Int] = isolatePerContainer ? [:] : counters
            var footerLastReset: [String: Int] = isolatePerContainer ? [:] : lastResetHeadingCount
            // Read-only seed for the resetLevel comparison; the walker never writes
            // to it because `isTopLevel` is false (#49; see the header loop above).
            var containerHeadingCount: [Int: Int] = isolatePerContainer ? [:] : currentHeadingCount
            var footerDirty = false
            for j in 0..<footers[i].bodyChildren.count {
                if walkAndProcessBodyChildForFields(
                    &footers[i].bodyChildren[j],
                    counters: &footerCounters,
                    lastResetHeadingCount: &footerLastReset,
                    currentHeadingCount: &containerHeadingCount,
                    isTopLevel: false,
                    report: report
                ) {
                    footerDirty = true
                }
            }
            if !isolatePerContainer {
                counters = footerCounters
                lastResetHeadingCount = footerLastReset
            }
            if footerDirty { dirtyFooterFiles.insert(footers[i].fileName) }
        }

        // Footnotes — single container family, isolated as a unit.
        // #25: walker recursion through bodyChildren (same as headers/footers).
        var footnotesCounters: [String: Int] = isolatePerContainer ? [:] : counters
        var footnotesLastReset: [String: Int] = isolatePerContainer ? [:] : lastResetHeadingCount
        // #50: one heading-count seed for the whole family, like the counter dicts
        // above. All footnotes live in `word/footnotes.xml` and share one isolation
        // scope, so the seed is declared once here, not once per footnote as it is
        // per header / footer instance. Read-only seed: the walker never writes to it
        // because `isTopLevel` is false (#49; see the header loop above).
        var footnotesContainerHeadingCount: [Int: Int] = isolatePerContainer ? [:] : currentHeadingCount
        var footnotesDirty = false
        for i in 0..<footnotes.footnotes.count {
            for j in 0..<footnotes.footnotes[i].bodyChildren.count {
                if walkAndProcessBodyChildForFields(
                    &footnotes.footnotes[i].bodyChildren[j],
                    counters: &footnotesCounters,
                    lastResetHeadingCount: &footnotesLastReset,
                    currentHeadingCount: &footnotesContainerHeadingCount,
                    isTopLevel: false,
                    report: report
                ) {
                    footnotesDirty = true
                }
            }
        }
        if !isolatePerContainer {
            counters = footnotesCounters
            lastResetHeadingCount = footnotesLastReset
        }

        // Endnotes — single container family, isolated as a unit.
        // #25: walker recursion through bodyChildren.
        var endnotesCounters: [String: Int] = isolatePerContainer ? [:] : counters
        var endnotesLastReset: [String: Int] = isolatePerContainer ? [:] : lastResetHeadingCount
        // #50 / #49: one read-only heading-count seed for the whole family (see
        // the footnotes block above).
        var endnotesContainerHeadingCount: [Int: Int] = isolatePerContainer ? [:] : currentHeadingCount
        var endnotesDirty = false
        for i in 0..<endnotes.endnotes.count {
            for j in 0..<endnotes.endnotes[i].bodyChildren.count {
                if walkAndProcessBodyChildForFields(
                    &endnotes.endnotes[i].bodyChildren[j],
                    counters: &endnotesCounters,
                    lastResetHeadingCount: &endnotesLastReset,
                    currentHeadingCount: &endnotesContainerHeadingCount,
                    isTopLevel: false,
                    report: report
                ) {
                    endnotesDirty = true
                }
            }
        }
        if !isolatePerContainer {
            counters = endnotesCounters
            lastResetHeadingCount = endnotesLastReset
        }
        // In isolation mode, return body's counter snapshot (per spec).
        if isolatePerContainer {
            counters = bodyCounters
        }

        // Honest dirty-bit propagation — only mark parts that ACTUALLY mutated.
        if bodyDirty { markTypedDirty("word/document.xml") }
        for fileName in dirtyHeaderFiles { markTypedDirty("word/\(fileName)") }
        for fileName in dirtyFooterFiles { markTypedDirty("word/\(fileName)") }
        if footnotesDirty { markTypedDirty("word/footnotes.xml") }
        if endnotesDirty { markTypedDirty("word/endnotes.xml") }
        return counters
    }

    /// Recursive walker for body children — processes SEQ fields in
    /// `.paragraph`, recurses into `.table` cells (rows × cells × paragraphs +
    /// nestedTables) and `.contentControl(_, children:)`. Mirrors the
    /// recursion pattern from `findBodyChildContainingText` (#220).
    ///
    /// `isTopLevel` controls whether headings increment `currentHeadingCount`.
    /// Only direct top-level body paragraphs trigger the heading counter to
    /// avoid container-nested headings causing false SEQ chapter-resets (#94).
    ///
    /// `currentHeadingCount` is written only when `isTopLevel` is true (the
    /// body's own top-level paragraphs). For every other call (tables, content
    /// controls, and all header / footer / footnote / endnote walks) it is
    /// read-only in practice: `inout` there only keeps one signature for body
    /// and containers (#49).
    ///
    /// - Returns: `true` if any descendant paragraph had a SEQ field rewritten.
    private func walkAndProcessBodyChildForFields(
        _ child: inout BodyChild,
        counters: inout [String: Int],
        lastResetHeadingCount: inout [String: Int],
        currentHeadingCount: inout [Int: Int],
        isTopLevel: Bool,
        report: (StaleFieldResult) -> Void
    ) -> Bool {
        var anyDirty = false
        switch child {
        case .paragraph(var para):
            if isTopLevel, let level = headingLevel(of: para) {
                currentHeadingCount[level, default: 0] += 1
            }
            if processParagraph(&para,
                                counters: &counters,
                                lastResetHeadingCount: &lastResetHeadingCount,
                                currentHeadingCount: currentHeadingCount, report: report) {
                anyDirty = true
            }
            child = .paragraph(para)
        case .table(var table):
            reportUncounted(in: table.ownRawBlocks, report: report)
            // Walk every cell paragraph + nested tables. All marked
            // non-top-level so heading-count is unaffected.
            for r in 0..<table.rows.count {
                for c in 0..<table.rows[r].cells.count {
                    for p in 0..<table.rows[r].cells[c].paragraphs.count {
                        var para = table.rows[r].cells[c].paragraphs[p]
                        if processParagraph(&para,
                                            counters: &counters,
                                            lastResetHeadingCount: &lastResetHeadingCount,
                                            currentHeadingCount: currentHeadingCount, report: report) {
                            anyDirty = true
                        }
                        table.rows[r].cells[c].paragraphs[p] = para
                    }
                    for n in 0..<table.rows[r].cells[c].nestedTables.count {
                        var nestedAsChild: BodyChild = .table(table.rows[r].cells[c].nestedTables[n])
                        if walkAndProcessBodyChildForFields(
                            &nestedAsChild,
                            counters: &counters,
                            lastResetHeadingCount: &lastResetHeadingCount,
                            currentHeadingCount: &currentHeadingCount,
                            isTopLevel: false,
                            report: report
                        ) {
                            anyDirty = true
                        }
                        if case .table(let updatedNested) = nestedAsChild {
                            table.rows[r].cells[c].nestedTables[n] = updatedNested
                        }
                    }
                }
            }
            child = .table(table)
        case .contentControl(let cc, var children):
            for i in 0..<children.count {
                if walkAndProcessBodyChildForFields(
                    &children[i],
                    counters: &counters,
                    lastResetHeadingCount: &lastResetHeadingCount,
                    currentHeadingCount: &currentHeadingCount,
                    isTopLevel: false,
                    report: report
                ) {
                    anyDirty = true
                }
            }
            child = .contentControl(cc, children: children)
        case .rawBlockElement(let element):
            reportUncounted(in: [element], report: report)
        case .bookmarkMarker:
            break
        }
        return anyDirty
    }

    private func reportUncounted(in elements: [RawElement], report: (StaleFieldResult) -> Void) {
        for element in elements {
            for field in FieldParser.sequences(inXML: element.xml) {
                report(StaleFieldResult(uncounted: field.identifier, field.instrText))
            }
        }
    }

    /// The SEQ fields of a paragraph that `FieldParser.parse(paragraph:)` does
    /// not give: in children kept raw (a tracked insertion around a field), and
    /// simple fields in a hyperlink or a content control.
    private func reportUncounted(in para: Paragraph, report: (StaleFieldResult) -> Void) {
        var found: [(identifier: String, instrText: String)] = []
        for child in para.unrecognizedChildren { found += FieldParser.sequences(inXML: child.rawXML) }
        for hyperlink in para.hyperlinks {
            for case .rawXML(let xml) in hyperlink.children { found += FieldParser.sequences(inXML: xml) }
        }
        func search(_ control: ContentControl) {
            found += FieldParser.sequences(inXML: control.content, simpleOnly: true)
            control.children.forEach(search)
        }
        para.contentControls.forEach(search)
        for field in found { report(StaleFieldResult(uncounted: field.identifier, field.instrText)) }
    }

    /// Process one paragraph: find SEQ fields, increment counters (with reset
    /// when the SEQ's resetLevel matches a fresh heading), rewrite cached
    /// result in rawXML.
    ///
    /// - Returns: `true` when at least one SEQ field's cached result was
    ///   rewritten in the paragraph's rawXML; `false` otherwise. Callers use
    ///   this to mark only containers whose content actually changed (#42 fix).
    private func processParagraph(
        _ para: inout Paragraph,
        counters: inout [String: Int],
        lastResetHeadingCount: inout [String: Int],
        currentHeadingCount: [Int: Int],
        report: (StaleFieldResult) -> Void
    ) -> Bool {
        reportUncounted(in: para, report: report)
        let fields = FieldParser.parse(paragraph: para)
        guard !fields.isEmpty else { return false }

        var rewroteSomething = false
        // Inline content controls and AlternateContent hold XML: their new
        // results are collected here, keyed by the place of the field among
        // those reported for the same container, and written at the end.
        var controlResults: [Int: [Int: String]] = [:]
        var alternateResults: [Int: [Int: String]] = [:]
        for (position, field) in fields.enumerated() {
            guard case .sequence(let seq) = field.field else { continue }
            let id = seq.identifier

            // Check reset: if resetLevel is set and heading count at that level
            // has advanced since last reset for this identifier, reset counter.
            if let resetLevel = seq.resetLevel {
                let currentCount = currentHeadingCount[resetLevel] ?? 0
                let lastCount = lastResetHeadingCount[id] ?? -1
                if currentCount != lastCount {
                    counters[id] = 0
                    lastResetHeadingCount[id] = currentCount
                }
            }

            // Increment
            counters[id, default: 0] += 1
            let newValue = counters[id]!

            let newText = seq.format.text(for: newValue)
            switch field.location {
            case .paragraphRun:
                var runs = para.runs
                if rewriteResult(of: field, in: &runs, to: newText, report: report) {
                    para.runs = runs
                    rewroteSomething = true
                }
            case .hyperlinkRun(let index):
                var hyperlink = para.hyperlinks[index]
                let typedRuns = hyperlink.children.filter { if case .run = $0 { return true } else { return false } }
                let childrenFollowRuns = typedRuns == hyperlink.runs.map { HyperlinkChild.run($0) }
                if rewriteResult(of: field, in: &hyperlink.runs, to: newText, report: report) {
                    if childrenFollowRuns {
                        // Keep `children` equal to `runs`, or the writer moves
                        // everything that is not a run behind the runs.
                        var next = hyperlink.runs.makeIterator()
                        hyperlink.children = hyperlink.children.map { child in
                            if case .run = child, let run = next.next() { return .run(run) }
                            return child
                        }
                    }
                    para.hyperlinks[index] = hyperlink
                    rewroteSomething = true
                }
            case .fieldSimple(let index):
                if rewriteResult(ofFieldSimple: &para.fieldSimples[index], field: field, to: newText, report: report) {
                    rewroteSomething = true
                }
            case .contentControl(let index):
                let ordinal = fields[..<position].filter { $0.location == field.location }.count
                controlResults[index, default: [:]][ordinal] = newText
            case .alternateContentFallbackRun(let index):
                let ordinal = fields[..<position].filter { $0.location == field.location }.count
                alternateResults[index, default: [:]][ordinal] = newText
            }
        }

        for (index, results) in controlResults {
            var control = para.contentControls[index]
            var ordinal = 0
            let reported = fields.filter { $0.location == .contentControl(index: index) }
            let failed = FieldParser.setResults(results, in: &control, ordinal: &ordinal)
                .filter { !hidesResult(reported[$0]) }
            for field in failed { report(StaleFieldResult(reported[field], in: "a content control")) }
            if control != para.contentControls[index] {
                para.contentControls[index] = control
                rewroteSomething = true
            }
        }
        for (index, results) in alternateResults {
            let old = para.alternateContents[index]
            let reported = fields.filter { $0.location == .alternateContentFallbackRun(alternateContentIndex: index) }
            let rewritten = FieldParser.alternateContentXML(
                old.rawXML, instructions: reported.map(\.instrText), settingResults: results)
            // A hidden number has no result to write; the others still do.
            let failed = (rewritten?.failed ?? []).filter { !hidesResult(reported[$0]) }
            guard let rawXML = rewritten?.xml, failed.isEmpty else {
                // The raw XML is what gets written; runs that disagree with it
                // would make the document impossible to save.
                let stale = rewritten == nil ? Array(results.keys) : failed
                for field in stale.sorted() { report(StaleFieldResult(reported[field], in: "an AlternateContent")) }
                continue
            }
            guard rawXML != old.rawXML else { continue }
            var runs = old.fallbackRuns
            for (ordinal, text) in results {
                _ = rewriteResult(of: reported[ordinal], in: &runs, to: text, report: report)
            }
            para.alternateContents[index] = AlternateContent(
                rawXML: rawXML, fallbackRuns: runs, position: old.position)
            rewroteSomething = true
        }
        return rewroteSomething
    }

    private func hidesResult(_ field: ParsedField) -> Bool {
        if case .sequence(let sequence) = field.field { return sequence.hideResult }
        return false
    }

    /// Set the rendered result of a `fldSimple`: every run in it is the
    /// result, so the number goes into the first text run and the others are
    /// emptied. Without one, a run is added, unless the field hides its result.
    private func rewriteResult(
        ofFieldSimple fieldSimple: inout FieldSimple, field: ParsedField, to newText: String,
        report: (StaleFieldResult) -> Void
    ) -> Bool {
        guard let first = field.cachedResultRunIdx else {
            if case .sequence(let sequence) = field.field, sequence.hideResult { return false }
            fieldSimple.runs.append(Run(text: newText))
            return true
        }
        var runs = fieldSimple.runs
        var rewrote = rewriteResult(of: field, in: &runs, to: newText, report: report)
        for index in runs.indices.dropFirst(first + 1) where !runs[index].text.isEmpty && runs[index].rawXML == nil {
            runs[index].text = ""
            rewrote = true
        }
        if rewrote { fieldSimple.runs = runs }
        return rewrote
    }

    /// Set the cached result of a field whose runs are in `runs`, the array
    /// its `location` names. Returns whether anything changed.
    private func rewriteResult(
        of field: ParsedField, in runs: inout [Run], to newText: String, report: (StaleFieldResult) -> Void
    ) -> Bool {
        // Rewrite cachedResult run.
        //
        // Two forms (PsychQuant/che-word-mcp#271):
        //
        // 1. Baked form (v2.0.0 convention): `cachedResultRunIdx` points to
        //    the SAME run that holds all 5 `<w:fldChar>` elements in its
        //    `rawXML`. Use the regex-based `rewriteCachedResult` to splice
        //    the new value into the embedded `<w:t>...</w:t>` between
        //    `separate` and `end`. See `isBakedFormCachedRun(_:)` for the
        //    discriminator invariant pinned by tests (#33).
        //
        // 2. Canonical 5-run form (post-roundtrip / native Word):
        //    `cachedResultRunIdx` points to a DEDICATED run whose only
        //    content is the cached value. After DocxReader, that run has
        //    `rawXML == nil` and the value lives in `Run.text` (`<w:t>`
        //    is in `recognizedRunChildren` at DocxReader.swift:1985 so it
        //    isn't captured as raw). For native-emitted XML constructed by
        //    hand, it may have `rawXML == "<w:t>1</w:t>"`. Either way, we
        //    update `Run.text` directly — no regex needed.
        if let idx = field.cachedResultRunIdx, idx < runs.count {
            let cachedRun = runs[idx]
            let isBakedForm = isBakedFormCachedRun(cachedRun)

            if isBakedForm {
                let oldXML = cachedRun.rawXML ?? ""
                let (newXML, didMatch) = rewriteCachedResult(oldXML, newValue: newText, matchingInstrText: field.instrText)
                if newXML != oldXML {
                    runs[idx].rawXML = newXML
                    return true
                } else if !didMatch {
                    // v0.13.5+ (#54 sub-finding #5): regex schema drift detection.
                    // FieldParser saw a SEQ with a cached-result run, but our
                    // rewrite regex couldn't locate the cached <w:t>...</w:t>
                    // block. The cached value may now be stale.
                    report(StaleFieldResult(field, in: "its run"))
                }
            } else {
                // Canonical 5-run form: dedicated cached-value run.
                //
                // The cached run can take two shapes:
                //
                // (a) Post-DocxReader: `rawXML == nil`, value lives in
                //     `Run.text`. Updating `text` round-trips because
                //     `Run.toXML()` falls through to the typed-text path.
                //
                // (b) Hand-built / native-Word emit / upstream tools:
                //     `rawXML == "<w:rPr>...</w:rPr><w:t>1</w:t>"` (or
                //     just `<w:t>1</w:t>`). `Run.toXML()` short-circuits
                //     on non-nil rawXML (Run.swift:246-248) — mutating
                //     `Run.text` alone would silently no-op the rewrite.
                //
                // Strategy: splice the new value into the embedded `<w:t>`
                // when rawXML is non-nil, AND keep `Run.text` in sync so
                // both surfaces report the new value consistently. This
                // matches the v0.21.10 #104 follow-up gap surfaced by
                // 6-AI verify — see ooxml-swift#209 (closed) and the
                // verify report at che-word-mcp#271.
                var rewrote = false
                if let rawXML = cachedRun.rawXML {
                    let (newXML, didMatch) = rewriteCanonicalCachedText(rawXML, newValue: newText)
                    if didMatch && newXML != rawXML {
                        runs[idx].rawXML = newXML
                        rewrote = true
                    }
                }
                if cachedRun.text != newText {
                    runs[idx].text = newText
                    rewrote = true
                }
                // Word can split a result over several runs: the number is in
                // the first one now, so the rest of the old one has to go.
                for index in runs.indices where index > idx && index < field.endRunIdx {
                    if let rawXML = runs[index].rawXML {
                        let emptied = rewriteCanonicalCachedText(rawXML, newValue: "").0
                        if emptied != rawXML { runs[index].rawXML = emptied; rewrote = true }
                    }
                    if !runs[index].text.isEmpty { runs[index].text = ""; rewrote = true }
                }
                return rewrote
            }
        }
        return false
    }

    /// Returns true for the v2.0.0 baked SEQ emission form where the parsed
    /// field's cached-result run is the same `Run.rawXML` that embeds the full
    /// begin/instrText/separate/cached/end field block.
    ///
    /// In canonical 5-run form, `cachedResultRunIdx` points to a dedicated
    /// cached-value run. That run may have `<w:t>...</w:t>` rawXML, but it must
    /// not contain `fldChar`. This deliberately narrow discriminator prevents
    /// canonical cached runs from being routed through the baked-form regex
    /// rewrite path (#33).
    private func isBakedFormCachedRun(_ run: Run) -> Bool {
        run.rawXML?.contains("fldChar") ?? false
    }

    /// Returns heading level (1-9) if paragraph has `pStyle == "Heading N"`, else nil.
    private func headingLevel(of para: Paragraph) -> Int? {
        guard let style = para.properties.style else { return nil }
        let prefix = "Heading "
        guard style.hasPrefix(prefix) else { return nil }
        return Int(style.dropFirst(prefix.count))
    }

    /// Replace the `<w:t>OLD</w:t>` value between `<w:fldChar separate>` and
    /// `<w:fldChar end>` within a field block matching the given instrText.
    /// Only rewrites the specific field — other field blocks in the same rawXML
    /// (if any) are untouched.
    ///
    /// v0.13.5+ (#54 sub-finding #5): returns `(rewritten: String, didMatch: Bool)`.
    /// `didMatch == false` means the regex couldn't locate a SEQ field with the
    /// expected XML structure — caller can use this to detect schema drift
    /// vs. legitimate "value didn't change" no-op.
    private func rewriteCachedResult(_ rawXML: String, newValue: String, matchingInstrText: String) -> (String, didMatch: Bool) {
        // Locate the instrText block to anchor our replacement.
        let instrPattern = "<w:instrText[^>]*>\(escapeForRegex(matchingInstrText))</w:instrText>"
        guard let instrRegex = try? NSRegularExpression(pattern: instrPattern, options: [.dotMatchesLineSeparators]),
              let instrMatch = instrRegex.firstMatch(in: rawXML, options: [], range: NSRange(rawXML.startIndex..., in: rawXML)) else {
            return (rawXML, false)
        }
        // From end of instrText, find the next <w:t>...</w:t>
        let afterInstr = instrMatch.range.location + instrMatch.range.length
        let searchRange = NSRange(location: afterInstr, length: rawXML.count - afterInstr)
        // Note: toFieldXML wraps each run's fldChar/instrText/t in its own
        // <w:r>...</w:r>, so between the separate-fldChar and the cached <w:t>
        // we have `</w:r><w:r>`. Match accordingly.
        let cachedPattern = #"(<w:fldChar[^/]*fldCharType="separate"[^/]*/>\s*</w:r>\s*<w:r[^>]*>\s*<w:t[^>]*>)[^<]*(</w:t>)"#
        guard let cachedRegex = try? NSRegularExpression(pattern: cachedPattern, options: [.dotMatchesLineSeparators]) else {
            return (rawXML, false)
        }
        // Count matches so we can report didMatch honestly.
        let cachedMatchCount = cachedRegex.numberOfMatches(in: rawXML, options: [], range: searchRange)
        let rewritten = cachedRegex.stringByReplacingMatches(
            in: rawXML,
            options: [],
            range: searchRange,
            withTemplate: "$1\(newValue)$2"
        )
        return (rewritten, cachedMatchCount > 0)
    }

    /// Splice a new cached value into a canonical-form cached run's `rawXML`.
    ///
    /// The cached run in canonical 5-run form holds `<w:t>...</w:t>` (optionally
    /// with `<w:rPr>...</w:rPr>` siblings) inside its `rawXML`. Mutating only
    /// `Run.text` would silently no-op because `Run.toXML()` short-circuits on
    /// non-nil `rawXML` (Run.swift:246-248). This helper does the minimum splice
    /// to keep `<w:rPr>` and the `<w:t>` open-tag attributes (`xml:space="preserve"`)
    /// intact while replacing the inner text.
    ///
    /// Returns `(rewritten, didMatch)`. `didMatch == false` means no `<w:t>` was
    /// found in the rawXML — caller leaves rawXML untouched and falls back to
    /// the typed-text path.
    private func rewriteCanonicalCachedText(_ rawXML: String, newValue: String) -> (String, didMatch: Bool) {
        let pattern = #"(<w:t(?:\s[^>]*)?>)[^<]*(</w:t>)"#
        guard let regex = try? NSRegularExpression(pattern: pattern, options: [.dotMatchesLineSeparators]) else {
            return (rawXML, false)
        }
        let range = NSRange(rawXML.startIndex..., in: rawXML)
        let matchCount = regex.numberOfMatches(in: rawXML, options: [], range: range)
        if matchCount == 0 {
            return (rawXML, false)
        }
        // newValue for SEQ counters is digits-only (Int → String), but escape
        // defensively in case future field kinds reuse this helper.
        let escaped = newValue.xmlEscaped(.text)
        let rewritten = regex.stringByReplacingMatches(
            in: rawXML,
            options: [],
            range: range,
            withTemplate: "$1\(escaped)$2"
        )
        return (rewritten, true)
    }

    private func escapeForRegex(_ s: String) -> String {
        let metachars = CharacterSet(charactersIn: #"\.^$*+?()[]{}|"#)
        return String(s.map { c -> String in
            if metachars.contains(c.unicodeScalars.first!) {
                return "\\\(c)"
            }
            return String(c)
        }.joined())
    }
}
