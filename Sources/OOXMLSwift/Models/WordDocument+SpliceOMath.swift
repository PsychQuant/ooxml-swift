import Foundation

// Cross-document OMath splice — main API implementation.
//
// Spec: openspec/changes/cross-document-omath-splice/specs/omath-splice/spec.md
// Design: openspec/changes/cross-document-omath-splice/design.md
// Issue: PsychQuant/ooxml-swift#211

extension WordDocument {

    /// Copy a verbatim `<m:oMath>` XML block from a source `Paragraph` and splice it
    /// into a target body paragraph at the specified position.
    ///
    /// Source carrier shape is preserved (Decision Q1):
    /// - Inline OMath in source `Run.rawXML` → target gets a new `Run` with `rawXML`
    /// - Direct-child OMath in source `unrecognizedChildren` → target gets a new
    ///   `UnrecognizedChild(name: "oMath", ...)`
    ///
    /// `omathIndex` selects which OMath to splice when source paragraph contains
    /// multiple, in source-document order joint-sorted across both carriers (Q2).
    ///
    /// Mid-paragraph splice (`.afterText` / `.beforeText` resolving inside a run)
    /// triggers run-split: the anchor run is divided into prefix/suffix segments,
    /// rPr is copied to both, OMath Run is inserted between them, all sharing
    /// the original run's `position` value (Q3 — relies on `Paragraph.toXML`'s
    /// stable sort to retain insertion order).
    ///
    /// - Parameters:
    ///   - sourceParagraph: paragraph from which to extract OMath
    ///   - toBodyParagraphIndex: body-children paragraph index in `self`
    ///     (counts only `.paragraph` direct children of body, NOT including tables / SDTs)
    ///   - position: where within the target paragraph to splice the OMath
    ///   - omathIndex: 0-based index into source's joint-ordered OMath list (default 0)
    ///   - rPrMode: how to propagate source Run rPr to the new OMath Run (Q4)
    ///   - namespacePolicy: how to handle prefix / URI mismatch (Q6)
    /// - Returns: number of OMath blocks spliced (always 1 in this single-OMath API)
    /// - Throws: `OMathSpliceError` per the failure taxonomy
    @discardableResult
    public mutating func spliceOMath(
        from sourceParagraph: Paragraph,
        toBodyParagraphIndex: Int,
        position: OMathSplicePosition,
        omathIndex: Int = 0,
        rPrMode: OMathSpliceRpRMode = .full,
        namespacePolicy: OMathSpliceNamespacePolicy = .lenient
    ) throws -> Int {
        // === Validate target paragraph index ===
        let targetParagraphIndices = Self.bodyParagraphIndices(in: body)
        guard toBodyParagraphIndex >= 0 && toBodyParagraphIndex < targetParagraphIndices.count else {
            throw OMathSpliceError.targetParagraphOutOfRange(toBodyParagraphIndex)
        }
        let bodyChildIdx = targetParagraphIndices[toBodyParagraphIndex]

        // === Extract OMath from source ===
        let extracted = OMathExtractor.extract(from: sourceParagraph)
        guard !extracted.isEmpty else {
            throw OMathSpliceError.sourceHasNoOMath
        }
        guard omathIndex >= 0 && omathIndex < extracted.count else {
            throw OMathSpliceError.omathIndexOutOfRange(requested: omathIndex, available: extracted.count)
        }
        let omath = extracted[omathIndex]

        // === Namespace policy check (Q6) ===
        if case .paragraph(let targetPara) = body.children[bodyChildIdx] {
            try Self.checkNamespacePolicy(
                source: omath.xml,
                targetParagraph: targetPara,
                policy: namespacePolicy
            )
        }

        // === Splice into target ===
        guard case .paragraph(var targetPara) = body.children[bodyChildIdx] else {
            throw OMathSpliceError.targetParagraphOutOfRange(toBodyParagraphIndex)
        }

        try Self.performSplice(
            into: &targetPara,
            omath: omath,
            position: position,
            rPrMode: rPrMode
        )

        body.children[bodyChildIdx] = .paragraph(targetPara)
        markTypedDirty("word/document.xml")
        return 1
    }

    /// Paragraph-level batch splice — copies all OMath blocks from one source paragraph
    /// to a corresponding target body paragraph in source-document order, auto-deriving
    /// the splice anchor for each OMath from its source-text-context (Q5).
    ///
    /// For each OMath in source order, this method:
    /// 1. Slices `flattenedDisplayText()` ~10 chars before and after the OMath's source position
    /// 2. Routes to `spliceOMath(..., position: .afterText(prefix, instance: 1), ...)` for the
    ///    target side
    /// 3. Throws `.contextAnchorNotFound(omathIndex:, snippet:)` per OMath where prefix lookup fails
    ///
    /// Partial-success semantics: any OMath blocks already spliced before a failure remain
    /// in target — caller can inspect target paragraph state.
    @discardableResult
    public mutating func spliceParagraphOMath(
        from sourceParagraph: Paragraph,
        toBodyParagraphIndex: Int,
        rPrMode: OMathSpliceRpRMode = .full,
        namespacePolicy: OMathSpliceNamespacePolicy = .lenient
    ) throws -> Int {
        let extracted = OMathExtractor.extract(from: sourceParagraph)
        guard !extracted.isEmpty else {
            return 0  // No OMath to splice — graceful no-op for batch driver loops
        }

        // Build a flattened text view of source paragraph WITH OMath visibleText included.
        // For each OMath we need the prefix substring (from prose only, NOT including
        // OMath visible glyphs themselves — we use original Run text positions).
        //
        // Approach: walk the source paragraph collecting per-run text, finding each OMath's
        // anchor as the ~10 chars of plain prose immediately preceding it.
        let prefixContexts = Self.deriveContextAnchors(
            from: sourceParagraph,
            forExtracted: extracted,
            charsBefore: 10
        )

        var spliced = 0
        for i in extracted.indices {
            // PsychQuant/ooxml-swift#125: `nil` means this OMath could not be
            // matched back to a source Run at all (extraction/normalization
            // mismatch) — that MUST fail loudly, not silently guess a
            // boundary. `""` means "matched, no preceding prose" — only
            // meaningful as "the source paragraph starts with this OMath"
            // for the FIRST extracted equation (`i == 0`); any other index
            // with an empty-but-matched prefix falls back to the pre-#125
            // `.atEnd` behavior (undefined/rare case, out of this fix's
            // scope — see spec Scope note).
            guard let snippet = prefixContexts[i] else {
                throw OMathSpliceError.contextAnchorNotFound(omathIndex: i, snippet: "")
            }
            let position: OMathSplicePosition
            if snippet.isEmpty {
                position = i == 0 ? .atStart : .atEnd
            } else {
                position = .afterText(snippet, instance: 1, options: AnchorLookupOptions())
            }

            do {
                try self.spliceOMath(
                    from: sourceParagraph,
                    toBodyParagraphIndex: toBodyParagraphIndex,
                    position: position,
                    omathIndex: i,
                    rPrMode: rPrMode,
                    namespacePolicy: namespacePolicy
                )
                spliced += 1
            } catch OMathSpliceError.anchorNotFound(_, _) {
                throw OMathSpliceError.contextAnchorNotFound(
                    omathIndex: i,
                    snippet: snippet
                )
            }
        }
        _ = extracted  // retain captured array (loop already used); silences Swift hint
        return spliced
    }

    // MARK: - Internal helpers

    /// Indices into `body.children` that are `.paragraph(_)` cases.
    /// Used to translate caller's body-paragraph index into the actual `body.children` index.
    internal static func bodyParagraphIndices(in body: Body) -> [Int] {
        var out: [Int] = []
        for (i, child) in body.children.enumerated() {
            if case .paragraph = child { out.append(i) }
        }
        return out
    }

    /// Validates source XML's namespace against target paragraph's first OMath occurrence
    /// (or, if target has no existing OMath, against the OMML standard URI).
    ///
    /// `.lenient`: accept prefix mismatch with same URI; throw on URI mismatch.
    /// `.strict`: throw on any prefix or URI mismatch.
    internal static func checkNamespacePolicy(
        source: String,
        targetParagraph: Paragraph,
        policy: OMathSpliceNamespacePolicy
    ) throws {
        let standardOMMLURI = "http://schemas.openxmlformats.org/officeDocument/2006/math"
        let sourceURI = OMathNamespace.extractURI(from: source) ?? standardOMMLURI
        let sourcePrefix = OMathNamespace.extractPrefix(from: source) ?? ""

        // Find target OMath URI/prefix from existing OMath in target paragraph (if any).
        var targetURI: String = standardOMMLURI
        var targetPrefix: String = "m"
        for run in targetParagraph.runs {
            if let raw = run.rawXML, raw.contains(":oMath") || raw.contains("<oMath") {
                if let uri = OMathNamespace.extractURI(from: raw) { targetURI = uri }
                if let pre = OMathNamespace.extractPrefix(from: raw) { targetPrefix = pre }
                break
            }
        }
        for child in targetParagraph.unrecognizedChildren where child.name == "oMath" || child.name == "oMathPara" {
            if let uri = OMathNamespace.extractURI(from: child.rawXML) { targetURI = uri }
            if let pre = OMathNamespace.extractPrefix(from: child.rawXML) { targetPrefix = pre }
            break
        }

        if sourceURI != targetURI {
            throw OMathSpliceError.namespaceMismatch(sourceURI: sourceURI, targetURI: targetURI)
        }
        if policy == .strict && sourcePrefix != targetPrefix {
            throw OMathSpliceError.namespaceMismatch(sourceURI: sourceURI, targetURI: targetURI)
        }
    }

    /// Performs the actual splice into the given target paragraph (in-place mutation).
    internal static func performSplice(
        into targetPara: inout Paragraph,
        omath: ExtractedOMath,
        position: OMathSplicePosition,
        rPrMode: OMathSpliceRpRMode
    ) throws {
        switch omath.kind {
        case .inRun:
            try spliceAsRun(into: &targetPara, omath: omath, position: position, rPrMode: rPrMode)
        case .directChild:
            try spliceAsDirectChild(into: &targetPara, omath: omath, position: position)
        }
    }

    /// Splice OMath as a new Run into target paragraph.
    ///
    /// PsychQuant/ooxml-swift#117: the OMath payload is carried as a verbatim
    /// `Run.rawElements` child, NOT `Run.rawXML`. `Run.toXML()` treats
    /// `rawXML` as a complete replacement for the whole `<w:r>...</w:r>`
    /// element — it returns immediately, before ever reaching the `<w:rPr>`
    /// emission code below it, so any rPr copied into `omathRun.properties`
    /// (per `rPrMode`) would be silently dropped from the serialized XML even
    /// though it was set correctly in memory. `rawElements` is emitted by the
    /// *normal* Run serializer path — after `<w:rPr>`, in source-document
    /// order — so the copied rPr and the OMath body both survive, in the
    /// correct relative order, inside one properly-opened `<w:r>` element.
    /// Generic non-OMML `rawXML` usage elsewhere (field codes, SDTs) is
    /// unaffected — this only changes how *this* splice API constructs its
    /// own new Run.
    private static func spliceAsRun(
        into targetPara: inout Paragraph,
        omath: ExtractedOMath,
        position: OMathSplicePosition,
        rPrMode: OMathSpliceRpRMode
    ) throws {
        // Build the new OMath Run.
        var omathRun = Run(text: "")
        omathRun.rawElements = [RawElement(name: omath.rootName, xml: omath.xml)]
        if let sourceRpR = omath.sourceRunProperties {
            omathRun.properties = sourceRpR.filteredForOMathSplice(mode: rPrMode)
        } else {
            // Source carrier was directChild — no Run rPr. Use empty.
            omathRun.properties = RunProperties()
        }

        switch position {
        case .atStart:
            // PsychQuant/ooxml-swift#122: "true start" must precede every
            // positioned carrier in the paragraph, not just other Runs — a
            // low-positioned direct-child OMath, hyperlink, etc. must not
            // sort ahead of a `.atStart`-inserted Run just because this
            // computation only looked at `targetPara.runs`.
            let minPos = paragraphAllPositions(targetPara).min() ?? 1
            omathRun.position = max(1, minPos - 1)
            targetPara.runs.insert(omathRun, at: 0)

        case .atEnd:
            // PsychQuant/ooxml-swift#122: a positive position is ALWAYS
            // serialized before any nil/zero-position ("API-built") carrier
            // — `Paragraph.toXMLSortedByPosition()` emits its whole sorted
            // section first, then a fixed post-content section for
            // position-0 entries, unconditionally. So "after every existing
            // carrier" cannot be achieved by just picking a larger positive
            // number; any zero-position carriers must first be materialized
            // into positive positions (see `materializeZeroPositionCarriers`).
            let materializedMax = Self.materializeZeroPositionCarriers(in: &targetPara)
            omathRun.position = materializedMax + 1
            targetPara.runs.append(omathRun)

        case .afterText(let anchor, let instance, let options):
            try insertAtAnchor(
                anchor: anchor,
                instance: instance,
                options: options,
                position: .after,
                omathRun: omathRun,
                in: &targetPara
            )

        case .beforeText(let anchor, let instance, let options):
            try insertAtAnchor(
                anchor: anchor,
                instance: instance,
                options: options,
                position: .before,
                omathRun: omathRun,
                in: &targetPara
            )
        }
    }

    private enum AnchorSide { case before, after }

    /// Resolve anchor + perform run-split + insert OMath Run at split point.
    /// Q3 decision: shared position with original run, stable sort retains order.
    ///
    /// Handles three cases:
    /// 1. Anchor falls entirely within one run → split that run.
    /// 2. Anchor spans multiple runs and `.after` is requested → split only the END run
    ///    at the position where the anchor ends.
    /// 3. Anchor spans multiple runs and `.before` is requested → split only the START
    ///    run at the position where the anchor begins.
    private static func insertAtAnchor(
        anchor: String,
        instance: Int,
        options: AnchorLookupOptions,
        position side: AnchorSide,
        omathRun: Run,
        in para: inout Paragraph
    ) throws {
        guard let resolved = resolveRunAnchor(
            anchor: anchor,
            instance: instance,
            in: para
        ) else {
            throw OMathSpliceError.anchorNotFound(anchor, instance: instance)
        }

        let splitRunIdx = side == .after ? resolved.endRunIdx : resolved.startRunIdx
        let charOffset = side == .after ? resolved.endOffsetInEndRun : resolved.startOffsetInStartRun
        let originalRun = para.runs[splitRunIdx]

        // Split run into prefix [0..<charOffset] and suffix [charOffset..<end].
        let (prefix, suffix) = splitRun(originalRun, atCharOffset: charOffset)

        var newOmath = omathRun
        newOmath.position = originalRun.position

        var newRuns: [Run] = []
        if !prefix.text.isEmpty || prefix.rawXML != nil {
            newRuns.append(prefix)
        }
        newRuns.append(newOmath)
        if !suffix.text.isEmpty || suffix.rawXML != nil {
            newRuns.append(suffix)
        }

        para.runs.replaceSubrange(splitRunIdx...splitRunIdx, with: newRuns)
    }

    /// Splits a run's `text` at the given UTF-16 character offset, returning prefix and suffix.
    /// `properties`, `position`, `rawXML`, etc. are deep-copied to both sides (rawXML stays
    /// only on whichever segment carries the underlying content — but for plain-text runs,
    /// rawXML is typically nil, so both sides get nil).
    internal static func splitRun(_ original: Run, atCharOffset offset: Int) -> (prefix: Run, suffix: Run) {
        let text = original.text
        let utf16 = text.utf16
        let safeOffset = max(0, min(offset, utf16.count))
        let prefixStr: String
        let suffixStr: String
        if let pStr = String(utf16.prefix(safeOffset)),
           let sStr = String(utf16.suffix(utf16.count - safeOffset)) {
            prefixStr = pStr
            suffixStr = sStr
        } else {
            // Fallback: Character-level slicing (safe for ASCII / BMP).
            let chars = Array(text)
            let cap = min(safeOffset, chars.count)
            prefixStr = String(chars[0..<cap])
            suffixStr = String(chars[cap..<chars.count])
        }

        var prefixRun = original
        prefixRun.text = prefixStr
        // Prefix keeps drawing/rawXML/etc. only if it's non-text content (rare). For
        // plain text runs, drawing/rawXML are typically nil — they pass through.
        // For OMath-bearing runs, we shouldn't be splitting them in the first place
        // (anchor resolution skips them). So this is safe.

        var suffixRun = original
        suffixRun.text = suffixStr

        return (prefixRun, suffixRun)
    }

    /// Result of resolving an anchor to runs.
    /// `startRunIdx` and `startOffsetInStartRun` describe where the anchor begins;
    /// `endRunIdx` and `endOffsetInEndRun` describe where it ends. For single-run
    /// anchors, `startRunIdx == endRunIdx`. For cross-run anchors, they differ.
    internal struct RunAnchorResolution {
        let startRunIdx: Int
        let startOffsetInStartRun: Int
        let endRunIdx: Int
        let endOffsetInEndRun: Int
    }

    /// Walks paragraph runs in array order, accumulating text-only flatten, and locates
    /// the Nth occurrence of the anchor string. Supports cross-run anchors — returns
    /// the start and end run indices + offsets so callers can split only the relevant run.
    ///
    /// Skips runs whose rawXML contains OMath — those are pure-OMath runs whose visibleText
    /// would mislead the splitter (we cannot split inside an OMath run).
    internal static func resolveRunAnchor(
        anchor: String,
        instance: Int,
        in para: Paragraph
    ) -> RunAnchorResolution? {
        guard !anchor.isEmpty, instance >= 1 else { return nil }
        let anchorUtf16 = Array(anchor.utf16)

        // Build (runIdx, runText, startGlobal) excluding OMath-bearing runs.
        var runSpans: [(runIdx: Int, text: String, startGlobal: Int)] = []
        var globalOffset = 0
        for (i, run) in para.runs.enumerated() {
            if let raw = run.rawXML, raw.contains(":oMath") || raw.contains("<oMath")
                || raw.contains(":oMathPara") || raw.contains("<oMathPara") {
                continue
            }
            runSpans.append((i, run.text, globalOffset))
            globalOffset += run.text.utf16.count
        }

        let combined = runSpans.map { $0.text }.joined()
        let combinedUtf16 = Array(combined.utf16)
        guard combinedUtf16.count >= anchorUtf16.count else { return nil }

        var occurrencesFound = 0
        var searchStart = 0
        while searchStart + anchorUtf16.count <= combinedUtf16.count {
            var match = true
            for j in 0..<anchorUtf16.count {
                if combinedUtf16[searchStart + j] != anchorUtf16[j] {
                    match = false
                    break
                }
            }
            if match {
                occurrencesFound += 1
                if occurrencesFound == instance {
                    let globalStart = searchStart
                    let globalEnd = searchStart + anchorUtf16.count

                    // Find run containing globalStart.
                    var startSpan: (runIdx: Int, text: String, startGlobal: Int)? = nil
                    for span in runSpans {
                        let runEnd = span.startGlobal + span.text.utf16.count
                        if globalStart >= span.startGlobal && globalStart < runEnd {
                            startSpan = span
                            break
                        }
                    }
                    // Find run containing globalEnd-1 (last anchor char).
                    var endSpan: (runIdx: Int, text: String, startGlobal: Int)? = nil
                    let lastCharGlobal = globalEnd - 1
                    for span in runSpans {
                        let runEnd = span.startGlobal + span.text.utf16.count
                        if lastCharGlobal >= span.startGlobal && lastCharGlobal < runEnd {
                            endSpan = span
                            break
                        }
                    }
                    guard let start = startSpan, let end = endSpan else { return nil }

                    return RunAnchorResolution(
                        startRunIdx: start.runIdx,
                        startOffsetInStartRun: globalStart - start.startGlobal,
                        endRunIdx: end.runIdx,
                        endOffsetInEndRun: globalEnd - end.startGlobal
                    )
                }
                searchStart += 1
            } else {
                searchStart += 1
            }
        }
        return nil
    }

    /// Splice OMath as a direct child of `<w:p>` via `unrecognizedChildren`.
    private static func spliceAsDirectChild(
        into targetPara: inout Paragraph,
        omath: ExtractedOMath,
        position: OMathSplicePosition
    ) throws {
        var newPos: Int
        switch position {
        case .atStart:
            let allPositions = paragraphAllPositions(targetPara)
            newPos = max(1, (allPositions.min() ?? 1) - 1)

        case .atEnd, .afterText, .beforeText:
            // PsychQuant/ooxml-swift#122: `.afterText`/`.beforeText` on a
            // direct-child OMath fall back to end-of-paragraph as a v0.1
            // simplification (direct-child OMath is rarely mid-paragraph in
            // practice), so all three cases share the same "true end" rule
            // as `.atEnd` — see `materializeZeroPositionCarriers`'s doc
            // comment for why a plain `max(positions) + 1` is insufficient
            // whenever the paragraph has any nil/zero-position carrier.
            let materializedMax = Self.materializeZeroPositionCarriers(in: &targetPara)
            newPos = materializedMax + 1
        }

        // PsychQuant/ooxml-swift#124: reuse the extracted root's own local name
        // (`oMath` or `oMathPara`) instead of hardcoding `"oMath"` — a spliced
        // `oMathPara` must keep disagreeing typed metadata from ever existing.
        targetPara.unrecognizedChildren.append(
            UnrecognizedChild(name: omath.rootName, rawXML: omath.xml, position: newPos)
        )
    }

    private static func paragraphAllPositions(_ para: Paragraph) -> [Int] {
        var positions: [Int] = []
        positions += para.runs.compactMap { $0.position }
        positions += para.unrecognizedChildren.compactMap { $0.position }
        positions += para.bookmarkMarkers.compactMap { $0.position }
        positions += para.commentRangeMarkers.compactMap { $0.position }
        positions += para.permissionRangeMarkers.compactMap { $0.position }
        positions += para.proofErrorMarkers.compactMap { $0.position }
        positions += para.smartTags.compactMap { $0.position }
        positions += para.customXmlBlocks.compactMap { $0.position }
        positions += para.bidiOverrides.compactMap { $0.position }
        positions += para.contentControls.compactMap { $0.position }
        // PsychQuant/ooxml-swift#122: these three collections are also part
        // of `Paragraph`'s 13 position-indexed carriers (see
        // `Paragraph.sortByPositionEntries()`), but were missing from this
        // sweep — an existing positive-position hyperlink / fieldSimple /
        // alternateContent was invisible to `.atStart`/`.atEnd` boundary
        // computation before this fix.
        positions += para.hyperlinks.compactMap { $0.position }
        positions += para.fieldSimples.compactMap { $0.position }
        positions += para.alternateContents.compactMap { $0.position }
        positions += para.notePositions.all
        return positions
    }

    /// PsychQuant/ooxml-swift#122: assigns positive positions (continuing
    /// from the current maximum across all 13 position-indexed carriers) to
    /// any nil/zero-position ("API-built") entries, in the same relative
    /// order `Paragraph.sortByPositionPostContentXML()` currently emits them
    /// — preserving their existing serialization order while making them
    /// addressable by a strictly larger position than anything else in the
    /// paragraph. Returns the new maximum position across all carriers
    /// after materialization (0 if the paragraph has no positioned content
    /// at all).
    ///
    /// This exists because `Paragraph.toXMLSortedByPosition()` always emits
    /// its whole sorted section (any positive-position entry) BEFORE its
    /// fixed post-content section (any nil/zero-position entry) — no
    /// positive position, however large, can serialize after a
    /// zero-position entry. A true "insert after everything" therefore
    /// cannot be achieved by just picking `max(existingPositions) + 1`; any
    /// zero-position entries must first be promoted into the sorted section
    /// so the new entry can be placed after them too.
    ///
    /// Scope note: this handles the reproductions in the issue (API-built
    /// text Runs, and mixed Run / direct-child / wrapper carriers). It does
    /// NOT attempt to handle negative positions, `Int.max` collisions, or
    /// paragraphs in tree-backed mode (`Paragraph.xmlNode != nil`) — none of
    /// `DocxReader.parseParagraph`'s output (used throughout this splice API
    /// and its test suite) is tree-backed, so this is an existing,
    /// unaffected limitation, not a regression.
    private static func materializeZeroPositionCarriers(in para: inout Paragraph) -> Int {
        var next = paragraphAllPositions(para).max() ?? 0

        // Same relative order as `Paragraph.sortByPositionPostContentXML()`.
        for i in para.contentControls.indices where (para.contentControls[i].position ?? 0) == 0 {
            next += 1
            para.contentControls[i].position = next
        }
        for i in para.runs.indices where (para.runs[i].position ?? 0) == 0 {
            next += 1
            para.runs[i].position = next
        }
        for i in para.hyperlinks.indices where (para.hyperlinks[i].position ?? 0) == 0 {
            next += 1
            para.hyperlinks[i].position = next
        }
        for i in para.fieldSimples.indices where (para.fieldSimples[i].position ?? 0) == 0 {
            next += 1
            para.fieldSimples[i].position = next
        }
        for i in para.alternateContents.indices where (para.alternateContents[i].position ?? 0) == 0 {
            next += 1
            para.alternateContents[i].position = next
        }
        for i in para.bookmarkMarkers.indices where (para.bookmarkMarkers[i].position ?? 0) == 0 {
            next += 1
            para.bookmarkMarkers[i].position = next
        }
        for i in para.commentRangeMarkers.indices where (para.commentRangeMarkers[i].position ?? 0) == 0 {
            next += 1
            para.commentRangeMarkers[i].position = next
        }
        for i in para.permissionRangeMarkers.indices where (para.permissionRangeMarkers[i].position ?? 0) == 0 {
            next += 1
            para.permissionRangeMarkers[i].position = next
        }
        for i in para.proofErrorMarkers.indices where (para.proofErrorMarkers[i].position ?? 0) == 0 {
            next += 1
            para.proofErrorMarkers[i].position = next
        }
        for i in para.smartTags.indices where (para.smartTags[i].position ?? 0) == 0 {
            next += 1
            para.smartTags[i].position = next
        }
        for i in para.customXmlBlocks.indices where (para.customXmlBlocks[i].position ?? 0) == 0 {
            next += 1
            para.customXmlBlocks[i].position = next
        }
        for i in para.bidiOverrides.indices where (para.bidiOverrides[i].position ?? 0) == 0 {
            next += 1
            para.bidiOverrides[i].position = next
        }
        for i in para.unrecognizedChildren.indices where (para.unrecognizedChildren[i].position ?? 0) == 0 {
            next += 1
            para.unrecognizedChildren[i].position = next
        }
        // References of notes added through the API are bare ids without a
        // position of their own (#205).
        for id in para.footnoteIds where para.notePositions.footnotes[id] == nil {
            next += 1
            para.notePositions.footnotes[id] = next
        }
        for id in para.endnoteIds where para.notePositions.endnotes[id] == nil {
            next += 1
            para.notePositions.endnotes[id] = next
        }

        return next
    }

    /// For each extracted OMath in source order, derive a context anchor (~N chars of
    /// plain prose immediately preceding the OMath) for batch splice.
    ///
    /// Walks runs in array order, accumulating text. When we hit a Run whose rawXML
    /// matches `extracted[i].xml`, we capture the `charsBefore`-trailing chars of the
    /// concatenated prose so far.
    ///
    /// PsychQuant/ooxml-swift#125: returns `[String?]`, not `[String]`. `nil`
    /// means "this extracted OMath could not be matched back to a source Run
    /// at all" (an extraction/normalization bug, or a structural mismatch);
    /// `""` means "matched, and there was no preceding prose" (the OMath is
    /// the first thing in the paragraph). Collapsing both into the same `""`
    /// sentinel was the root cause of #125's leading-OMath misplacement —
    /// callers could not tell "genuinely at the start" from "we lost track
    /// of this equation".
    internal static func deriveContextAnchors(
        from sourceParagraph: Paragraph,
        forExtracted extracted: [ExtractedOMath],
        charsBefore: Int
    ) -> [String?] {
        var anchors = [String?](repeating: nil, count: extracted.count)
        var matchedExtractedIndices = Set<Int>()
        var proseAccumulator = ""

        // Walk runs in array order; whenever a run's rawXML matches an extracted OMath,
        // capture the trailing N chars of proseAccumulator.
        for run in sourceParagraph.runs {
            if let raw = run.rawXML,
               (raw.contains(":oMath") || raw.contains("<oMath") || raw.contains(":oMathPara") || raw.contains("<oMathPara")) {
                // Find which extracted index this run corresponds to. Compare
                // after the SAME `ensureXmlnsDeclared` normalization extraction
                // itself applied to `ex.xml` (PsychQuant/ooxml-swift#125):
                // extraction may inject a self-contained root `xmlns:` onto
                // `ex.xml` that the original Run's `rawXML` never had, so a
                // raw byte comparison (`ex.xml == raw`) could spuriously fail
                // to match a run to its own extracted entry.
                let normalizedRaw = OMathExtractor.ensureXmlnsDeclared(in: raw)
                for (i, ex) in extracted.enumerated() where !matchedExtractedIndices.contains(i) {
                    if ex.kind == .inRun && ex.xml == normalizedRaw {
                        let trailing = String(proseAccumulator.suffix(charsBefore)).trimmingCharacters(in: .whitespaces)
                        anchors[i] = trailing
                        matchedExtractedIndices.insert(i)
                        break
                    }
                }
                continue
            }
            proseAccumulator += run.text
        }

        // Direct-child OMath in unrecognizedChildren — derive from its source position
        // by walking runs up to that position.
        for (i, ex) in extracted.enumerated() where ex.kind == .directChild && !matchedExtractedIndices.contains(i) {
            // For direct-child OMath, use the prose accumulated up to the OMath's position.
            // (Best-effort — direct-child OMath typically doesn't have meaningful surrounding prose.)
            guard let omathPos = ex.sourcePosition else { continue }
            var prose = ""
            for run in sourceParagraph.runs {
                if let runPos = run.position, runPos < omathPos {
                    if run.rawXML?.contains("oMath") != true {
                        prose += run.text
                    }
                }
            }
            anchors[i] = String(prose.suffix(charsBefore)).trimmingCharacters(in: .whitespaces)
        }

        return anchors
    }
}

// MARK: - String UTF-16 helpers

private extension String {
    /// Construct a String from a UTF-16 unit sequence (e.g. `String.UTF16View.SubSequence`)
    /// via NSString bridge. Returns nil for empty sequences only when explicitly empty;
    /// the bridge always succeeds for finite input.
    init?<S: Sequence>(_ utf16: S) where S.Element == UInt16 {
        let array = Array(utf16)
        let ns = NSString(characters: array, length: array.count)
        self = ns as String
    }
}
