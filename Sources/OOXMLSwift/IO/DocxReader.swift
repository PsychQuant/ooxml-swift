import Foundation

/// DOCX 檔案讀取器
public struct DocxReader {

    /// When `true`, the parser writes one line to stderr for each direct child
    /// of `<w:p>` whose local name is not recognized by `parseParagraph`. Use
    /// during development / tests to surface parser coverage gaps. Default
    /// `false` — production parses have zero overhead (the flag is checked
    /// before any string formatting).
    ///
    /// Not thread-safe for concurrent toggles during parallel parses. Toggle at
    /// test setup / teardown, not during document parsing.
    public static var debugLoggingEnabled: Bool = false

    /// Direct-child element local names of `<w:p>` that have already been
    /// consumed by a dedicated parser BEFORE `parseParagraph`'s child walker
    /// runs (currently just `pPr` via `parseParagraphProperties`). Filtered
    /// at loop entry so they cannot reach `unrecognizedChildren.append` in
    /// the `default` branch — see PsychQuant/ooxml-swift#4 (v0.21.1+) for
    /// the regression-guard rationale and the v0.19.0 → v0.19.1 hot-fix
    /// history that motivated this structural defense.
    ///
    /// Grow this set when adding new walker-pre steps (e.g., a future
    /// "pre-scan footnoteReference" pass).
    ///
    /// Asymmetry note (#15): `parseRun` uses a function-local
    /// `recognizedRunChildren` allowlist (declared near the end of `parseRun`,
    /// see the typed-handler block) instead of a static pre-consumed set. The
    /// patterns are intentionally different — `parseRun` has only one
    /// pre-consumer (`rPr` via `parseRunProperties`) and its recognized-set IS
    /// the natural typed-handler coverage, while `parseParagraph`'s
    /// pre-consumer (`pPr`) is structurally distinct from its typed handlers
    /// and benefits from `@testable` static introspection (#4). If `parseRun`
    /// ever gets a second pre-consumer, migrate to a parallel static
    /// `runWalkerPreConsumed` for symmetry.
    ///
    /// Foreign-namespace asymmetry note (#14): this set's `localName ==
    /// "pPr"` match is **prefix-agnostic** — `<x:pPr xmlns:x="other-ns">` is
    /// silently filtered here, while `parseParagraphProperties` (see
    /// `parseParagraph` body) consumes only `w:pPr` (prefix-qualified). Net
    /// effect: foreign-namespace pPr is silently dropped (neither parsed nor
    /// preserved). Intentional: ECMA-376 defines `<w:pPr>` only in the
    /// wordprocessingml/2006/main namespace; silent-drop is the conservative
    /// response to malformed input. If `walkerPreConsumed` is ever extended
    /// (e.g., add `"sectPr"`), update both sites in lockstep.
    internal static let walkerPreConsumed: Set<String> = ["pPr"]

    /// v3.12.0+ (#168): direct children of `<w:pPr>` (qualified `w:` names —
    /// v3.13.0+, #175) that `parseParagraphProperties` extracts into a typed
    /// `ParagraphProperties` field, or that `Paragraph` emits itself
    /// (`sectPr`, `pPrChange`). Anything
    /// else — `<w:kinsoku>`, `<w:snapToGrid>`, `<w:widowControl>`,
    /// `<w:wordWrap>`, and the rest of CT_PPrBase's long tail — is captured
    /// verbatim into `ParagraphProperties.rawChildren` instead of being
    /// silently dropped.
    ///
    /// Excluded from raw capture on purpose:
    /// - `pPrChange` is consumed separately (see the `pPrChange` handling in
    ///   `parseParagraph`, right after this function returns) into a typed
    ///   `Revision` + `previousProperties`; raw-capturing it too would
    ///   duplicate it in the writer's output (once from that revision path,
    ///   once verbatim from `rawChildren`).
    /// - `sectPr` (mid-body section break) is read into `sectionBreak` and
    ///   `sourceSection` (#228), and `Paragraph` emits it after
    ///   `ParagraphProperties.toXML()`; a raw-captured copy would put two
    ///   `<w:sectPr>` in one `<w:pPr>`.
    /// - `pBdr` (border) and `shd` (shading) — v3.13.0+ (#176): typed-
    ///   extracted into `ParagraphProperties.border` / `.shading` (plus the
    ///   verbatim source element in `sourceBorder` / `sourceShading`, emitted
    ///   while the typed value still equals its read-time projection). They
    ///   MUST stay in this set, exactly like `pStyle` and `jc`: raw-capturing
    ///   them as well would emit a second `<w:pBdr>` / `<w:shd>` next to the
    ///   typed one (Codex round-2 review of #168, HIGH finding #1; round-3,
    ///   LOW finding #1). Before #176 they were in this set but NOT
    ///   typed-extracted, so every typed re-serialization silently dropped
    ///   every paragraph's borders and shading.
    ///
    /// Grow this set in lockstep with `parseParagraphProperties` (or with any
    /// other typed field/setter for a pPr child) whenever a new one gains
    /// typed extraction or a typed setter — otherwise the typed side and
    /// `rawChildren` can both carry the same source element.
    internal static let recognizedPPrChildNames: Set<String> = [
        "pStyle", "jc", "spacing", "ind", "numPr",
        "keepNext", "keepLines", "pageBreakBefore",
        "rPr", "pPrChange", "sectPr", "pBdr", "shd",
    ]

    // MARK: - Whitespace overlay context (#59 sub-stack B, v0.19.10+)

    /// Per-part whitespace recovery context. Class (not struct) so the counter
    /// mutates through a static `let` reference without `inout` plumbing through
    /// 8 `parseRun` call sites. Single-threaded use only — DocxReader is serial
    /// post-#41 fix.
    internal final class WhitespaceParseContext {
        let overlay: WhitespaceOverlay
        var counter: Int = 0
        /// v0.19.11+ (#59 B-CONT P1, R5 finding): independent counter for
        /// `<w:delText>` elements (DOM walks them via separate `forName: "w:delText"`
        /// query, not interleaved with `<w:t>`).
        var delTextCounter: Int = 0
        init(overlay: WhitespaceOverlay) { self.overlay = overlay }
    }

    /// The whitespace context of a part, whose `document` was parsed from
    /// `tree`. Also puts the whitespace-only texts Foundation dropped back into
    /// `document`, so the raw copies the reader takes of its elements have them
    /// (#249). The counters stay in use for what was not put back.
    private static func whitespaceContext(for document: XMLDocument, readFrom tree: XmlTree) -> WhitespaceParseContext {
        if let root = document.rootElement() {
            WhitespaceOverlay.restorePreservedText(in: root, from: tree.root)
        }
        return WhitespaceParseContext(overlay: WhitespaceOverlay(scanning: tree.sourceBytes))
    }

    /// Active whitespace context for the part being parsed. Set by
    /// `withWhitespaceContext` at part-parse boundaries, consulted by `parseRun`
    /// for each `<w:t>` element. nil when no whitespace recovery is needed
    /// (e.g., during `parseStyles`, where whitespace-significance doesn't apply).
    internal static var currentWhitespaceContext: WhitespaceParseContext?

    /// PsychQuant/che-word-mcp#275 round 4: the registry that keeps revision
    /// ids unique per kind while a package is read (nil for parser-only
    /// callers, which keep the ids they read).
    internal static var currentRevisionIdRegistry: RevisionIdRegistry?

    /// The id a revision read as `id` keeps (see `RevisionIdRegistry`).
    static func claimRevisionId(_ id: Int, _ type: RevisionType, mixed: Bool = false) -> Int {
        currentRevisionIdRegistry?.claim(id, type, mixed: mixed) ?? id
    }

    /// `claimRevisionId` for an `<w:ins>` / `<w:del>` / move wrapper. A
    /// wrapper kept as raw XML gets a fresh id written into its element too,
    /// since its raw copy is what the writer emits.
    static func claimWrapperRevisionId(_ element: XMLElement, _ type: RevisionType) -> Int {
        let read = Int(element.attribute(forName: "w:id")?.stringValue ?? "0") ?? 0
        let mixed = hasNonRunChild(element)
        let id = claimRevisionId(read, type, mixed: mixed)
        if mixed, id != read { element.attribute(forName: "w:id")?.stringValue = String(id) }
        return id
    }

    /// Set the whitespace context for the duration of `block`, then restore
    /// the previous context. Use at part-parse boundaries (one per
    /// `XMLDocument(data:)` for `<w:t>`-bearing parts: document, header*, footer*,
    /// footnotes, endnotes, comments).
    internal static func withWhitespaceContext<T>(
        _ context: WhitespaceParseContext?,
        _ block: () throws -> T
    ) rethrows -> T {
        let prev = currentWhitespaceContext
        currentWhitespaceContext = context
        defer { currentWhitespaceContext = prev }
        return try block()
    }

    /// v0.19.11+ (#59 B-CONT P0-B): advance the active whitespace counter
    /// by the number of `<w:t>` elements in a raw-XML subtree the parser is
    /// about to skip (raw-capture). Keeps the `WhitespaceOverlay` source-order
    /// counter in sync with the parser's actual `parseRun` visit count.
    ///
    /// No-op when no context is active (e.g., parts not wrapped with
    /// `withWhitespaceContext`, hand-driven parser-only tests).
    ///
    /// Called from raw-capture sites:
    ///   - `parseBodyChildren` `.rawBlockElement` capture (sub-stack A path)
    ///   - `parseInsRevisionWrapper` non-run-child paths (`<w:ins>`, `<w:del>`,
    ///     `<w:moveFrom>`, `<w:moveTo>`)
    ///   - `parseAlternateContent` `<mc:Choice>` skip
    ///   - `parseParagraph` unrecognized-child catch-all (line ~1200)
    internal static func advanceWhitespaceCounter(forSkippedXML xml: String, includeDelText: Bool = true) {
        guard let ctx = currentWhitespaceContext else { return }
        ctx.counter += WhitespaceOverlay.countWtElements(in: xml)
        // v0.19.11+ (#59 B-CONT P1): also advance delText counter — raw-captured
        // wrappers can contain `<w:delText>` elements (e.g., `<w:del>` with
        // non-run children). Same desync class as `<w:t>`.
        // v0.19.13+ (#59 B-CONT-2-CONT, R2 finding): the `includeDelText: false`
        // mode is used by parseRun's rawElements path when capturing a `<w:delText>`
        // direct child of `<w:r>` — the explicit `<w:del>` loop at line ~970-993
        // already advances delTextCounter. Without this opt-out, advancing again
        // here would double-count.
        if includeDelText {
            ctx.delTextCounter += WhitespaceOverlay.countDelTextElements(in: xml)
        }
    }

    /// The same for an element.
    private static func advanceWhitespaceCounter(forSkipped element: XMLElement, includeDelText: Bool = true) {
        advanceWhitespaceCounter(
            forSkippedXML: element.xmlString(options: .nodeCompactEmptyElement), includeDelText: includeDelText)
    }

    /// The same for an inline content control, whose raw text is kept in
    /// pieces around its nested controls.
    private static func advanceWhitespaceCounter(forSkipped control: ContentControl) {
        let pieces = control.contentOrder?.pieces ?? [control.content]
        for (index, piece) in pieces.enumerated() {
            advanceWhitespaceCounter(forSkippedXML: piece)
            if index < control.children.count { advanceWhitespaceCounter(forSkipped: control.children[index]) }
        }
    }

    private static let relationshipIdPattern = try! NSRegularExpression(
        pattern: #"<w:hyperlink\b[^>]*?\br:id="([^"]+)""#)

    /// See `Paragraph.rawInlineNotes`; nil when there is nothing to note.
    @inline(never)
    private static func rawInlineNotes(
        for paragraph: Paragraph, relationships: RelationshipsCollection
    ) -> RawInlineNotes? {
        func contents(_ control: ContentControl) -> [String] {
            [control.content] + control.children.flatMap(contents)
        }
        var raw = paragraph.unrecognizedChildren.map(\.rawXML)
        raw += paragraph.smartTags.map(\.rawXML)
        raw += paragraph.customXmlBlocks.map(\.rawXML)
        raw += paragraph.bidiOverrides.map(\.rawXML)
        raw += paragraph.alternateContents.map(\.rawXML)
        raw += paragraph.contentControls.flatMap(contents)
        for child in paragraph.fieldSimples.flatMap({ $0.content?.children ?? [] }) {
            if case .rawXML(let xml) = child { raw.append(xml) }
        }
        var targets: [String: String] = [:]
        for xml in raw where xml.contains("<w:hyperlink") {
            let source = xml as NSString
            for match in relationshipIdPattern.matches(
                in: xml, range: NSRange(location: 0, length: source.length)) {
                let id = source.substring(with: match.range(at: 1))
                targets[id] = relationships.relationships
                    .first { $0.id == id && $0.type == .hyperlink }?.target
            }
        }
        guard !targets.isEmpty else { return nil }
        return RawInlineNotes(hyperlinkTargets: targets)
    }

    /// 讀取 .docx 檔案並解析為 WordDocument
    ///
    /// - Parameter url: source `.docx` URL
    /// - Parameter wireTreeBackedViews: when `true`, after the typed model is
    ///   constructed, body-level Paragraph and Table values in `body.children`
    ///   are wired to their corresponding `<w:p>` / `<w:tbl>` `XmlNode` from
    ///   `xmlTrees["word/document.xml"]`. Default `false` preserves the
    ///   v0.31.1 detached-typed-view contract — every Reader-produced typed
    ///   value has `xmlNode == nil`. Opt-in to `true` when downstream code
    ///   needs `paragraph.id` / `table.id` for op-log addressing (Phase 2).
    /// - Parameter limits: how far the package may expand and how large one
    ///   part may be read into memory before it is refused
    ///   (PsychQuant/ooxml-swift#130). Defaults to `ZipHelper.defaultLimits`.
    public static func read(from url: URL,
                            wireTreeBackedViews: Bool = false,
                            limits: ZipHelper.Limits = ZipHelper.defaultLimits) throws -> WordDocument {
        guard FileManager.default.fileExists(atPath: url.path) else {
            throw WordError.fileNotFound(url.path)
        }

        // 1. 解壓縮 ZIP
        let tempDir = try ZipHelper.unzip(url, limits: limits)

        // tempDir is retained on the returned WordDocument for preserve-by-default
        // round-trip fidelity (v0.12.0+). Only clean up on error paths — success
        // hands ownership to the document via `preservedArchive`. Caller releases
        // via `WordDocument.close()`.
        var transferOwnership = false
        defer {
            if !transferOwnership {
                ZipHelper.cleanup(tempDir)
            }
        }

        // 2. 讀取關係檔案 word/_rels/document.xml.rels
        let relationships = try parseRelationships(from: tempDir)
        // PsychQuant/ooxml-swift#173: the tree form of the same rels part,
        // for styles/theme/fontTable/numbering relationship resolution
        // below (`RelationshipsCollection` above is the flattened form
        // header/footer/hyperlink resolution needs; `ProfileXML.implicitPart`
        // needs the tree).
        let mainRelsTree = try relationshipsTree(at: tempDir.appendingPathComponent("word/_rels/document.xml.rels"))

        // PsychQuant/ooxml-swift#173: which part is the main part, per the
        // package-level `_rels/.rels`'s `officeDocument` relationship.
        // "Falls back to `word/document.xml`" below covers exactly two
        // cases (Codex R1 LOW-7 — precision, not scope: neither is a
        // fallback FROM an error): `_rels/.rels` absent, and it present
        // but naming no `officeDocument` relationship (or one that
        // resolves ambiguously — duplicate/External/trailing-slash — see
        // `mainPartTarget`). `relationshipsTree(at:)` itself is a plain
        // `try`, not `try?`: a genuinely malformed rels part (unparsable
        // XML, disallowed DTD, unsupported encoding) still fails the read,
        // as it always has — this reader does not silently swallow a
        // parse or security error to keep reading. Only a CLEAN,
        // unambiguous resolution to something other than `word/document.xml`
        // is acted on, and deliberately as a loud refusal rather than a
        // silent partial read: honouring it fully would mean re-deriving
        // every header/footer/style/rels lookup below relative to the
        // resolved part's own directory (they are presently hardcoded to
        // `word/`), which is out of scope here — no Word-authored `.docx`
        // ever uses a non-default main part, so failing loud on the rare
        // package that does is safer than
        // guessing which of `word/document.xml` or the resolved part
        // reflects the author's intent while headers/footers/hyperlinks
        // silently come up empty either way.
        let packageRelsTree = try relationshipsTree(at: tempDir.appendingPathComponent("_rels/.rels"))
        if let mainPart = (try? ProfileXML.mainPartTarget(in: packageRelsTree)) ?? nil, mainPart.name != "word/document.xml" {
            throw WordError.parseError(
                "_rels/.rels 的 officeDocument relationship 解析為「\(mainPart.name)」，不是 word/document.xml；"
                    + "目前的 reader 不支援非預設位置的主 part（PsychQuant/ooxml-swift#173 已知限制）")
        }

        // 3. 提取圖片資源
        let imageExtraction = try extractImages(from: tempDir, relationships: relationships)

        // PsychQuant/che-word-mcp#275 round 4: revision ids unique per kind
        // across every part; fresh ids avoid every id in the file.
        let revisionIdRegistry = RevisionIdRegistry(fileIds: RevisionIdRegistry.revisionIds(inPackageAt: tempDir))
        let previousRevisionIdRegistry = currentRevisionIdRegistry
        currentRevisionIdRegistry = revisionIdRegistry
        defer { currentRevisionIdRegistry = previousRevisionIdRegistry }

        // 4. 讀取 document.xml
        let documentURL = tempDir.appendingPathComponent("word/document.xml")
        guard FileManager.default.fileExists(atPath: documentURL.path) else {
            throw WordError.parseError("找不到 word/document.xml")
        }

        let documentData = try ZipHelper.readPart(at: documentURL, describedAs: "word/document.xml", limits: limits)
        try Self.rejectDTD(documentData, part: "word/document.xml")

        // 5. 讀取 styles.xml（先解析，用於語義標註）
        var document = WordDocument()

        // v1.0 (word-aligned-state-sync task 6.1): the tree is the ONLY path
        // that reads XML bytes from disk. The typed model parses the tree's
        // serialization — typed views are structurally a projection of the
        // tree (`typed = f(tree)`), and any tree lossless gap would surface
        // immediately as a typed-parse difference in round-trip tests.
        //
        // PsychQuant/ooxml-swift#171: `documentData` is gated through
        // `utf8TreeInputData` first — same rule as word/styles.xml (#214) —
        // so the tree below decodes the SAME bytes a genuinely non-UTF-8,
        // non-UTF-16 document.xml would previously have decoded with U+FFFD
        // replacement characters; that class of document is now refused
        // instead of silently corrupted.
        let documentTree = try XmlTreeReader.parse(Self.utf8TreeInputData(documentData, part: "word/document.xml"))
        document.xmlTrees["word/document.xml"] = documentTree
        let projectedDocumentData = try XmlTreeWriter.serialize(documentTree)
        // PsychQuant/ooxml-swift#171 (was macdoc#214, characterization not
        // endorsement — now fixed, testReaderDocumentPartTypedTextFollowsDeclarationWhileTreeStaysUTF8
        // replaced by testReaderDocumentPartTypedModelAgreesWithTreeRegardlessOfDeclaration):
        // `projectedDocumentData` above keeps the ORIGINAL declaration
        // (whatever it said) — it is what `xmlTrees["word/document.xml"]`
        // round-trips through for byte-exact preservation of untouched
        // content, and what `parseDocumentRootAttributes` below reads. The
        // TYPED MODEL must NOT be built from it: `XMLDocument(data:)`
        // honours a declaration `XmlTreeReader` above ignored, so for a
        // part declaring e.g. ISO-8859-1 whose bytes are valid UTF-8, typed
        // text used to read differently from the tree's text, and a save
        // after an edit used to silently change what Word shows for
        // UNEDITED text (the declaration got rewritten to UTF-8 over kept,
        // differently-encoded bytes). Building the typed model from a
        // FRESH, always-UTF-8-labeled re-serialization of the SAME tree
        // (`typedModelInputXML`) makes it agree with the tree by
        // construction, whatever the source declaration said.
        let documentXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: documentTree), options: [])

        // 5a. v0.19.0+ (PsychQuant/che-word-mcp#56): preserve every attribute
        // (xmlns:* declarations, mc:Ignorable, anything else) on the source
        // <w:document> root so DocxWriter can rebuild the open tag verbatim
        // instead of collapsing to the hardcoded xmlns:w + xmlns:r pair.
        // Without this, libxml2 reports "unbound prefix" on every body element
        // that references an undeclared namespace.
        //
        // Foundation's XMLDocument (libxml2 under the hood) splits namespace
        // declarations onto `XMLNode.namespaces` (separate from `attributes`)
        // and silently drops xmlns:* prefixes that are not referenced in the
        // tree it can see — so to capture the source set verbatim we re-parse
        // the root open tag from raw bytes instead of relying on the DOM.
        document.documentRootAttributes = try Self.parseDocumentRootAttributes(from: projectedDocumentData)

        try Self.readStylesPart(mainRelsTree: mainRelsTree, tempDir: tempDir, document: &document)

        try Self.readNumberingPart(mainRelsTree: mainRelsTree, tempDir: tempDir, document: &document)

        try Self.readSettingsPart(tempDir: tempDir, document: &document)

        try Self.parseBodyAndSectionProperties(documentXML: documentXML, relationships: relationships, documentTree: documentTree, document: &document)

        document.images = imageExtraction.images
        document.imageTargetContainmentFailures = imageExtraction.containmentFailures

        // PsychQuant/ooxml-swift#246: the writer owns every relationship of
        // the hyperlink type (`DocxWriter.typedManagedRelationshipTypes`) and
        // drops a source row of an owned type the typed model does not list.
        // This list used to stay empty for a document read from disk, so the
        // first rewrite of `word/_rels/document.xml.rels` removed every
        // hyperlink relationship of the source while `word/document.xml` kept
        // pointing at them. `hyperlinkRelationships` matches the exact type
        // string the writer owns: a strict-namespace hyperlink row is not
        // owned by the writer and is preserved by the merge as it always was.
        document.hyperlinkReferences = relationships.hyperlinkRelationships.map {
            HyperlinkReference(relationshipId: $0.id, url: $0.target)
        }

        // v0.19.4+ (#56 R3-NEW-5): nextBookmarkId calibration moved AFTER
        // all parts (body + headers + footers + footnotes + endnotes) load.
        // Pre-v0.19.4 (R2 P1-1) calibration scanned only body.children's
        // top-level `.paragraph` cases — missed table cells, block-level SDT
        // children, and ran BEFORE headers/footers/footnotes/endnotes were
        // even parsed. A document with bookmark id 99 inside a table cell or
        // any header would false-succeed at calibration → subsequent
        // insertBookmark allocates id 1 → collision with source id 99 →
        // silent overwrite or Word schema reject. The post-load scan below
        // walks every part recursively. See R3-NEW-5 in spectra change
        // `che-word-mcp-issue-56-r3-stack-completion`.

        try Self.readHeaders(relationships: relationships, tempDir: tempDir, document: &document)

        try Self.readFooters(relationships: relationships, tempDir: tempDir, document: &document)

        try Self.readFootnotesPart(relationships: relationships, tempDir: tempDir, document: &document)

        try Self.readEndnotesPart(relationships: relationships, tempDir: tempDir, document: &document)

        try Self.readCorePropertiesPart(tempDir: tempDir, document: &document)

        try Self.readCommentsPart(tempDir: tempDir, document: &document)

        Self.linkCommentParagraphIndices(document: &document)

        Self.propagateAllRevisions(document: &document)
        try Self.readCommentsExtendedPart(tempDir: tempDir, document: &document)

        Self.calibrateNextBookmarkId(document: &document)

        // Hand tempDir ownership to the returned WordDocument. Caller MUST call
        // `doc.close()` when finished to release it (otherwise the tempDir leaks
        // until process exit; macOS reclaims `/tmp` on reboot).
        document.preservedArchive = PreservedArchive(tempDir: tempDir)
        transferOwnership = true

        Self.wireTreeBackedBodyViews(wireTreeBackedViews: wireTreeBackedViews, document: &document)

        Self.sweepRemainingXMLParts(tempDir: tempDir, document: &document)

        // v0.13.0+: clear modifiedParts to empty as the final step before returning.
        // Guarantees freshly loaded documents start with `modifiedParts.isEmpty == true`,
        // so DocxWriter overlay mode skips every typed-part writer until the caller
        // mutates the typed model.
        document.modifiedParts.removeAll()

        // PsychQuant/ooxml-swift#133: stamp each body block with where it was
        // read and remember the body, so a typed-dirty save rewrites only the
        // blocks that changed. #129: tree-backed reads too. Their values share
        // tree nodes with the snapshot, so a block's typed serialization at
        // save time reflects the live tree; surgery relies on the dirty mark
        // (every XmlNode mutation sets it, nothing clears it) and falls back
        // whenever any node is dirty.
        BodySourceBaseline.install(on: &document)

        // New revision ids must not reuse an id the model does not type
        // (deleted paragraph marks, table-row revisions stay raw).
        document.revisions.reservedIds = revisionIdRegistry.used

        return document
    }


    @inline(never)
    private static func readStylesPart(
        mainRelsTree: XmlNode?,
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // PsychQuant/ooxml-swift#173: read the part the main part's
        // `styles` relationship names, not a fixed default path. Falls
        // back to `word/styles.xml` when there is no such relationship
        // (or it cannot be resolved unambiguously) — see
        // `resolvedFormattingPart`. The content still lands under the
        // canonical `"word/styles.xml"` key below regardless of which
        // on-disk part it came from.
        let stylesPath = Self.resolvedFormattingPart(type: "styles", defaultPath: "word/styles.xml", relationships: mainRelsTree, tempDir: tempDir)
        let stylesURL = tempDir.appendingPathComponent(stylesPath)
        if FileManager.default.fileExists(atPath: stylesURL.path) {
            let stylesData = try Data(contentsOf: stylesURL)
            try Self.rejectDTD(stylesData, part: stylesPath)
            // The lossless tree parser expects UTF-8. Decode other XML
            // encodings through the XML parser; retain the archive bytes for
            // untouched saves and a valid UTF-8 tree for typed edits.
            //
            // PsychQuant/macdoc#214 (decided, locked by
            // testReaderDecodesUTF8ValidStylesAsUTF8DespiteNonUTF8Declaration):
            // bytes that are valid UTF-8 without NUL are decoded as UTF-8 and
            // the XML declaration's `encoding` is NOT consulted — a part
            // declaring ISO-8859-1 or Shift_JIS whose bytes happen to be
            // valid UTF-8 is read as UTF-8 anyway. PsychQuant/ooxml-swift#171
            // extended this exact rule (`utf8TreeInputData`) to every part
            // this reader treats as a tree + typed-model pair, closing the
            // gap that previously existed for word/document.xml and others.
            let treeData = try Self.utf8TreeInputData(stylesData, part: stylesPath)
            let stylesTree = try XmlTreeReader.parse(treeData)
            document.xmlTrees["word/styles.xml"] = stylesTree
            let canonicalStyles = ProfileXML.canonicalWordTree(stylesTree.root)
            let originalStylesXML = try ProfileXML.string(canonicalStyles)
            let stylesXML = try XMLDocument(xmlString: originalStylesXML, options: [])
            document.styles = try parseStyles(from: stylesXML)
            document.latentStyles = parseLatentStyles(from: stylesXML)
            // Retain docDefaults independently of transient carried/tree
            // freshness, so a typed style edit after reopening cannot reset it.
            let defaultsXML = try ProfileXML.child(canonicalStyles, "docDefaults").map { defaults in
                let copy = defaults.deepClone()
                for attr in canonicalStyles.attributes where attr.isNamespaceDeclaration {
                    if !copy.attributes.contains(where: { $0.qualifiedName == attr.qualifiedName }) { copy.attributes.append(attr) }
                }
                return try ProfileXML.string(copy)
            }
            func optionalData(_ path: String) throws -> Data? {
                let url = tempDir.appendingPathComponent(path)
                guard FileManager.default.fileExists(atPath: url.path) else { return nil }
                return try Data(contentsOf: url)
            }
            // PsychQuant/ooxml-swift#173: same relationship resolution as
            // styles, for theme and fontTable.
            let themePath = Self.resolvedFormattingPart(type: "theme", defaultPath: "word/theme/theme1.xml", relationships: mainRelsTree, tempDir: tempDir)
            let fontsPath = Self.resolvedFormattingPart(type: "fontTable", defaultPath: "word/fontTable.xml", relationships: mainRelsTree, tempDir: tempDir)
            document.formattingState = DocumentFormattingState(
                defaultsXML: defaultsXML,
                originalStylesXML: originalStylesXML, baselineStyles: document.styles,
                themeData: try optionalData(themePath), fontsData: try optionalData(fontsPath),
                explicitlyApplied: false)
        }
    }

    @inline(never)
    private static func readNumberingPart(
        mainRelsTree: XmlNode?,
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // 6. 讀取 numbering.xml（可選，用於清單語義標註）
        // PsychQuant/ooxml-swift#173: same relationship resolution as styles.
        let numberingPath = Self.resolvedFormattingPart(type: "numbering", defaultPath: "word/numbering.xml", relationships: mainRelsTree, tempDir: tempDir)
        let numberingURL = tempDir.appendingPathComponent(numberingPath)
        if FileManager.default.fileExists(atPath: numberingURL.path) {
            let numberingData = try Data(contentsOf: numberingURL)
            try Self.rejectDTD(numberingData, part: numberingPath)
            let numberingTree = try XmlTreeReader.parse(Self.utf8TreeInputData(numberingData, part: numberingPath))
            document.xmlTrees["word/numbering.xml"] = numberingTree
            let numberingXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: numberingTree), options: [])
            document.numbering = try parseNumbering(from: numberingXML)
        }
    }

    @inline(never)
    private static func readSettingsPart(
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // v0.31.2+ Settings.xml — loaded into xmlTrees so Phase 2's op log can
        // address settings elements by id, and (task 2.5, #221) so the writer
        // can serialize dirty settings from the tree instead of a template.
        let settingsURL = tempDir.appendingPathComponent("word/settings.xml")
        if FileManager.default.fileExists(atPath: settingsURL.path) {
            let settingsData = try Data(contentsOf: settingsURL)
            try Self.rejectDTD(settingsData, part: "word/settings.xml")
            document.xmlTrees["word/settings.xml"] = try XmlTreeReader.parse(Self.utf8TreeInputData(settingsData, part: "word/settings.xml"))

            // word-aligned-state-sync Phase 1 task 2.5 (#221): typed settings
            // flags are tree-backed. Populate them from the parsed tree so
            // writer-side flag sync (DocxWriter.writeSettings) reflects what
            // the source document — possibly Word itself — already enabled,
            // instead of silently reverting flags the typed model never saw.
            if let settingsRoot = document.xmlTrees["word/settings.xml"]?.root {
                // #227: `w:trackRevisions` is the WordprocessingML element
                // (what Word writes); the legacy `w:trackChanges` spelling is
                // tolerated. See `settingsTrackRevisionsEnabled`.
                document.revisions.settings.enabled = settingsRoot.settingsTrackRevisionsEnabled
                document.evenAndOddHeaders = settingsRoot.children.contains {
                    $0.kind == .element && $0.localName == "evenAndOddHeaders" && $0.settingsOnOffValue
                }
                // #113: `<w:documentProtection>` is read into the typed
                // model. Through the storage, not the public setter: reading
                // must not mark settings.xml dirty.
                document.documentProtectionStorage = settingsRoot.children
                    .first { $0.kind == .element && $0.localName == DocumentProtection.settingsElementName }
                    .map(DocumentProtection.init(settingsElement:))
            }
        }
    }

    @inline(never)
    private static func parseBodyAndSectionProperties(
        documentXML: XMLDocument,
        relationships: RelationshipsCollection,
        documentTree: XmlTree,
        document: inout WordDocument
    ) throws {
        // 7. 解析文件內容（傳入 styles 和 numbering 用於語義標註）
        // v0.19.10+ (#59 sub-stack B): wrap body parse in WhitespaceContext so
        // parseRun can recover whitespace-only `<w:t>` content that Foundation's
        // XMLDocument silently strips at parse time.
        // PsychQuant/ooxml-swift#171: scan the SAME bytes the tree and typed
        // model were built from (`documentTree.sourceBytes`), not the raw
        // archive bytes — identical to `documentData` except when
        // `utf8TreeInputData` transcoded a genuinely UTF-16 document.xml,
        // where scanning the original (still-UTF-16) bytes for ASCII `<w:t>`
        // byte patterns would not find them.
        let bodyWhitespaceContext = Self.whitespaceContext(for: documentXML, readFrom: documentTree)
        document.body = try Self.withWhitespaceContext(bodyWhitespaceContext) {
            try parseBody(
                from: documentXML,
                relationships: relationships,
                styles: document.styles,
                numbering: document.numbering
            )
        }
        // #84: body-level <w:sectPr>. parseBody deliberately skips it (it is
        // not a BodyChild) and nothing else read it, so DocxWriter always
        // emitted a default-constructed SectionProperties — silently swapping
        // the source page size (A4 -> US Letter), margins and docGrid, and
        // dropping header/footer references. Parsed here, after the body, so
        // what the writer emits round-trips.
        if let bodyEl = (try? documentXML.nodes(forXPath: "//*[local-name()='body']"))?
            .first as? XMLElement,
           let sectPrEl = bodyEl.elements(forName: "w:sectPr").last {
            document.sectionProperties = Self.parseSectionProperties(sectPrEl)
        }
    }

    // MARK: - PsychQuant/ooxml-swift#153 R: read() phase extraction
    //
    // `read(from:wireTreeBackedViews:)` used to be one ~830-line function.
    // Under `-Onone` (debug builds), every local variable declared ANYWHERE
    // in a function body gets its own permanent stack slot for the entire
    // duration of that function call — the compiler does not reclaim a
    // slot when its variable goes dead, and it does not matter whether the
    // branch that declares it ever actually runs (an `if let ... =
    // FileManager...fileExists` guard that is false at runtime still
    // reserves the `if` body's locals in the enclosing frame). A function
    // with a dozen sequential "read this optional part, parse it, append
    // it" phases therefore carries the SUM of every phase's locals for its
    // entire body, even for a minimal document that has none of
    // headers/footers/footnotes/endnotes/comments/commentsExtended and
    // hits none of those `if FileManager...fileExists` branches.
    //
    // Measured effect (PsychQuant/ooxml-swift#153 fix report): before this
    // split, reading even a ONE-level, no-optional-parts document on a
    // 512KB thread (Swift concurrency's cooperative-pool worker stack size
    // — the same convention #195 established) required stack headroom
    // above 256KB just for `read()`'s own frame, before any table-nesting
    // recursion even began. That is the same "-Onone frame is the sum of
    // every local, not the peak of any one branch" mechanism #195 found in
    // `Table`/`TableCell`/`Paragraph`'s serializers — here applied to a wide
    // sequential function instead of a deep recursive one: splitting each
    // phase into its own `@inline(never)` function means that phase's
    // locals are freed the moment it returns, instead of staying resident
    // in `read()`'s own frame for the rest of the read.
    //
    // Each helper takes `document` `inout` and mutates the same fields the
    // original inline block did, in the same order — this is a pure
    // extract-function refactor, not a behavior change. `@inline(never)`
    // is required, not decorative: without it the optimizer would be free
    // to fold the callee back into `read()`'s frame (moot in `-Onone`
    // builds specifically, but this repo's release builds are unaffected
    // either way — release stack frames are already small enough that
    // #153 never reproduced there).

    @inline(never)
    private static func readHeaders(
        relationships: RelationshipsCollection,
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // 7b. 讀取 headers (Part C of ooxml-swift#1)
        // v0.13.0+: preserve `originalFileName` from rel.target so multi-instance
        // same-type headers (header1.xml..header6.xml) don't collapse to a single fileName.
        // v0.13.5+ (#55): validate rel.target BEFORE forming the read URL to
        // block path traversal at the read sink (the property setter on
        // Header.originalFileName is defense-in-depth for post-load mutation).
        for rel in relationships.relationships where rel.type == .header {
            // ox-image-target-containment audit: `TargetMode="External"` is
            // never legitimate for a header part (it is an internal XML
            // part, not a hyperlink) — reject it explicitly alongside the
            // pre-existing #55 traversal guard rather than relying on the
            // resulting bogus path simply not existing.
            guard isSafeRelativeOOXMLPath(rel.target), rel.targetMode != "External" else {
                FileHandle.standardError.write(
                    Data("Warning: DocxReader skipped header rel '\(rel.id)' with unsafe target '\(rel.target)' (#55 security baseline)\n".utf8)
                )
                continue
            }
            let headerURL = tempDir.appendingPathComponent("word/\(rel.target)")
            guard FileManager.default.fileExists(atPath: headerURL.path) else { continue }
            let headerData = try Data(contentsOf: headerURL)
            try Self.rejectDTD(headerData, part: "word/\(rel.target)")
            let headerTree = try XmlTreeReader.parse(Self.utf8TreeInputData(headerData, part: "word/\(rel.target)"))
            document.xmlTrees["word/\(rel.target)"] = headerTree
            let headerXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: headerTree), options: [])
            // v0.19.5+ (#56 R5-CONT P1 #8): load per-container rels
            // (`word/_rels/header*.xml.rels`) and merge with document-scope
            // rels so hyperlinks inside the header resolve their URLs via
            // the container's own rels file. Pre-fix the parser only
            // consulted document.xml.rels → header hyperlink URLs always
            // came back nil.
            let headerRelsURL = tempDir
                .appendingPathComponent("word/_rels/\(rel.target).rels")
            let headerRels = try Self.parseRelationshipsFile(at: headerRelsURL)
            // v0.19.5+ (#56 R5-CONT P1 #8): rIds are per-part scoped — a
            // header's rId1 is independent of document.xml.rels rId1. The
            // parser uses first-match lookup so container rels MUST appear
            // FIRST in the merged collection (else colliding ids resolve
            // against the wrong part). Codex caught this during scoped verify.
            var mergedRels = RelationshipsCollection()
            mergedRels.relationships = headerRels.relationships + relationships.relationships
            // v0.19.5+ (#56 R5 P0 #6): use parseContainerBody to capture both
            // <w:p> and <w:tbl> direct children in source order. Pre-R5
            // parseContainerParagraphs silently dropped tables.
            // v0.19.10+ (#59 sub-stack B): per-header whitespace context.
            let headerWsContext = Self.whitespaceContext(for: headerXML, readFrom: headerTree)
            let bodyChildren = try Self.withWhitespaceContext(headerWsContext) {
                try parseContainerBody(
                    from: headerXML,
                    relationships: mergedRels, styles: document.styles, numbering: document.numbering
                )
            }
            // v0.19.2+ (#56 follow-up F4): preserve `<w:hdr>` root attributes
            // (xmlns:* + mc:Ignorable + vendor) so VML watermark prefixes
            // round-trip beyond the hardcoded 5-namespace template.
            // PsychQuant/ooxml-swift#171 (Codex R1 MEDIUM-4): parse from the
            // SAME always-UTF-8-labeled data body text now comes from
            // (typedModelInputXML), not the raw archive bytes — `XMLParser`
            // (unlike `XmlTreeReader`) respects a wrong declaration, so
            // feeding it the ORIGINAL bytes could disagree with the
            // now-correct body text for a mislabeled-but-valid-UTF-8 header.
            let rootAttrs = try Self.parseContainerRootAttributes(from: Data(Self.typedModelInputXML(from: headerTree).utf8))
            var header = Header(id: rel.id, originalFileName: rel.target, rootAttributes: rootAttrs)
            header.bodyChildren = bodyChildren
            header.relationships = headerRels  // store ONLY the container's own rels (not merged)
            // v0.19.5+ (#56 R5-CONT-2 P1 #8): part-scope hyperlink ids so
            // cross-part collisions don't return ambiguous results from
            // getHyperlinks / updateHyperlink / deleteHyperlink. See
            // parseHyperlink id-format comment.
            Self.rewriteHyperlinkIdsInBodyChildren(&header.bodyChildren, prefix: rel.target)
            document.headers.append(header)
        }
    }

    @inline(never)
    private static func readFooters(
        relationships: RelationshipsCollection,
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // 7c. 讀取 footers
        // v0.13.0+: see headers comment above re: originalFileName preservation.
        // v0.13.5+ (#55): same path-traversal guard as headers.
        for rel in relationships.relationships where rel.type == .footer {
            // ox-image-target-containment audit: see the matching header
            // comment above — External is never legitimate for a footer part.
            guard isSafeRelativeOOXMLPath(rel.target), rel.targetMode != "External" else {
                FileHandle.standardError.write(
                    Data("Warning: DocxReader skipped footer rel '\(rel.id)' with unsafe target '\(rel.target)' (#55 security baseline)\n".utf8)
                )
                continue
            }
            let footerURL = tempDir.appendingPathComponent("word/\(rel.target)")
            guard FileManager.default.fileExists(atPath: footerURL.path) else { continue }
            let footerData = try Data(contentsOf: footerURL)
            try Self.rejectDTD(footerData, part: "word/\(rel.target)")
            let footerTree = try XmlTreeReader.parse(Self.utf8TreeInputData(footerData, part: "word/\(rel.target)"))
            document.xmlTrees["word/\(rel.target)"] = footerTree
            let footerXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: footerTree), options: [])
            // v0.19.5+ (#56 R5-CONT P1 #8): per-container rels — see header parse.
            // Container rels prepended for first-match correctness.
            let footerRelsURL = tempDir
                .appendingPathComponent("word/_rels/\(rel.target).rels")
            let footerRels = try Self.parseRelationshipsFile(at: footerRelsURL)
            var mergedRels = RelationshipsCollection()
            mergedRels.relationships = footerRels.relationships + relationships.relationships
            // v0.19.5+ (#56 R5 P0 #6): see header parse comment.
            // v0.19.10+ (#59 sub-stack B): per-footer whitespace context.
            let footerWsContext = Self.whitespaceContext(for: footerXML, readFrom: footerTree)
            let bodyChildren = try Self.withWhitespaceContext(footerWsContext) {
                try parseContainerBody(
                    from: footerXML,
                    relationships: mergedRels, styles: document.styles, numbering: document.numbering
                )
            }
            // v0.19.2+ (#56 follow-up F4): preserve `<w:ftr>` root attributes.
            // PsychQuant/ooxml-swift#171 (Codex R1 MEDIUM-4): see header parse.
            let rootAttrs = try Self.parseContainerRootAttributes(from: Data(Self.typedModelInputXML(from: footerTree).utf8))
            var footer = Footer(id: rel.id, originalFileName: rel.target, rootAttributes: rootAttrs)
            footer.bodyChildren = bodyChildren
            footer.relationships = footerRels
            Self.rewriteHyperlinkIdsInBodyChildren(&footer.bodyChildren, prefix: rel.target)
            document.footers.append(footer)
        }
    }

    @inline(never)
    private static func readFootnotesPart(
        relationships: RelationshipsCollection,
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // 7d. 讀取 footnotes
        let footnotesURL = tempDir.appendingPathComponent("word/footnotes.xml")
        if FileManager.default.fileExists(atPath: footnotesURL.path) {
            let footnotesData = try Data(contentsOf: footnotesURL)
            try Self.rejectDTD(footnotesData, part: "word/footnotes.xml")
            let footnotesTree = try XmlTreeReader.parse(Self.utf8TreeInputData(footnotesData, part: "word/footnotes.xml"))
            document.xmlTrees["word/footnotes.xml"] = footnotesTree
            let footnotesXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: footnotesTree), options: [])
            // v0.19.5+ (#56 R5-CONT P1 #8): per-collection rels for the
            // footnotes part. See header parse comment for full rationale.
            let footnotesRels = try Self.parseRelationshipsFile(
                at: tempDir.appendingPathComponent("word/_rels/footnotes.xml.rels")
            )
            document.footnotes.relationships = footnotesRels
            // Container rels first — per-part rId scope (see header parse).
            var mergedFootnoteRels = RelationshipsCollection()
            mergedFootnoteRels.relationships = footnotesRels.relationships + relationships.relationships
            // v0.19.2+ (#56 follow-up F4): preserve `<w:footnotes>` root attributes.
            // PsychQuant/ooxml-swift#171 (Codex R1 MEDIUM-4): see header parse.
            document.footnotes.rootAttributes = try Self.parseContainerRootAttributes(from: Data(Self.typedModelInputXML(from: footnotesTree).utf8))
            // v0.19.10+ (#59 sub-stack B): footnotes-part-wide whitespace context.
            // ALL footnote entries share the same overlay because they live in
            // the same XML part — the byte-stream scan covers all `<w:t>` tags
            // in footnotes.xml, and the per-`<w:t>` sequence counter advances
            // monotonically across all `<w:footnote>` children.
            let footnotesWsContext = Self.whitespaceContext(for: footnotesXML, readFrom: footnotesTree)
            try Self.withWhitespaceContext(footnotesWsContext) {
            if let root = footnotesXML.rootElement() {
                for child in root.children ?? [] {
                    guard
                        let element = child as? XMLElement,
                        element.localName == "footnote",
                        let idStr = element.attribute(forName: "w:id")?.stringValue,
                        let id = Int(idStr)
                    else { continue }
                    // Skip structural footnotes (separator / continuationSeparator) by w:type attribute
                    let fnType = element.attribute(forName: "w:type")?.stringValue
                    if fnType == "separator" || fnType == "continuationSeparator" { continue }
                    // v0.19.5+ (#56 R5 P0 #6): capture w:tbl too via bodyChildren.
                    let bodyChildren = try parseContainerChildBodyChildren(
                        in: element,
                        relationships: mergedFootnoteRels, styles: document.styles, numbering: document.numbering
                    )
                    let paragraphsOnly = bodyChildren.compactMap { c -> Paragraph? in
                        if case .paragraph(let p) = c { return p } else { return nil }
                    }
                    let text = paragraphsOnly.map { $0.getText() }.joined(separator: " ")
                    var footnote = Footnote(id: id, text: text, paragraphIndex: 0)
                    footnote.bodyChildren = bodyChildren
                    Self.rewriteHyperlinkIdsInBodyChildren(&footnote.bodyChildren, prefix: "footnotes.xml")
                    document.footnotes.footnotes.append(footnote)
                }
            }
            }  // end withWhitespaceContext (footnotes — #59 sub-stack B)
        }
    }

    @inline(never)
    private static func readEndnotesPart(
        relationships: RelationshipsCollection,
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // 7e. 讀取 endnotes
        let endnotesURL = tempDir.appendingPathComponent("word/endnotes.xml")
        if FileManager.default.fileExists(atPath: endnotesURL.path) {
            let endnotesData = try Data(contentsOf: endnotesURL)
            try Self.rejectDTD(endnotesData, part: "word/endnotes.xml")
            let endnotesTree = try XmlTreeReader.parse(Self.utf8TreeInputData(endnotesData, part: "word/endnotes.xml"))
            document.xmlTrees["word/endnotes.xml"] = endnotesTree
            let endnotesXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: endnotesTree), options: [])
            // v0.19.5+ (#56 R5-CONT P1 #8): per-collection rels for endnotes.
            let endnotesRels = try Self.parseRelationshipsFile(
                at: tempDir.appendingPathComponent("word/_rels/endnotes.xml.rels")
            )
            document.endnotes.relationships = endnotesRels
            // Container rels first — per-part rId scope (see header parse).
            var mergedEndnoteRels = RelationshipsCollection()
            mergedEndnoteRels.relationships = endnotesRels.relationships + relationships.relationships
            // v0.19.2+ (#56 follow-up F4): preserve `<w:endnotes>` root attributes.
            // PsychQuant/ooxml-swift#171 (Codex R1 MEDIUM-4): see header parse.
            document.endnotes.rootAttributes = try Self.parseContainerRootAttributes(from: Data(Self.typedModelInputXML(from: endnotesTree).utf8))
            // v0.19.10+ (#59 sub-stack B): endnotes-part-wide whitespace context.
            let endnotesWsContext = Self.whitespaceContext(for: endnotesXML, readFrom: endnotesTree)
            try Self.withWhitespaceContext(endnotesWsContext) {
            if let root = endnotesXML.rootElement() {
                for child in root.children ?? [] {
                    guard
                        let element = child as? XMLElement,
                        element.localName == "endnote",
                        let idStr = element.attribute(forName: "w:id")?.stringValue,
                        let id = Int(idStr)
                    else { continue }
                    // Skip structural endnotes (separator / continuationSeparator) by w:type attribute
                    let enType = element.attribute(forName: "w:type")?.stringValue
                    if enType == "separator" || enType == "continuationSeparator" { continue }
                    // v0.19.5+ (#56 R5 P0 #6): capture w:tbl too via bodyChildren.
                    let bodyChildren = try parseContainerChildBodyChildren(
                        in: element,
                        relationships: mergedEndnoteRels, styles: document.styles, numbering: document.numbering
                    )
                    let paragraphsOnly = bodyChildren.compactMap { c -> Paragraph? in
                        if case .paragraph(let p) = c { return p } else { return nil }
                    }
                    let text = paragraphsOnly.map { $0.getText() }.joined(separator: " ")
                    var endnote = Endnote(id: id, text: text, paragraphIndex: 0)
                    endnote.bodyChildren = bodyChildren
                    Self.rewriteHyperlinkIdsInBodyChildren(&endnote.bodyChildren, prefix: "endnotes.xml")
                    document.endnotes.endnotes.append(endnote)
                }
            }
            }  // end withWhitespaceContext (endnotes — #59 sub-stack B)
        }
    }

    @inline(never)
    private static func readCorePropertiesPart(
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // 8. 讀取 core.xml（可選）
        let coreURL = tempDir.appendingPathComponent("docProps/core.xml")
        if FileManager.default.fileExists(atPath: coreURL.path) {
            let coreData = try Data(contentsOf: coreURL)
            try Self.rejectDTD(coreData, part: "docProps/core.xml")
            let coreTree = try XmlTreeReader.parse(Self.utf8TreeInputData(coreData, part: "docProps/core.xml"))
            document.xmlTrees["docProps/core.xml"] = coreTree
            let coreXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: coreTree), options: [])
            document.properties = try parseCoreProperties(from: coreXML)
        }
    }

    @inline(never)
    private static func readCommentsPart(
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // 8. 讀取 comments.xml（可選）
        // v0.19.10+ (#59 sub-stack B): comments-part-wide whitespace context.
        let commentsURL = tempDir.appendingPathComponent("word/comments.xml")
        if FileManager.default.fileExists(atPath: commentsURL.path) {
            let commentsData = try Data(contentsOf: commentsURL)
            try Self.rejectDTD(commentsData, part: "word/comments.xml")
            let commentsTree = try XmlTreeReader.parse(Self.utf8TreeInputData(commentsData, part: "word/comments.xml"))
            document.xmlTrees["word/comments.xml"] = commentsTree
            let commentsXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: commentsTree), options: [])
            let commentsWsContext = Self.whitespaceContext(for: commentsXML, readFrom: commentsTree)
            document.comments = try Self.withWhitespaceContext(commentsWsContext) {
                try parseComments(from: commentsXML)
            }
        }
    }

    @inline(never)
    private static func linkCommentParagraphIndices(document: inout WordDocument) {
        // 9. Link comment paragraphIndex from paragraph commentRangeMarkers
        // v0.21.4+ (#6, F9): Reader no longer populates the deprecated
        // `commentIds` stored field. Source of truth is now the marker list,
        // exposed as the computed `commentRangeIds`.
        //
        // v0.21.9+ (PsychQuant/che-word-mcp#265, ooxml-swift#10 family):
        // walks via flat-paragraph counter matching `getParagraphs()`
        // semantics — recurses into `.contentControl` children, skips
        // `.table` / `.bookmarkMarker` / `.rawBlockElement`. Pre-fix the
        // loop wrote `paragraphIndex = body.children.enumerated() index`,
        // which broke `getParagraphs()[paragraphIndex]` callers when
        // tables / SDTs sat before the commented paragraph (off-by-N).
        // Same convention-split fix family as #221 / #75 / #79 (insert
        // tools) and `propagateRevisionsFromBodyChildren` (revisions linker).
        var commentFlatParaCounter = 0
        func linkCommentMarkers(in para: Paragraph) {
            for commentId in para.commentRangeIds {
                if let idx = document.comments.comments.firstIndex(where: { $0.id == commentId }) {
                    document.comments.comments[idx].paragraphIndex = commentFlatParaCounter
                }
            }
            commentFlatParaCounter += 1
        }
        func walkBodyChildForCommentLinker(_ child: BodyChild) {
            switch child {
            case .paragraph(let para):
                linkCommentMarkers(in: para)
            case .contentControl(_, let inner):
                for c in inner { walkBodyChildForCommentLinker(c) }
            case .table, .bookmarkMarker, .rawBlockElement:
                // `getParagraphs()` excludes table cells; comment linker
                // mirrors that semantics. Cell-anchored comments remain
                // unlinked at body level (additive enhancement if needed).
                return
            }
        }
        for child in document.body.children { walkBodyChildForCommentLinker(child) }
    }

    @inline(never)
    private static func propagateAllRevisions(document: inout WordDocument) {
        // 10. 收集段落內的修訂記錄到 document.revisions
        // v0.19.5+ (#56 R5-CONT-2 P0 #1+#5): single call to the shared
        // helper which now uses an internal flat-paragraph counter. Pre-fix
        // the body switch wrote `paragraphIndex = body.children enum index`
        // (incl. .table and .contentControl cases) but `applyToFlatParagraph`
        // counts paragraphs only — the two semantics diverged whenever
        // body contained tables or SDTs, causing typed `.deletion` accept
        // to land in the wrong paragraph.
        propagateRevisionsFromBodyChildren(document.body.children, source: .body, into: &document)

        // v0.19.5+ (#56 R5-CONT P0 #2 + H1): containers route through
        // `propagateRevisionsFromBodyChildren` so typed Revisions inside
        // container tables / nested tables / content-control children are
        // visible to MCP `accept_revision` / `reject_revision` /
        // `get_revisions`. Pre-fix the four loops iterated `.paragraphs` (the
        // R5 P0 #6 flat backward-compat view), missing anything inside
        // `.table` / `.contentControl` BodyChild cases. The shared helper
        // also accepts the correct `source` label per container, replacing
        // the hardcoded `.body` that DA-N H1 flagged.

        // v0.19.5+ (#56 R5-CONT-2 P0 #1): container call sites no longer
        // hardcode `paragraphIndex: 0`. The shared helper's internal
        // flat-paragraph counter writes the correct per-paragraph index
        // (0, 1, 2, ...) so multi-paragraph container `.deletion` accept
        // lands on the right paragraph.

        // Header revisions (source = .header(id:))
        for header in document.headers {
            propagateRevisionsFromBodyChildren(
                header.bodyChildren,
                source: .header(id: header.id),
                into: &document
            )
        }
        // Footer revisions (source = .footer(id:))
        for footer in document.footers {
            propagateRevisionsFromBodyChildren(
                footer.bodyChildren,
                source: .footer(id: footer.id),
                into: &document
            )
        }
        // Footnote revisions (source = .footnote(id:))
        for footnote in document.footnotes.footnotes {
            propagateRevisionsFromBodyChildren(
                footnote.bodyChildren,
                source: .footnote(id: footnote.id),
                into: &document
            )
        }
        // Endnote revisions (source = .endnote(id:))
        for endnote in document.endnotes.endnotes {
            propagateRevisionsFromBodyChildren(
                endnote.bodyChildren,
                source: .endnote(id: endnote.id),
                into: &document
            )
        }

    }

    @inline(never)
    private static func readCommentsExtendedPart(
        tempDir: URL,
        document: inout WordDocument
    ) throws {
        // 11. 讀取 commentsExtended.xml（可選，Word 2012+ 回覆與已解決狀態）

        // (helper inlined below in fileprivate section — see propagateRevisionsFromBodyChildren)
        let commentsExtURL = tempDir.appendingPathComponent("word/commentsExtended.xml")
        if FileManager.default.fileExists(atPath: commentsExtURL.path) {
            let extData = try Data(contentsOf: commentsExtURL)
            try Self.rejectDTD(extData, part: "word/commentsExtended.xml")
            let extTree = try XmlTreeReader.parse(Self.utf8TreeInputData(extData, part: "word/commentsExtended.xml"))
            document.xmlTrees["word/commentsExtended.xml"] = extTree
            let extXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: extTree), options: [])
            try parseCommentsExtended(from: extXML, into: &document.comments)
        }
    }

    @inline(never)
    private static func calibrateNextBookmarkId(document: inout WordDocument) {
        // v0.19.4+ (#56 R3-NEW-5): comprehensive nextBookmarkId calibration.
        // Walks every paragraph in body (recursing into tables and content
        // controls), headers, footers, footnotes, and endnotes for the max
        // bookmark id across both `bookmarks` (typed) and `bookmarkMarkers`
        // (raw). Sets nextBookmarkId past the global max so subsequent
        // insertBookmark cannot collide with any source bookmark.
        // v0.19.5+ (#56 R5-CONT P1 #12): route through the shared
        // `DocumentWalker.walkAllParagraphs` instead of the private
        // `Self.walkAllParagraphs` duplicate. Same recursion shape, single
        // source of truth — verify R5 P2 #13 (DA C4 walker centralization).
        //
        // #232: ids come from the file. An id at or above
        // `IdAllocation.ceiling` is left out of the calibration: `+ 1` on
        // `Int.max` trapped here, while reading the file. The counter then
        // starts past the largest ordinary id and counts up, so it cannot
        // reach the out-of-range one.
        var maxBookmarkId = 0
        func note(_ id: Int) {
            if id < IdAllocation.ceiling, id > maxBookmarkId { maxBookmarkId = id }
        }
        DocumentWalker.walkAllParagraphs(in: document) { para, _ in
            for bookmark in para.bookmarks { note(bookmark.id) }
            for marker in para.bookmarkMarkers { note(marker.id) }
        }
        // v0.19.6+ (#212): also walk body-level `.bookmarkMarker` BodyChild
        // entries (TOC anchors that wrap multiple paragraphs land at body
        // level, not inside any paragraph). Without this, a future API-built
        // bookmark could collide with an existing body-level id.
        func collectBodyLevelBookmarkIds(_ children: [BodyChild]) {
            for child in children {
                switch child {
                case .bookmarkMarker(let marker):
                    note(marker.id)
                case .contentControl(_, let inner):
                    collectBodyLevelBookmarkIds(inner)
                case .paragraph, .table, .rawBlockElement:
                    continue
                }
            }
        }
        collectBodyLevelBookmarkIds(document.body.children)
        for header in document.headers {
            collectBodyLevelBookmarkIds(header.bodyChildren)
        }
        for footer in document.footers {
            collectBodyLevelBookmarkIds(footer.bodyChildren)
        }
        for footnote in document.footnotes.footnotes {
            collectBodyLevelBookmarkIds(footnote.bodyChildren)
        }
        for endnote in document.endnotes.endnotes {
            collectBodyLevelBookmarkIds(endnote.bodyChildren)
        }
        if maxBookmarkId > 0 {
            document.nextBookmarkId = maxBookmarkId + 1
        }
    }

    @inline(never)
    private static func wireTreeBackedBodyViews(
        wireTreeBackedViews: Bool,
        document: inout WordDocument
    ) {
        guard wireTreeBackedViews, let docTree = document.xmlTrees["word/document.xml"] else { return }
        // Opt-in wiring of the body's typed paragraphs and tables to their
        // `<w:p>` and `<w:tbl>`. `parseBodyChildren` makes one of them for each
        // such child of `<w:body>`, in order, and other entries for bookmarks,
        // content controls and the rest, so each kind is matched by itself
        // (#242).
        guard let body = docTree.body else { return }
        var paragraphs = body.children.filter { $0.kind == .element && $0.localName == "p" }[...]
        var tables = body.children.filter { $0.kind == .element && $0.localName == "tbl" }[...]
        for index in document.body.children.indices {
            switch document.body.children[index] {
            case .paragraph(var paragraph):
                guard let node = paragraphs.popFirst() else { continue }
                paragraph.xmlNode = node
                paragraph.isReadInFull = true
                document.body.children[index] = .paragraph(paragraph)
            case .table(var table):
                guard let node = tables.popFirst() else { continue }
                table.xmlNode = node
                table.isReadInFull = true
                document.body.children[index] = .table(table)
            case .contentControl, .bookmarkMarker, .rawBlockElement:
                continue
            }
        }
    }

    @inline(never)
    private static func sweepRemainingXMLParts(
        tempDir: URL,
        document: inout WordDocument
    ) {
        // word-aligned-state-sync Phase 1 task 2.6 (`docx-container-parsing`
        // Requirement "All parts preserved via XmlNode tree alongside typed
        // views"): generic sweep loading every remaining XML part of the
        // package into `xmlTrees` so the Phase 2 op log can address parts the
        // typed model does not consume (customXml/*, word/theme/*,
        // word/fontTable.xml, word/webSettings.xml, docProps/*, glossary/…).
        // Relationship parts are also loaded into `xmlTrees`: typed
        // RelationshipsCollection remains the convenience view, while the
        // tree is the lossless mutation base for addRelationship/comment ops.
        // Skipped: `[Content_Types].xml` (package metadata with a dedicated
        // overlay) and non-XML (binary) parts. A part that fails to parse is
        // recorded in `xmlTreeLoadFailures` and does NOT abort the read — its
        // bytes still round-trip verbatim via the overlay save path.
        if let sweep = FileManager.default.enumerator(
            at: tempDir, includingPropertiesForKeys: [.isDirectoryKey]) {
            let tempBase = tempDir.resolvingSymlinksInPath().path
            for case let fileURL as URL in sweep {
                let isDir = (try? fileURL.resourceValues(forKeys: [.isDirectoryKey]))?.isDirectory ?? false
                if isDir { continue }
                let partExtension = fileURL.pathExtension.lowercased()
                guard partExtension == "xml" || partExtension == "rels" else { continue }
                let partPath = String(
                    fileURL.resolvingSymlinksInPath().path.dropFirst(tempBase.count + 1))
                if partPath == "[Content_Types].xml" { continue }
                if document.xmlTrees[partPath] != nil { continue }
                do {
                    let partData = try Data(contentsOf: fileURL)
                    try Self.rejectDTD(partData, part: partPath)
                    // PsychQuant/ooxml-swift#171: same encoding gate as every
                    // part parsed above — a genuinely non-UTF-8/UTF-16/
                    // ISO-8859-1/Shift_JIS part is recorded into
                    // `xmlTreeLoadFailures` (this loop's existing
                    // error-tolerant contract) rather than silently decoded
                    // with U+FFFD replacement characters.
                    document.xmlTrees[partPath] = try XmlTreeReader.parse(Self.utf8TreeInputData(partData, part: partPath))
                } catch {
                    // R2 (PsychQuant/ooxml-swift#150): `xmlTreeLoadFailures`
                    // is a `public` property — `String(describing: error)`
                    // bypasses `LocalizedError.errorDescription` entirely
                    // (it renders an enum's raw case + associated values via
                    // reflection, e.g. `invalidEntityReference(reference:
                    // "<2,000,000 characters>", at: 5)`), so it kept leaking
                    // unbounded attacker-controlled text even after
                    // `XmlTreeReaderError`/`XMLHardeningError` gained escaped
                    // `errorDescription`s. `.localizedDescription` routes
                    // through that (falling back to Swift's generic message
                    // for anything that doesn't conform to `LocalizedError`).
                    document.xmlTreeLoadFailures[partPath] = error.localizedDescription
                }
            }
        }
    }

    // MARK: - PsychQuant/ooxml-swift#171 encoding consistency

    /// Bytes safe to feed to `XmlTreeReader.parse` (which always decodes
    /// UTF-8 and never consults the XML declaration) — a REAL transcode
    /// when `data` is not already UTF-8, not a relabel: every byte,
    /// declaration included, is re-derived from the decoded text, so the
    /// tree parsed from the result (and everything raw-byte-copied from it
    /// on a later partial edit — `XmlTreeWriter`'s clean-subtree blob copy)
    /// is consistently UTF-8 end to end, prolog and all. A declaration
    /// left saying e.g. `ISO-8859-1` over now-UTF-8 body bytes would
    /// reintroduce exactly the bug this closes.
    ///
    /// - Already valid UTF-8 (no NUL): returned unchanged, whatever the
    ///   declaration says, right or wrong — matches `word/styles.xml`'s
    ///   existing, locked behavior (PsychQuant/macdoc#214,
    ///   `testReaderDecodesUTF8ValidStylesAsUTF8DespiteNonUTF8Declaration`):
    ///   a part that IS UTF-8 reads correctly regardless of a wrong label.
    ///   Known, accepted residual ambiguity inherited from that decision,
    ///   not introduced here (Codex R1 HIGH-1): a byte pair like `C3 A9`
    ///   is simultaneously valid UTF-8 (`é`) and a valid TWO-character
    ///   ISO-8859-1 reading (`Ã©`) — for a part genuinely ISO-8859-1-encoded
    ///   whose bytes happen to collide this way, this function (like
    ///   styles.xml before it) decodes as UTF-8, which disagrees with what
    ///   Word would show from the very first read, not just after an edit.
    ///   There is no byte-level way to distinguish "mislabeled UTF-8" from
    ///   "genuinely ISO-8859-1 that happens to collide" without the
    ///   author's true intent; #171 was scoped to make document.xml agree
    ///   with styles.xml's already-decided answer, not to re-litigate it.
    ///   Real Word output is UTF-8 always, so this is a non-issue in
    ///   practice.
    /// - Otherwise, decoded per the declared `encoding` (read the way
    ///   `ProfileXML.declaredEncoding` reads it) when it names ISO-8859-1
    ///   or Shift_JIS, or by UTF-16 BOM/null-pattern sniffing otherwise —
    ///   including every genuinely UTF-16-encoded part, whose OWN
    ///   declaration is unreadable to a byte-level ASCII scanner (see the
    ///   comment at the `switch` below) — with the declaration re-checked,
    ///   once readable, against the sniffed byte order. Named set: UTF-16
    ///   (BE/LE), ISO-8859-1, Shift_JIS — real-world `.docx` document
    ///   parts are UTF-8, so this covers the legacy encodings this issue
    ///   was asked to demonstrate rather than attempting every encoding
    ///   Foundation happens to know; anything else declared is refused,
    ///   not guessed at.
    /// - A DTD is refused (`rejectDTD`) on the DECODED text — the same
    ///   ASCII-losslessness reason the pre-#171 UTF-16 branch already
    ///   rejected on decoded text rather than raw bytes: a byte-level scan
    ///   for `<!DOCTYPE` over still-encoded (e.g. UTF-16) bytes would miss
    ///   it — BEFORE any XML parser (`XMLDocument`) sees the content, so a
    ///   hostile DTD hidden behind an unusual declared encoding is caught
    ///   pre-parse exactly like a plain-UTF-8 one already is by the
    ///   caller's `rejectDTD` on the raw bytes.
    internal static func utf8TreeInputData(_ data: Data, part: String) throws -> Data {
        if !data.contains(0), String(data: data, encoding: .utf8) != nil {
            return data
        }
        // `ProfileXML.declaredEncoding`'s byte-level scanner assumes one
        // byte per ASCII character (true for UTF-8, ISO-8859-1, and
        // Shift_JIS's ASCII-compatible range in the declaration region) —
        // it CANNOT read a declaration that is itself UTF-16-encoded (2
        // bytes per character, interleaved with NULs the `<?xml` needle
        // never matches). Since the guard above already ruled out valid
        // UTF-8, a `declared` value here reading "iso-8859-1" or
        // "shift_jis" is trustworthy (those declarations, being
        // ASCII-compatible, decoded correctly); "utf-16be"/"utf-16le"
        // never legitimately comes out of this scan for genuinely
        // UTF-16-encoded bytes — byte order for UTF-16 is decided below,
        // by BOM/null-pattern, and cross-checked against what the
        // declaration ACTUALLY says once it becomes ASCII-readable again
        // (see `decoded` below).
        let declared = ((try? ProfileXML.declaredEncoding([UInt8](data), part: part)) ?? nil)?.lowercased()
        let encoding: String.Encoding
        switch declared {
        case "iso-8859-1", "iso8859-1", "latin1":
            encoding = .isoLatin1
        case "shift_jis", "shift-jis", "sjis":
            encoding = .shiftJIS
        default:
            // No declaration, or one the raw-byte scanner couldn't read
            // (`nil`) — including any UTF-16 case, per the comment above,
            // AND any declared name this function does not otherwise
            // recognize (e.g. "windows-1252"). This reader treats the BOM
            // as authoritative once one is physically present — a design
            // choice this reader already made before #171 generalized it
            // (`testReaderBOMAndDeclarationMismatchCounterexamples`'s
            // `utf16le-bom/utf8-decl` case: BOM=LE wins over a completely
            // unrelated declared "UTF-8"), not a hard requirement XML 1.0
            // Appendix F imposes (Appendix F is autodetection guidance for
            // when there is no OTHER reliable signal, not a mandate that a
            // BOM must override an explicit, readable declaration). Absent
            // a BOM, fall back to the null-byte position `word/styles.xml`
            // already used before this generalization.
            if data.starts(with: [0xFE, 0xFF]) || data.starts(with: [0, 0x3C]) {
                encoding = .utf16BigEndian
            } else if data.starts(with: [0xFF, 0xFE]) || data.starts(with: [0x3C, 0]) {
                encoding = .utf16LittleEndian
            } else {
                throw WordError.invalidDocx("\(part) has an unsupported XML encoding")
            }
        }
        // UTF-32LE shares UTF-16LE's leading bytes. Its UTF-16
        // interpretation contains NULs (invalid in XML); refuse it before
        // the parser can auto-detect a different encoding. ISO-8859-1
        // never fails to decode (every byte 0–255 is a valid Latin-1
        // scalar); Shift_JIS can, for byte sequences that are not
        // well-formed Shift_JIS.
        guard let decoded = String(data: data, encoding: encoding), !decoded.contains("\u{0000}") else {
            throw WordError.invalidDocx("\(part) has an unsupported XML encoding")
        }
        // DTD-reject on the DECODED text FIRST — before any OTHER encoding
        // validation, not just before an XML parser: DTD safety is the
        // outermost gate this reader guarantees regardless of what other
        // encoding problem a part might also have (matches
        // testReaderBOMAndDeclarationMismatchCounterexamples's design: a
        // DTD-bearing payload throws `dtdNotAllowed` even when it ALSO has
        // a byte-order conflict, never some other error racing it). A
        // DOCTYPE the original (non-UTF-8) encoding would have hidden from
        // a raw byte-level scan on the original bytes is ASCII-visible here.
        try Self.rejectDTD(Data(decoded.utf8), part: part)
        // Now that `decoded` is byte-per-character again, the ORIGINAL
        // declaration (if any) is finally readable as text — this is
        // where a genuine UTF-16 byte-order conflict is caught: XML 1.0
        // requires an explicit `encoding="UTF-16BE"`/`"UTF-16LE"` to agree
        // with the actual byte order; disagreeing is malformed input, not
        // "BOM wins" (Appendix F's BOM-priority rule is for when there is
        // NO explicit, readable declaration to contradict).
        if let inner = ((try? ProfileXML.declaredEncoding(Array(decoded.utf8), part: part)) ?? nil)?.lowercased() {
            if inner == "utf-16be", encoding != .utf16BigEndian {
                throw WordError.invalidDocx("\(part) declares UTF-16BE but is encoded little-endian")
            }
            if inner == "utf-16le", encoding != .utf16LittleEndian {
                throw WordError.invalidDocx("\(part) declares UTF-16LE but is encoded big-endian")
            }
        }
        // `decoded` — NOT a round trip through `XMLDocument` — is the
        // result: constructing `XMLDocument(data:)`/`XMLDocument(xmlString:)`
        // here to normalize the declaration would strip whitespace-only
        // `<w:t>` text nodes irrecoverably. Per the pre-existing, verified
        // finding this codebase already relies on (Issue58_60ContentPreservationTests
        // `testWhitespaceOnlyTextRunsRoundTripInBody`): Foundation's
        // `XMLDocument` drops whitespace-only text content regardless of
        // `xml:space="preserve"` AND regardless of `.nodePreserveWhitespace`.
        // `WhitespaceOverlay` recovers that loss ELSEWHERE by scanning raw
        // bytes that never went through a DOM — if this function itself
        // routed the bytes through one first, there would be nothing left
        // for the overlay to recover. `String(data:encoding:)` above is a
        // pure text decode with no DOM involved, so nothing is lost; only
        // the declaration text needs fixing (see `rewrittenAsUTF8Declaration`).
        return Data(Self.rewrittenAsUTF8Declaration(decoded).utf8)
    }

    /// Replaces JUST the `<?xml ... ?>` prolog (if present) with one
    /// declaring UTF-8, leaving every other character of `text` —
    /// including whitespace-only content — untouched.
    ///
    /// Codex R2 HIGH-1: a plain whole-text search for `"<?xml"` is NOT
    /// safe — `<![CDATA[...<?xml version="1.0"?>...]]>` may legally
    /// contain that literal text as DATA, and `<?xml-stylesheet ...?>` is
    /// a legal, ordinary processing instruction (its target is
    /// `"xml-stylesheet"`, not the reserved `"xml"` the declaration uses)
    /// that also starts with the same 5 characters. Matching either would
    /// corrupt user content or destroy a legitimate PI. XML 1.0 requires
    /// the declaration, if present, to be the FIRST thing in the document
    /// (optionally after a byte-order-mark the decode above would have
    /// already consumed into a leading U+FEFF) — so this function looks
    /// ONLY at the start of `text`, never searches the rest of it, and
    /// additionally requires `<?xml` to be followed by XML whitespace
    /// (`VersionInfo`'s leading `S` in the XMLDecl grammar) so
    /// `<?xml-stylesheet` — `-`, not whitespace, right after `<?xml` —
    /// cannot match either. No declaration present at the start is
    /// already correct as-is: XML 1.0 without a declared `encoding`
    /// defaults to UTF-8, which these bytes now are.
    private static func rewrittenAsUTF8Declaration(_ text: String) -> String {
        var start = text.startIndex
        if text[start...].hasPrefix("\u{FEFF}") { start = text.index(after: start) }
        let marker = "<?xml"
        guard text[start...].hasPrefix(marker) else { return text }
        let afterMarker = text.index(start, offsetBy: marker.count)
        guard afterMarker < text.endIndex, isXMLDeclWhitespace(text[afterMarker]) else { return text }
        guard let close = text.range(of: "?>", range: afterMarker..<text.endIndex) else { return text }
        return text.replacingCharacters(in: start..<close.upperBound, with: "<?xml version=\"1.0\" encoding=\"UTF-8\"?>")
    }

    /// XML 1.0 `S` (whitespace) production: space, tab, CR, LF.
    ///
    /// Codex R3 MEDIUM: checked against `c`'s FIRST Unicode scalar, not
    /// `c` itself — Swift's `Character` is an extended grapheme cluster,
    /// so a `<?xml\r\nversion=...` declaration's CR+LF right after
    /// `<?xml` is ONE `Character` (`"\r\n"`), which matches none of ` `,
    /// `\t`, `\r`, `\n` individually and would make this function refuse
    /// to recognize an otherwise well-formed declaration, leaving the
    /// (wrong) source encoding label on now-UTF-8 bytes.
    private static func isXMLDeclWhitespace(_ c: Character) -> Bool {
        guard let scalar = c.unicodeScalars.first else { return false }
        return scalar == " " || scalar == "\t" || scalar == "\r" || scalar == "\n"
    }

    /// A fresh, always-`encoding="UTF-8"`-labeled re-serialization of
    /// `tree`'s root, safe to feed to `XMLDocument(xmlString:)` so the
    /// typed model reads identical text to `XmlTreeReader`'s tree —
    /// whatever the ORIGINAL part's declaration said (PsychQuant/ooxml-swift#171).
    ///
    /// `document.xmlTrees[canonicalPath] = tree` (set by every call site
    /// below) keeps the tree `XmlTreeReader.parse` produced — original
    /// `sourceRange`s intact — so an untouched save still blob-copies the
    /// exact original bytes (including the original declaration) via the
    /// whole-part preserve-by-default archive copy, and a PARTIAL edit's
    /// clean subtrees still blob-copy from that SAME original tree. This
    /// function only supplies a SEPARATE, throwaway input for constructing
    /// the typed model — it does not touch what gets written.
    ///
    /// Reuses `ProfileXML.string`, which already does exactly this (deep
    /// clone, wipe every node's `sourceRange`, serialize via
    /// `XmlTree.synthesized`) for the narrower, cleaned styles/section
    /// subset `DocumentFormattingProfile` works with — the walk-and-emit
    /// itself does not depend on that vocabulary, so it works unmodified
    /// on an arbitrary, uncleaned tree.
    internal static func typedModelInputXML(from tree: XmlTree) throws -> String {
        try ProfileXML.string(wordPrefixed(tree.root))
    }

    /// `root`, or a copy in which every WordprocessingML name has the prefix
    /// `w`, when the part binds that namespace to another one or to none
    /// (#19). The typed model finds most elements and attributes by their
    /// `w:` name and writes that prefix, so under any other prefix it read a
    /// paragraph without its properties. A part that binds `w` to something
    /// else is left as it is.
    private static func wordPrefixed(_ root: XmlNode) -> XmlNode {
        guard hasOtherWordPrefix(root) else { return root }
        let copy = root.deepClone()
        guard useWordPrefix(in: copy, boundTo: []) else { return root }
        if copy.attributeValue(prefix: "xmlns", localName: "w") == nil {
            copy.attributes.append(XmlAttribute(prefix: "xmlns", localName: "w", value: wordprocessingMLNamespace))
        }
        return copy
    }

    private static func hasOtherWordPrefix(_ node: XmlNode) -> Bool {
        guard node.kind == .element else { return false }
        if node.prefix != "w", node.namespaceURI == wordprocessingMLNamespace { return true }
        return node.children.contains(where: hasOtherWordPrefix)
    }

    /// Renames the prefixes at and below `node`. `prefixes` are those bound to
    /// WordprocessingML around it. False when `w` is bound to something else.
    private static func useWordPrefix(in node: XmlNode, boundTo prefixes: Set<String>) -> Bool {
        guard node.kind == .element else { return true }
        var prefixes = prefixes
        for attribute in node.attributes where attribute.prefix == "xmlns" {
            let isWord = attribute.value == wordprocessingMLNamespace
            if attribute.localName == "w" {
                guard isWord else { return false }
            } else if isWord {
                prefixes.insert(attribute.localName)
            } else {
                prefixes.remove(attribute.localName)
            }
        }
        if node.namespaceURI == wordprocessingMLNamespace, node.prefix != "w" { node.prefix = "w" }
        if node.attributes.contains(where: { $0.prefix.map(prefixes.contains) == true }) {
            node.attributes = node.attributes.map { attribute in
                guard let prefix = attribute.prefix, prefixes.contains(prefix) else { return attribute }
                return XmlAttribute(prefix: "w", localName: attribute.localName, value: attribute.value)
            }
        }
        return node.children.allSatisfy { useWordPrefix(in: $0, boundTo: prefixes) }
    }

    // MARK: - Relationships Parsing

    /// 解析關係檔案
    private static func parseRelationships(from tempDir: URL) throws -> RelationshipsCollection {
        return try parseRelationshipsFile(at: tempDir.appendingPathComponent("word/_rels/document.xml.rels"))
    }

    /// PsychQuant/ooxml-swift#173. The relationships part as an `XmlNode`
    /// tree, for use with `ProfileXML.implicitPart`/`mainPartTarget` (which
    /// need the tree, not the flattened `RelationshipsCollection`
    /// `parseRelationshipsFile` builds for header/footer/hyperlink
    /// resolution). `nil` when the part does not exist — no relationships
    /// is legitimate, not malformed.
    internal static func relationshipsTree(at relsURL: URL) throws -> XmlNode? {
        guard FileManager.default.fileExists(atPath: relsURL.path) else { return nil }
        let data = try Data(contentsOf: relsURL)
        try Self.rejectDTD(data, part: relsURL.lastPathComponent)
        return try XmlTreeReader.parse(Self.utf8TreeInputData(data, part: relsURL.lastPathComponent)).root
    }

    /// PsychQuant/ooxml-swift#173. Which part's bytes to read for
    /// styles/theme/fontTable/numbering: the main part's own implicit
    /// relationship when it resolves unambiguously AND the part it names
    /// actually exists in the package, `defaultPath` otherwise. Shares
    /// `ProfileXML.implicitPart`'s normalization and duplicate/External/
    /// trailing-slash checks with `DocumentFormattingProfile.importOfficial`
    /// (PsychQuant/macdoc#213), so the two agree on where a part lives —
    /// but stays tolerant where `importOfficial`'s strict template contract
    /// fails closed: `DocxReader` is the general reader used for arbitrary
    /// real-world documents, so a relationship that cannot be resolved
    /// unambiguously (duplicate registrations naming different parts, an
    /// External target, a target lexically ending in `/`), OR that names a
    /// part absent from the package (a stale/wrong Target left over from
    /// hand-editing, e.g. `testTargetRepairRewritesEveryEquivalentRegistration`'s
    /// fixture — the relationship claims `old-styles.xml` but the real
    /// content never moved from `word/styles.xml`), falls back to
    /// `defaultPath` instead of failing the whole document read — the same
    /// tolerance the pre-#173 fixed-path behavior already had for a
    /// missing or malformed rels part. This is the one case DocxReader is
    /// intentionally MORE tolerant than `importOfficial`, which refuses a
    /// relationship naming a missing part outright (`related(_:required:)`)
    /// — a general reader recovering silently-broken real documents is a
    /// different job from a template importer validating a contract.
    ///
    /// Only WHICH PART's bytes to read changes. The result is still stored
    /// under the canonical default path (e.g. `document.xmlTrees["word/styles.xml"]`)
    /// so nothing else in the reader, the typed model or the writer needs
    /// to know a part lives somewhere else — matching how
    /// `DocumentFormattingProfile` is itself path-agnostic.
    internal static func resolvedFormattingPart(type: String, defaultPath: String, relationships: XmlNode?, tempDir: URL) -> String {
        guard let resolved = (try? ProfileXML.implicitPart(of: type, in: relationships)) ?? nil else { return defaultPath }
        guard FileManager.default.fileExists(atPath: tempDir.appendingPathComponent(resolved.name).path) else { return defaultPath }
        return resolved.name
    }

    /// v0.19.5+ (#56 R5-CONT P1 #8): generic per-file rels parser.
    /// Used for `word/_rels/document.xml.rels` AND for per-container rels
    /// (`word/_rels/header*.xml.rels`, `word/_rels/footer*.xml.rels`,
    /// `word/_rels/footnotes.xml.rels`, `word/_rels/endnotes.xml.rels`).
    /// Returns empty collection when the file doesn't exist (legitimate
    /// for parts that carry no external relationships).
    static func parseRelationshipsFile(at relsURL: URL) throws -> RelationshipsCollection {
        var collection = RelationshipsCollection()

        guard FileManager.default.fileExists(atPath: relsURL.path) else {
            // 沒有關係檔案也是合法的
            return collection
        }

        let relsData = try Data(contentsOf: relsURL)
        try Self.rejectDTD(relsData, part: "word/_rels/document.xml.rels")
        // v1.0 task 6.1: rels parts go through the tree projection too —
        // typed parse consumes the tree's serialization, never raw bytes.
        // PsychQuant/ooxml-swift#171: gated + typed-model-from-tree like
        // every other part pair this reader builds.
        let relsTree = try XmlTreeReader.parse(Self.utf8TreeInputData(relsData, part: "word/_rels/document.xml.rels"))
        let relsXML = try XMLDocument(xmlString: Self.typedModelInputXML(from: relsTree), options: [])

        try appendRelationships(in: relsXML, to: &collection)
        return collection
    }

    private static func appendRelationships(in relsXML: XMLDocument, to collection: inout RelationshipsCollection) throws {
        // 取得所有 Relationship 節點
        let relNodes = try relsXML.nodes(forXPath: "//*[local-name()='Relationship']")

        for node in relNodes {
            guard let element = node as? XMLElement else { continue }

            guard let id = element.attribute(forName: "Id")?.stringValue,
                  let typeStr = element.attribute(forName: "Type")?.stringValue,
                  let target = element.attribute(forName: "Target")?.stringValue else {
                continue
            }

            let targetMode = element.attribute(forName: "TargetMode")?.stringValue
            let relationship = Relationship(
                id: id,
                type: RelationshipType(rawValue: typeStr),
                target: target,
                targetMode: targetMode,
                // v0.19.5+ (#56 R5-CONT-2 P1 #6): preserve raw type string
                // verbatim so unknown vendor extension types round-trip
                // byte-equivalent. Writer prefers `rawType` over
                // `type.rawValue`.
                rawType: typeStr
            )
            collection.relationships.append(relationship)
        }
    }

    // MARK: - Blocks from a tree

    /// The body blocks `nodes` read as: what `parseBodyChildren` returns for a
    /// body that holds them, declared as in `root` (PsychQuant/ooxml-swift#106).
    /// `relationships` is the tree of the part's relationships, if it has any.
    static func bodyBlocks(
        from nodes: [XmlNode], declaredIn root: XmlNode, relationships: XmlTree?,
        styles: [Style], numbering: Numbering
    ) throws -> [BodyChild] {
        guard !nodes.isEmpty else { return [] }
        let declarations = root.attributes.filter { $0.prefix == "xmlns" || ($0.prefix == nil && $0.localName == "xmlns") }
        let holder = XmlNode.element(
            prefix: root.prefix, localName: root.localName, namespaceURI: root.namespaceURI,
            attributes: declarations, children: nodes)
        let xml = try ProfileXML.string(wordPrefixed(holder))
        let document = try XMLDocument(xmlString: xml, options: [])
        guard let element = document.rootElement() else { return [] }
        var collection = RelationshipsCollection()
        if let relationships {
            let rels = try XMLDocument(xmlString: typedModelInputXML(from: relationships), options: [])
            try appendRelationships(in: rels, to: &collection)
        }
        let context = whitespaceContext(for: document, readFrom: try XmlTreeReader.parse(Data(xml.utf8)))
        var tables: [Table] = []
        return try withWhitespaceContext(context) {
            try parseBodyChildren(
                in: element, relationships: collection, styles: styles, numbering: numbering,
                collectingTablesInto: &tables)
        }
    }

    // MARK: - Image Extraction

    /// 從 word/media/ 提取圖片
    /// v0.13.1 (closes che-word-mcp#35 root cause A): rewritten to be
    /// **relationship-driven** instead of directory-driven. Pre-v0.13.1 the
    /// loop iterated `word/media/` and fell back to `"rId_\(fileName)"` when
    /// `targetToId` lookup missed — producing forged ids like `rId_image1.png`
    /// that violate the OOXML `rId[0-9]+` convention AND made
    /// `hasNewTypedRelationships` return true on no-op round-trip.
    ///
    /// Now: iterate `relationships.imageRelationships` (the authoritative
    /// source). For each rel, try multiple path normalizations to locate the
    /// file. If the file isn't found, skip the rel rather than forge an id.
    /// Orphan files in `word/media/` not referenced by any rel are dropped
    /// (they're unreferenced anyway).
    /// Security baseline (che-word-mcp `export_all_images` path-traversal
    /// report; `ox-image-target-containment`). Every candidate here used to
    /// be built by joining `rel.target` — an attacker-controlled string from
    /// `word/_rels/document.xml.rels` — directly onto `wordDir`/`tempDir`
    /// with `URL.appendingPathComponent`, which does NOT collapse `..`; the
    /// OS resolves it at `Data(contentsOf:)` time instead, with no boundary
    /// at the extraction root. A `Target` of `../../../../<path>` walked
    /// straight out of the temporary directory and onto the real filesystem,
    /// and a second "sanitizing" candidate that stripped the literal
    /// substring `"../"` was itself bypassable (`"..././".replacingOccurrences(
    /// of: "../", with: "")` leaves `"../"` behind — removing the middle
    /// occurrence makes the untouched first and last characters adjacent
    /// into a new match a single left-to-right scan never re-examines).
    /// Both candidate shapes are gone; `resolveContainedOOXMLTarget` (see
    /// `PathValidator.swift`) is now the only path from a `Target` string to
    /// a file read, and it resolves OPC-correctly (so a legitimate `Target`
    /// that climbs out of `word/` and back into a sibling directory, e.g.
    /// `../media/image1.png`, still works) while refusing anything whose
    /// resolved, symlink-resolved candidate is not a regular file strictly
    /// inside `tempDir`. Rejections are recorded in
    /// `imageTargetContainmentFailures`, never thrown — an unreadable or
    /// unsafe image relationship is an orphan for this general reader,
    /// exactly like one naming a part that does not exist.
    private static func extractImages(
        from tempDir: URL,
        relationships: RelationshipsCollection
    ) throws -> (images: [ImageReference], containmentFailures: [String: String]) {
        var images: [ImageReference] = []
        var containmentFailures: [String: String] = [:]

        let wordDir = tempDir.appendingPathComponent("word")
        guard FileManager.default.fileExists(atPath: wordDir.path) else {
            return (images, containmentFailures)
        }

        for rel in relationships.imageRelationships {
            guard let fileURL = resolveContainedOOXMLTarget(
                rel.target,
                targetMode: rel.targetMode,
                relativeToPartDirectory: "/word/",
                packageRoot: tempDir
            ) else {
                let reason = "image relationship '\(rel.id)' target '\(rel.target.prefix(200))' did not resolve to a "
                    + "regular file inside the package (path traversal, TargetMode=\"External\", a directory, a "
                    + "symlink escaping the package, or an orphan target); skipped — security baseline, "
                    + "PsychQuant/ooxml-swift ox-image-target-containment."
                containmentFailures[rel.id] = reason
                FileHandle.standardError.write(Data("Warning: DocxReader skipped \(reason)\n".utf8))
                continue
            }
            let data = try Data(contentsOf: fileURL)
            let fileName = fileURL.lastPathComponent
            let ext = (fileName as NSString).pathExtension.lowercased()

            images.append(ImageReference(
                id: rel.id,
                fileName: fileName,
                contentType: mimeType(for: ext),
                data: data
            ))
        }

        return (images, containmentFailures)
    }

    /// 取得副檔名對應的 MIME 類型
    private static func mimeType(for ext: String) -> String {
        switch ext {
        case "png": return "image/png"
        case "jpg", "jpeg": return "image/jpeg"
        case "gif": return "image/gif"
        case "bmp": return "image/bmp"
        case "tiff", "tif": return "image/tiff"
        case "webp": return "image/webp"
        case "emf": return "image/x-emf"
        case "wmf": return "image/x-wmf"
        default: return "application/octet-stream"
        }
    }

    // MARK: - Body Parsing

    private static func parseBody(
        from xml: XMLDocument,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering
    ) throws -> Body {
        var body = Body()

        // v0.13.3+ (che-word-mcp#41 + save-durability prerequisite):
        // Serial parsing always (no parallel primitives in OOXML IO).
        // Parsing determinism is load-bearing for recover_from_autosave.
        guard let bodyEl = (try xml.nodes(forXPath: "//*[local-name()='body']").first) as? XMLElement
        else { return body }

        body.children = try parseBodyChildren(
            in: bodyEl,
            relationships: relationships,
            styles: styles,
            numbering: numbering,
            collectingTablesInto: &body.tables
        )
        return body
    }

    /// Recursively parse the body-level children of an XML element. Used for
    /// `<w:body>`, `<w:sdtContent>` (block-level SDT children), and `<w:tc>`
    /// (table cell contents that may include nested block-level SDTs).
    ///
    /// Walks direct children: `<w:p>` → paragraph, `<w:tbl>` → table,
    /// `<w:sdt>` → block-level ContentControl with recursively-parsed
    /// `<w:sdtContent>` children. `<w:bookmarkStart>` / `<w:bookmarkEnd>` →
    /// typed `BodyChild.bookmarkMarker` (v0.19.6+, #212). `<w:sectPr>` is
    /// skipped (parsed separately into `WordDocument.sectionProperties`).
    /// All other elements are captured as `BodyChild.rawBlockElement` for
    /// byte-equivalent round-trip (v0.19.6+, #212, "if not typed, preserve as raw"
    /// principle — same pattern as `Run.rawElements` v0.14.0+/#52).
    ///
    /// The `collectingTablesInto` parameter preserves the existing
    /// `body.tables` flat list for backwards compatibility with consumers
    /// that iterate it directly.
    internal static func parseBodyChildren(
        in element: XMLElement,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering,
        collectingTablesInto tables: inout [Table],
        sdtDepth: Int = 0
    ) throws -> [BodyChild] {
        // PsychQuant/ooxml-swift#55: block-level (body-level) `<w:sdt>`
        // nesting recurses through THIS function (not `SDTParser.parseSDT`,
        // which only handles paragraph-level/inline SDT nesting) — same
        // underlying DoS shape, same guard, same limit
        // (`SDTParser.MAX_SDT_NEST_DEPTH`), independent recursion path.
        guard sdtDepth <= SDTParser.MAX_SDT_NEST_DEPTH else {
            throw WordError.invalidDocx("nested SDT depth exceeds \(SDTParser.MAX_SDT_NEST_DEPTH)")
        }
        var children: [BodyChild] = []
        for node in element.children ?? [] {
            guard let el = node as? XMLElement else { continue }
            switch el.localName {
            case "p":
                let paragraph = try parseParagraph(
                    from: el,
                    relationships: relationships,
                    styles: styles,
                    numbering: numbering
                )
                children.append(.paragraph(paragraph))
            case "tbl":
                let table = try parseTable(
                    from: el,
                    relationships: relationships,
                    styles: styles,
                    numbering: numbering
                )
                children.append(.table(table))
                tables.append(table)
            case "sdt":
                // v0.15.0+ (#44 task 3.4): block-level SDT wrapping body
                // children. Parse SDT metadata via SDTParser (without
                // descending into <w:sdtContent>'s children), then recurse
                // here to parse the body children inside.
                let metadata = ContentControl(
                    sdt: SDTParser.parseSdtPr(from: el),
                    content: ""
                )
                var sdtChildren: [BodyChild] = []
                if let sdtContent = el.elements(forName: "w:sdtContent").first {
                    sdtChildren = try parseBodyChildren(
                        in: sdtContent,
                        relationships: relationships,
                        styles: styles,
                        numbering: numbering,
                        collectingTablesInto: &tables,
                        sdtDepth: sdtDepth + 1
                    )
                }
                children.append(.contentControl(metadata, children: sdtChildren))
            case "sectPr":
                // <w:sectPr> as a direct child of <w:body> is the document-wide
                // section properties block. It's parsed separately into
                // `WordDocument.sectionProperties` (not into BodyChild) — skip
                // here so it doesn't get captured as a `.rawBlockElement`.
                // Pre-#58 this hit `default: continue`; post-#58 the default
                // captures unknowns as raw, so we need an explicit skip.
                continue
            case "bookmarkStart":
                // v0.19.6+ (PsychQuant/che-word-mcp#58): body-level
                // `<w:bookmarkStart>` (e.g., TOC anchor wrapping multiple
                // paragraphs). Pre-fix this hit `default: continue` and was
                // silently dropped on save. Captured as typed BodyChild for
                // structured access; `position: 0` because there is no
                // enclosing paragraph to position within.
                if let idStr = el.attribute(forName: "w:id")?.stringValue,
                   let id = Int(idStr) {
                    let name = el.attribute(forName: "w:name")?.stringValue
                    children.append(.bookmarkMarker(
                        BookmarkRangeMarker(kind: .start, id: id, position: 0, name: name)
                    ))
                }
            case "bookmarkEnd":
                // v0.19.6+ (#212): body-level `<w:bookmarkEnd>` matching
                // body-level `<w:bookmarkStart>`.
                if let idStr = el.attribute(forName: "w:id")?.stringValue,
                   let id = Int(idStr) {
                    children.append(.bookmarkMarker(
                        BookmarkRangeMarker(kind: .end, id: id, position: 0)
                    ))
                }
            default:
                // v0.19.6+ (#212): unknown direct child of `<w:body>` (other
                // EG_BlockLevelElts members like `<w:moveFromRangeStart>`,
                // body-level `<w:commentRangeStart>`, vendor extensions).
                // Pre-fix `continue` silently dropped these; now captured as
                // raw XML so they round-trip byte-equivalent. Architectural
                // pattern: same as `Run.rawElements` (v0.14.0+, #52).
                children.append(.rawBlockElement(
                    RawElement(name: el.localName ?? "unknown", xml: el.xmlString(options: .nodeCompactEmptyElement))
                ))
                // v0.19.11+ (#59 B-CONT P0-B): scanner counted any `<w:t>`
                // inside this raw-captured body-level element during pre-scan,
                // but parseRun won't visit them (we never descend into raw
                // block elements). Advance counter to keep parser+scanner in sync.
                Self.advanceWhitespaceCounter(forSkipped: el)
            }
        }
        return children
    }

    // MARK: - Paragraph Parsing

    /// Parse a `<w:p>` element into a `Paragraph`.
    ///
    /// Internal (not private) so unit tests in `OOXMLSwiftTests` can exercise the parser
    /// directly via `@testable import OOXMLSwift` with hand-constructed `XMLElement`
    /// instances, bypassing the full .docx ZIP read path.
    internal static func parseParagraph(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering
    ) throws -> Paragraph {
        var paragraph = Paragraph()
        let isoFormatter = ISO8601DateFormatter()

        // v0.20.3+ (#218 sub-stack E): extract w14:paraId / w14:textId on the
        // <w:p> opening tag — Word's revision-tracking GUIDs (8-char hex,
        // NOT RFC 4122 UUIDs). Same XMLElement.attribute lookup pattern
        // already used by parseComments at line 3177 for comment threading.
        // Independent fields (Word may emit either alone). Empty-string
        // values are treated as absent: w14:paraId="" is schema-invalid per
        // ECMA-376 ST_LongHexNumber; storing "" would re-emit the invalid
        // attribute and Word's repair path would silently drop it.
        if let paraIdAttr = element.attribute(forName: "w14:paraId")?.stringValue, !paraIdAttr.isEmpty {
            paragraph.w14ParaId = paraIdAttr
        }
        if let textIdAttr = element.attribute(forName: "w14:textId")?.stringValue, !textIdAttr.isEmpty {
            paragraph.w14TextId = textIdAttr
        }

        // PsychQuant/ooxml-swift#185: `<w:p>`'s own rsid attributes
        // (`w:rsidRPr`, `w:rsidR`, `w:rsidDel`, `w:rsidP`, `w:rsidRDefault`)
        // — captured opaquely by local-name prefix, same approach #112 used
        // for `<w:sectPr>`. Prefix-filtering also naturally excludes the
        // `w14:paraId`/`w14:textId` attributes already handled above (their
        // local names don't start with "rsid").
        for attribute in element.attributes ?? [] {
            guard let localName = attribute.localName, let value = attribute.stringValue,
                  localName.hasPrefix("rsid") else { continue }
            paragraph.rsidAttributes[localName] = value
        }

        // 解析段落屬性
        //
        // Foreign-namespace asymmetry note (#14): this lookup is
        // **prefix-qualified** (`w:pPr` matches the OOXML main-namespace
        // prefix only), while `walkerPreConsumed` (see static `let` near top
        // of file) and the `case "pPr": break` defense in the switch below
        // (in `parseParagraph`'s child-walker) are **prefix-agnostic**
        // (`localName == "pPr"` matches any namespace).
        //
        // A crafted .docx with `<x:pPr xmlns:x="other-ns">` as a child of
        // `<w:p>` will:
        //   - miss this prefix-qualified consumer (not parsed into properties)
        //   - hit the prefix-agnostic walker whitelist (silently skipped)
        // Net effect: foreign-namespace pPr is silently dropped — neither
        // captured into `paragraph.properties` nor preserved in
        // `unrecognizedChildren`.
        //
        // This asymmetry is **intentional**: ECMA-376 / OOXML defines
        // `<w:pPr>` only in the wordprocessingml/2006/main namespace, so
        // legitimate documents will never trigger this path. Silent-drop is
        // the conservative response to malformed input. If a real-world doc
        // ever exhibits foreign-ns pPr, switch this to (localName,
        // namespaceURI) pair lookup (Option A from #14 diagnosis).
        var markInsertion: Revision?
        if let pPr = element.elements(forName: "w:pPr").first {
            paragraph.properties = parseParagraphProperties(from: pPr)

            // PsychQuant/che-word-mcp#275: an inserted paragraph MARK
            // (`<w:pPr><w:rPr><w:ins …/>`) is typed as `markRevisionId`, so
            // accept / reject resolve it after a save and reopen; the raw copy
            // is dropped so the writer emits it once. Deleted / moved marks
            // are not modelled and stay raw.
            if let markIns = pPr.elements(forName: "w:rPr").first?.elements(forName: "w:ins").first,
               let rawMarkId = Int(markIns.attribute(forName: "w:id")?.stringValue ?? "") {
                let markId = Self.claimRevisionId(rawMarkId, .insertion)
                paragraph.markRevisionId = markId
                if var mark = paragraph.properties.markRunProperties {
                    mark.rawChildren?.removeAll { $0.name == "ins" }
                    if mark.rawChildren?.isEmpty == true { mark.rawChildren = nil }
                    paragraph.properties.markRunProperties = mark
                }
                markInsertion = Self.revision(readFrom: markIns, id: markId, .insertion)
            }

            // Part B: detect <w:pPrChange> inside <w:pPr> for paragraph property change tracking
            if let pPrChange = pPr.elements(forName: "w:pPrChange").first {
                let revId = Self.claimRevisionId(
                    Int(pPrChange.attribute(forName: "w:id")?.stringValue ?? "0") ?? 0, .paragraphChange)
                let prior = pPrChange.elements(forName: "w:pPr").first
                var rev = Self.revision(readFrom: pPrChange, id: revId, .paragraphChange)
                rev.previousFormatDescription = Self.summarizeParagraphPropertiesXML(prior)
                paragraph.revisions.append(rev)
                // PsychQuant/che-word-mcp#284: the writer writes the change back
                // from these two.
                paragraph.paragraphFormatChangeRevisionId = revId
                paragraph.previousProperties = prior.map { parseParagraphProperties(from: $0) } ?? ParagraphProperties()
            }
        }

        // 解析 Runs（包含 w:ins/w:del 追蹤修訂）。
        //
        // v0.19.0+ (PsychQuant/che-word-mcp#56) Phase 2: track a `position`
        // counter that increments by 1 per direct child element of <w:p>, so
        // `BookmarkRangeMarker.position` (and the other position-indexed
        // raw-carriers Phase 4 adds) record source-document order. This is the
        // input the Phase 4 sort-by-position emit consumes — it has no effect
        // until Paragraph.toXML() refactor lands, so behavior is additive here.
        //
        // v0.19.5+ (#56 R5 P0 #2): start at 1 (not 0) so the first source child
        // receives position == 1. Reserves position == 0 for the "API-built
        // sentinel" semantic — children added programmatically without
        // specifying a position keep position 0 and route through the legacy
        // post-content emit path, while every source-loaded child routes
        // through the sorted positioned-emit path. This eliminates the
        // collision flagged by R4 verify (Codex R4-NEW-1) where a first-child
        // source SDT was silently demoted to end-of-paragraph.
        var childPosition = 1
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement else { continue }
            defer { childPosition += 1 }

            // v0.21.1+ (#4): walker entry whitelist. Any localName in
            // `walkerPreConsumed` was already handled by a dedicated parser
            // BEFORE this loop (currently just `pPr` via
            // `parseParagraphProperties`); skipping here at loop entry —
            // BEFORE the switch — guarantees structurally that such elements
            // can never reach `unrecognizedChildren.append` in the `default`
            // branch, even if a future maintainer removes the explicit
            // `case "pPr": break` below. Defer still increments childPosition
            // so subsequent children retain correct source-order indices.
            if Self.walkerPreConsumed.contains(childElement.localName ?? "") {
                continue
            }

            switch childElement.localName {
            case "pPr":
                // v0.19.1+ (#56 follow-up): pPr is consumed by the dedicated
                // `paragraph.properties = parseParagraphProperties(from: pPr)`
                // call ABOVE this loop. Letting it fall through to the
                // `default` branch in v0.19.0 silently captured pPr into
                // `unrecognizedChildren` AS WELL, causing the sort-by-position
                // emit to write `<w:pPr>` twice (once via the legacy pPr block
                // at the top of `Paragraph.toXMLSortedByPosition`, once
                // verbatim from `unrecognizedChildren`). xmllint accepts the
                // duplicate but file size grows by ~1 KB per round-trip per
                // paragraph.
                //
                // v0.21.1+ (#4): kept as defense-in-depth alongside the
                // `walkerPreConsumed` whitelist above. The whitelist
                // `continue` path means this branch is unreachable in normal
                // flow, but if the whitelist is ever silently dropped this
                // explicit `break` still prevents pPr from reaching `default`.
                break

            case "r":
                var parsedRun = try parseRun(from: childElement, relationships: relationships)
                // v0.19.0+ (#56) Phase 4: assign source-order position so the
                // sort-by-position emit interleaves runs with bookmarks /
                // hyperlinks / fldSimple / etc. correctly.
                parsedRun.position = childPosition
                paragraph.runs.append(parsedRun)
                Self.adoptFormatChange(of: childElement, into: &paragraph)

            case "ins":
                // 插入修訂：提取 w:r 並建立 Revision
                let revId = Self.claimWrapperRevisionId(childElement, .insertion)

                // v0.19.3+ (#56 round 2 P0-7): if the wrapper carries any
                // non-`<w:r>` child (`<w:hyperlink>`, `<w:sdt>`, `<w:fldSimple>`,
                // `<mc:AlternateContent>`, etc.), capture the whole wrapper
                // verbatim into `unrecognizedChildren` at this position so the
                // sort path emits it byte-for-byte. Pre-fix the per-run loop
                // skipped the non-run children entirely — Track Changes
                // hyperlink insertions silently lost the hyperlink on round-trip.
                if Self.hasNonRunChild(childElement) {
                    paragraph.unrecognizedChildren.append(
                        UnrecognizedChild(name: "ins", rawXML: childElement.xmlString(options: .nodeCompactEmptyElement), position: childPosition)
                    )
                    // v0.19.11+ (#59 B-CONT P0-B): scanner counted any `<w:t>`
                    // inside this raw-captured wrapper during pre-scan, but
                    // parseRun won't visit them. Advance counter so the next
                    // real `parseRun` query stays in sync with scanner index.
                    Self.advanceWhitespaceCounter(forSkipped: childElement)
                    // v0.19.4+ (#56 R3-NEW-4): also publish a typed Revision so
                    // MCP get_revisions / accept_revision / reject_revision tools
                    // see the wrapper. The flag tells accept/reject to strip /
                    // unwrap the unrecognizedChildren entry rather than apply
                    // run-text replacement (which would no-op on raw XML).
                    var rev = Self.revision(readFrom: childElement, id: revId, .insertion)
                    rev.isMixedContentWrapper = true
                    paragraph.revisions.append(rev)
                    break
                }

                var insertedText = ""
                for insRun in childElement.elements(forName: "w:r") {
                    var parsedRun = try parseRun(from: insRun, relationships: relationships)
                    // v0.19.2+ (#56 follow-up F3): assign source-order position so
                    // sort-by-position emit doesn't collapse all wrapper-internal
                    // runs to position=0 (paragraph front). Set revisionId so the
                    // sort path can re-wrap consecutive same-revisionId runs in
                    // <w:ins>/<w:del>/<w:moveFrom>/<w:moveTo> on emit.
                    parsedRun.position = childPosition
                    parsedRun.revisionId = revId
                    paragraph.runs.append(parsedRun)
                    Self.adoptFormatChange(of: insRun, into: &paragraph)
                    insertedText += parsedRun.text
                }

                // v0.19.3+ (#56 round 2 P0-6): always create the Revision
                // entry regardless of whether inserted text is empty. Pre-fix
                // the `!insertedText.isEmpty` guard meant insertions of pure
                // non-text content (`<w:tab/>`, `<w:br/>`, `<w:drawing>`,
                // `<w:fldChar>`) parsed runs with `revisionId` but produced
                // no Revision — the sort-path grouping then fell back to a
                // naked `<w:r>` and the wrapper silently disappeared.
                paragraph.revisions.append(Self.revision(
                    readFrom: childElement, id: revId, .insertion,
                    originalText: nil, newText: insertedText))

            case "del":
                // 刪除修訂：提取 w:delText 並建立 Revision
                let revId = Self.claimWrapperRevisionId(childElement, .deletion)

                if Self.hasNonRunChild(childElement) {
                    paragraph.unrecognizedChildren.append(
                        UnrecognizedChild(name: "del", rawXML: childElement.xmlString(options: .nodeCompactEmptyElement), position: childPosition)
                    )
                    // v0.19.11+ (#59 B-CONT P0-B): see "ins" case for rationale.
                    Self.advanceWhitespaceCounter(forSkipped: childElement)
                    // v0.19.4+ (#56 R3-NEW-4): publish typed Revision (see "ins" case).
                    var rev = Self.revision(readFrom: childElement, id: revId, .deletion)
                    rev.isMixedContentWrapper = true
                    paragraph.revisions.append(rev)
                    break
                }

                var deletedText = ""
                for delRun in childElement.elements(forName: "w:r") {
                    var runDeletedTexts: [String] = []
                    defer { deletedText += runDeletedTexts.joined() }
                    for delText in delRun.elements(forName: "w:delText") {
                        // v0.19.11+ (#59 B-CONT P1, R5 finding): consult
                        // WhitespaceOverlay for `<w:delText>` whitespace
                        // (Foundation strips it identically to `<w:t>`).
                        let observed = delText.stringValue ?? ""
                        if let ctx = Self.currentWhitespaceContext {
                            if observed.isEmpty,
                               let recovered = ctx.overlay.delText(forElementSequenceIndex: ctx.delTextCounter) {
                                runDeletedTexts.append(recovered)
                            } else {
                                runDeletedTexts.append(observed)
                            }
                            ctx.delTextCounter += 1
                        } else {
                            runDeletedTexts.append(observed)
                        }
                    }
                    // v0.19.2+ (#56 F3): persist run with position + revisionId
                    // so sort-by-position emit can re-wrap with <w:del>. Without
                    // this, the deletion wrapper is silently dropped on round-trip
                    // and the deletion looks accepted in Word post-save.
                    var parsedRun = try parseRun(
                        from: delRun, relationships: relationships, deletedTexts: runDeletedTexts)
                    parsedRun.position = childPosition
                    parsedRun.revisionId = revId
                    paragraph.runs.append(parsedRun)
                    Self.adoptFormatChange(of: delRun, into: &paragraph)
                }

                paragraph.revisions.append(Self.revision(
                    readFrom: childElement, id: revId, .deletion,
                    originalText: deletedText, newText: nil))

            case "moveFrom":
                // 移動來源修訂（mirrors w:del）：抽取 w:r 並建立 Revision
                let revId = Self.claimWrapperRevisionId(childElement, .moveFrom)

                if Self.hasNonRunChild(childElement) {
                    paragraph.unrecognizedChildren.append(
                        UnrecognizedChild(name: "moveFrom", rawXML: childElement.xmlString(options: .nodeCompactEmptyElement), position: childPosition)
                    )
                    // v0.19.11+ (#59 B-CONT P0-B): see "ins" case for rationale.
                    Self.advanceWhitespaceCounter(forSkipped: childElement)
                    // v0.19.4+ (#56 R3-NEW-4): publish typed Revision (see "ins" case).
                    var rev = Self.revision(readFrom: childElement, id: revId, .moveFrom)
                    rev.isMixedContentWrapper = true
                    paragraph.revisions.append(rev)
                    break
                }

                var movedText = ""
                for moveRun in childElement.elements(forName: "w:r") {
                    var parsedRun = try parseRun(from: moveRun, relationships: relationships)
                    // v0.19.2+ (#56 F3): position + revisionId for sort path wrapping
                    parsedRun.position = childPosition
                    parsedRun.revisionId = revId
                    paragraph.runs.append(parsedRun)
                    Self.adoptFormatChange(of: moveRun, into: &paragraph)
                    movedText += parsedRun.text
                }

                paragraph.revisions.append(Self.revision(
                    readFrom: childElement, id: revId, .moveFrom,
                    originalText: movedText, newText: nil))

            case "moveTo":
                // 移動目標修訂（mirrors w:ins）：抽取 w:r 並建立 Revision
                let revId = Self.claimWrapperRevisionId(childElement, .moveTo)

                if Self.hasNonRunChild(childElement) {
                    paragraph.unrecognizedChildren.append(
                        UnrecognizedChild(name: "moveTo", rawXML: childElement.xmlString(options: .nodeCompactEmptyElement), position: childPosition)
                    )
                    // v0.19.11+ (#59 B-CONT P0-B): see "ins" case for rationale.
                    Self.advanceWhitespaceCounter(forSkipped: childElement)
                    // v0.19.4+ (#56 R3-NEW-4): publish typed Revision (see "ins" case).
                    var rev = Self.revision(readFrom: childElement, id: revId, .moveTo)
                    rev.isMixedContentWrapper = true
                    paragraph.revisions.append(rev)
                    break
                }

                var movedText = ""
                for moveRun in childElement.elements(forName: "w:r") {
                    var parsedRun = try parseRun(from: moveRun, relationships: relationships)
                    // v0.19.2+ (#56 F3): position + revisionId for sort path wrapping
                    parsedRun.position = childPosition
                    parsedRun.revisionId = revId
                    paragraph.runs.append(parsedRun)
                    Self.adoptFormatChange(of: moveRun, into: &paragraph)
                    movedText += parsedRun.text
                }

                paragraph.revisions.append(Self.revision(
                    readFrom: childElement, id: revId, .moveTo,
                    originalText: nil, newText: movedText))

            case "commentRangeStart":
                if let idStr = childElement.attribute(forName: "w:id")?.stringValue,
                   let id = Int(idStr) {
                    // v0.21.4+ (#6, F9): Reader stops populating the deprecated
                    // `paragraph.commentIds` stored field. The new computed
                    // `paragraph.commentRangeIds` derives the canonical id list
                    // from `commentRangeMarkers` instead.
                    paragraph.commentRangeMarkers.append(
                        CommentRangeMarker(kind: .start, id: id, position: childPosition)
                    )
                }

            case "commentRangeEnd":
                // v0.19.0+ (#56) Phase 4: previously dropped silently. Now
                // captured as a position-indexed marker for round-trip preservation.
                if let idStr = childElement.attribute(forName: "w:id")?.stringValue,
                   let id = Int(idStr) {
                    paragraph.commentRangeMarkers.append(
                        CommentRangeMarker(kind: .end, id: id, position: childPosition)
                    )
                }

            case "permStart":
                // v0.19.0+ (#56) Phase 4: editor-permission gate start.
                let id = childElement.attribute(forName: "w:id")?.stringValue ?? ""
                let editorGroup = childElement.attribute(forName: "w:edGrp")?.stringValue
                let editor = childElement.attribute(forName: "w:ed")?.stringValue
                paragraph.permissionRangeMarkers.append(
                    PermissionRangeMarker(
                        kind: .start, id: id,
                        editorGroup: editorGroup, editor: editor,
                        position: childPosition
                    )
                )

            case "permEnd":
                let id = childElement.attribute(forName: "w:id")?.stringValue ?? ""
                paragraph.permissionRangeMarkers.append(
                    PermissionRangeMarker(kind: .end, id: id, position: childPosition)
                )

            case "proofErr":
                // v0.19.0+ (#56) Phase 4: proof error markers (spelling /
                // grammar). Source attribute `w:type` distinguishes start / end
                // and spell / grammar.
                if let typeStr = childElement.attribute(forName: "w:type")?.stringValue,
                   let errType = ProofErrorMarker.ErrorType(rawValue: typeStr) {
                    paragraph.proofErrorMarkers.append(
                        ProofErrorMarker(type: errType, position: childPosition)
                    )
                }

            case "smartTag":
                // v0.19.0+ (#56) Phase 4: smart tag raw-carrier. Stored verbatim
                // because its <w:smartTagPr> child surface is vendor-specific.
                paragraph.smartTags.append(
                    SmartTagBlock(rawXML: childElement.xmlString(options: .nodeCompactEmptyElement), position: childPosition)
                )
                // v0.19.12+ (#59 B-CONT-2 P0, R2 finding): scanner counts inner
                // `<w:t>` elements during pre-scan; parser doesn't descend into
                // raw-carrier. Advance counter to keep alignment.
                Self.advanceWhitespaceCounter(forSkipped: childElement)

            case "customXml":
                // v0.19.0+ (#56) Phase 4: custom XML wrapper raw-carrier.
                paragraph.customXmlBlocks.append(
                    CustomXmlBlock(rawXML: childElement.xmlString(options: .nodeCompactEmptyElement), position: childPosition)
                )
                // v0.19.12+ (#59 B-CONT-2 P0): see smartTag case.
                Self.advanceWhitespaceCounter(forSkipped: childElement)

            case "dir":
                // v0.19.0+ (#56) Phase 4: directional override (RTL / LTR) wrapper.
                paragraph.bidiOverrides.append(
                    BidiOverrideBlock(element: .dir, rawXML: childElement.xmlString(options: .nodeCompactEmptyElement), position: childPosition)
                )
                // v0.19.12+ (#59 B-CONT-2 P0): see smartTag case.
                Self.advanceWhitespaceCounter(forSkipped: childElement)

            case "bdo":
                // v0.19.0+ (#56) Phase 4: bidirectional override wrapper.
                paragraph.bidiOverrides.append(
                    BidiOverrideBlock(element: .bdo, rawXML: childElement.xmlString(options: .nodeCompactEmptyElement), position: childPosition)
                )
                // v0.19.12+ (#59 B-CONT-2 P0): see smartTag case.
                Self.advanceWhitespaceCounter(forSkipped: childElement)

            case "bookmarkStart":
                // v0.19.0+ (PsychQuant/che-word-mcp#56) Phase 2: source-side
                // bookmark population. Each <w:bookmarkStart w:id w:name/>
                // produces both a typed Bookmark on `paragraph.bookmarks`
                // (legacy model used by 218 MCP tools) and a position-indexed
                // BookmarkRangeMarker on `paragraph.bookmarkMarkers` so Phase 4
                // sort-by-position emit can re-emit at original relative offset.
                if let idStr = childElement.attribute(forName: "w:id")?.stringValue,
                   let id = Int(idStr),
                   let name = childElement.attribute(forName: "w:name")?.stringValue {
                    paragraph.bookmarks.append(Bookmark(id: id, name: name))
                    paragraph.bookmarkMarkers.append(
                        BookmarkRangeMarker(kind: .start, id: id, position: childPosition)
                    )
                }

            case "bookmarkEnd":
                if let idStr = childElement.attribute(forName: "w:id")?.stringValue,
                   let id = Int(idStr) {
                    paragraph.bookmarkMarkers.append(
                        BookmarkRangeMarker(kind: .end, id: id, position: childPosition)
                    )
                }

            case "sdt":
                // v0.15.0+ (#44 task 3.1): paragraph-level SDT becomes a
                // first-class ContentControl on Paragraph.contentControls
                // (sibling of runs), not a Run.rawXML blob. See SDD
                // `che-word-mcp-content-controls-read-write`.
                //
                // v0.19.4+ (#56 R3-NEW-2): pass childPosition so the SDT
                // round-trips at its source position via
                // `Paragraph.toXMLSortedByPosition` (otherwise the post-content
                // legacy emit forces it to end-of-paragraph).
                let control = try SDTParser.parseSDT(from: childElement, position: childPosition)
                // Its `w:t` elements are in the scanner's count and no run
                // is parsed for them.
                Self.advanceWhitespaceCounter(forSkipped: control)
                paragraph.contentControls.append(control)

            case "hyperlink":
                // v0.19.0+ (PsychQuant/che-word-mcp#56) Phase 3: parse
                // <w:hyperlink> wrappers as typed Hyperlink instances. Inner
                // <w:r> children populate `runs` (typed editable surface so
                // tool-mediated `replace_text` / `format_text` find content
                // inside hyperlinks); unrecognized attributes / non-Run
                // children flow into `rawAttributes` / `rawChildren` for
                // byte-level survival.
                let parsedHyperlink = try parseHyperlink(
                    from: childElement,
                    relationships: relationships,
                    position: childPosition
                )
                paragraph.hyperlinks.append(parsedHyperlink)

            case "fldSimple":
                // v0.19.0+ (#56) Phase 3: typed FieldSimple model so SEQ Table
                // captions / REF cross-references / TOC entries are addressable
                // by `replace_text` / `format_text`.
                let parsedField = try parseFieldSimple(
                    from: childElement,
                    relationships: relationships,
                    position: childPosition
                )
                paragraph.fieldSimples.append(parsedField)

            case "AlternateContent":
                // v0.19.0+ (#56) Phase 3: <mc:AlternateContent> hybrid model.
                // Captures verbatim raw XML for byte-equivalent emit and
                // extracts <mc:Fallback> runs as typed surface for tool reads.
                let parsedAC = try parseAlternateContent(
                    from: childElement,
                    relationships: relationships,
                    position: childPosition
                )
                paragraph.alternateContents.append(parsedAC)

            default:
                // v0.19.0+ (#56) Phase 4: every unrecognized <w:p> child is
                // captured verbatim with its source position so the round-trip
                // suite can XCTFail with the element name (per design decision
                // "ECMA-376 <w:p> schema as the completeness checklist").
                // Without this, dropped elements would silently disappear and
                // the test would have no way to surface the gap.
                let name = childElement.localName ?? "<nil>"
                #if DEBUG
                // v0.21.1+ (#4) regression-guard tripwire: pPr should be
                // filtered by `walkerPreConsumed` at loop entry and absorbed
                // by the explicit `case "pPr": break` even if the whitelist
                // is removed. Reaching this default branch with name == "pPr"
                // means BOTH layers of defense were silently dropped — we'd
                // re-introduce the v0.19.0 double-emit bug. Fail loudly in
                // debug so the regression is impossible to miss in CI.
                assert(
                    name != "pPr",
                    "DocxReader.parseParagraph: pPr leaked into unrecognizedChildren — see PsychQuant/ooxml-swift#4 + che-word-mcp#56. The walker entry whitelist (or the explicit case) was removed. This would cause double-emit of <w:pPr> on every round-trip."
                )
                #endif
                paragraph.unrecognizedChildren.append(
                    UnrecognizedChild(
                        name: name,
                        rawXML: childElement.xmlString(options: .nodeCompactEmptyElement),
                        position: childPosition
                    )
                )
                // v0.19.11+ (#59 B-CONT P0-B): scanner counted any `<w:t>`
                // inside this raw-captured paragraph child during pre-scan,
                // but parseRun won't visit them. Advance counter accordingly.
                Self.advanceWhitespaceCounter(forSkipped: childElement)
                if DocxReader.debugLoggingEnabled {
                    let line = "DocxReader.parseParagraph: captured unmodeled element \(name) at position \(childPosition)\n"
                    if let data = line.data(using: .utf8) {
                        FileHandle.standardError.write(data)
                    }
                }
            }
        }

        // The mark shares its id with the runs when che-word-mcp wrote it
        // (one Revision); Word gives it its own.
        // Round 3: deduplicated only against an insertion with the same id,
        // and listed first so reject-all (which walks backwards) resolves the
        // paragraph's content before its mark.
        if var markInsertion,
           !paragraph.revisions.contains(where: { $0.id == markInsertion.id && $0.type == .insertion }) {
            markInsertion.isParagraphMark = true
            paragraph.revisions.insert(markInsertion, at: 0)
        }

        // 🆕 語義標註
        paragraph.semantic = detectParagraphSemantic(
            properties: paragraph.properties,
            runs: paragraph.runs,
            styles: styles,
            numbering: numbering
        )
        paragraph.rawInlineNotes = rawInlineNotes(for: paragraph, relationships: relationships)

        return paragraph
    }

    static func parseParagraphProperties(from element: XMLElement) -> ParagraphProperties {
        var props = ParagraphProperties()

        // 樣式
        if let pStyle = element.elements(forName: "w:pStyle").first,
           let val = pStyle.attribute(forName: "w:val")?.stringValue {
            props.style = val
        }

        // 對齊
        if let jc = element.elements(forName: "w:jc").first,
           let val = jc.attribute(forName: "w:val")?.stringValue {
            props.alignment = Alignment(rawValue: val)
        }

        // 間距
        if let spacing = element.elements(forName: "w:spacing").first {
            var spacingProps = Spacing()
            if let before = spacing.attribute(forName: "w:before")?.stringValue {
                spacingProps.before = Int(before)
            }
            if let after = spacing.attribute(forName: "w:after")?.stringValue {
                spacingProps.after = Int(after)
            }
            if let line = spacing.attribute(forName: "w:line")?.stringValue {
                spacingProps.line = Int(line)
            }
            if let lineRule = spacing.attribute(forName: "w:lineRule")?.stringValue {
                spacingProps.lineRule = LineRule(rawValue: lineRule)
            }
            props.spacing = spacingProps
        }

        // 縮排
        if let ind = element.elements(forName: "w:ind").first {
            var indentation = Indentation()
            if let left = ind.attribute(forName: "w:left")?.stringValue {
                indentation.left = Int(left)
            }
            if let right = ind.attribute(forName: "w:right")?.stringValue {
                indentation.right = Int(right)
            }
            if let firstLine = ind.attribute(forName: "w:firstLine")?.stringValue {
                indentation.firstLine = Int(firstLine)
            }
            if let hanging = ind.attribute(forName: "w:hanging")?.stringValue {
                indentation.hanging = Int(hanging)
            }
            props.indentation = indentation
        }

        // 編號/項目符號 (w:numPr)
        if let numPr = element.elements(forName: "w:numPr").first {
            var numInfo: NumberingInfo?
            var numId: Int?
            var level: Int = 0

            if let ilvl = numPr.elements(forName: "w:ilvl").first,
               let val = ilvl.attribute(forName: "w:val")?.stringValue {
                level = Int(val) ?? 0
            }
            if let numIdEl = numPr.elements(forName: "w:numId").first,
               let val = numIdEl.attribute(forName: "w:val")?.stringValue {
                numId = Int(val)
            }

            if let id = numId {
                numInfo = NumberingInfo(numId: id, level: level)
            }
            props.numbering = numInfo
        }

        // 分頁控制
        if let flag = element.elements(forName: "w:keepNext").first {
            props.keepNext = parseOnOff(flag)
        }
        if let flag = element.elements(forName: "w:keepLines").first {
            props.keepLines = parseOnOff(flag)
        }
        if let flag = element.elements(forName: "w:pageBreakBefore").first {
            props.pageBreakBefore = parseOnOff(flag)
        }

        // v3.13.0+ (#176): 段落框線與網底。過去從未讀進 typed 欄位，任何
        // typed 重新序列化都讓整份文件的框線與網底消失。typed 模型表達不了
        // 來源的全部內容，所以同時保存來源原文；`ParagraphProperties.toXML()`
        // 在讀取後沒被指派過時原樣輸出原文（見 `sourceBorder`）。順序不可對調：
        // `border`／`shading` 的 `didSet` 會清掉原文，所以先指派投影、再設原文。
        if let pBdr = element.elements(forName: "w:pBdr").first {
            let projection = parseParagraphBorder(from: pBdr)
            props.border = projection
            props.sourceBorder = SourcePreservedPPrChild(
                xml: pBdr.xmlString(options: .nodeCompactEmptyElement), projection: projection)
        }
        if let shd = element.elements(forName: "w:shd").first {
            let projection = parseParagraphShading(from: shd)
            props.shading = projection
            props.sourceShading = SourcePreservedPPrChild(
                xml: shd.xmlString(options: .nodeCompactEmptyElement), projection: projection)
        }

        // PsychQuant/ooxml-swift#228: a section that ends at this paragraph.
        // It used to be skipped, so editing the paragraph dropped the break
        // and merged the section into the next one.
        if let sectPr = element.elements(forName: "w:sectPr").first {
            let section = parseSectionProperties(sectPr)
            props.sectionBreak = section.sectionBreakType ?? .nextPage
            props.sourceSection = SourceSectionBox(section)
        }

        // v0.20.2+ (#217 sub-stack D): paragraph-mark <w:rPr> direct child of
        // <w:pPr> per ECMA-376 §17.3.1.27 CT_PPrBase. Schema is identical to
        // run-level CT_RPr — reuse `parseRunProperties` verbatim so all
        // typed extraction (rFonts 4-axis, noProof, kern, lang 3-axis) and
        // raw passthrough (rawChildren for w14:* effects) come for free from
        // sub-stack C. Pre-fix this nested rPr was silently dropped at parse
        // time, accounting for ~50% of residual <w:lang> loss in the <org>
        // document fixture round-trip.
        if let markRPr = element.elements(forName: "w:rPr").first {
            props.markRunProperties = parseRunProperties(from: markRPr)
        }

        // v3.12.0+ (#168): preserve pPr children outside the typed
        // vocabulary above (`<w:kinsoku>`, `<w:snapToGrid>`, `<w:widowControl>`,
        // …) instead of silently dropping them — see `recognizedPPrChildNames`
        // and `ParagraphProperties.rawChildren` for the full rationale.
        //
        // v3.13.0+ (#175):
        // - 只有 qualified name 是 `w:<名稱>` 的才可能是上面 typed 解析吃掉的
        //   元素（typed 解析以 `w:` 前綴查詢）。`w14:jc` 這種擴充命名空間的同名
        //   元素過去只比 localName，被當成已建模而丟掉；現在一律 raw 保留。
        // - 同時為每個表外 raw 子元素記下來源錨點（前一個 schema 已知兄弟），
        //   供 `ParagraphProperties.toXML()` 以元素身分對應、放回原本的相對位置。
        // - 以 `.nodeCompactEmptyElement` 序列化，空元素維持 `<w:kinsoku/>`
        //   這種自閉合寫法（Word 的寫法），不被 Foundation 展開成
        //   `<w:kinsoku></w:kinsoku>`。
        var anchors: [RawChildSourceAnchor] = []
        var lastKnownSibling: String? = nil
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement,
                  let localName = childElement.localName else {
                continue
            }
            let isWordprocessingML = childElement.name == "w:\(localName)"
            let isSchemaKnown = isWordprocessingML
                && ParagraphProperties.canonicalPPrPosition[localName] != nil
            // An explicit off cancels what the style turns on. The typed flags
            // cannot tell it from a missing element, so it stays raw.
            let isExplicitOff = ParagraphProperties.onOffNames.contains(localName) && !parseOnOff(childElement)
            if isWordprocessingML, Self.recognizedPPrChildNames.contains(localName), !isExplicitOff {
                if isSchemaKnown { lastKnownSibling = localName }
                continue
            }
            let xml = childElement.xmlString(options: .nodeCompactEmptyElement)
            props.rawChildren.append(RawElement(name: localName, xml: xml))
            if ParagraphProperties.schemaLocalName(ofRawXML: xml) == nil {
                anchors.append(RawChildSourceAnchor(xml: xml, anchor: lastKnownSibling))
            }
            if isSchemaKnown { lastKnownSibling = localName }
        }
        props.rawChildSourceAnchors = anchors

        return props
    }

    /// v3.13.0+ (#176), extended by #179: `<w:pBdr>` 的 typed 投影。來源有這個
    /// 元素就回傳非 nil 的 `ParagraphBorder`（即使沒有任何一邊表達得了），讓
    /// `border = nil` 能表達「刪除」。一個邊只有在 `w:val` 對得上
    /// `ParagraphBorderType` 時才投影；缺席的屬性取 schema 預設值（`color` =
    /// "auto"、`space` = 0），`sz` 在 schema 沒有預設值，缺席時投影成 0。
    /// #179 起 `bar` 邊與 `themeColor`／`themeTint`／`themeShade`／`shadow`／
    /// `frame` 也讀進 typed 欄位；`ParagraphBorderType` 外的 `w:val`（如
    /// vendor 擴充值）仍靠 `sourceBorder` 原文保留。
    private static func parseParagraphBorder(from element: XMLElement) -> ParagraphBorder {
        func side(_ name: String) -> ParagraphBorderStyle? {
            guard let side = element.elements(forName: "w:\(name)").first,
                  let val = side.attribute(forName: "w:val")?.stringValue,
                  let type = ParagraphBorderType(rawValue: val) else { return nil }
            return ParagraphBorderStyle(
                type: type,
                color: side.attribute(forName: "w:color")?.stringValue ?? "auto",
                size: side.attribute(forName: "w:sz")?.stringValue.flatMap { Int($0) } ?? 0,
                space: side.attribute(forName: "w:space")?.stringValue.flatMap { Int($0) } ?? 0,
                themeColor: side.attribute(forName: "w:themeColor")?.stringValue,
                themeTint: side.attribute(forName: "w:themeTint")?.stringValue,
                themeShade: side.attribute(forName: "w:themeShade")?.stringValue,
                shadow: side.attribute(forName: "w:shadow")?.stringValue.map { !["0", "false", "off"].contains($0.lowercased()) },
                frame: side.attribute(forName: "w:frame")?.stringValue.map { !["0", "false", "off"].contains($0.lowercased()) })
        }
        return ParagraphBorder(top: side("top"), bottom: side("bottom"),
                               left: side("left"), right: side("right"),
                               between: side("between"), bar: side("bar"))
    }

    /// v3.13.0+ (#176), extended by #179: `<w:shd>` 的 typed 投影。`fill` 缺席時
    /// 投影成 "auto"（`CellShading.fill` 非 optional，而「來源有 shd」必須對應
    /// 非 nil 的值）；`w:val` 對不上 `ShadingPattern` 時 `pattern` 為 nil。
    /// #179 起六個 theme* 屬性也讀進 typed 欄位；enum 外的 `w:val` 仍靠
    /// `sourceShading` 原文保留。
    private static func parseParagraphShading(from element: XMLElement) -> ParagraphShading {
        CellShading(
            fill: element.attribute(forName: "w:fill")?.stringValue ?? "auto",
            color: element.attribute(forName: "w:color")?.stringValue,
            pattern: element.attribute(forName: "w:val")?.stringValue
                .flatMap(ShadingPattern.init(rawValue:)),
            themeColor: element.attribute(forName: "w:themeColor")?.stringValue,
            themeTint: element.attribute(forName: "w:themeTint")?.stringValue,
            themeShade: element.attribute(forName: "w:themeShade")?.stringValue,
            themeFill: element.attribute(forName: "w:themeFill")?.stringValue,
            themeFillTint: element.attribute(forName: "w:themeFillTint")?.stringValue,
            themeFillShade: element.attribute(forName: "w:themeFillShade")?.stringValue)
    }

    // MARK: - Container Parsing Helpers (Part C of ooxml-swift#1)

    /// Parse `<w:p>` children directly under an XML document's root element
    /// (used for headers `<w:hdr>` and footers `<w:ftr>` which are paragraph containers).
    private static func parseContainerParagraphs(
        from xml: XMLDocument,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering
    ) throws -> [Paragraph] {
        let body = try parseContainerBody(
            from: xml,
            relationships: relationships, styles: styles, numbering: numbering
        )
        return body.compactMap { if case .paragraph(let p) = $0 { return p } else { return nil } }
    }

    /// v0.19.5+ (#56 R5 P0 #6): capture both `<w:p>` AND `<w:tbl>` direct
    /// children of `<w:hdr>/<w:ftr>/<w:footnote>/<w:endnote>` roots into a
    /// `[BodyChild]` collection. Pre-R5 the parser silently dropped `<w:tbl>`
    /// siblings, hiding their bookmarks/revisions/contentControls from the
    /// model.
    static func parseContainerBody(
        from xml: XMLDocument,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering
    ) throws -> [BodyChild] {
        guard let root = xml.rootElement() else { return [] }
        return try parseContainerChildBodyChildren(
            in: root,
            relationships: relationships, styles: styles, numbering: numbering
        )
    }

    /// Parse `<w:p>` children inside a given XML element
    /// (used for footnote/endnote individual entries that contain paragraphs).
    private static func parseContainerChildParagraphs(
        in element: XMLElement,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering
    ) throws -> [Paragraph] {
        let body = try parseContainerChildBodyChildren(
            in: element,
            relationships: relationships, styles: styles, numbering: numbering
        )
        return body.compactMap { if case .paragraph(let p) = $0 { return p } else { return nil } }
    }

    /// v0.19.5+ (#56 R5 P0 #6): Parse `<w:p>` AND `<w:tbl>` children of an
    /// element into `[BodyChild]` preserving source order. Used for headers,
    /// footers, footnotes, endnotes (and inline-walk for nested cases).
    static func parseContainerChildBodyChildren(
        in element: XMLElement,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering,
        sdtDepth: Int = 0
    ) throws -> [BodyChild] {
        // PsychQuant/ooxml-swift#55: same guard, same limit, same
        // independent-recursion-path reasoning as `parseBodyChildren`'s —
        // this is the header/footer/footnote/endnote container analogue of
        // that body-level recursion, and was equally unguarded before #55.
        guard sdtDepth <= SDTParser.MAX_SDT_NEST_DEPTH else {
            throw WordError.invalidDocx("nested SDT depth exceeds \(SDTParser.MAX_SDT_NEST_DEPTH)")
        }
        var children: [BodyChild] = []
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement else { continue }
            switch childElement.localName {
            case "p":
                let para = try parseParagraph(
                    from: childElement,
                    relationships: relationships,
                    styles: styles,
                    numbering: numbering
                )
                children.append(.paragraph(para))
            case "tbl":
                let table = try parseTable(
                    from: childElement,
                    relationships: relationships,
                    styles: styles,
                    numbering: numbering
                )
                children.append(.table(table))
            case "sectPr":
                // <w:sectPr> as a direct child of a container is the section
                // properties block. Skip — pre-#58 it hit `default: continue`,
                // post-#58 we need an explicit skip so the new `default:`
                // doesn't capture it as a `.rawBlockElement`. Same handling as
                // `parseBodyChildren`.
                continue
            case "sdt":
                // v0.19.8+ (#212 A-CONT-2): block-level `<w:sdt>` recursion in
                // container parts. Pre-A-CONT-2 this hit `default:` and was
                // captured as `.rawBlockElement` — XML byte-preserved but the
                // typed model lost SDT structural access AND nested bookmark
                // ids inside the SDT were invisible to `nextBookmarkId`
                // calibration. Mirrors `parseBodyChildren`'s `case "sdt"` branch.
                let metadata = ContentControl(
                    sdt: SDTParser.parseSdtPr(from: childElement),
                    content: ""
                )
                var sdtChildren: [BodyChild] = []
                if let sdtContent = childElement.elements(forName: "w:sdtContent").first {
                    sdtChildren = try parseContainerChildBodyChildren(
                        in: sdtContent,
                        relationships: relationships,
                        styles: styles,
                        numbering: numbering,
                        sdtDepth: sdtDepth + 1
                    )
                }
                children.append(.contentControl(metadata, children: sdtChildren))
            case "bookmarkStart":
                // v0.19.7+ (#212 A-CONT): mirror the parseBodyChildren branch
                // into the container parser entry point. Pre-A-CONT this hit
                // `default: continue` and was silently dropped — body-level
                // bookmarks in headers / footers / footnotes / endnotes had
                // the same data-loss bug as #212 in the body parser.
                if let idStr = childElement.attribute(forName: "w:id")?.stringValue,
                   let id = Int(idStr) {
                    let name = childElement.attribute(forName: "w:name")?.stringValue
                    children.append(.bookmarkMarker(
                        BookmarkRangeMarker(kind: .start, id: id, position: 0, name: name)
                    ))
                }
            case "bookmarkEnd":
                // v0.19.7+ (#212 A-CONT): mirror parseBodyChildren.
                if let idStr = childElement.attribute(forName: "w:id")?.stringValue,
                   let id = Int(idStr) {
                    children.append(.bookmarkMarker(
                        BookmarkRangeMarker(kind: .end, id: id, position: 0)
                    ))
                }
            default:
                // v0.19.7+ (#212 A-CONT): unrecognized direct child of a container
                // (other EG_BlockLevelElts members, vendor extensions). Pre-A-CONT
                // `continue` silently dropped these; now captured as raw XML so
                // they round-trip byte-equivalent. Same architectural pattern as
                // parseBodyChildren default: branch.
                children.append(.rawBlockElement(
                    RawElement(name: childElement.localName ?? "unknown", xml: childElement.xmlString(options: .nodeCompactEmptyElement))
                ))
                // v0.19.12+ (#59 B-CONT-2 P0, Codex finding): mirror of body
                // raw fallback fix — scanner counts inner `<w:t>` during pre-scan
                // for container parts (header/footer/footnote/endnote), but
                // parser doesn't descend into raw block elements. Advance counter.
                Self.advanceWhitespaceCounter(forSkipped: childElement)
            }
        }
        return children
    }

    // MARK: - Nested Revision Helpers (Part B of ooxml-swift#1)

    /// The revision `element` records, with its attributes as read.
    private static func revision(
        readFrom element: XMLElement, id: Int, _ type: RevisionType,
        originalText: String? = nil, newText: String? = nil
    ) -> Revision {
        let author = element.attribute(forName: "w:author")?.stringValue ?? "Unknown"
        let date = element.attribute(forName: "w:date")?.stringValue.flatMap(revisionDate) ?? Date()
        var revision = Revision(id: id, type: type, author: author, paragraphIndex: 0,
                                originalText: originalText, newText: newText, date: date)
        let attributes = (element.attributes ?? []).compactMap { attribute -> (name: String, value: String)? in
            guard let name = attribute.name, let value = attribute.stringValue else { return nil }
            return (name, value)
        }
        revision.sourceAttributes = RevisionSourceAttributes(attributes: attributes, author: author, date: date)
        return revision
    }

    /// An `xsd:dateTime`, whose seconds may have a fraction and whose time
    /// zone may be missing (read as UTC).
    private static func revisionDate(_ text: String) -> Date? {
        let formatter = ISO8601DateFormatter()
        for candidate in [text, text + "Z"] {
            formatter.formatOptions = [.withInternetDateTime]
            if let date = formatter.date(from: candidate) { return date }
            formatter.formatOptions = [.withInternetDateTime, .withFractionalSeconds]
            if let date = formatter.date(from: candidate) { return date }
        }
        return nil
    }

    /// PsychQuant/che-word-mcp#279: types the `<w:rPrChange>` of `runElement`,
    /// just read as the last run of `paragraph`, as a revision of that run.
    /// Elsewhere (hyperlinks, fields, paragraph marks) it stays raw in the
    /// run properties.
    private static func adoptFormatChange(of runElement: XMLElement, into paragraph: inout Paragraph) {
        guard let change = runElement.elements(forName: "w:rPr").first?
                .elements(forName: "w:rPrChange").first,
              let last = paragraph.runs.indices.last else { return }
        let id = claimRevisionId(Int(change.attribute(forName: "w:id")?.stringValue ?? "0") ?? 0, .formatChange)
        let prior = change.elements(forName: "w:rPr").first
        var rev = revision(readFrom: change, id: id, .formatChange)
        rev.previousFormatDescription = summarizeRunPropertiesXML(prior)
        rev.previousFormat = prior.map { parseRunProperties(from: $0) } ?? RunProperties()
        paragraph.revisions.append(rev)
        paragraph.runs[last].formatChangeRevisionId = id
        paragraph.runs[last].properties.removeRawChildren(named: ["rPrChange"])
    }

    /// Human-readable summary of run formatting from a `<w:rPr>` XML element.
    private static func summarizeRunPropertiesXML(_ element: XMLElement?) -> String {
        guard let el = element else { return "no prior formatting" }
        var parts: [String] = []
        if el.elements(forName: "w:b").first != nil { parts.append("bold") }
        if el.elements(forName: "w:i").first != nil { parts.append("italic") }
        if el.elements(forName: "w:u").first != nil { parts.append("underline") }
        if el.elements(forName: "w:strike").first != nil { parts.append("strikethrough") }
        if let sz = el.elements(forName: "w:sz").first?.attribute(forName: "w:val")?.stringValue,
           let halfPt = Int(sz) {
            parts.append("\(halfPt / 2)pt")
        }
        if let font = el.elements(forName: "w:rFonts").first?.attribute(forName: "w:ascii")?.stringValue {
            parts.append(font)
        }
        if let color = el.elements(forName: "w:color").first?.attribute(forName: "w:val")?.stringValue {
            parts.append("color:\(color)")
        }
        return parts.isEmpty ? "no prior formatting" : parts.joined(separator: ", ")
    }

    /// Human-readable summary of paragraph formatting from a `<w:pPr>` XML element.
    private static func summarizeParagraphPropertiesXML(_ element: XMLElement?) -> String {
        guard let el = element else { return "no prior formatting" }
        var parts: [String] = []
        if let jc = el.elements(forName: "w:jc").first?.attribute(forName: "w:val")?.stringValue {
            parts.append("alignment: \(jc)")
        }
        if let spacing = el.elements(forName: "w:spacing").first {
            if let before = spacing.attribute(forName: "w:before")?.stringValue {
                parts.append("spacing-before: \(before)")
            }
            if let after = spacing.attribute(forName: "w:after")?.stringValue {
                parts.append("spacing-after: \(after)")
            }
        }
        if let ind = el.elements(forName: "w:ind").first {
            if let left = ind.attribute(forName: "w:left")?.stringValue {
                parts.append("indent-left: \(left)")
            }
        }
        if let pStyle = el.elements(forName: "w:pStyle").first?.attribute(forName: "w:val")?.stringValue {
            parts.append("style: \(pStyle)")
        }
        return parts.isEmpty ? "no prior formatting" : parts.joined(separator: ", ")
    }

    // MARK: - Run Parsing

    /// v0.19.0+ (PsychQuant/che-word-mcp#56) Phase 3: parse a `<w:hyperlink>`
    /// element into the hybrid `Hyperlink` model. Inner `<w:r>` children become
    /// typed Runs (so MCP tools can edit text inside hyperlinks). Recognized
    /// attributes (`r:id`, `w:anchor`, `w:tooltip`, `w:history`, `w:tgtFrame`,
    /// `w:docLocation`) populate typed fields. Anything else is captured by
    /// the raw passthrough fields so a no-op round-trip preserves the wrapper
    /// byte-equivalent.
    internal static func parseHyperlink(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        position: Int,
        partFileName: String? = nil
    ) throws -> Hyperlink {
        // v0.19.3+ (#56 round 2 P0-2): only attributes with a typed `Hyperlink`
        // field belong here. Removed `w:tgtFrame` and `w:docLocation` because
        // the model has no typed surface for them and `toXML()` doesn't emit
        // them — leaving them in `recognizedAttrs` silently dropped vendor /
        // browser-target attributes on round-trip. They now flow into
        // `rawAttributes` and the writer emits them via the alphabetical loop.
        let recognizedAttrs: Set<String> = [
            "r:id", "w:anchor", "w:tooltip", "w:history",
        ]

        let rId = element.attribute(forName: "r:id")?.stringValue
        let anchor = element.attribute(forName: "w:anchor")?.stringValue
        let tooltip = element.attribute(forName: "w:tooltip")?.stringValue
        // `w:history` defaults true; only `"0"` flips it false (per Hyperlink doc).
        let historyAttr = element.attribute(forName: "w:history")?.stringValue
        let history = (historyAttr != "0")

        var rawAttributes: [String: String] = [:]
        for attr in element.attributes ?? [] {
            guard let name = attr.name, !recognizedAttrs.contains(name) else { continue }
            rawAttributes[name] = attr.stringValue ?? ""
        }
        // v0.19.4+ (#56 D-3): capture vendor `xmlns:` declarations from
        // `element.namespaces` (separate from `attributes` in Foundation
        // XMLElement). Pre-fix `<w:hyperlink xmlns:vendor="..." vendor:custom="x">`
        // would round-trip with the prefixed attribute but lose its namespace
        // declaration → Word schema-rejects the unbound prefix on save.
        // Foundation gives us the bare prefix (e.g. "vendor") in `name`; we
        // prepend `xmlns:` so the writer's alphabetical attribute loop emits
        // `xmlns:vendor="..."` correctly.
        for ns in element.namespaces ?? [] {
            guard let name = ns.name, !name.isEmpty else { continue }
            let attrName = "xmlns:\(name)"
            rawAttributes[attrName] = ns.stringValue ?? ""
        }

        // v0.19.3+ (#56 round 2 P0-3): walk children once, building both the
        // ordered `children` list (source of truth for the writer) and the
        // typed `runs` projection. Non-run children live only as `.rawXML`
        // after the v1.0 rawChildren bridge removal.
        var runs: [Run] = []
        var children: [HyperlinkChild] = []
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement else { continue }
            if childElement.localName == "r" {
                let run = try parseRun(from: childElement, relationships: relationships)
                runs.append(run)
                children.append(.run(run))
            } else {
                let raw = childElement.xmlString(options: .nodeCompactEmptyElement)
                children.append(.rawXML(raw))
                // v0.19.12+ (#59 B-CONT-2 P0, R2 finding): nested non-`<w:r>`
                // hyperlink children (e.g., `<w:fldSimple>`, `<mc:AlternateContent>`,
                // `<w:smartTag>`) are stored as raw XML — parser doesn't descend.
                // Scanner counts inner `<w:t>`; advance counter to keep alignment.
                Self.advanceWhitespaceCounter(forSkippedXML: raw)
            }
        }

        // For external hyperlinks, resolve the URL via the rels collection so
        // downstream consumers (e.g., visualization, link audit tools) can read
        // `Hyperlink.url` without separately joining against rels.
        //
        // v0.19.5+ (#56 R5-CONT-2 P1 #7): filter by type == .hyperlink to
        // avoid wrong-type resolution edge case. Pre-fix the lookup matched
        // any rel with matching id — if `header*.xml.rels` lacked rId1 but
        // `document.xml.rels` had rId1 of type `header` (Type=header
        // Target=header1.xml), the header hyperlink's URL silently resolved
        // to the part path instead of nil. Per-container rels merge order
        // (R5-CONT P1 #8 container-first) plus this type filter close the
        // gap together.
        var url: String? = nil
        if let rId = rId {
            url = relationships.relationships
                .first(where: { $0.id == rId && $0.type == .hyperlink })?.target
        }

        // v0.19.3+ (#56 round 2 P1-7): allocate a unique id by appending the
        // source position. Pre-fix `id = rId ?? anchor ?? "hl-\(position)"`
        // returned the same id when two hyperlinks shared the same `r:id`
        // (legitimate when two anchors target the same URL via one rels entry),
        // breaking MCP tools that find / edit / delete hyperlinks by id.
        // Format: `<rId-or-anchor-or-hl>@<position>` so the human-readable
        // prefix survives for debugging and the suffix guarantees uniqueness.
        //
        // v0.19.5+ (#56 R5-CONT-2 P1 #8): when the hyperlink is parsed from
        // a container (header / footer / footnote / endnote), prepend the
        // part fileName so cross-part hyperlinks with the same `rId@position`
        // get distinct ids. Body hyperlinks keep the original
        // `rId@position` format for backward compat. After R5-CONT P0 #7
        // made `getHyperlinks` cross-part, two parts producing same
        // `rId@position` would otherwise be indistinguishable to MCP
        // callers (verify R5-CONT P1 #8 / Codex P1 #4).
        let idPrefix = rId ?? anchor ?? "hl"
        let basicId = "\(idPrefix)@\(position)"
        let id: String
        if let partFileName = partFileName {
            id = "\(partFileName):\(basicId)"
        } else {
            id = basicId
        }

        return Hyperlink(
            id: id,
            runs: runs,
            relationshipId: rId,
            anchor: anchor,
            url: url,
            tooltip: tooltip,
            history: history,
            rawAttributes: rawAttributes,
            children: children,
            position: position
        )
    }

    /// v0.19.0+ (PsychQuant/che-word-mcp#56) Phase 3: parse a `<w:fldSimple>`
    /// element into the typed `FieldSimple` model. `w:instr` whitespace is
    /// preserved exactly so existing field-recalc tools that match on the raw
    /// instruction string continue to work. Inner `<w:r>` children populate
    /// `runs` so `replace_text` / `format_text` can edit the rendered field
    /// result. Unrecognized attributes flow into `rawAttributes`.
    internal static func parseFieldSimple(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        position: Int
    ) throws -> FieldSimple {
        let recognizedAttrs: Set<String> = ["w:instr", "w:fldLock", "w:dirty"]

        let instr = element.attribute(forName: "w:instr")?.stringValue ?? ""

        var rawAttributes: [String: String] = [:]
        for attr in element.attributes ?? [] {
            guard let name = attr.name, !recognizedAttrs.contains(name) else { continue }
            rawAttributes[name] = attr.stringValue ?? ""
        }

        var runs: [Run] = []
        var children: [HyperlinkChild] = []
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement else { continue }
            if childElement.localName == "r" {
                let run = try parseRun(from: childElement, relationships: relationships)
                runs.append(run)
                children.append(.run(run))
            } else {
                children.append(.rawXML(childElement.xmlString(options: .nodeCompactEmptyElement)))
                // v0.19.12+ (#59 B-CONT-2 P0, R2 finding): non-`<w:r>` children
                // (e.g., nested `<mc:AlternateContent>`, `<w:fldSimple>`) are
                // silently skipped here. This is an independent content-loss
                // bug, but at minimum advance the whitespace counter so any
                // inner `<w:t>` doesn't desync subsequent overlay lookups.
                Self.advanceWhitespaceCounter(forSkipped: childElement)
            }
        }

        var field = FieldSimple(
            instr: instr,
            runs: runs,
            rawAttributes: rawAttributes,
            position: position
        )
        if children.count > runs.count { field.content = FieldSimpleContent(children: children) }
        return field
    }

    /// v0.19.0+ (PsychQuant/che-word-mcp#56) Phase 3: parse an
    /// `<mc:AlternateContent>` block into the hybrid `AlternateContent` model.
    /// `rawXML` captures the verbatim source XML (so Writer emits byte-equivalent
    /// output and `<mc:Choice>` content is preserved without typed modeling);
    /// `fallbackRuns` extracts `<w:r>` children inside `<mc:Fallback>` as
    /// typed Runs for tool-mediated read access (e.g., reporting math
    /// transliterations or letting a future SDD apply edits).
    internal static func parseAlternateContent(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        position: Int
    ) throws -> AlternateContent {
        // Capture verbatim XML via XMLNode.xmlString (Foundation guarantees this
        // is well-formed XML even though it may differ from the source bytes by
        // canonicalization). For Phase 3 this is acceptable; if we ever need
        // strict byte equality, callers can mark the part dirty and the original
        // ZIP entry stays preserved-by-default via overlay mode.
        let rawXML = element.xmlString(options: .nodeCompactEmptyElement)

        // Walk children to find <mc:Fallback> and extract its <w:r> children.
        // v0.19.11+ (#59 B-CONT P0-B): also count `<w:t>` in <mc:Choice> branches
        // (which we DO NOT descend into) so we can advance the WhitespaceOverlay
        // counter accordingly. Pre-fix, scanner counted Choice's `<w:t>` during
        // pre-scan but parseRun never visited them → counter desyncs by N for
        // each AlternateContent block, breaking every subsequent whitespace
        // recovery in the document. Triple-confirmed by sub-stack B 6-AI verify
        // (R2 + Codex). The xmlString of the <mc:Choice> subtree is the safe
        // unit to count — Fallback's own `<w:t>` are advanced via the parseRun
        // calls below (each parseRun call iterates `<w:t>` elements via the
        // shared context).
        var fallbackRuns: [Run] = []
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement else { continue }
            if childElement.localName == "Fallback" {
                for grandchild in childElement.children ?? [] {
                    guard let runElement = grandchild as? XMLElement else { continue }
                    if runElement.localName == "r" {
                        fallbackRuns.append(try parseRun(from: runElement, relationships: relationships))
                    }
                }
            } else if childElement.localName == "Choice" {
                // Skip Choice subtree but compensate the counter for any
                // `<w:t>` elements scanner pre-scanned inside it.
                Self.advanceWhitespaceCounter(forSkipped: childElement)
            }
        }

        return AlternateContent(rawXML: rawXML, fallbackRuns: fallbackRuns, position: position)
    }

    /// Parse a `<w:r>` element into a `Run`. Internal access (was private)
    /// so `@testable import OOXMLSwift` consumers can drive parser directly.
    ///
    /// `deletedTexts` are the texts of the run's `w:delText` children when the
    /// caller has read them through the whitespace overlay.
    internal static func parseRun(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        deletedTexts: [String] = []
    ) throws -> Run {
        var run = Run(text: "")

        // PsychQuant/ooxml-swift#185: `<w:r>`'s own rsid attributes
        // (`w:rsidRPr`, `w:rsidDel`, `w:rsidR`) — captured opaquely by
        // local-name prefix, same approach #112 used for `<w:sectPr>` and
        // #185 used for `<w:p>` above.
        for attribute in element.attributes ?? [] {
            guard let localName = attribute.localName, let value = attribute.stringValue,
                  localName.hasPrefix("rsid") else { continue }
            run.rsidAttributes[localName] = value
        }

        // 解析 Run 屬性
        // Matched by namespace URI, not the literal `w:` QName: the raw-capture
        // loop below skips `rPr` / `t` by local name, so a QName-only lookup
        // silently dropped both for any other prefix bound to WordprocessingML.
        let rPr = wordChild(element, localName: "rPr")
        if let rPr {
            run.properties = parseRunProperties(from: rPr)
        }

        // 解析文字
        // v0.19.10+ (#59 sub-stack B): consult WhitespaceParseContext for each
        // <w:t> element. Foundation `XMLDocument` strips whitespace-only
        // <w:t xml:space="preserve">[ws]</w:t> stringValue to "" regardless of
        // xml:space attribute and `.nodePreserveWhitespace` option (see
        // WhitespaceOverlay.swift docs). The overlay's pre-parse byte-stream
        // scan recovers those bytes; we consult by sequence index in DOM
        // document order.
        let textElements = (element.children ?? []).compactMap { $0 as? XMLElement }.filter {
            $0.localName == "t" && isWordprocessingMLElement($0)
        }
        var texts: [String] = []
        for t in textElements {
            let observed = t.stringValue ?? ""
            if let ctx = Self.currentWhitespaceContext {
                if observed.isEmpty,
                   let recovered = ctx.overlay.text(forElementSequenceIndex: ctx.counter) {
                    texts.append(recovered)
                } else {
                    texts.append(observed)
                }
                ctx.counter += 1
            } else {
                texts.append(observed)
            }
        }
        run.text = texts.joined()

        // 解析圖片 (w:drawing)
        // `Run` holds one drawing. Any other, and one without a picture that can
        // be typed (a chart, a shape, a picture without a size), is kept as raw
        // XML like the other children the model does not know.
        var typedDrawing: XMLElement?
        if let drawingElement = element.elements(forName: "w:drawing").first {
            run.drawing = try parseDrawing(from: drawingElement, relationships: relationships)
            if run.drawing != nil { typedDrawing = drawingElement }
            // 🆕 圖片語義標註（標為 unknown，等後續分類）
            run.semantic = SemanticAnnotation.unknownImage
        }

        // 🆕 檢查是否為 OMML 公式 (m:oMath 或 m:oMathPara)
        // Only as a child of the run. `rawXML` replaces the whole run when it is
        // written, so for an equation further down (in a text box) the text box
        // would go; such a child is kept whole as raw XML below (#249).
        if let oMathElement = (element.children ?? []).lazy.compactMap({ $0 as? XMLElement }).first(where: {
            $0.localName == "oMath" || $0.localName == "oMathPara"
        }) {
            run.rawXML = oMathElement.xmlString(options: .nodeCompactEmptyElement)
            run.semantic = SemanticAnnotation.ommlFormula
        }

        // v0.14.0+ (che-word-mcp#52): preserve unknown direct children of <w:r>
        // (e.g., <w:pict> VML watermarks, <w:object> OLE embeds, <w:ruby>).
        // Recognized typed kinds are skipped because they're already captured
        // into typed fields above. Source-document order is preserved by
        // walking children sequentially.
        //
        // v0.19.13+ (#59 B-CONT-2-CONT, R2 + R5 verify finding): `<w:delText>` is
        // intentionally NOT in this set despite the v0.19.12 attempt to add it.
        // Reasoning: the explicit `<w:del>` loop at DocxReader.swift:970-993 reads
        // delText.stringValue (with overlay-consult) for `Revision.originalText`,
        // but the ROUND-TRIP path needs delText to ALSO be in `Run.rawElements`
        // so the writer (Paragraph.swift:787) emits the delText bytes verbatim
        // via the rawElements loop. Adding "delText" to this set caused an
        // empty `<w:delText></w:delText>` to be emitted (gate fired the synthetic
        // emission with empty run.text). The double-counter-advance issue is
        // instead resolved by passing `includeDelText: false` to
        // `advanceWhitespaceCounter` below — the explicit loop already handles it.
        // `recognizedRunChildren` is a function-local allowlist of `<w:r>`
        // direct children handled by typed extraction blocks above (`rPr`,
        // `<w:t>`, `<w:drawing>`, `<m:oMath>`, `<m:oMathPara>`). Anything not
        // in this set falls into the `RawElement` capture loop below for
        // verbatim round-trip preservation.
        //
        // Pattern divergence from `parseParagraph` (#15): `parseParagraph` uses
        // a static `walkerPreConsumed: Set<String> = ["pPr"]` (deny-list at
        // loop entry — see the static `let` doc comment near the top of this
        // file). Different mental models because the responsibilities differ:
        //   - `walkerPreConsumed` = "elements eaten by a separate parser
        //     BEFORE the walker runs" → must be skipped at loop entry to avoid
        //     duplicate capture (defense-in-depth from #4)
        //   - `recognizedRunChildren` = "elements handled by my typed
        //     extraction blocks" → natural allowlist for which children NOT
        //     to raw-capture
        // Both achieve the same goal (don't double-capture typed-handled
        // children) via complementary mechanisms. Keep local until parseRun
        // gains a second pre-consumer that would benefit from `@testable`
        // introspection.
        //
        // Foreign-namespace note (#19): the typed `rPr` lookup above matches by
        // namespace URI (`wordChild`), so the `rPr` container is found under any
        // prefix bound to the WordprocessingML URI. This allowlist
        // matches by local name only. A lookalike such as
        // `<x:rPr xmlns:x="other-ns">` is therefore neither parsed as run
        // properties nor kept in `rawElements`; foreign children whose local
        // name is not in this set are kept. Intentional, the same policy as the
        // paragraph-level `pPr` note (#14, in `parseParagraph`): silent-drop is
        // the conservative response to malformed input. If a real-world
        // document ever carries a foreign `rPr` that matters, make this
        // allowlist check the namespace too; the lookup already does.
        //
        // Another prefix for the WordprocessingML URI is no lookalike, and does
        // not get this far: `typedModelInputXML` renames it to `w`.
        let recognizedRunChildren: Set<String> = ["rPr", "t", "oMath", "oMathPara"]
        var collectedRawElements: [RawElement] = []
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement,
                  let localName = childElement.localName,
                  !recognizedRunChildren.contains(localName) else {
                continue
            }
            if childElement === typedDrawing {
                Self.advanceWhitespaceCounter(forSkipped: childElement)
                continue
            }
            collectedRawElements.append(
                RawElement(name: localName, xml: childElement.xmlString(options: .nodeCompactEmptyElement))
            )
            // v0.19.11+ (#59 B-CONT P0-B): scanner counted any `<w:t>` inside
            // this raw-captured `<w:r>` direct child during pre-scan, but
            // parseRun won't descend (unknown element kind). Common case: a
            // nested `<mc:AlternateContent>` whose `<w:t>` elements scanner
            // counts but the parser only typed-handles when AC is a paragraph
            // direct child. Advance counter accordingly.
            //
            // v0.19.13+ (#59 B-CONT-2-CONT, R2 + R5 verify): for `<w:delText>`
            // direct children, pass `includeDelText: false` because the
            // explicit `<w:del>` loop at DocxReader.swift:970-993 already
            // advances delTextCounter for each delText element. Without this
            // opt-out, advancing again here would double-count and break
            // multi-`<w:del>` whitespace recovery (sub-stack B-CONT P0-1).
            // Note: delText DOES need to stay in rawElements (NOT in the
            // recognizedRunChildren skip-set above) so the writer emits it
            // verbatim via the rawElements loop — without this, writer's
            // synthetic emission would produce empty `<w:delText></w:delText>`
            // because run.text is "" (parseRun's `<w:t>` loop never sees delText).
            let isDelText = (localName == "delText")
            Self.advanceWhitespaceCounter(forSkipped: childElement, includeDelText: !isDelText)
        }
        if !collectedRawElements.isEmpty {
            run.rawElements = collectedRawElements
        }
        // Most runs hold only `w:t`, besides `w:rPr`: nothing to order.
        let formattingCount = rPr == nil ? 0 : 1
        if element.childCount > textElements.count + formattingCount {
            run.contentOrder = contentOrder(
                of: element, in: run, texts: texts, deletedTexts: deletedTexts, drawing: typedDrawing,
                isRaw: { !recognizedRunChildren.contains($0) })
        }

        return run
    }

    /// The order of the children of `element`, just read into `run`; nil when
    /// it is the order in which `run` is written (PsychQuant/ooxml-swift#290).
    @inline(never)
    private static func contentOrder(
        of element: XMLElement, in run: Run, texts: [String], deletedTexts: [String],
        drawing: XMLElement?, isRaw: (String) -> Bool
    ) -> RunContentOrder? {
        var texts = texts[...]
        var deletedTexts = deletedTexts[...]
        var rawIndex = 0
        let drawingXML = drawing?.xmlString(options: .nodeCompactEmptyElement)
        var items: [RunContentOrder.Item] = []
        for case let child as XMLElement in element.children ?? [] {
            guard let name = child.localName else { continue }
            if name == "t", isWordprocessingMLElement(child) {
                let text = texts.popFirst() ?? ""
                if case .text(let previous)? = items.last {
                    items[items.count - 1] = .text(previous + text)
                } else if !text.isEmpty {
                    items.append(.text(text))
                }
            } else if child === drawing {
                items.append(isPicture(child) ? .drawing : .xml(name: name, drawingXML ?? ""))
            } else if isRaw(name) {
                let deletedText = child.name == "w:delText" ? deletedTexts.popFirst() : nil
                if let deletedText, deletedText != child.stringValue ?? "" {
                    items.append(.deletedText(deletedText))
                } else {
                    items.append(.rawElement(rawIndex))
                }
                rawIndex += 1
            } else if name != "rPr" {
                items.append(.xml(name: name, child.xmlString))
            }
        }
        guard drawingXML != nil || items != RunContentOrder.written(run) else { return nil }
        return RunContentOrder(items: items, run: run, drawingXML: drawingXML)
    }

    // MARK: - Drawing Parsing

    /// Whether a `w:drawing` is one picture. `parseDrawing` returns the first
    /// picture anywhere inside, so for a group or a text box its result does
    /// not stand for the whole drawing (PsychQuant/ooxml-swift#290).
    static func isPicture(_ drawing: XMLElement) -> Bool {
        func onlyChild(of element: XMLElement?, _ names: Set<String>, ignoringOthers: Bool) -> XMLElement? {
            let children = (element?.children ?? []).compactMap { $0 as? XMLElement }
            let matches = children.filter { names.contains($0.localName ?? "") }
            guard matches.count == 1, ignoringOthers || children.count == 1 else { return nil }
            return matches[0]
        }
        let frame = onlyChild(of: drawing, ["inline", "anchor"], ignoringOthers: false)
        let graphic = onlyChild(of: frame, ["graphic"], ignoringOthers: true)
        let data = onlyChild(of: graphic, ["graphicData"], ignoringOthers: true)
        return onlyChild(of: data, ["pic"], ignoringOthers: false) != nil
    }

    /// 解析 <w:drawing> 元素
    static func parseDrawing(from element: XMLElement, relationships: RelationshipsCollection) throws -> Drawing? {
        // 尋找 inline 或 anchor 元素（使用 children 遍歷取代 XPath）
        if let inlineElement = findFirstDescendant(of: element, localNames: ["inline"]) {
            return try parseInlineDrawing(from: inlineElement, relationships: relationships)
        } else if let anchorElement = findFirstDescendant(of: element, localNames: ["anchor"]) {
            return try parseAnchorDrawing(from: anchorElement, relationships: relationships)
        }

        return nil
    }

    /// 解析 inline drawing
    private static func parseInlineDrawing(from element: XMLElement, relationships: RelationshipsCollection) throws -> Drawing? {
        // 取得尺寸 (wp:extent)
        guard let extentElement = findFirstDescendant(of: element, localNames: ["extent"]),
              let cxStr = extentElement.attribute(forName: "cx")?.stringValue,
              let cyStr = extentElement.attribute(forName: "cy")?.stringValue,
              let cx = Int(cxStr),
              let cy = Int(cyStr) else {
            return nil
        }

        // 取得圖片參照 (a:blip r:embed)
        guard let blipElement = findFirstDescendant(of: element, localNames: ["blip"]) else {
            return nil
        }

        // r:embed 屬性包含 relationship ID
        let embedId = blipElement.attribute(forName: "r:embed")?.stringValue
            ?? blipElement.attribute(forName: "embed")?.stringValue

        guard let imageId = embedId else {
            return nil
        }

        // 取得圖片名稱和描述 (wp:docPr)
        var name = "Picture"
        var description = ""

        if let docPrElement = findFirstDescendant(of: element, localNames: ["docPr"]) {
            if let nameAttr = docPrElement.attribute(forName: "name")?.stringValue {
                name = nameAttr
            }
            if let descrAttr = docPrElement.attribute(forName: "descr")?.stringValue {
                description = descrAttr
            }
        }

        let drawing = Drawing(
            type: .inline,
            width: cx,
            height: cy,
            imageId: imageId,
            name: name,
            description: description
        )

        return drawing
    }

    /// 解析 anchor drawing (浮動圖片)
    private static func parseAnchorDrawing(from element: XMLElement, relationships: RelationshipsCollection) throws -> Drawing? {
        // 取得尺寸
        guard let extentElement = findFirstDescendant(of: element, localNames: ["extent"]),
              let cxStr = extentElement.attribute(forName: "cx")?.stringValue,
              let cyStr = extentElement.attribute(forName: "cy")?.stringValue,
              let cx = Int(cxStr),
              let cy = Int(cyStr) else {
            return nil
        }

        // 取得圖片參照
        guard let blipElement = findFirstDescendant(of: element, localNames: ["blip"]) else {
            return nil
        }

        let embedId = blipElement.attribute(forName: "r:embed")?.stringValue
            ?? blipElement.attribute(forName: "embed")?.stringValue

        guard let imageId = embedId else {
            return nil
        }

        // 取得名稱和描述
        var name = "Picture"
        var description = ""

        if let docPrElement = findFirstDescendant(of: element, localNames: ["docPr"]) {
            if let nameAttr = docPrElement.attribute(forName: "name")?.stringValue {
                name = nameAttr
            }
            if let descrAttr = docPrElement.attribute(forName: "descr")?.stringValue {
                description = descrAttr
            }
        }

        var drawing = Drawing(
            type: .anchor,
            width: cx,
            height: cy,
            imageId: imageId,
            name: name,
            description: description
        )

        // 解析定位屬性
        var anchorPos = AnchorPosition()

        // 水平定位
        if let posHElement = findFirstDescendant(of: element, localNames: ["positionH"]) {
            if let relativeFrom = posHElement.attribute(forName: "relativeFrom")?.stringValue {
                anchorPos.horizontalRelativeFrom = HorizontalRelativeFrom(rawValue: relativeFrom) ?? .column
            }

            // posOffset 或 align
            let hOffsetElement = findFirstDescendant(of: posHElement, localNames: ["posOffset"])
            let hAlignElement = findFirstDescendant(of: posHElement, localNames: ["align"])

            if let offsetEl = hOffsetElement, let offsetStr = offsetEl.stringValue, let offset = Int(offsetStr) {
                anchorPos.horizontalOffset = offset
            } else if let alignEl = hAlignElement, let alignStr = alignEl.stringValue {
                anchorPos.horizontalAlignment = HorizontalAlignment(rawValue: alignStr)
            }
        }

        // 垂直定位
        if let posVElement = findFirstDescendant(of: element, localNames: ["positionV"]) {
            if let relativeFrom = posVElement.attribute(forName: "relativeFrom")?.stringValue {
                anchorPos.verticalRelativeFrom = VerticalRelativeFrom(rawValue: relativeFrom) ?? .paragraph
            }

            let offsetElement = findFirstDescendant(of: posVElement, localNames: ["posOffset"])
            let alignElement = findFirstDescendant(of: posVElement, localNames: ["align"])

            if let offsetEl = offsetElement, let offsetStr = offsetEl.stringValue, let offset = Int(offsetStr) {
                anchorPos.verticalOffset = offset
            } else if let alignEl = alignElement, let alignStr = alignEl.stringValue {
                anchorPos.verticalAlignment = VerticalAlignment(rawValue: alignStr)
            }
        }

        drawing.anchorPosition = anchorPos

        return drawing
    }

    /// v0.19.3+ (#56 round 2 P0-7): returns true when a revision wrapper
    /// (`<w:ins>`/`<w:del>`/`<w:moveFrom>`/`<w:moveTo>`) contains any direct
    /// child whose local name is NOT `w:r`. Such wrappers can hold nested
    /// `<w:hyperlink>`, `<w:sdt>`, `<w:fldSimple>`, `<mc:AlternateContent>`
    /// etc. (Word's Track Changes "user inserted a hyperlink" emit shape).
    /// The parseParagraph caller routes mixed-content wrappers to verbatim
    /// raw-carrier capture so the wrapper round-trips byte-equivalent
    /// instead of dropping the non-run children.
    private static func hasNonRunChild(_ element: XMLElement) -> Bool {
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement else { continue }
            if childElement.localName != "r" {
                return true
            }
        }
        return false
    }

    /// v0.19.5+ (#56 R5 P0 #4): propagate per-paragraph typed Revisions from
    /// every paragraph reachable inside a `BodyChild` slice (handles nested
    /// tables and nested content controls) into `document.revisions.revisions`.
    /// Called from the body propagation step's `case .contentControl` branch
    /// so SDT-wrapped revisions become visible to MCP `accept_revision` /
    /// `reject_revision`. Match the recursion shape of `walkAllParagraphs`.
    /// v0.19.5+ (#56 R5-CONT P0 #2 + H1): parameterized over `source` so
    /// container call sites (header / footer / footnote / endnote) can reuse
    /// the same recursion with the correct `Revision.source` label. Pre-fix
    /// `revision.source = .body` was hardcoded → would mis-tag any revision
    /// surfaced from a container's nested SDT/table even after R6 extended
    /// the call sites.
    /// v0.19.5+ (#56 R5-CONT-2 P0 #1+#5): now uses an internal flat-paragraph
    /// counter (no external `paragraphIndex` parameter). For every visited
    /// paragraph (including those inside tables / nested tables / SDT inner
    /// children), the helper writes `revision.paragraphIndex = counter` and
    /// then increments. This matches the lookup semantics of
    /// `Document.applyToFlatParagraph(at:in:)` which counts paragraphs flat
    /// across the same recursion. Pre-fix the helper hardcoded the supplied
    /// `paragraphIndex` for every visit → multi-paragraph container
    /// `.deletion` either silently no-op'd or deleted from the wrong
    /// paragraph (verify R5-CONT P0 #1 + #5).
    ///
    /// Table-position fields (`tableRow`, `tableColumn`, `cellParagraphIndex`)
    /// are populated for revisions inside table cells so consumers that want
    /// the structural location can find it without re-walking.
    /// v0.19.5+ (#56 R5-CONT-2 P1 #8): post-process container bodyChildren
    /// to part-scope every hyperlink id. Body hyperlinks keep their
    /// `<rId-or-anchor-or-hl>@<position>` format; container hyperlinks
    /// get prepended with the container's part fileName so cross-part
    /// callers can disambiguate. Walks paragraphs / tables (incl. nested
    /// tables) / contentControl children — same recursion as the other
    /// walkers in this file.
    fileprivate static func rewriteHyperlinkIdsInBodyChildren(_ children: inout [BodyChild], prefix: String) {
        func rewriteParagraph(_ para: inout Paragraph) {
            for hi in 0..<para.hyperlinks.count {
                let oldId = para.hyperlinks[hi].id
                if !oldId.contains(":") {
                    para.hyperlinks[hi].id = "\(prefix):\(oldId)"
                }
            }
        }
        func walk(_ child: inout BodyChild) {
            switch child {
            case .bookmarkMarker, .rawBlockElement:
                // Body-level markers carry no hyperlink ids (#212).
                return
            case .paragraph(var para):
                rewriteParagraph(&para)
                child = .paragraph(para)
            case .table(var table):
                for r in 0..<table.rows.count {
                    for c in 0..<table.rows[r].cells.count {
                        for p in 0..<table.rows[r].cells[c].paragraphs.count {
                            rewriteParagraph(&table.rows[r].cells[c].paragraphs[p])
                        }
                        for nt in 0..<table.rows[r].cells[c].nestedTables.count {
                            var nestedChildren: [BodyChild] = [.table(table.rows[r].cells[c].nestedTables[nt])]
                            rewriteHyperlinkIdsInBodyChildren(&nestedChildren, prefix: prefix)
                            if case .table(let updated) = nestedChildren[0] {
                                table.rows[r].cells[c].nestedTables[nt] = updated
                            }
                        }
                    }
                }
                child = .table(table)
            case .contentControl(let metadata, var inner):
                rewriteHyperlinkIdsInBodyChildren(&inner, prefix: prefix)
                child = .contentControl(metadata, children: inner)
            }
        }
        for i in 0..<children.count {
            walk(&children[i])
        }
    }

    fileprivate static func propagateRevisionsFromBodyChildren(
        _ children: [BodyChild],
        source: RevisionSource = .body,
        into document: inout WordDocument
    ) {
        var counter = 0
        func visitPara(_ para: Paragraph, tableRow: Int? = nil, tableColumn: Int? = nil, cellParagraphIndex: Int? = nil) {
            for var revision in para.revisions {
                revision.paragraphIndex = counter
                revision.source = source
                if let r = tableRow { revision.tableRow = r }
                if let c = tableColumn { revision.tableColumn = c }
                if let cpi = cellParagraphIndex { revision.cellParagraphIndex = cpi }
                document.revisions.revisions.append(revision.anchored())
            }
            counter += 1
        }
        func walkTable(_ table: Table) {
            for (rowIdx, row) in table.rows.enumerated() {
                for (colIdx, cell) in row.cells.enumerated() {
                    for (cellParaIdx, para) in cell.paragraphs.enumerated() {
                        visitPara(para,
                                  tableRow: rowIdx,
                                  tableColumn: colIdx,
                                  cellParagraphIndex: cellParaIdx)
                    }
                    for nested in cell.nestedTables { walkTable(nested) }
                }
            }
        }
        func walk(_ child: BodyChild) {
            switch child {
            case .paragraph(let para): visitPara(para)
            case .table(let t): walkTable(t)
            case .contentControl(_, let inner):
                for c in inner { walk(c) }
            case .bookmarkMarker, .rawBlockElement:
                // Body-level markers contain no paragraphs to visit (#212).
                return
            }
        }
        for c in children { walk(c) }
    }

    // v0.19.5+ (#56 R5-CONT P1 #12): the prior `private static func
    // walkAllParagraphs(in:_:)` duplicate was removed. The single source
    // of truth is now `DocumentWalker.walkAllParagraphs(in:visit:)` (in
    // `IO/DocumentWalker.swift`), which the nextBookmarkId calibration
    // call site (search this file for `DocumentWalker.walkAllParagraphs`)
    // routes through. Walker centralization closes verify R5 P2 #13
    // (DA C4 — promised "single walker = no walker asymmetry" per
    // R5 design).

    static func parseRunProperties(from element: XMLElement) -> RunProperties {
        var props = RunProperties()

        // v0.19.3+ (#56 round 2 P0-1): rStyle reference (e.g., "Hyperlink"
        // for hyperlink-styled runs). Source-loaded runs preserve their style
        // name through round-trip; API-built hyperlinks set this so Word
        // applies the Hyperlink character style (blue + underline).
        if let rStyle = element.elements(forName: "w:rStyle").first,
           let val = rStyle.attribute(forName: "w:val")?.stringValue {
            props.rStyle = val
        }

        // 粗體（OOXML ST_OnOff：presence 不是永遠等於 true）
        if let bold = wordChild(element, localName: "b") {
            props.bold = parseOnOff(bold)
        }

        // 斜體
        if let italic = wordChild(element, localName: "i") {
            props.italic = parseOnOff(italic)
        }

        // 底線
        // Elements whose value the typed field cannot hold; kept raw below.
        var unreadable: Set<String> = []
        if let u = element.elements(forName: "w:u").first {
            let val = u.attribute(forName: "w:val")?.stringValue
            if let type = val.flatMap({ UnderlineType(rawValue: $0) }) {
                props.underline = type
            } else if val == "none" {
                props.underline = nil
            } else {
                // Any other ST_Underline value (wavyDouble, dottedHeavy, …) has
                // no UnderlineType case. Assigning nil would mark it explicitly
                // specified and emit w:val="none", cancelling even a style's
                // underline.
                unreadable.insert("u")
            }
            if !unreadable.contains("u") {
                // PsychQuant/che-word-mcp#277: colour and theme colour.
                props.underlineAttributes = (u.attributes ?? []).compactMap { attribute in
                    guard let name = attribute.name, name != "w:val",
                          let value = attribute.stringValue else { return nil }
                    return UnderlineAttribute(name: name, value: value)
                }
            }
        }

        // 刪除線
        if let strike = wordChild(element, localName: "strike") {
            props.strikethrough = parseOnOff(strike)
        }

        // 字型大小
        // PsychQuant/che-word-mcp#277: `w:szCs` is a value of its own.
        let sizeText = element.elements(forName: "w:sz").first?.attribute(forName: "w:val")?.stringValue
        props.fontSize = sizeText.flatMap { Int($0) }
        if sizeText != nil, props.fontSize == nil { unreadable.insert("sz") }
        let complexSizeText = element.elements(forName: "w:szCs").first?.attribute(forName: "w:val")?.stringValue
        if let complexSizeText, complexSizeText != sizeText || props.fontSize == nil {
            props.complexScriptSize = .value(complexSizeText)
        } else if complexSizeText == nil, props.fontSize != nil {
            props.complexScriptSize = .absent
        }

        // 字型 — v0.20.0+ (#60): 4-axis preservation. Parse `<w:rFonts>` into
        // typed `RFontsProperties` capturing all 4 axes + hint independently.
        // Mirror `ascii` to legacy `fontName` field for backward compat with
        // any caller still reading it.
        if let rFontsEl = element.elements(forName: "w:rFonts").first {
            let rFonts = RFontsProperties(
                ascii: rFontsEl.attribute(forName: "w:ascii")?.stringValue,
                hAnsi: rFontsEl.attribute(forName: "w:hAnsi")?.stringValue,
                eastAsia: rFontsEl.attribute(forName: "w:eastAsia")?.stringValue,
                cs: rFontsEl.attribute(forName: "w:cs")?.stringValue,
                hint: rFontsEl.attribute(forName: "w:hint")?.stringValue,
                // PsychQuant/che-word-mcp#274: theme-font references.
                asciiTheme: rFontsEl.attribute(forName: "w:asciiTheme")?.stringValue,
                hAnsiTheme: rFontsEl.attribute(forName: "w:hAnsiTheme")?.stringValue,
                eastAsiaTheme: rFontsEl.attribute(forName: "w:eastAsiaTheme")?.stringValue,
                csTheme: rFontsEl.attribute(forName: "w:cstheme")?.stringValue
            )
            props.rFonts = rFonts
            // Legacy mirror — pre-#60 callers reading fontName still work
            // when the source emits a single ascii value.
            if let ascii = rFonts.ascii {
                props.fontName = ascii
            }
        }

        // 顏色
        if let color = element.elements(forName: "w:color").first {
            if let val = color.attribute(forName: "w:val")?.stringValue {
                props.color = val
            }
            // PsychQuant/che-word-mcp#274: theme-colour attributes. Read
            // independently of `w:val` so a theme-only `<w:color>` survives.
            props.themeColor = color.attribute(forName: "w:themeColor")?.stringValue
            props.themeTint = color.attribute(forName: "w:themeTint")?.stringValue
            props.themeShade = color.attribute(forName: "w:themeShade")?.stringValue
        }

        // 螢光標記
        if let highlight = element.elements(forName: "w:highlight").first,
           let val = highlight.attribute(forName: "w:val")?.stringValue {
            props.highlight = HighlightColor(rawValue: val)
        }

        // 垂直對齊
        if let vertAlign = element.elements(forName: "w:vertAlign").first,
           let val = vertAlign.attribute(forName: "w:val")?.stringValue {
            props.verticalAlign = VerticalAlign(rawValue: val)
        }

        // v0.20.0+ (#60): noProof — suppress spell/grammar check.
        if let noProof = wordChild(element, localName: "noProof") {
            props.noProof = parseOnOff(noProof)
        }

        // v0.20.0+ (#60): kern — minimum kerning threshold (half-points).
        if let kernEl = element.elements(forName: "w:kern").first,
           let val = kernEl.attribute(forName: "w:val")?.stringValue,
           let intVal = Int(val) {
            props.kern = intVal
        }

        // v0.20.0+ (#60): lang — 3-axis language tags.
        if let langEl = element.elements(forName: "w:lang").first {
            let lang = LanguageProperties(
                val: langEl.attribute(forName: "w:val")?.stringValue,
                eastAsia: langEl.attribute(forName: "w:eastAsia")?.stringValue,
                bidi: langEl.attribute(forName: "w:bidi")?.stringValue
            )
            props.lang = lang
        }

        // v0.20.0+ (#60): collect unrecognized direct rPr children into
        // rawChildren for byte-equivalent emission. Includes `<w14:textOutline>`,
        // `<w14:textFill>`, `<w14:glow>`, `<w14:shadow>`, `<w14:reflection>`,
        // `<w14:scene3d>`, `<w14:props3d>`, `<w14:ligatures>`, and any other
        // element that isn't in our typed set. Same pattern as `Run.rawElements`.
        //
        // v0.20.1+ (#60 sub-stack C-CONT, R2 + R5 verify finding): the set
        // SHALL contain ONLY elements that parseRunProperties actually extracts
        // into typed fields. Pre-fix included `spacing`/`position`/`w`/`effect`/
        // `shd`/`outline`/`shadow`/`emboss`/`imprint`/`vanish`/`specVanish`/
        // `webHidden`/`em`/`fitText`/`rtl`/`cs`/`snapToGrid`/`caps`/`smallCaps`/
        // `bdr` — but parseRunProperties has NO extraction for these → silent
        // drop because they neither become typed fields NOR get captured into
        // rawChildren. R2 caught this as P2; R5 escalated to P0 noting that
        // common elements like `<w:spacing>` (character spacing), `<w:caps>`,
        // `<w:smallCaps>`, `<w:position>`, `<w:shd>` (run shading), `<w:bdr>`
        // (run border), `<w:em>` (CJK emphasis marks) all silently disappear
        // post-roundtrip. Trim set to ONLY actually-parsed kinds; everything
        // else falls into rawChildren and round-trips byte-equivalent.
        let recognizedRprChildren: Set<String> = [
            // Typed-extracted by parseRunProperties + typed-emitted by RunProperties.toXML().
            "rStyle", "b", "i", "u", "strike", "sz", "szCs",
            "rFonts", "color", "highlight", "vertAlign",
            "noProof", "kern", "lang",
            // bCs/iCs/dstrike/eastAsianLayout/etc are NOT typed-emitted;
            // EXCLUDED from set so rawChildren captures them. So is
            // rPrChange: `adoptFormatChange` types the one of a run that
            // stands directly in a paragraph or a revision wrapper and drops
            // the raw copy; any other stays raw (che-word-mcp#279).
        ]
        // v1.0 task 6.3 removed rawChildren capture here on the premise that
        // the tree-backed reducer path would keep unknown content alive
        // structurally. #164 found that the legacy direct-typed mutation
        // surface (`updateParagraph`, `replaceText`, che-word-mcp's
        // `format_text`) is not tree-fresh, so `DocxWriter` re-derives
        // `word/document.xml` from this typed model whenever it — or any
        // OTHER part of the same document — is dirty, silently dropping
        // every run's unmodeled `<w:rPr>` children. Reinstated: capture any
        // direct child not in `recognizedRprChildren` verbatim so
        // `RunProperties.toXML()` can re-emit it at its canonical position.
        var collectedRawChildren: [RawElement] = []
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement,
                  let localName = childElement.localName,
                  !recognizedRprChildren.contains(localName) || unreadable.contains(localName) else {
                continue
            }
            collectedRawChildren.append(
                RawElement(name: localName, xml: childElement.xmlString(options: .nodeCompactEmptyElement)))
        }
        if !collectedRawChildren.isEmpty {
            props.rawChildren = collectedRawChildren
        }
        return props
    }

    // MARK: - Table Parsing

    /// v0.17.0+ (#49): max table nesting depth — beyond this we throw rather
    /// than risk OOM on malformed input. Matches Word's own internal threshold.
    static let MAX_TABLE_NEST_DEPTH = 5

    private static func isWordprocessingMLElement(_ element: XMLElement) -> Bool {
        isWordprocessingMLNamespace(element.uri)
            || (element.uri == nil && element.name?.hasPrefix("w:") == true)
    }

    private static func wordChild(
        _ element: XMLElement,
        localName: String
    ) -> XMLElement? {
        (element.children ?? []).compactMap { $0 as? XMLElement }.first {
            $0.localName == localName && isWordprocessingMLElement($0)
        }
    }

    private static func wordAttributeValue(
        _ element: XMLElement,
        localName: String
    ) -> String? {
        (element.attributes ?? []).first { attribute in
            guard attribute.localName == localName else { return false }
            return isWordprocessingMLNamespace(attribute.uri)
                || (attribute.uri == nil && attribute.name?.hasPrefix("w:") == true)
        }?.stringValue
    }

    private static func parseOnOff(_ element: XMLElement) -> Bool {
        guard let raw = wordAttributeValue(element, localName: "val")?
            .lowercased() else { return true }
        // "no" is outside ST_OnOff but was read as off through 3.7.0; keep it,
        // since any unrecognised value falls through to on.
        return !["0", "false", "off", "no"].contains(raw)
    }

    private static func parseTable(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering,
        depth: Int = 0
    ) throws -> Table {
        guard depth <= MAX_TABLE_NEST_DEPTH else {
            throw WordError.invalidDocx("nested table depth exceeds \(MAX_TABLE_NEST_DEPTH)")
        }

        // PsychQuant/ooxml-swift#153 R: table-properties parsing (tblPr,
        // tblInd, explicit layout, conditional styles — several locals
        // including a per-`tblStylePr` `TableConditionalStyleProperties`
        // loop variable) moved into a separate `@inline(never)` helper for
        // the same reason `parseTableCell`'s paragraph loop was (see that
        // call site's comment): under `-Onone` these locals would otherwise
        // sit in THIS function's frame for the entire `for tr in
        // element.elements(forName: "w:tr")` recursion below — i.e. on
        // every currently-open nesting level, all the way down. Mirrors
        // `Table.toXML(depth:)`'s `tblGridXML` extraction on the writer
        // side (#195), same pattern, same rationale.
        var table = Self.parseTablePropertiesBlock(from: element)

        // 解析表格行
        var places: [TablePlace] = []
        for child in element.children ?? [] {
            guard let tr = tableElement(child, named: "w:tr", known: TablePlace.knownInTable, places: &places) else { continue }
            let row = try parseTableRow(
                from: tr,
                relationships: relationships,
                styles: styles,
                numbering: numbering,
                depth: depth
            )
            table.rows.append(row)
        }
        if places.count > table.rows.count { table._rowPlaces = places }
        table.noteGrid(Self.gridColumns(of: element))

        return table
    }

    /// The widths in the `w:tblGrid` of a table; empty when one is missing.
    @inline(never)
    private static func gridColumns(of table: XMLElement) -> [Int] {
        guard let grid = wordChild(table, localName: "tblGrid") else { return [] }
        let columns = (grid.children ?? []).compactMap { $0 as? XMLElement }.filter { $0.localName == "gridCol" }
        let widths = columns.compactMap { wordAttributeValue($0, localName: "w").flatMap { Int($0) } }
        return widths.count == columns.count ? widths : []
    }

    /// `child` when it is a `name` element. Anything else between the rows of
    /// a table or the cells of a row (a `w:sdt` around a row or a cell) is kept
    /// raw in `places` (#45), and the `<w:t>` elements in it still count in the
    /// whitespace overlay (PsychQuant/ooxml-swift#249). `known` elements are
    /// read by the caller.
    @inline(never)
    private static func tableElement(
        _ child: XMLNode, named name: String, known: Set<String>, places: inout [TablePlace]
    ) -> XMLElement? {
        guard let element = child as? XMLElement else { return nil }
        if element.name == name {
            places.append(.item)
            return element
        }
        advanceWhitespaceCounter(forSkipped: element)
        if let localName = element.localName, !known.contains(localName) {
            places.append(.raw(rawElement(element)))
        }
        return nil
    }

    private static func rawElement(_ element: XMLElement) -> RawElement {
        RawElement(name: element.localName ?? "unknown", xml: element.xmlString(options: .nodeCompactEmptyElement))
    }

    /// `@inline(never)`: PsychQuant/ooxml-swift#153 R — see the doc comment
    /// on the call site in `parseTable`. Returns a `Table` with only its
    /// properties-related fields populated (`rows` is empty); the caller
    /// fills `rows` itself.
    @inline(never)
    private static func parseTablePropertiesBlock(from element: XMLElement) -> Table {
        var table = Table()
        // 解析表格屬性 (extended in v0.17.0+ to also pick up tblInd / explicit
        // layout / conditional styles)
        if let tblPr = element.elements(forName: "w:tblPr").first {
            table.properties = parseTableProperties(from: tblPr)
            // tblInd
            if let tblInd = wordChild(tblPr, localName: "tblInd"),
               let w = wordAttributeValue(tblInd, localName: "w"),
               let value = Int(w) {
                table.tableIndent = value
            }
            // explicit layout (separate from properties.layout for round-trip clarity)
            if let layout = wordChild(tblPr, localName: "tblLayout"),
               let val = wordAttributeValue(layout, localName: "type"),
               let lay = TableLayout(rawValue: val) {
                table.explicitLayout = lay
            }
            // conditional styles
            for stylePr in (tblPr.children ?? []).compactMap({ $0 as? XMLElement })
            where stylePr.localName == "tblStylePr" && isWordprocessingMLElement(stylePr) {
                guard let typeStr = wordAttributeValue(stylePr, localName: "type"),
                      let type = TableConditionalStyleType(rawValue: typeStr)
                else { continue }
                var props = TableConditionalStyleProperties()
                if let rPr = wordChild(stylePr, localName: "rPr") {
                    if let bold = wordChild(rPr, localName: "b") {
                        props.bold = parseOnOff(bold)
                    }
                    if let italic = wordChild(rPr, localName: "i") {
                        props.italic = parseOnOff(italic)
                    }
                    if let color = wordChild(rPr, localName: "color"),
                       let c = wordAttributeValue(color, localName: "val") {
                        props.color = c
                    }
                    if let size = wordChild(rPr, localName: "sz"),
                       let szStr = wordAttributeValue(size, localName: "val"),
                       let sz = Int(szStr) {
                        props.fontSize = sz
                    }
                }
                if let tcPr = wordChild(stylePr, localName: "tcPr"),
                   let shading = wordChild(tcPr, localName: "shd"),
                   let bg = wordAttributeValue(shading, localName: "fill") {
                    props.backgroundColor = bg
                }
                table.conditionalStyles.append(TableConditionalStyle(type: type, properties: props))
            }
            table.sourcePropertyProjection = TableSourcePropertyProjection(
                tableIndent: table.tableIndent,
                explicitLayout: table.explicitLayout,
                conditionalStyles: table.conditionalStyles)
        }
        return table
    }

    private static func parseTableProperties(from element: XMLElement) -> TableProperties {
        var props = TableProperties()

        let children = (element.children ?? []).compactMap { $0 as? XMLElement }
        // 寬度
        if let tblW = wordChild(element, localName: "tblW") {
            if let w = wordAttributeValue(tblW, localName: "w") {
                props.width = Int(w)
            }
            if let type = wordAttributeValue(tblW, localName: "type") {
                props.widthType = WidthType(rawValue: type)
            }
        }

        // 對齊
        if let jc = wordChild(element, localName: "jc"),
           let val = wordAttributeValue(jc, localName: "val") {
            props.alignment = Alignment(rawValue: val)
        }

        // 版面配置
        if let layout = wordChild(element, localName: "tblLayout"),
           let val = wordAttributeValue(layout, localName: "type") {
            props.layout = TableLayout(rawValue: val)
        }

        // Preserve every child, including typed projections. The source
        // checkpoint lets the writer keep extension attributes on otherwise
        // typed elements until the caller actually changes that property.
        let mcNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006"
        func expandedNameKey(namespaceURI: String?, localName: String) -> String {
            (namespaceURI ?? "") + "\u{0}" + localName
        }
        var namespaceAncestry: [XMLElement] = []
        var namespaceCursor: XMLNode? = element
        while let current = namespaceCursor as? XMLElement {
            namespaceAncestry.append(current)
            namespaceCursor = current.parent
        }
        var namespaceContext: [String: String] = [:]
        var processContentNames: Set<String> = []
        for current in namespaceAncestry.reversed() {
            for namespace in current.namespaces ?? [] {
                let prefix = namespace.name ?? ""
                namespaceContext[prefix] = namespace.stringValue ?? ""
            }
            for attribute in current.attributes ?? []
            where attribute.uri == mcNamespace && attribute.localName == "ProcessContent" {
                for token in (attribute.stringValue ?? "")
                    .split(whereSeparator: \.isWhitespace).map(String.init) {
                    let pieces = token.split(separator: ":", maxSplits: 1).map(String.init)
                    let prefix = pieces.count == 2 ? pieces[0] : ""
                    let localName = pieces.count == 2 ? pieces[1] : pieces[0]
                    processContentNames.insert(expandedNameKey(
                        namespaceURI: namespaceContext[prefix],
                        localName: localName))
                }
            }
        }
        props.processContentCarrierNames = processContentNames

        func directCanonicalSlot(_ child: XMLElement) -> Int? {
            guard isWordprocessingMLElement(child),
                  let localName = child.localName else { return nil }
            return TableProperties.canonicalPosition[localName]
        }
        func lexicalContext(
            for element: XMLElement,
            namespaces inheritedNamespaces: [String: String],
            processContent inheritedProcessContent: Set<String>
        ) -> (namespaces: [String: String], processContent: Set<String>) {
            var namespaces = inheritedNamespaces
            for namespace in element.namespaces ?? [] {
                namespaces[namespace.name ?? ""] = namespace.stringValue ?? ""
            }
            var processContent = inheritedProcessContent
            for attribute in element.attributes ?? []
            where attribute.uri == mcNamespace && attribute.localName == "ProcessContent" {
                for token in (attribute.stringValue ?? "")
                    .split(whereSeparator: \.isWhitespace).map(String.init) {
                    let pieces = token.split(separator: ":", maxSplits: 1).map(String.init)
                    let prefix = pieces.count == 2 ? pieces[0] : ""
                    let localName = pieces.count == 2 ? pieces[1] : pieces[0]
                    processContent.insert(expandedNameKey(
                        namespaceURI: namespaces[prefix], localName: localName))
                }
            }
            return (namespaces, processContent)
        }
        func isTraversableCarrier(
            _ element: XMLElement,
            processContent: Set<String>
        ) -> Bool {
            if element.uri == mcNamespace,
               let localName = element.localName,
               ["AlternateContent", "Choice", "Fallback"].contains(localName) {
                return true
            }
            guard let localName = element.localName else { return false }
            return processContent.contains(expandedNameKey(
                namespaceURI: element.uri,
                localName: localName))
        }
        func representedWMLNames(
            _ element: XMLElement,
            namespaces inheritedNamespaces: [String: String],
            processContent inheritedProcessContent: Set<String>
        ) -> Set<String> {
            if isWordprocessingMLElement(element),
               let localName = element.localName,
               TableProperties.canonicalPosition[localName] != nil {
                return [localName]
            }
            guard isTraversableCarrier(
                element, processContent: inheritedProcessContent) else { return [] }
            let context = lexicalContext(
                for: element,
                namespaces: inheritedNamespaces,
                processContent: inheritedProcessContent)
            var names: Set<String> = []
            for case let child as XMLElement in element.children ?? [] {
                names.formUnion(representedWMLNames(
                    child,
                    namespaces: context.namespaces,
                    processContent: context.processContent))
            }
            return names
        }
        func representedStyleTypes(
            _ element: XMLElement,
            namespaces inheritedNamespaces: [String: String],
            processContent inheritedProcessContent: Set<String>
        ) -> Set<String> {
            if isWordprocessingMLElement(element),
               element.localName == "tblStylePr",
               let type = wordAttributeValue(element, localName: "type") {
                return [type]
            }
            guard isTraversableCarrier(
                element, processContent: inheritedProcessContent) else { return [] }
            let context = lexicalContext(
                for: element,
                namespaces: inheritedNamespaces,
                processContent: inheritedProcessContent)
            var types: Set<String> = []
            for case let child as XMLElement in element.children ?? [] {
                types.formUnion(representedStyleTypes(
                    child,
                    namespaces: context.namespaces,
                    processContent: context.processContent))
            }
            return types
        }
        func namespaceBindingsUsed(
            in element: XMLElement,
            inheritedNamespaces: [String: String]
        ) -> [String: String] {
            var bindings: [String: String] = [:]
            let carrierRootNamespaces = inheritedNamespaces
            func record(
                qualifiedName: String?,
                namespaceURI: String?,
                isElement: Bool
            ) {
                guard let qualifiedName, let namespaceURI else { return }
                let pieces = qualifiedName.split(
                    separator: ":", maxSplits: 1, omittingEmptySubsequences: false)
                let prefix: String?
                if pieces.count == 2 {
                    prefix = String(pieces[0])
                } else {
                    prefix = isElement ? "" : nil
                }
                if let prefix, prefix != "xml" {
                    if carrierRootNamespaces[prefix] == namespaceURI {
                        // A local declaration remains in the raw fragment,
                        // while the artificial wrapper must reproduce the
                        // binding inherited at the carrier root. Otherwise an
                        // earlier nested rebind can change the expanded name
                        // of a later ProcessContent wrapper during rewriting.
                        bindings[prefix] = namespaceURI
                    } else if bindings[prefix] == nil {
                        bindings[prefix] = namespaceURI
                    }
                }
            }
            func walk(
                _ current: XMLElement,
                namespaces inheritedNamespaces: [String: String]
            ) {
                var namespaces = inheritedNamespaces
                for namespace in current.namespaces ?? [] {
                    namespaces[namespace.name ?? ""] = namespace.stringValue ?? ""
                }
                record(
                    qualifiedName: current.name,
                    namespaceURI: current.uri,
                    isElement: true)
                for attribute in current.attributes ?? [] {
                    record(
                        qualifiedName: attribute.name,
                        namespaceURI: attribute.uri,
                        isElement: false)
                    if attribute.uri == mcNamespace,
                       attribute.localName == "ProcessContent" {
                        for token in (attribute.stringValue ?? "")
                            .split(whereSeparator: \.isWhitespace) {
                            let pieces = token.split(
                                separator: ":", maxSplits: 1,
                                omittingEmptySubsequences: false)
                            let prefix = pieces.count == 2 ? String(pieces[0]) : ""
                            if let uri = namespaces[prefix] {
                                if carrierRootNamespaces[prefix] == uri {
                                    bindings[prefix] = uri
                                } else if bindings[prefix] == nil {
                                    bindings[prefix] = uri
                                }
                            }
                        }
                    }
                }
                for case let child as XMLElement in current.children ?? [] {
                    walk(child, namespaces: namespaces)
                }
            }
            walk(element, namespaces: inheritedNamespaces)
            return bindings
        }
        let directSlots = children.map(directCanonicalSlot)
        var nearestPrevious: [Int?] = Array(repeating: nil, count: children.count)
        var previous: Int?
        for index in children.indices {
            nearestPrevious[index] = previous
            if let slot = directSlots[index] { previous = slot }
        }
        var nearestNext: [Int?] = Array(repeating: nil, count: children.count)
        var next: Int?
        for index in children.indices.reversed() {
            nearestNext[index] = next
            if let slot = directSlots[index] { next = slot }
        }
        var recognizedStyleIndex = 0
        for (childIndex, child) in children.enumerated() {
            guard let localName = child.localName else { continue }
            let styleType = wordAttributeValue(child, localName: "type")
            let styleProjectionIndex: Int?
            if isWordprocessingMLElement(child),
               localName == "tblStylePr",
               let styleType,
               TableConditionalStyleType(rawValue: styleType) != nil {
                styleProjectionIndex = recognizedStyleIndex
                recognizedStyleIndex += 1
            } else {
                styleProjectionIndex = nil
            }

            // Markup-compatibility wrappers must stay at the schema position
            // of the property carried by their effective branch. For other
            // extensions, retain their source position between the nearest
            // standard siblings instead of moving every extension to the end.
            let isMarkupCompatibilityWrapper = child.uri == mcNamespace
                && localName == "AlternateContent"
            let isProcessContentWrapper = processContentNames.contains(
                expandedNameKey(namespaceURI: child.uri, localName: localName))
            let isCompatibilityCarrier = isMarkupCompatibilityWrapper
                || isProcessContentWrapper
            let representedNames = isCompatibilityCarrier
                ? representedWMLNames(
                    child,
                    namespaces: namespaceContext,
                    processContent: processContentNames) : []
            let descendantSlot = representedNames.compactMap {
                TableProperties.canonicalPosition[$0]
            }.min()
            let previousSlot = nearestPrevious[childIndex]
            let nextSlot = nearestNext[childIndex]
            let sourceSlot = directSlots[childIndex]
                ?? descendantSlot
                ?? nextSlot
                ?? previousSlot
                ?? 900
            props.rawChildren.append(PreservedTableProperty(
                qualifiedName: child.name ?? localName,
                localName: localName,
                namespaceURI: child.uri,
                styleProjectionIndex: styleProjectionIndex,
                representedStyleTypes: isCompatibilityCarrier
                    ? representedStyleTypes(
                        child,
                        namespaces: namespaceContext,
                        processContent: processContentNames) : [],
                slotPosition: sourceSlot,
                sourceOrder: childIndex,
                representedWMLNames: representedNames,
                namespaceBindings: namespaceBindingsUsed(
                    in: child,
                    inheritedNamespaces: namespaceContext),
                xml: child.xmlString(options: .nodeCompactEmptyElement)))
        }

        // Foundation serializes a child without namespace declarations that
        // were inherited from tblPr/body/table ancestors. Capture the local
        // in-scope closure below this XML part's root (the root declarations
        // are preserved by the container root bridge) and re-declare it on
        // the rebuilt tblPr.
        var ancestry: [XMLElement] = []
        var cursor: XMLNode? = element
        while let current = cursor as? XMLElement {
            if current.parent is XMLElement {
                ancestry.append(current)
            }
            cursor = current.parent
        }
        for ancestor in ancestry.reversed() {
            for namespace in ancestor.namespaces ?? [] {
                let prefix = namespace.name ?? ""
                props.inScopeNamespaces[prefix] = namespace.stringValue ?? ""
            }
        }
        for attribute in element.attributes ?? [] {
            guard let name = attribute.name else { continue }
            props.wrapperAttributes[name] = attribute.stringValue ?? ""
        }

        props.sourceProjection = TablePropertiesSourceProjection(
            width: props.width,
            widthType: props.widthType,
            alignment: props.alignment,
            borders: props.borders,
            cellMargins: props.cellMargins,
            layout: props.layout)

        return props
    }

    private static func parseTableRow(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering,
        depth: Int = 0
    ) throws -> TableRow {
        var row = TableRow()

        // 解析行屬性
        if let trPr = element.elements(forName: "w:trPr").first {
            row.properties = parseTableRowProperties(from: trPr)
        }

        // 解析儲存格
        var places: [TablePlace] = []
        for child in element.children ?? [] {
            guard let tc = tableElement(child, named: "w:tc", known: TablePlace.knownInRow, places: &places) else { continue }
            let cell = try parseTableCell(
                from: tc,
                relationships: relationships,
                styles: styles,
                numbering: numbering,
                depth: depth
            )
            row.cells.append(cell)
        }
        if places.count > row.cells.count { row._cellPlaces = places }

        return row
    }

    static func parseTableRowProperties(from element: XMLElement) -> TableRowProperties {
        var props = TableRowProperties()

        // 行高
        if let trHeight = element.elements(forName: "w:trHeight").first {
            if let val = trHeight.attribute(forName: "w:val")?.stringValue {
                props.height = Int(val)
            }
            if let hRule = trHeight.attribute(forName: "w:hRule")?.stringValue {
                props.heightRule = HeightRule(rawValue: hRule)
            }
        }

        // 表頭行
        if let flag = element.elements(forName: "w:tblHeader").first {
            props.isHeader = parseOnOff(flag)
        }

        // 禁止分割
        if let flag = element.elements(forName: "w:cantSplit").first {
            props.cantSplit = parseOnOff(flag)
        }

        // che-word-mcp#224(b): 列級水平對齊（未觸及列在存檔後會遺失，因為
        // TableRowProperties 原本沒有對應欄位可以放）
        if let jc = element.elements(forName: "w:jc").first,
           let val = jc.attribute(forName: "w:val")?.stringValue {
            props.justification = Alignment(rawValue: val)
        }

        // che-word-mcp#224(b) 附帶修：跟 isHeader/cantSplit 同形狀的缺口
        if let flag = element.elements(forName: "w:hidden").first {
            props.hidden = parseOnOff(flag)
        }

        // PsychQuant/ooxml-swift#184: every other `<w:trPr>` child
        // (`cnfStyle`, `divId`, `gridBefore`/`gridAfter`, `wBefore`/`wAfter`,
        // `tblCellSpacing`, `ins`/`del`/`trPrChange`) has no typed field —
        // preserve verbatim so a typed edit elsewhere in the document doesn't
        // silently drop it from this row. `.nodeCompactEmptyElement` keeps
        // self-closing source elements self-closing on re-emit (matches the
        // `ParagraphProperties.rawChildren` capture convention).
        let typedNames: Set<String> = ["trHeight", "tblHeader", "cantSplit", "jc", "hidden"]
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement,
                  let localName = childElement.localName,
                  isWordprocessingMLElement(childElement),
                  !typedNames.contains(localName) else { continue }
            props.rawChildren.append(RawElement(
                name: localName,
                xml: childElement.xmlString(options: .nodeCompactEmptyElement)))
        }

        return props
    }

    private static func parseTableCell(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering,
        depth: Int = 0
    ) throws -> TableCell {
        var cell = TableCell()

        // PsychQuant/ooxml-swift#248: walk the cell's children ONCE, in
        // document order, and record which kind each block is.
        //
        // This used to be two passes (every `<w:p>`, then every `<w:tbl>`),
        // which dropped the order between paragraphs and nested tables before
        // the writer could see it: `A, table, B` became paragraphs `[A, B]`
        // plus one table, and came back out as `A, B, table`.
        //
        // PsychQuant/ooxml-swift#153 R still holds: nothing `Paragraph`-sized
        // may sit in THIS function's frame. Under `-Onone` a frame is sized
        // for every local declared anywhere in the body, and this frame stays
        // open across the recursive `parseTable(depth:)` call below, once per
        // nesting level. So the paragraph is parsed and appended inside
        // `appendCellParagraph` (`@inline(never)`), and this function only
        // ever holds the arrays.
        cell.properties = Self.cellProperties(from: element)

        var paragraphs: [Paragraph] = []
        var nestedTables: [Table] = []
        var blockOrder: [CellBlockKind] = []
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement else { continue }
            switch childElement.name {
            case "w:p":
                try Self.appendCellParagraph(
                    from: childElement, relationships: relationships, styles: styles,
                    numbering: numbering, to: &paragraphs)
                blockOrder.append(.paragraph)
            case "w:tbl":
                // v0.17.0+ (#49): nested tables — recurse into <w:tbl> children of <w:tc>
                nestedTables.append(try parseTable(
                    from: childElement,
                    relationships: relationships,
                    styles: styles,
                    numbering: numbering,
                    depth: depth + 1
                ))
                blockOrder.append(.table)
            case "w:tcPr":
                continue    // read above; holds no text
            default:
                // Anything else a cell may hold (block-level SDTs, bookmark
                // markers) has no typed form here; it is kept raw in its place
                // (#45). Its `<w:t>` elements are still counted, as the body-
                // and paragraph-level raw-skip sites do: the whitespace overlay
                // looks text up by an ordinal that runs across the whole
                // part, so an uncounted skip shifts every lookup after it,
                // in this cell and in everything that follows the table.
                blockOrder.append(.raw(Self.rawElement(childElement)))
                Self.advanceWhitespaceCounter(forSkipped: childElement)
            }
        }

        // 確保至少有一個段落. The record must say the same thing as
        // `paragraphs`, and the added paragraph goes LAST: a cell whose only
        // child is a table gets it after the table, where `<w:tc>` needs one.
        if paragraphs.isEmpty {
            Self.appendEmptyCellParagraph(to: &paragraphs)
            let isInRaw = blockOrder.contains { kind in
                if case .raw(let element) = kind { return element.holdsAParagraph }
                return false
            }
            blockOrder.append(isInRaw ? .addedParagraph : .paragraph)
        }

        // The record is assigned LAST: the two setters above it drop any
        // record when the array length changes.
        cell.paragraphs = paragraphs
        cell.nestedTables = nestedTables
        cell._blockOrder = blockOrder

        return cell
    }

    /// `@inline(never)`: PsychQuant/ooxml-swift#153 R — see the comment at
    /// the call site in `parseTableCell`.
    @inline(never)
    private static func cellProperties(from element: XMLElement) -> TableCellProperties {
        guard let tcPr = element.elements(forName: "w:tcPr").first else { return TableCellProperties() }
        return parseTableCellProperties(from: tcPr)
    }

    /// Parses one `<w:p>` child of a cell and appends it.
    ///
    /// `@inline(never)`: PsychQuant/ooxml-swift#153 R — the parsed
    /// `Paragraph` lives in this frame, which is gone before the caller
    /// recurses into a nested table.
    @inline(never)
    private static func appendCellParagraph(
        from element: XMLElement,
        relationships: RelationshipsCollection,
        styles: [Style],
        numbering: Numbering,
        to paragraphs: inout [Paragraph]
    ) throws {
        paragraphs.append(try parseParagraph(
            from: element,
            relationships: relationships,
            styles: styles,
            numbering: numbering
        ))
    }

    /// `@inline(never)`: same reason as `appendCellParagraph`.
    @inline(never)
    private static func appendEmptyCellParagraph(to paragraphs: inout [Paragraph]) {
        paragraphs.append(Paragraph())
    }

    static func parseTableCellProperties(from element: XMLElement) -> TableCellProperties {
        var props = TableCellProperties()

        // PsychQuant/che-word-mcp#323: these record tracked changes; without
        // them a typed rewrite of the table would accept the changes silently.
        for child in element.children ?? [] {
            guard let childElement = child as? XMLElement, let name = childElement.localName,
                  ["cellIns", "cellDel", "cellMerge", "tcPrChange"].contains(name),
                  isWordprocessingMLElement(childElement) else { continue }
            props.revisionMarkup.append(
                RawElement(name: name, xml: childElement.xmlString(options: .nodeCompactEmptyElement)))
        }

        // 寬度
        if let tcW = element.elements(forName: "w:tcW").first {
            if let w = tcW.attribute(forName: "w:w")?.stringValue {
                props.width = Int(w)
            }
            if let type = tcW.attribute(forName: "w:type")?.stringValue {
                props.widthType = WidthType(rawValue: type)
            }
        }

        // 水平合併
        if let gridSpan = element.elements(forName: "w:gridSpan").first,
           let val = gridSpan.attribute(forName: "w:val")?.stringValue {
            props.gridSpan = Int(val)
        }

        // 垂直合併
        //
        // che-word-mcp#185: `<w:vMerge/>` with no `w:val` is valid OOXML
        // (ECMA-376 Part 1's `w:vMerge` definition) and the common continuation form emitted by
        // Word / python-docx — absence of `w:val` means "continue". The
        // previous guard chain required `w:val` to exist before recording
        // anything, so a bare continuation cell read as `verticalMerge ==
        // nil`. Because the writer re-serializes the whole part once any
        // table mutation marks it dirty, that silently dropped the
        // continuation from every untouched row in the document, not just
        // the one being edited.
        if let vMerge = element.elements(forName: "w:vMerge").first {
            if let val = vMerge.attribute(forName: "w:val")?.stringValue {
                props.verticalMerge = VerticalMerge(rawValue: val)
            } else {
                props.verticalMerge = .continue
            }
        }

        // 垂直對齊
        if let vAlign = element.elements(forName: "w:vAlign").first,
           let val = vAlign.attribute(forName: "w:val")?.stringValue {
            props.verticalAlignment = CellVerticalAlignment(rawValue: val)
        }

        // 底色
        //
        // PsychQuant/ooxml-swift#188: `CellShading` gained six `w:theme*`
        // attributes in #179, but that fix only wired them into the
        // paragraph-shading read path (`parseParagraphShading`) — this
        // table-cell path kept reading only `fill`/`color`/`val`, so a
        // theme-colored cell background lost its theme attributes on the
        // next typed edit anywhere in the document (whole part regenerated
        // from the typed model). Mirrors `parseParagraphShading` exactly.
        if let shd = element.elements(forName: "w:shd").first,
           let fill = shd.attribute(forName: "w:fill")?.stringValue {
            var shading = CellShading(fill: fill)
            if let color = shd.attribute(forName: "w:color")?.stringValue {
                shading.color = color
            }
            if let val = shd.attribute(forName: "w:val")?.stringValue {
                shading.pattern = ShadingPattern(rawValue: val)
            }
            shading.themeColor = shd.attribute(forName: "w:themeColor")?.stringValue
            shading.themeTint = shd.attribute(forName: "w:themeTint")?.stringValue
            shading.themeShade = shd.attribute(forName: "w:themeShade")?.stringValue
            shading.themeFill = shd.attribute(forName: "w:themeFill")?.stringValue
            shading.themeFillTint = shd.attribute(forName: "w:themeFillTint")?.stringValue
            shading.themeFillShade = shd.attribute(forName: "w:themeFillShade")?.stringValue
            props.shading = shading
        }

        // v0.17.0+ (#49): diagonal borders.
        // #99: the four edge borders were never parsed here, so any operation
        // that re-serialised from the model dropped every cell border in the
        // document — including cells that were never touched. `CellBorders`
        // already declared the fields and `TableCellProperties.toXML()` already
        // emitted all six directions; the gap was read-side only.
        if let tcBorders = element.elements(forName: "w:tcBorders").first {
            let top = parseBorder(tcBorders.elements(forName: "w:top").first)
            let bottom = parseBorder(tcBorders.elements(forName: "w:bottom").first)
            let left = parseBorder(tcBorders.elements(forName: "w:left").first)
            let right = parseBorder(tcBorders.elements(forName: "w:right").first)
            // #99: inside borders had no model field, so nothing read them and
            // nothing could write them back — the same three-sided absence
            // #101 had for `<w:tcMar>`.
            let insideH = parseBorder(tcBorders.elements(forName: "w:insideH").first)
            let insideV = parseBorder(tcBorders.elements(forName: "w:insideV").first)
            let tl2br = parseBorder(tcBorders.elements(forName: "w:tl2br").first)
            let tr2bl = parseBorder(tcBorders.elements(forName: "w:tr2bl").first)
            // Allocate only when the source actually carried a border: a cell
            // with no `<w:tcBorders>` (or an empty one) must not gain borders
            // on read, because `parseBorder` substitutes defaults for absent
            // attributes and would otherwise invent them.
            if [top, bottom, left, right, insideH, insideV, tl2br, tr2bl].contains(where: { $0 != nil }) {
                if props.borders == nil { props.borders = CellBorders() }
                props.borders?.top = top
                props.borders?.bottom = bottom
                props.borders?.left = left
                props.borders?.right = right
                props.borders?.insideH = insideH
                props.borders?.insideV = insideV
                props.borders?.tl2br = tl2br
                props.borders?.tr2bl = tr2bl
            }
        }

        // #101: cell-level margins. `<w:tcMar>` was read by nothing and emitted
        // by nothing, so any re-serialisation dropped every cell's margins —
        // the other half of the same `<w:tcPr>` as #99's borders.
        if let tcMar = element.elements(forName: "w:tcMar").first {
            let top = parseMarginWidth(tcMar.elements(forName: "w:top").first)
            let bottom = parseMarginWidth(tcMar.elements(forName: "w:bottom").first)
            let left = parseMarginWidth(tcMar.elements(forName: "w:left").first)
            let right = parseMarginWidth(tcMar.elements(forName: "w:right").first)
            // Allocate only when the source carried at least one edge, and
            // leave absent edges nil: a partially-specified `<w:tcMar>` must
            // not have its missing sides invented. Note `w:w="0"` is a real
            // value (the macdoc#142 sample has top/bottom at 0), so the guard
            // tests for nil rather than for zero.
            if [top, bottom, left, right].contains(where: { $0 != nil }) {
                props.margins = TableCellMargins(top: top, bottom: bottom, left: left, right: right)
            }
        }

        return props
    }

    /// #101 helper: parse the `w:w` (twips) attribute of a `<w:tcMar>` child.
    /// Returns nil when the element or the attribute is absent, so an
    /// unspecified edge stays unspecified rather than defaulting to zero.
    private static func parseMarginWidth(_ element: XMLElement?) -> Int? {
        guard let el = element,
              let raw = el.attribute(forName: "w:w")?.stringValue else { return nil }
        return Int(raw)
    }


    /// #84: parse a body-level `<w:sectPr>` into the typed model.
    ///
    /// Before this existed, `parseBody` skipped `<w:sectPr>` (correctly — it is
    /// not a `BodyChild`) and nothing else read it, so `DocxWriter` always
    /// emitted a default-constructed `SectionProperties`: US Letter page size,
    /// generic 1440 margins, no header/footer references. The failure mode was
    /// not a missing attribute but a whole section block swapped for another
    /// document's.
    ///
    /// The typed fields cover the set `SectionProperties.toXML()` can emit, so
    /// read and write are symmetric; the source children are kept next to them
    /// (`SectionSource`, #307). Both attributes this note used to
    /// list as unexpressible — `<w:docGrid w:type>` and a non-720
    /// `<w:cols w:space>` — are now modelled and round-trip.
    /// PsychQuant/ooxml-swift#191: `ST_OnOff` string-attribute parser (as
    /// opposed to `parseOnOff(_:)` above, which reads an element's `w:val`
    /// child attribute) — same off-value vocabulary as `parseOnOff`
    /// ("0"/"false"/"off"/"no"), used for `w:equalWidth`/`w:sep` on
    /// `<w:cols>`, which are themselves boolean-valued attributes rather
    /// than child elements with a `w:val`.
    private static func parseOnOffString(_ raw: String) -> Bool {
        !["0", "false", "off", "no"].contains(raw.lowercased())
    }

    /// PsychQuant/ooxml-swift#191: one `<w:top|left|bottom|right>` child of
    /// `<w:pgBorders>`. Returns `nil` when absent or missing `w:val` (a
    /// `<w:pgBorders>` side with no style isn't a meaningful border).
    private static func parsePageBorderSide(_ element: XMLElement?) -> PageBorderSide? {
        guard let el = element, let style = el.attribute(forName: "w:val")?.stringValue else { return nil }
        let size = Int(el.attribute(forName: "w:sz")?.stringValue ?? "") ?? 0
        let color = el.attribute(forName: "w:color")?.stringValue ?? "auto"
        let space = Int(el.attribute(forName: "w:space")?.stringValue ?? "") ?? 0
        return PageBorderSide(style: style, size: size, color: color, space: space)
    }

    static func parseSectionProperties(_ element: XMLElement) -> SectionProperties {
        var props = SectionProperties()

        func intAttr(_ el: XMLElement?, _ name: String) -> Int? {
            guard let raw = el?.attribute(forName: name)?.stringValue else { return nil }
            return Int(raw)
        }

        // PsychQuant/ooxml-swift#112: `<w:sectPr>`'s own attributes are the
        // rsid family (`AG_SectPrAttributes` — no other attribute is legal
        // directly on this element per schema). Captured opaquely so a
        // typed re-serialization no longer discards them.
        for attribute in element.attributes ?? [] {
            guard let localName = attribute.localName, let value = attribute.stringValue,
                  localName.hasPrefix("rsid") else { continue }
            props.rsidAttributes[localName] = value
        }

        // Header / footer references, per w:type.
        for ref in element.elements(forName: "w:headerReference") {
            guard let rId = ref.attribute(forName: "r:id")?.stringValue else { continue }
            switch ref.attribute(forName: "w:type")?.stringValue {
            case "first": props.headerReferences.firstRef = rId
            case "even":  props.headerReferences.evenRef = rId
            default:
                props.headerReferences.defaultRef = rId
                props.headerReference = rId
            }
        }
        for ref in element.elements(forName: "w:footerReference") {
            guard let rId = ref.attribute(forName: "r:id")?.stringValue else { continue }
            switch ref.attribute(forName: "w:type")?.stringValue {
            case "first": props.footerReferences.firstRef = rId
            case "even":  props.footerReferences.evenRef = rId
            default:
                props.footerReferences.defaultRef = rId
                props.footerReference = rId
            }
        }

        // Section break type.
        if let raw = element.elements(forName: "w:type").first?
            .attribute(forName: "w:val")?.stringValue {
            props.sectionBreakType = SectionBreakType(rawValue: raw)
        }

        // Page size + orientation.
        if let pgSz = element.elements(forName: "w:pgSz").first {
            let w = intAttr(pgSz, "w:w") ?? props.pageSize.width
            let h = intAttr(pgSz, "w:h") ?? props.pageSize.height
            props.pageSize = PageSize(width: w, height: h)
            if pgSz.attribute(forName: "w:orient")?.stringValue == "landscape" {
                props.orientation = .landscape
            }
        }

        // Page margins — keep the model default for any attribute the source omits.
        if let pgMar = element.elements(forName: "w:pgMar").first {
            var m = props.pageMargins
            m.top = intAttr(pgMar, "w:top") ?? m.top
            m.right = intAttr(pgMar, "w:right") ?? m.right
            m.bottom = intAttr(pgMar, "w:bottom") ?? m.bottom
            m.left = intAttr(pgMar, "w:left") ?? m.left
            m.header = intAttr(pgMar, "w:header") ?? m.header
            m.footer = intAttr(pgMar, "w:footer") ?? m.footer
            m.gutter = intAttr(pgMar, "w:gutter") ?? m.gutter
            props.pageMargins = m
        }

        // PsychQuant/ooxml-swift#191: page border. `nil` on any side stays
        // `nil` if the source omitted it — `parsePageBorderSide` only
        // constructs a side when it has a `w:val`.
        if let pgBorders = element.elements(forName: "w:pgBorders").first {
            var pb = PageBorders()
            pb.top = parsePageBorderSide(pgBorders.elements(forName: "w:top").first)
            pb.left = parsePageBorderSide(pgBorders.elements(forName: "w:left").first)
            pb.bottom = parsePageBorderSide(pgBorders.elements(forName: "w:bottom").first)
            pb.right = parsePageBorderSide(pgBorders.elements(forName: "w:right").first)
            pb.offsetFrom = pgBorders.attribute(forName: "w:offsetFrom")?.stringValue
            pb.display = pgBorders.attribute(forName: "w:display")?.stringValue
            pb.zOrder = pgBorders.attribute(forName: "w:zOrder")?.stringValue
            props.pageBorders = pb
        }

        // Page numbering.
        if let pgNum = element.elements(forName: "w:pgNumType").first {
            props.pageNumberStartValue = intAttr(pgNum, "w:start")
            if let fmt = pgNum.attribute(forName: "w:fmt")?.stringValue {
                props.pageNumberFormat = SectionPageNumberFormat(rawValue: fmt)
            }
        }

        // Columns. `w:num` and `w:space` are read independently: a section may
        // carry a gutter without stating a count (one column is the default),
        // and reading them together would drop the gutter in that shape.
        //
        // PsychQuant/ooxml-swift#191: `w:equalWidth`/`w:sep` (`ST_OnOff`
        // attributes — accept "1"/"true"/"on" as true, everything else as
        // false) and individual `<w:col>` children for unequal-width layouts.
        if let cols = element.elements(forName: "w:cols").first {
            if let num = intAttr(cols, "w:num") { props.columns = num }
            if let space = intAttr(cols, "w:space") { props.columnSpacing = space }
            if let equalWidth = cols.attribute(forName: "w:equalWidth")?.stringValue {
                props.columnsEqualWidth = parseOnOffString(equalWidth)
            }
            if let sep = cols.attribute(forName: "w:sep")?.stringValue {
                props.columnSeparator = parseOnOffString(sep)
            }
            let colElements = cols.elements(forName: "w:col")
            if !colElements.isEmpty {
                props.individualColumnWidths = colElements.map { col in
                    ColumnDefinition(width: intAttr(col, "w:w") ?? 0, spacing: intAttr(col, "w:space"))
                }
            }
        }

        // Line numbering.
        if let ln = element.elements(forName: "w:lnNumType").first,
           let countBy = intAttr(ln, "w:countBy") {
            let restart = ln.attribute(forName: "w:restart")?.stringValue
                .flatMap(LineNumberRestart.init(rawValue:)) ?? .newPage  // the schema default
            props.lineNumbers = LineNumbers(
                countBy: countBy, start: intAttr(ln, "w:start"), restart: restart)
        }

        // Vertical alignment.
        if let raw = element.elements(forName: "w:vAlign").first?
            .attribute(forName: "w:val")?.stringValue {
            props.verticalAlignment = SectionVerticalAlignment(rawValue: raw)
        }

        // Distinct title page.
        props.titlePageDistinct = element.elements(forName: "w:titlePg").first.map(parseOnOff) ?? false

        // Document grid.
        if let grid = element.elements(forName: "w:docGrid").first,
           let linePitch = intAttr(grid, "w:linePitch") {
            props.docGrid = DocumentGrid(
                linePitch: linePitch,
                charSpace: intAttr(grid, "w:charSpace"),
                type: grid.attribute(forName: "w:type")?.stringValue)
        }

        // PsychQuant/ooxml-swift#307: keep every child as it was, so a later
        // change to one setting does not drop what the fields above cannot
        // hold (`footnotePr`, `paperSrc`, `textDirection`, `pgSz w:code`, …).
        var children: [SectionChild] = []
        for case let child as XMLElement in element.children ?? [] {
            guard let qualifiedName = child.name else { continue }
            let name = qualifiedName.hasPrefix("w:") ? String(qualifiedName.dropFirst(2)) : qualifiedName
            var referenceType: String?
            if name == "headerReference" || name == "footerReference" {
                // Any other value is read as the default reference above.
                let type = child.attribute(forName: "w:type")?.stringValue
                referenceType = type == "first" || type == "even" ? type : "default"
            }
            children.append(SectionChild(
                name: name, referenceType: referenceType,
                xml: child.xmlString(options: .nodeCompactEmptyElement)))
        }
        // The root's declarations are written back with the root. One further
        // down would be lost with its element, and a kept child that uses the
        // prefix would no longer be well-formed.
        var bindings: [String: String] = [:]
        var ancestor: XMLNode? = element
        while let current = ancestor as? XMLElement, current.parent is XMLElement {
            for namespace in current.namespaces ?? [] {
                guard let prefix = namespace.name, !prefix.isEmpty, bindings[prefix] == nil,
                      children.contains(where: { $0.xml.contains(prefix + ":") }) else { continue }
                bindings[prefix] = namespace.stringValue ?? ""
            }
            ancestor = current.parent
        }
        let namespaceAttributes = bindings.keys.sorted().map { prefix in
            " xmlns:\(prefix)=\"\(escapeXMLAttribute(bindings[prefix] ?? ""))\""
        }.joined()
        props.source = SectionSource(
            children: children, typedAtRead: props.typedChildren(), namespaceAttributes: namespaceAttributes)

        return props
    }

    /// v0.17.0+ helper: parse a single `<w:top|bottom|...>` border element.
    private static func parseBorder(_ element: XMLElement?) -> Border? {
        guard let el = element else { return nil }
        let style = BorderStyle(rawValue: el.attribute(forName: "w:val")?.stringValue ?? "single") ?? .single
        let size = Int(el.attribute(forName: "w:sz")?.stringValue ?? "4") ?? 4
        let color = el.attribute(forName: "w:color")?.stringValue ?? "000000"
        return Border(style: style, size: size, color: color)
    }

    // MARK: - Styles Parsing

    internal static func parseStyles(from xml: XMLDocument) throws -> [Style] {
        var styles: [Style] = []

        let styleNodes = try xml.nodes(forXPath: "//*[local-name()='style']")

        for node in styleNodes {
            guard let element = node as? XMLElement else { continue }

            guard let styleId = element.attribute(forName: "w:styleId")?.stringValue else { continue }
            guard let typeStr = element.attribute(forName: "w:type")?.stringValue,
                  let type = StyleType(rawValue: typeStr) else { continue }

            var name = styleId
            if let nameElement = element.elements(forName: "w:name").first,
               let val = nameElement.attribute(forName: "w:val")?.stringValue {
                name = val
            }

            var style = Style(id: styleId, name: name, type: type)

            // 基於
            if let basedOn = element.elements(forName: "w:basedOn").first,
               let val = basedOn.attribute(forName: "w:val")?.stringValue {
                style.basedOn = val
            }

            // 下一樣式
            if let next = element.elements(forName: "w:next").first,
               let val = next.attribute(forName: "w:val")?.stringValue {
                style.nextStyle = val
            }

            // 預設
            if element.attribute(forName: "w:default")?.stringValue == "1" {
                style.isDefault = true
            }

            // 快速樣式
            style.isQuickStyle = element.elements(forName: "w:qFormat").first != nil

            // v0.16.0+ (#44 §8): linked paragraph↔character style
            if let link = element.elements(forName: "w:link").first,
               let val = link.attribute(forName: "w:val")?.stringValue {
                style.linkedStyleId = val
            }

            // v0.16.0+ (#44 §8): visibility flags
            style.hidden = element.elements(forName: "w:hidden").first != nil
            style.semiHidden = element.elements(forName: "w:semiHidden").first != nil

            // v0.16.0+ (#44 §8): localized name aliases — additional <w:name>
            // elements with xml:lang. The first <w:name> (already consumed
            // above) is the primary; subsequent ones with xml:lang are aliases.
            let nameElements = element.elements(forName: "w:name")
            for nameEl in nameElements.dropFirst() {
                guard let lang = nameEl.attribute(forName: "xml:lang")?.stringValue,
                      let val = nameEl.attribute(forName: "w:val")?.stringValue
                else { continue }
                style.aliases.append(StyleAlias(lang: lang, name: val))
            }

            // 段落屬性
            if let pPr = element.elements(forName: "w:pPr").first {
                style.paragraphProperties = parseParagraphProperties(from: pPr)
            }

            // Run 屬性
            if let rPr = element.elements(forName: "w:rPr").first {
                style.runProperties = parseRunProperties(from: rPr)
            }

            styles.append(style)
        }

        // 如果沒有讀到樣式，使用預設樣式
        if styles.isEmpty {
            styles = Style.defaultStyles
        }

        return styles
    }

    /// v0.16.0+ (#44 §8): parse `<w:latentStyles>` block into LatentStyle entries.
    /// Returns empty array when no block is present.
    private static func parseLatentStyles(from xml: XMLDocument) -> [LatentStyle] {
        guard let nodes = try? xml.nodes(forXPath: "//*[local-name()='lsdException']") else {
            return []
        }
        var entries: [LatentStyle] = []
        for node in nodes {
            guard let el = node as? XMLElement,
                  let name = el.attribute(forName: "w:name")?.stringValue
            else { continue }
            let priority = el.attribute(forName: "w:uiPriority")?.stringValue.flatMap(Int.init)
            let semiHidden = el.attribute(forName: "w:semiHidden")?.stringValue == "1"
            let unhideWhenUsed = el.attribute(forName: "w:unhideWhenUsed")?.stringValue == "1"
            let qFormat = el.attribute(forName: "w:qFormat")?.stringValue == "1"
            entries.append(LatentStyle(
                name: name,
                uiPriority: priority,
                semiHidden: semiHidden,
                unhideWhenUsed: unhideWhenUsed,
                qFormat: qFormat
            ))
        }
        return entries
    }

    // MARK: - Core Properties Parsing

    private static func parseCoreProperties(from xml: XMLDocument) throws -> DocumentProperties {
        var props = DocumentProperties()

        // 標題
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='title']"),
           let node = nodes.first {
            props.title = node.stringValue
        }

        // 主題
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='subject']"),
           let node = nodes.first {
            props.subject = node.stringValue
        }

        // 作者
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='creator']"),
           let node = nodes.first {
            props.creator = node.stringValue
        }

        // 關鍵字
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='keywords']"),
           let node = nodes.first {
            props.keywords = node.stringValue
        }

        // 描述
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='description']"),
           let node = nodes.first {
            props.description = node.stringValue
        }

        // 最後修改者
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='lastModifiedBy']"),
           let node = nodes.first {
            props.lastModifiedBy = node.stringValue
        }

        // 版本
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='revision']"),
           let node = nodes.first,
           let value = node.stringValue {
            props.revision = Int(value)
        }

        // 建立日期
        let dateFormatter = ISO8601DateFormatter()
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='created']"),
           let node = nodes.first,
           let value = node.stringValue {
            props.created = dateFormatter.date(from: value)
        }

        // 修改日期
        if let nodes = try? xml.nodes(forXPath: "//*[local-name()='modified']"),
           let node = nodes.first,
           let value = node.stringValue {
            props.modified = dateFormatter.date(from: value)
        }

        return props
    }

    // MARK: - Numbering Parsing

    /// 解析 numbering.xml
    private static func parseNumbering(from xml: XMLDocument) throws -> Numbering {
        var numbering = Numbering()

        // 解析抽象編號定義 (w:abstractNum)
        let abstractNumNodes = try xml.nodes(forXPath: "//*[local-name()='abstractNum']")
        for node in abstractNumNodes {
            guard let element = node as? XMLElement,
                  let abstractNumIdStr = element.attribute(forName: "w:abstractNumId")?.stringValue,
                  let abstractNumId = Int(abstractNumIdStr) else { continue }

            var levels: [Level] = []

            // 解析層級 (w:lvl)
            for lvlElement in element.elements(forName: "w:lvl") {
                guard let ilvlStr = lvlElement.attribute(forName: "w:ilvl")?.stringValue,
                      let ilvl = Int(ilvlStr) else { continue }

                var numFmt: NumberFormat = .decimal
                var lvlText = ""
                var start = 1
                var indent = 720  // 預設縮排
                var fontName: String?

                // 編號格式 (w:numFmt)
                if let numFmtEl = lvlElement.elements(forName: "w:numFmt").first,
                   let val = numFmtEl.attribute(forName: "w:val")?.stringValue {
                    numFmt = NumberFormat(rawValue: val) ?? .decimal
                }

                // 文字格式 (w:lvlText)
                if let lvlTextEl = lvlElement.elements(forName: "w:lvlText").first,
                   let val = lvlTextEl.attribute(forName: "w:val")?.stringValue {
                    lvlText = val
                }

                // 起始值 (w:start)
                if let startEl = lvlElement.elements(forName: "w:start").first,
                   let val = startEl.attribute(forName: "w:val")?.stringValue {
                    start = Int(val) ?? 1
                }

                // 縮排 (w:pPr/w:ind)
                if let pPr = lvlElement.elements(forName: "w:pPr").first,
                   let ind = pPr.elements(forName: "w:ind").first,
                   let left = ind.attribute(forName: "w:left")?.stringValue {
                    indent = Int(left) ?? 720
                }

                // 字型 (w:rPr/w:rFonts)
                if let rPr = lvlElement.elements(forName: "w:rPr").first,
                   let rFonts = rPr.elements(forName: "w:rFonts").first,
                   let ascii = rFonts.attribute(forName: "w:ascii")?.stringValue {
                    fontName = ascii
                }

                let level = Level(
                    ilvl: ilvl,
                    start: start,
                    numFmt: numFmt,
                    lvlText: lvlText,
                    indent: indent,
                    fontName: fontName
                )
                levels.append(level)
            }

            let abstractNum = AbstractNum(abstractNumId: abstractNumId, levels: levels)
            numbering.abstractNums.append(abstractNum)
        }

        // 解析編號實例 (w:num)
        let numNodes = try xml.nodes(forXPath: "//*[local-name()='num']")
        for node in numNodes {
            guard let element = node as? XMLElement,
                  let numIdStr = element.attribute(forName: "w:numId")?.stringValue,
                  let numId = Int(numIdStr) else { continue }

            // 取得對應的 abstractNumId
            guard let abstractNumIdRef = element.elements(forName: "w:abstractNumId").first,
                  let abstractNumIdStr = abstractNumIdRef.attribute(forName: "w:val")?.stringValue,
                  let abstractNumId = Int(abstractNumIdStr) else { continue }

            // v0.16.0+ (#44 §3): parse w:lvlOverride children
            var overrides: [LvlOverride] = []
            for ovEl in element.elements(forName: "w:lvlOverride") {
                guard let ilvlStr = ovEl.attribute(forName: "w:ilvl")?.stringValue,
                      let ilvl = Int(ilvlStr),
                      let startEl = ovEl.elements(forName: "w:startOverride").first,
                      let startStr = startEl.attribute(forName: "w:val")?.stringValue,
                      let start = Int(startStr)
                else { continue }
                overrides.append(LvlOverride(ilvl: ilvl, startOverride: start))
            }

            let num = Num(numId: numId, abstractNumId: abstractNumId, lvlOverrides: overrides)
            numbering.nums.append(num)
        }

        return numbering
    }

    // MARK: - Semantic Detection

    /// 偵測段落的語義類型
    private static func detectParagraphSemantic(
        properties: ParagraphProperties,
        runs: [Run],
        styles: [Style],
        numbering: Numbering
    ) -> SemanticAnnotation? {
        // 1. 檢查標題樣式
        if let styleName = properties.style {
            if let headingLevel = detectHeadingLevel(styleName: styleName, styles: styles) {
                return SemanticAnnotation.heading(headingLevel)
            }

            // 檢查 Title/Subtitle
            let lowerStyle = styleName.lowercased()
            if lowerStyle == "title" || lowerStyle.contains("title") {
                return SemanticAnnotation(type: .title)
            }
            if lowerStyle == "subtitle" || lowerStyle.contains("subtitle") {
                return SemanticAnnotation(type: .subtitle)
            }
        }

        // 2. 檢查編號/項目符號
        if let numInfo = properties.numbering {
            let isBullet = isBulletList(numId: numInfo.numId, numbering: numbering)
            if isBullet {
                return SemanticAnnotation.bulletItem(level: numInfo.level)
            } else {
                return SemanticAnnotation.numberedItem(level: numInfo.level)
            }
        }

        // 3. 檢查分頁符
        if properties.pageBreakBefore {
            return SemanticAnnotation.pageBreak
        }

        // 4. 檢查 runs 中是否有公式或圖片（段落級別標註）
        for run in runs {
            // 有 OMML 公式
            if let rawXML = run.rawXML, rawXML.contains("oMath") {
                return SemanticAnnotation.ommlFormula
            }
            // 有圖片
            if run.drawing != nil {
                return SemanticAnnotation.unknownImage
            }
        }

        // 5. 預設為一般段落
        return SemanticAnnotation.paragraph
    }

    /// 從樣式名稱偵測標題層級
    private static func detectHeadingLevel(styleName: String, styles: [Style]) -> Int? {
        let lowerName = styleName.lowercased()

        // 直接比對常見標題樣式 ID
        // Word 預設: Heading1, Heading2, ... Heading9
        // 或中文: 標題1, 標題2, ...
        if lowerName.hasPrefix("heading") {
            let numPart = lowerName.dropFirst("heading".count)
            if let level = Int(numPart), level >= 1, level <= 9 {
                return level
            }
        }

        // 檢查樣式定義中的 name
        if let style = styles.first(where: { $0.id == styleName }) {
            let displayName = style.name.lowercased()
            if displayName.hasPrefix("heading") {
                let numPart = displayName.dropFirst("heading".count).trimmingCharacters(in: .whitespaces)
                if let level = Int(numPart), level >= 1, level <= 9 {
                    return level
                }
            }
            // 檢查 basedOn 是否為標題樣式
            if let basedOn = style.basedOn {
                return detectHeadingLevel(styleName: basedOn, styles: styles)
            }
        }

        return nil
    }

    /// 判斷是否為項目符號清單
    private static func isBulletList(numId: Int, numbering: Numbering) -> Bool {
        // 找到對應的 numbering instance (Num)
        guard let num = numbering.nums.first(where: { $0.numId == numId }) else {
            return false
        }

        // 找到對應的 abstract numbering (AbstractNum)
        guard let abstractNum = numbering.abstractNums.first(where: { $0.abstractNumId == num.abstractNumId }) else {
            return false
        }

        // 檢查第一層的格式
        if let firstLevel = abstractNum.levels.first {
            // bullet 格式通常是 .bullet 或文字是符號
            if firstLevel.numFmt == .bullet {
                return true
            }
            // 檢查文字是否為符號（如 •、○、■ 等）
            let text = firstLevel.lvlText
            let bulletSymbols = ["•", "○", "■", "□", "◆", "◇", "▪", "▫", "●", "○", "\u{F0B7}", "\u{F0A7}"]
            for symbol in bulletSymbols {
                if text.contains(symbol) {
                    return true
                }
            }
        }

        return false
    }

    // MARK: - Comments Extended Parsing

    /// 解析 commentsExtended.xml（Word 2012+ 回覆與已解決狀態）
    private static func parseCommentsExtended(from xml: XMLDocument, into comments: inout CommentsCollection) throws {
        // commentsExtended.xml 的結構：
        // <w15:commentsEx>
        //   <w15:commentEx w15:paraId="..." w15:paraIdParent="..." w15:done="1"/>
        // </w15:commentsEx>
        let extNodes = try xml.nodes(forXPath: "//*[local-name()='commentEx']")

        for node in extNodes {
            guard let element = node as? XMLElement else { continue }

            // 取得 paraId
            let paraId = element.attribute(forName: "w15:paraId")?.stringValue
                ?? element.attribute(forName: "paraId")?.stringValue
            guard let paraId = paraId else { continue }

            // 找到對應的 comment（透過 paraId）
            guard let idx = comments.comments.firstIndex(where: { $0.paraId == paraId }) else { continue }

            // 解析 parentId（回覆）
            let parentParaId = element.attribute(forName: "w15:paraIdParent")?.stringValue
                ?? element.attribute(forName: "paraIdParent")?.stringValue
            if let parentParaId = parentParaId,
               let parentComment = comments.comments.first(where: { $0.paraId == parentParaId }) {
                comments.comments[idx].parentId = parentComment.id
            }

            // 解析 done（已解決）
            let doneStr = element.attribute(forName: "w15:done")?.stringValue
                ?? element.attribute(forName: "done")?.stringValue
            if doneStr == "1" {
                comments.comments[idx].done = true
            }
        }
    }

    // MARK: - Comments Parsing

    private static func parseComments(from xml: XMLDocument) throws -> CommentsCollection {
        var collection = CommentsCollection()

        // 取得所有註解節點
        let commentNodes = try xml.nodes(forXPath: "//*[local-name()='comment']")

        for node in commentNodes {
            guard let element = node as? XMLElement else { continue }

            // 解析註解 ID
            guard let idStr = element.attribute(forName: "w:id")?.stringValue,
                  let id = Int(idStr) else { continue }

            // 解析作者
            let author = element.attribute(forName: "w:author")?.stringValue ?? "Unknown"

            // 解析縮寫
            let initials = element.attribute(forName: "w:initials")?.stringValue

            // 解析日期
            let dateFormatter = ISO8601DateFormatter()
            var date = Date()
            if let dateStr = element.attribute(forName: "w:date")?.stringValue {
                date = dateFormatter.date(from: dateStr) ?? Date()
            }

            // 解析註解文字（從 w:p/w:r/w:t 取得）
            // v0.19.10+ (#59 sub-stack B): consult WhitespaceParseContext for
            // each w:t — Foundation strips whitespace stringValue regardless of
            // xml:space attribute. parseComments doesn't go through parseRun
            // (it does its own XPath walk over `<w:t>` nodes), so it needs the
            // same overlay-consult pattern that parseRun uses.
            var text = ""
            let textNodes = try element.nodes(forXPath: ".//*[local-name()='t']")
            for textNode in textNodes {
                let observed = textNode.stringValue ?? ""
                if let ctx = Self.currentWhitespaceContext {
                    if observed.isEmpty,
                       let recovered = ctx.overlay.text(forElementSequenceIndex: ctx.counter) {
                        text += recovered
                    } else {
                        text += observed
                    }
                    ctx.counter += 1
                } else {
                    text += observed
                }
            }

            // 建立 Comment 物件
            // 注意：從 comments.xml 讀取時，paragraphIndex 需要從文件中的 commentRangeStart 來確定
            // 這裡先設為 -1，表示需要從文件內容對應
            //
            // v0.19.11+ (#59 B-CONT P1, Codex finding): preserve whitespace
            // verbatim. Pre-fix `text.trimmingCharacters(in: .whitespacesAndNewlines)`
            // destroyed the WhitespaceOverlay-recovered text for any
            // whitespace-only comment (and silently stripped meaningful
            // leading/trailing whitespace from regular comments). The XPath
            // walk above already only reads `<w:t>` inner content, which never
            // includes incidental XML pretty-printing whitespace between
            // sibling tags — so the trim was lossy without being load-bearing.
            var comment = Comment(
                id: id,
                author: author,
                text: text,
                paragraphIndex: -1,
                date: date,
                initials: initials
            )

            // 嘗試解析 w14:paraId（用於回覆連結）
            // 從段落屬性中取得
            if let pElement = element.elements(forName: "w:p").first {
                // w14:paraId 可能在段落屬性中
                if let paraIdAttr = pElement.attribute(forName: "w14:paraId")?.stringValue {
                    comment.paraId = paraIdAttr
                }
            }

            collection.comments.append(comment)
        }

        return collection
    }

    // MARK: - XPath-free Helpers

    /// 在子孫中搜尋第一個符合 localName 的元素（取代 XPath，避免 O(n²)）
    private static func findFirstDescendant(of node: XMLNode, localNames: [String]) -> XMLElement? {
        guard let children = node.children else { return nil }
        for child in children {
            guard let el = child as? XMLElement else { continue }
            if let name = el.localName, localNames.contains(name) {
                return el
            }
            if let found = findFirstDescendant(of: el, localNames: localNames) {
                return found
            }
        }
        return nil
    }

    // MARK: - Document root attribute extraction (PsychQuant/che-word-mcp#56)

    /// Parse every attribute (xmlns:* declarations, mc:Ignorable, etc.) from the
    /// `<w:document>` opening tag in raw `document.xml` bytes. Bypasses
    /// Foundation's `XMLDocument` because libxml2 silently drops xmlns:*
    /// declarations whose prefix it sees as unused — and OOXML routinely declares
    /// 30+ extension namespaces that are referenced only inside parts the typed
    /// model has not yet expanded (e.g., w16cex inside `<w:document>` body).
    ///
    /// Locates the substring between `<w:document` and the matching `>` (skipping
    /// `?>` from the XML prolog), splits attributes on whitespace while respecting
    /// quoted values, and returns them as a `[name: value]` map.
    static func parseDocumentRootAttributes(from data: Data) throws -> [String: String] {
        return try parseContainerRootAttributes(from: data)
    }

    /// v0.21.3+ (PsychQuant/ooxml-swift#7 / F11): SAX-based root-element
    /// attribute parser using `Foundation.XMLParser`. Replaces the prior
    /// string-prefix matcher that hardcoded each container's open-tag
    /// literal (`<w:document` / `<w:hdr` / etc.) and silently failed for
    /// legitimate prefix variants like `<wordml:document>` or default-namespace
    /// `<document xmlns="...">`.
    ///
    /// Captures the first encountered start-element's `attributes` dictionary
    /// (qualified-name keys, exactly as written in source) and aborts the
    /// parser, so the cost is bounded regardless of part size. Returns `[:]`
    /// on truly malformed XML — the caller's existing fallback to a
    /// hardcoded namespace template still applies.
    ///
    /// Throws `XMLHardeningError.invalidAttributeName` /
    /// `.attributeValueTooLarge` indirectly through the post-validation pass
    /// (mirrors `splitAttributes` semantics for hardened ingest).
    static func parseContainerRootAttributes(
        from data: Data
    ) throws -> [String: String] {
        let delegate = RootAttrSAXDelegate()
        let parser = XMLParser(data: data)
        parser.delegate = delegate
        parser.shouldProcessNamespaces = false
        parser.shouldReportNamespacePrefixes = false
        parser.shouldResolveExternalEntities = false
        _ = parser.parse()
        guard let attrs = delegate.captured else { return [:] }
        // Apply the same hardening pass to SAX-captured attrs as `splitAttributes`
        // does for raw-byte ingest. Names get NameChar-validated; values get
        // 64 KiB cap-checked.
        for (name, value) in attrs {
            try validateAttrName(name, context: "split-attributes")
            let byteSize = value.utf8.count
            if byteSize > attrValueByteCap {
                throw XMLHardeningError.attributeValueTooLarge(
                    name: name, byteSize: byteSize, cap: attrValueByteCap
                )
            }
        }
        return attrs
    }

    /// XMLParser delegate that captures attributes of the first start-element
    /// and aborts. Internal — only used by `parseContainerRootAttributes`.
    private final class RootAttrSAXDelegate: NSObject, XMLParserDelegate {
        var captured: [String: String]?

        func parser(
            _ parser: XMLParser,
            didStartElement elementName: String,
            namespaceURI: String?,
            qualifiedName qName: String?,
            attributes attributeDict: [String: String]
        ) {
            if captured == nil {
#if canImport(FoundationXML)
                // On Linux an element with a broken start tag is reported
                // too, after the error (PsychQuant/ooxml-swift#289).
                guard parser.parserError == nil else { return parser.abortParsing() }
#endif
                captured = attributeDict
                parser.abortParsing()
            }
        }
    }

    // MARK: - XML hardening (PsychQuant/ooxml-swift#7)

    /// Per-attribute-value byte cap (D5 / F14). 64 KiB — ~1000× the largest
    /// legitimate `mc:Ignorable` / `xmlns:*` value observed in real docs.
    /// Truncation is unsafe (would break namespace declarations), so the
    /// helper throws instead of silently shortening.
    internal static let attrValueByteCap: Int = 65_536

    /// Validate a root-level attribute name against the XML 1.0 `Name`
    /// production, by the rule `XmlTreeReader` reads names with (#126). Throws
    /// `XMLHardeningError.invalidAttributeName` on violation (D4 / F12).
    /// Shared between reader-side (`splitAttributes`) and writer-side
    /// (`DocxWriter.renderDocumentRootOpenTag`).
    internal static func validateAttrName(_ name: String, context: String) throws {
        guard isXMLName(name) else {
            throw XMLHardeningError.invalidAttributeName(name: name, context: context)
        }
    }

    /// Pre-scan raw `Data` for `<!DOCTYPE` (case-insensitive ASCII) and throw
    /// `XMLHardeningError.dtdNotAllowed(part:)` if present. Applied before
    /// every `XMLDocument(data:)` construction site so that internal entity
    /// expansion (the billion-laughs vector) cannot begin. OOXML disallows
    /// DTD per ECMA-376 part 1 §17.18.42, so this introduces no false-positive
    /// on legitimate input. See `openspec/changes/harden-xml-security/` for
    /// the full hardening change.
    internal static func rejectDTD(_ data: Data, part: String) throws {
        // ASCII byte sequences for `<!DOCTYPE` and `<!doctype` (and one mixed
        // case sentinel). XML DTD declaration tokens are case-insensitive in
        // OOXML/Word output paths but the raw byte scan is case-sensitive, so
        // we cover all three observed forms explicitly.
        for needle in dtdNeedles {
            if data.range(of: needle) != nil {
                throw XMLHardeningError.dtdNotAllowed(part: part)
            }
        }
    }

    private static let dtdNeedles: [Data] = [
        Data("<!DOCTYPE".utf8),
        Data("<!doctype".utf8),
        Data("<!Doctype".utf8),
    ]

    /// Split a whitespace-and-attribute string like ` xmlns:w="..." mc:Ignorable="w14"`
    /// into a name→value map. Handles either `"` or `'` quoting and ignores the
    /// trailing `/` self-closing slash.
    ///
    /// Throws `XMLHardeningError.invalidAttributeName` if any attribute name
    /// fails the XML 1.0 NameChar whitelist, and
    /// `XMLHardeningError.attributeValueTooLarge` if any value exceeds the
    /// 64 KiB byte cap (PsychQuant/ooxml-swift#7 / F12 + F14).
    internal static func splitAttributes(_ s: String) throws -> [String: String] {
        var result: [String: String] = [:]
        var i = s.startIndex
        let end = s.endIndex
        while i < end {
            // Skip whitespace.
            while i < end, s[i].isWhitespace { i = s.index(after: i) }
            if i >= end { break }
            if s[i] == "/" { break }   // self-closing slash before `>`.
            // Read attribute name up to `=`.
            let nameStart = i
            while i < end, s[i] != "=" { i = s.index(after: i) }
            if i >= end { break }
            let name = String(s[nameStart..<i]).trimmingCharacters(in: .whitespaces)
            i = s.index(after: i)   // skip `=`.
            // Skip whitespace before value.
            while i < end, s[i].isWhitespace { i = s.index(after: i) }
            if i >= end { break }
            // Read quoted value.
            let quote = s[i]
            guard quote == "\"" || quote == "'" else { break }
            i = s.index(after: i)
            let valueStart = i
            while i < end, s[i] != quote { i = s.index(after: i) }
            if i >= end { break }
            let value = String(s[valueStart..<i])
            i = s.index(after: i)
            if !name.isEmpty {
                // F12 — reject names that fail the XML 1.0 Name rule
                // before they can transit into `documentRootAttributes` /
                // `headerN.xml` root attrs etc.
                try validateAttrName(name, context: "split-attributes")
                // F14 — enforce 64 KiB byte cap per attribute value to close
                // the DoS-amplification surface (oversized `mc:Ignorable`).
                let byteSize = value.utf8.count
                if byteSize > attrValueByteCap {
                    throw XMLHardeningError.attributeValueTooLarge(
                        name: name, byteSize: byteSize, cap: attrValueByteCap
                    )
                }
                result[name] = value
            }
        }
        return result
    }
}
