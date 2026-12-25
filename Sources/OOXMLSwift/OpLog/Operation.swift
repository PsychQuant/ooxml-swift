// Operation taxonomy for the word-aligned-state-sync op log (Phase 2a).
//
// Spectra change: operation-log-scaffold-impl, target ooxml-swift v0.31.3.
// Capability: ooxml-operation-log
//
// `Operation` enumerates every mutation kind the Phase 2 op log persists. Phase
// 2b (`operation-reducer-impl`) consumes these cases via exhaustive switch in
// the reducer; Phase 2c (`operation-log-setter-wiring-impl`) emits these cases
// from typed-view setters. The `unknown` fallback case carries any op_type the
// local code does not declare so the JSONL log round-trips byte-equal across
// version skews.

import Foundation

// MARK: - Operation taxonomy

/// A single mutation in the OOXML op log.
///
/// 21 cases total: 16 element-level + 4 tree-node-level fallback + 1 unknown
/// forward-compat fallback. See `openspec/specs/ooxml-operation-log/spec.md`
/// requirement "Operation taxonomy covers full OOXML mutation surface" for the
/// authoritative enumeration and meanings.
public enum Operation: Equatable, Sendable {

    // MARK: Element-level operations (typed)

    case insertParagraphAfter(after: ElementID, paragraph: ParagraphPayload)
    case insertParagraphBefore(before: ElementID, paragraph: ParagraphPayload)
    case removeParagraph(id: ElementID)
    case setText(target: ElementID, text: String)
    case setParagraphStyle(target: ElementID, styleId: String?)
    case insertTable(at: ElementID, table: TablePayload)
    case removeTable(id: ElementID)
    case setCellText(table: ElementID, row: Int, column: Int, text: String)
    case insertRun(in: ElementID, position: Int, run: RunPayload)
    case setRunFormat(target: ElementID, format: RunFormatPayload)
    case insertBookmark(at: ElementID, bookmarkId: Int, name: String)
    case insertComment(anchor: ElementID, commentId: Int, text: String, author: String)
    case undo(targetOpID: UUID)
    case redo(targetOpID: UUID)
    case batchBegin(label: String?)
    case batchEnd

    // MARK: Authoring operations (word-aligned-state-sync §4b, macdoc#128)
    // Additive; names + payload fields mirror ECMA-376 WordprocessingML per
    // the `ooxml-operation-log` requirement "Authoring operations extend the
    // taxonomy additively with OOXML-mirror naming".

    /// Appends a paragraph as the last block-level child of the container
    /// addressed by `in` (`nil` = the document body). Construction-order
    /// authoring anchor: the first paragraph in an empty body has no sibling
    /// to anchor on; subsequent inserts use `insertParagraphAfter`.
    case appendParagraph(in: ElementID?, paragraph: ParagraphPayload)

    /// Replaces the addressed paragraph's inline content with the given runs
    /// (`<w:pPr>` preserved). Formatting fields live on `RunPayload`
    /// (bold ↔ `<w:b>`, italic ↔ `<w:i>`, color ↔ `<w:color w:val>`).
    case setRuns(target: ElementID, runs: [RunPayload])

    /// Registers a style definition in `word/styles.xml` (define-on-first-use;
    /// replay of a duplicate `styleId` is an idempotent no-op).
    case defineStyle(payload: StylePayload)

    /// Applies `format` to the text range inside paragraph `target` located
    /// by the `instance`-th (1-based) occurrence of `substring` in the
    /// paragraph's SEARCHABLE text — the concatenation, in document order,
    /// of maximal runs of consecutive "simple" direct `<w:r>` children's
    /// `<w:t>` text (a simple run may also carry a single
    /// `<w:lastRenderedPageBreak/>`, R3). A run with anything else (e.g.
    /// interleaved `<w:tab/>`/`<w:br/>`), and any non-`<w:r>` direct child
    /// that is NOT a zero-width structural marker (tracked
    /// insertions/deletions, hyperlinks, SDT content controls, … ARE
    /// boundaries; `<w:proofErr>`, bookmark/comment-range/perm/move-range
    /// markers are NOT, R3), is EXCLUDED from that text and breaks
    /// adjacency — text on either side is never glued together across a
    /// REMAINING boundary. See `OperationReducer`'s
    /// `applySetRunFormatInRange` doc comment (the "Flatten/adjacency rule"
    /// and "ElementID allocation rule" sections) for the full, normative
    /// contract, including exactly which fragment keeps a split run's
    /// pre-existing `ElementID` and how a caller obtains the id of any
    /// newly-created fragment via `ElementID.derivedFragmentID(fromOpID:
    /// index:)`.
    ///
    /// `setRunFormat` requires its `target` to already resolve to a single
    /// `<w:r>`; it cannot locate a sub-run text range or split a run to
    /// isolate one. This op is the paragraph+substring-addressed sibling
    /// that does that resolution: it splits the run(s) spanning the matched
    /// range as needed so `format` touches ONLY the matched text — runs (or
    /// run fragments) outside the range keep their original formatting and
    /// any unmodeled `<w:rPr>` children unchanged.
    ///
    /// PsychQuant/macdoc#232: `docx apply`'s `set_bold` manifest step only
    /// has a paragraph anchor + a text range (the manifest's `substring`
    /// field, previously declared but never consumed) — never a Run
    /// ElementID — so `OOXMLEdit.setBold` (→ `setRunFormat`) always threw
    /// `malformedOp("setRunFormat target must be <w:r>")`.
    ///
    /// Reducer support is currently limited to `format.bold`; any other
    /// `RunFormatPayload` field being non-nil throws `ReducerError
    /// .malformedOp` rather than silently doing nothing — the payload type
    /// is shared with `setRunFormat` for forward compatibility (italic,
    /// underline, … can extend the reducer additively later) but only bold
    /// is implemented so far. `bold == false` writes an explicit
    /// `<w:b w:val="0"/>` off value (matches `RunProperties` post-#115 and
    /// closes the false-becomes-absent gap tracked for the plain
    /// `setRunFormat` path in PsychQuant/ooxml-swift#161), and `bold == true`
    /// writes the canonical naked `<w:b/>`.
    case setRunFormatInRange(
        target: ElementID, substring: String, instance: Int, format: RunFormatPayload)

    /// Component envelope markers — documented exception to OOXML-mirror
    /// naming: op-log metadata only (batch-marker pattern), zero OOXML output.
    case beginComponent(type: String, id: ElementID)
    case endComponent(id: ElementID)

    /// Inline atoms (`<w:tab/>` / `<w:br/>` / `<w:noBreakHyphen/>`), appended
    /// in construction order. `in:` addresses a run; a paragraph target makes
    /// the reducer synthesize a wrapping `<w:r>` (atoms are schema-invalid
    /// outside runs). Bare `<w:br/>` is the text-wrapping break; page/column
    /// variants await a future additive `type:` parameter.
    case insertTab(in: ElementID)
    case insertBreak(in: ElementID)
    case insertNoBreakHyphen(in: ElementID)

    // MARK: Tree-node-level fallback operations (typed)

    case insertNode(parent: ElementID, position: Int, nodeXML: String)
    case removeNode(target: ElementID)
    case updateAttribute(target: ElementID, prefix: String?, localName: String, value: String?)
    case moveNode(source: ElementID, destinationParent: ElementID, destinationIndex: Int)

    /// Inserts a new XML node as the next sibling of `after` (i.e., into
    /// after's parent at after's index + 1). Cleaner primitive than
    /// `insertNode` for sibling-relative insertion — caller doesn't need
    /// to resolve the parent and position; Reducer walks the tree to find
    /// after's parent and computes the index.
    ///
    /// Used by `OOXMLEdit.insertHyperlink` to insert the `<w:hyperlink>`
    /// wrapper after a target Run, and other "after X" sibling insertions
    /// where the caller has the sibling ID but not the parent ID.
    ///
    /// `nodeXML` is parsed at Reducer time (via XmlTreeReader on a
    /// fragment wrapped with namespace declarations).
    case insertSiblingAfter(after: ElementID, nodeXML: String)

    /// Wraps `target` element with a `<w:hyperlink r:id="rId">` wrapper.
    /// The Reducer:
    ///   1. Finds target's parent + index
    ///   2. Deep-clones target
    ///   3. Builds `<w:hyperlink r:id="rId">` element with the clone as child
    ///   4. Replaces parent.children[idx] with the wrapper
    ///
    /// Atomic single-op — avoids the placeholder substitution problem of
    /// `[insertNode + removeNode]` decomposition. Used by
    /// `OOXMLEdit.wrapWithHyperlink` and (downstream) by
    /// `WordEdit.applyLink` for Cmd-K parity.
    ///
    /// `rId` must match the Id in a paired `addRelationship` op (caller's
    /// responsibility) for referential integrity between document.xml
    /// and the rels part.
    case wrapWithHyperlink(target: ElementID, rId: String)

    // MARK: Rels-part operations (typed)

    /// Adds a `<Relationship Id="..." Type="..." Target="..." TargetMode="..."/>`
    /// entry to the specified rels part (e.g., "word/_rels/document.xml.rels").
    ///
    /// Rels-part xml has a rigid, well-known structure: a single
    /// `<Relationships>` root with `<Relationship>` children. Treating it
    /// as arbitrary XML mutation (via insertNode + updateAttribute) invites
    /// round-trip bugs because rels parts use a different namespace,
    /// attribute spelling, and validation rules than document.xml. This
    /// typed operation captures the rels-specific shape.
    ///
    /// Used by OOXMLEdit.insertHyperlink / wrapWithHyperlink composite
    /// emission to register the URL target on the rels side.
    ///
    /// `targetMode`: typically "External" for hyperlinks; nil omits the
    /// attribute. See macdoc#110 §5 design walkthrough Q3.
    case addRelationship(part: String, id: String, type: String, target: String, targetMode: String?)

    // MARK: Raw part channel (format-alignment-engine Phase A)

    /// Carries one XML part of the package verbatim so a rebuild script can
    /// reproduce it byte-for-byte — the byte-equal floor of the dual-track
    /// contract (`format-alignment-pipeline`, Decision 2). `partPath` is the
    /// OOXML part path (e.g. "word/styles.xml"); `xml` is that part's content
    /// as a UTF-8 string. The reducer stores it on `WordDocument.carriedParts`;
    /// `writeAuthoringPackage` emits it byte-exact, taking priority over any
    /// synthesized part of the same path.
    ///
    /// XML text parts only. Binary media (images, embedded fonts) are NOT
    /// representable here — a UTF-8 `String` would corrupt their bytes. A
    /// base64 media channel is deferred; until then such parts stay outside the
    /// raw channel and the coverage metric reflects that honestly.
    case carryPart(partPath: String, xml: String)

    /// Carries one non-UTF-8 package part verbatim. The payload is base64 so
    /// JSONL and `.mdocx.swift` remain text-only while Stage B can still
    /// reconstruct images, embedded fonts, and arbitrary binary OPC parts.
    case carryBinaryPart(partPath: String, base64: String)

    // MARK: Section properties (format-alignment-engine Phase B, task 2.1)

    /// Sets a `<w:sectPr>` from a typed `SectionPayload`. `at: nil` places
    /// (or replaces) the trailing body-level sectPr — the final section of
    /// the document. `at: <paragraph id>` places it inside that paragraph's
    /// `<w:pPr>` (a mid-body section break, ending the section at that
    /// paragraph). sectPr always lives in word/document.xml.
    case setSectionProperties(at: ElementID?, section: SectionPayload)

    // MARK: Table authoring (format-alignment-engine Phase B, task 2.5)

    /// Appends a full table (grid + cell text via `TablePayload.cells`) as
    /// the last block-level child of the container (nil = `<w:body>`,
    /// inserted before a trailing sectPr like `appendParagraph`). One-op
    /// table authoring: unlike `insertTable` + `setCellText`, it needs no
    /// table ElementID, so it round-trips scripts losslessly.
    case appendTable(in: ElementID?, table: TablePayload)

    /// Appends a bookmark range marker as a block-level body child. This is
    /// the escape hatch for bookmark spans crossing paragraph boundaries.
    case appendBlockMarker(marker: InlineMarker)

    // MARK: Document root (word-canonical-forms Phase 2, task 2.1)

    // MARK: Inline-passthrough markers (word-canonical-forms Phase 2, task 2.4)

    /// Replaces a paragraph's inline content with an ordered sequence of runs
    /// and inline markers (Decision 6). Runs become `<w:r>` (same as
    /// `setRuns`); markers are carried verbatim self-contained leaf elements
    /// (bookmarkStart/End, proofErr, …) stamped back in position byte-exact.
    /// Keeps `<w:pPr>`. Used by extraction only when a paragraph interleaves
    /// markers between runs — marker-free paragraphs keep the setRuns path.
    case setParagraphContent(target: ElementID, items: [InlineItem])

    /// Replaces the `<w:document>` root element's attribute list wholesale
    /// with `attributes` in array order — carries the Word-authored root's
    /// namespace cloud (all `xmlns:*` declarations + `mc:Ignorable`) so a
    /// real document rebuilds byte-equal. When the op is absent the authoring
    /// default root (minimal `xmlns:w` + `xmlns:w14`) is unchanged. Emitted
    /// first by extraction when the reference root differs from the default.
    case setDocumentRoot(attributes: [RootAttribute])

    /// Sets the synthesized document.xml prolog (XML declaration + separator)
    /// verbatim, so a Word-authored prolog (e.g. CRLF after the declaration)
    /// rebuilds byte-exact (word-canonical-forms task 3.1). Absent → the
    /// writer default `<?xml …?>\n`. Emitted first by extraction when the
    /// reference prolog differs from the default.
    case setDocumentProlog(prolog: String)

    // MARK: Forward-compat fallback (preserves unrecognized op_type byte-equal)

    /// Carries any op_type the local code does not declare so the JSONL log
    /// round-trips byte-equal across version skews. Phase 2b reducer treats
    /// `.unknown` as opaque (logs a warning, passes through to next op).
    case unknown(opType: String, payload: JSONValue)
}

// MARK: - Payload value types

/// Minimal data needed by `insertParagraphAfter` / `insertParagraphBefore` to
/// reconstruct a paragraph in the reducer (Phase 2b). Carries text-only +
/// optional style; rich formatting goes through `setRunFormat` follow-up ops.
///
/// format-alignment-engine Phase B (task 2.1): additive optional pPr fields
/// for five-layer extraction — spacing ↔ `<w:spacing>`, indentation ↔
/// `<w:ind>`, alignment ↔ `<w:jc w:val>`, numbering ↔ `<w:numPr>`. Absent
/// fields mean "not specified"; pre-extension JSONL decodes unchanged.
public struct ParagraphPayload: Equatable, Sendable, Codable {
    public var text: String
    public var styleId: String?
    /// §4b (#128): explicit stable id (↔ `w14:paraId`) carrying the mdocx
    /// DSL's mandatory identifier. When present the reducer stamps it on the
    /// created `<w:p>`; when absent the opID-derived libraryUUID behavior
    /// applies unchanged.
    public var paraId: String?
    /// ↔ `<w:jc w:val>` (e.g. "center", "both").
    public var alignment: String?
    /// ↔ `<w:spacing w:before>` in twentieths of a point.
    public var spacingBefore: Int?
    /// ↔ `<w:spacing w:after>` in twentieths of a point.
    public var spacingAfter: Int?
    /// ↔ `<w:spacing w:line>`.
    public var spacingLine: Int?
    /// ↔ `<w:spacing w:lineRule>` (e.g. "auto", "exact").
    public var spacingLineRule: String?
    /// ↔ `<w:ind w:left>`.
    public var indentLeft: Int?
    /// ↔ `<w:ind w:right>`.
    public var indentRight: Int?
    /// ↔ `<w:ind w:firstLine>`.
    public var indentFirstLine: Int?
    /// ↔ `<w:ind w:hanging>`.
    public var indentHanging: Int?
    /// ↔ `<w:numPr><w:numId w:val>`.
    public var numId: Int?
    /// ↔ `<w:numPr><w:ilvl w:val>`.
    public var numLevel: Int?
    // word-canonical-forms task 2.2 — Word-authored paragraph attributes.
    // Stamped on `<w:p>` AFTER paraId in Word's observed order:
    // w14:paraId, w14:textId, w:rsidR, w:rsidRPr, w:rsidRDefault, w:rsidP.
    /// ↔ `w14:textId`.
    public var textId: String?
    /// ↔ `w:rsidR`.
    public var rsidR: String?
    /// ↔ `w:rsidRPr`.
    public var rsidRPr: String?
    /// ↔ `w:rsidRDefault`.
    public var rsidRDefault: String?
    /// ↔ `w:rsidP`.
    public var rsidP: String?
    // word-canonical-forms task 3.1 — CJK indent char units + paragraph-mark rPr.
    /// ↔ `<w:ind w:firstLineChars>`.
    public var indentFirstLineChars: Int?
    /// ↔ `<w:ind w:hangingChars>`.
    public var indentHangingChars: Int?
    /// The paragraph-mark run properties (`<w:pPr><w:rPr>…</w:rPr></w:pPr>`) —
    /// a RunPayload whose text is unused; only its rPr fields are stamped as
    /// the pPr's trailing `<w:rPr>`.
    public var paragraphMarkRun: RunPayload?
    /// PsychQuant/ooxml-swift#234 — `true` asks the reducer to give the new
    /// paragraph its anchor's format (`insertParagraphAfter` /
    /// `insertParagraphBefore` only; the anchor is the op's `after` /
    /// `before` target). `nil` and `false` keep the payload-only behaviour.
    /// The rules are documented on `OOXMLEdit.insertParagraph`. Absent from
    /// the JSONL wire when `nil`, so logs written without the option keep
    /// their bytes.
    public var inheritAnchorFormat: Bool?

    public init(text: String, styleId: String? = nil, paraId: String? = nil,
                alignment: String? = nil,
                spacingBefore: Int? = nil, spacingAfter: Int? = nil,
                spacingLine: Int? = nil, spacingLineRule: String? = nil,
                indentLeft: Int? = nil, indentRight: Int? = nil,
                indentFirstLine: Int? = nil, indentHanging: Int? = nil,
                numId: Int? = nil, numLevel: Int? = nil,
                textId: String? = nil, rsidR: String? = nil, rsidRPr: String? = nil,
                rsidRDefault: String? = nil, rsidP: String? = nil,
                indentFirstLineChars: Int? = nil, indentHangingChars: Int? = nil,
                paragraphMarkRun: RunPayload? = nil,
                inheritAnchorFormat: Bool? = nil) {
        self.text = text
        self.styleId = styleId
        self.paraId = paraId
        self.alignment = alignment
        self.spacingBefore = spacingBefore
        self.spacingAfter = spacingAfter
        self.spacingLine = spacingLine
        self.spacingLineRule = spacingLineRule
        self.indentLeft = indentLeft
        self.indentRight = indentRight
        self.indentFirstLine = indentFirstLine
        self.indentHanging = indentHanging
        self.numId = numId
        self.numLevel = numLevel
        self.textId = textId
        self.rsidR = rsidR
        self.rsidRPr = rsidRPr
        self.rsidRDefault = rsidRDefault
        self.rsidP = rsidP
        self.indentFirstLineChars = indentFirstLineChars
        self.indentHangingChars = indentHangingChars
        self.paragraphMarkRun = paragraphMarkRun
        self.inheritAnchorFormat = inheritAnchorFormat
    }
}

/// Minimal data needed by `insertTable` to reconstruct an empty grid in the
/// reducer. Cell content arrives via subsequent `setCellText` ops.
///
/// format-alignment-engine Phase B (task 2.5): additive `cells` carries the
/// full grid text row-major (outer = rows, inner = columns) so `appendTable`
/// can rebuild a table in one op — `setCellText` needs a table ElementID,
/// which is not stable across script round-trips.
public struct TablePayload: Equatable, Sendable, Codable {
    public var rows: Int
    public var columns: Int
    /// Row-major cell text. Absent (pre-extension wire) means empty cells.
    public var cells: [[String]]?
    /// Rich paragraph payloads per row/cell. When present, this is the
    /// authoring source of truth; `cells` remains the plain-text projection.
    public var richCells: [[[TableParagraphPayload]]]?
    /// Stable DSL identities for the three OOXML table layers. Optional for
    /// backward-compatible decoding of logs created before the grammar's
    /// identifier contract was executable.
    public var tableId: String?
    public var rowIds: [String]?
    public var cellIds: [[String]]?

    public init(rows: Int, columns: Int, cells: [[String]]? = nil,
                richCells: [[[TableParagraphPayload]]]? = nil,
                tableId: String? = nil, rowIds: [String]? = nil,
                cellIds: [[String]]? = nil) {
        self.rows = rows
        self.columns = columns
        self.cells = cells
        self.richCells = richCells
        self.tableId = tableId
        self.rowIds = rowIds
        self.cellIds = cellIds
    }
}

public struct TableParagraphPayload: Equatable, Sendable, Codable {
    public var paragraph: ParagraphPayload
    public var runs: [RunPayload]?
    /// Ordered structural inline content for bookmarks/hyperlinks. Inline
    /// atoms remain separate canonical insert* operations targeting the
    /// identified runs in this sequence.
    public var items: [InlineItem]?

    public init(paragraph: ParagraphPayload, runs: [RunPayload]? = nil,
                items: [InlineItem]? = nil) {
        self.paragraph = paragraph
        self.runs = runs
        self.items = items
    }
}

/// Minimal data needed by `insertRun` to reconstruct a run inside a paragraph
/// in the reducer. Carries text-only; formatting goes through `setRunFormat`.
public struct RunPayload: Equatable, Sendable, Codable {
    public var text: String
    /// §4b (#128) `setRuns` formatting fields (bold ↔ `<w:b>`,
    /// italic ↔ `<w:i>` — spelled `italic` for cross-payload consistency
    /// with `RunFormatPayload.italic`; ECMA-376 titles the element
    /// "Italics" — color ↔ `<w:color w:val>`). Optional so pre-#128 JSONL
    /// decodes unchanged.
    public var bold: Bool?
    public var italic: Bool?
    /// ↔ `<w:strike>`; false emits explicit off.
    public var strikethrough: Bool?
    /// ↔ `<w:noProof>`; false emits explicit off.
    public var noProof: Bool?
    public var color: String?
    /// format-alignment-engine Phase B (task 2.1) — additive rPr fields.
    /// ↔ `<w:rFonts w:ascii>`.
    public var fontAscii: String?
    /// ↔ `<w:rFonts w:eastAsia>`.
    public var fontEastAsia: String?
    /// ↔ `<w:sz w:val>` (half-points).
    public var sizeHalfPoints: Int?
    /// ↔ `<w:u w:val>` (e.g. "single").
    public var underline: String?
    /// ↔ `<w:vertAlign w:val>` ("superscript" / "subscript").
    public var vertAlign: String?
    // word-canonical-forms task 2.2/2.3 — Word-authored run forms.
    /// ↔ `<w:r w:rsidR>` (stamped on the run element, order: rsidR, rsidRPr).
    public var rsidR: String?
    /// ↔ `<w:r w:rsidRPr>`.
    public var rsidRPr: String?
    /// ↔ `<w:t xml:space="preserve">` — true when the text run preserves
    /// leading/trailing whitespace (task 2.3).
    public var preserveSpace: Bool?
    // word-canonical-forms task 3.1 — Word-canonical rFonts + companions.
    /// ↔ `<w:rFonts w:hAnsi>`.
    public var fontHAnsi: String?
    /// ↔ `<w:rFonts w:hint>` ("eastAsia").
    public var fontHint: String?
    /// ↔ `<w:rFonts w:asciiTheme>`.
    public var fontAsciiTheme: String?
    /// ↔ `<w:rFonts w:eastAsiaTheme>`.
    public var fontEastAsiaTheme: String?
    /// ↔ `<w:rFonts w:hAnsiTheme>`.
    public var fontHAnsiTheme: String?
    /// ↔ `<w:bCs>` (complex-script bold).
    public var boldCs: Bool?
    /// ↔ `<w:iCs>` (complex-script italic).
    public var italicCs: Bool?
    /// ↔ `<w:szCs w:val>` (complex-script size, half-points).
    public var sizeCsHalfPoints: Int?
    // #260 — the complex-script font axis, and the source attribute order.
    /// ↔ `<w:rFonts w:cs>` (complex-script font).
    public var fontCs: String?
    /// ↔ `<w:rFonts w:cstheme>` (lower-case `t`, per the schema).
    public var fontCsTheme: String?
    /// Local names of the `<w:rFonts>` attributes in source order
    /// (`"ascii"`, `"hAnsi"`, `"eastAsia"`, `"cs"`, …). The reverse extractor
    /// records it ONLY when the source order differs from the canonical one
    /// (ascii, eastAsia, hAnsi, cs, hint, asciiTheme, eastAsiaTheme,
    /// hAnsiTheme, cstheme), e.g. for the typed serializer's
    /// `w:ascii w:hAnsi w:eastAsia w:cs`; nil means canonical order, so
    /// payloads for canonical documents are unchanged. It orders and nothing
    /// else: the reducer stamps the listed attributes that have a value
    /// first, in this order, then any remaining set attribute in canonical
    /// order. A name without a value, an unknown name or a repeat is ignored.
    public var fontAttributeOrder: [String]?

    public init(text: String, bold: Bool? = nil, italic: Bool? = nil,
                strikethrough: Bool? = nil, noProof: Bool? = nil,
                color: String? = nil,
                fontAscii: String? = nil, fontEastAsia: String? = nil,
                sizeHalfPoints: Int? = nil, underline: String? = nil,
                vertAlign: String? = nil,
                rsidR: String? = nil, rsidRPr: String? = nil, preserveSpace: Bool? = nil,
                fontHAnsi: String? = nil, fontHint: String? = nil,
                fontAsciiTheme: String? = nil, fontEastAsiaTheme: String? = nil,
                fontHAnsiTheme: String? = nil,
                boldCs: Bool? = nil, italicCs: Bool? = nil, sizeCsHalfPoints: Int? = nil,
                fontCs: String? = nil, fontCsTheme: String? = nil,
                fontAttributeOrder: [String]? = nil) {
        self.text = text
        self.bold = bold
        self.italic = italic
        self.strikethrough = strikethrough
        self.noProof = noProof
        self.color = color
        self.fontAscii = fontAscii
        self.fontEastAsia = fontEastAsia
        self.sizeHalfPoints = sizeHalfPoints
        self.underline = underline
        self.vertAlign = vertAlign
        self.rsidR = rsidR
        self.rsidRPr = rsidRPr
        self.preserveSpace = preserveSpace
        self.fontHAnsi = fontHAnsi
        self.fontHint = fontHint
        self.fontAsciiTheme = fontAsciiTheme
        self.fontEastAsiaTheme = fontEastAsiaTheme
        self.fontHAnsiTheme = fontHAnsiTheme
        self.boldCs = boldCs
        self.italicCs = italicCs
        self.sizeCsHalfPoints = sizeCsHalfPoints
        self.fontCs = fontCs
        self.fontCsTheme = fontCsTheme
        self.fontAttributeOrder = fontAttributeOrder
    }
}

extension RunPayload {
    /// The `<w:rFonts>` attribute order the reducer stamps when
    /// `fontAttributeOrder` is nil. The seven attributes modelled before #260
    /// keep their relative order (so every existing document and script
    /// rebuilds to the same bytes); `cs` sits after `hAnsi`, where Word
    /// writes it, and `cstheme` after `hAnsiTheme`. The reverse extractor
    /// compares a source `<w:rFonts>` against this same list.
    static let rFontsCanonicalAttributeOrder: [String] = [
        "ascii", "eastAsia", "hAnsi", "cs", "hint",
        "asciiTheme", "eastAsiaTheme", "hAnsiTheme", "cstheme",
    ]

    /// The value this payload carries for a `<w:rFonts>` attribute, by the
    /// attribute's local name; nil for an unset or unknown attribute.
    func rFontsValue(forAttribute localName: String) -> String? {
        switch localName {
        case "ascii": return fontAscii
        case "eastAsia": return fontEastAsia
        case "hAnsi": return fontHAnsi
        case "cs": return fontCs
        case "hint": return fontHint
        case "asciiTheme": return fontAsciiTheme
        case "eastAsiaTheme": return fontEastAsiaTheme
        case "hAnsiTheme": return fontHAnsiTheme
        case "cstheme": return fontCsTheme
        default: return nil
        }
    }

    /// The `<w:rFonts>` attributes to stamp, in stamp order: the names in
    /// `fontAttributeOrder` first (when recorded), then the canonical order.
    /// Each set attribute appears exactly once; empty when no font is set.
    var rFontsAttributesInStampOrder: [(localName: String, value: String)] {
        var result: [(localName: String, value: String)] = []
        var stamped: Set<String> = []
        for localName in (fontAttributeOrder ?? []) + Self.rFontsCanonicalAttributeOrder {
            guard !stamped.contains(localName),
                  let value = rFontsValue(forAttribute: localName) else { continue }
            stamped.insert(localName)
            result.append((localName, value))
        }
        return result
    }
}

/// A self-contained inline marker carried verbatim by `setParagraphContent`
/// (word-canonical-forms task 2.4). `localName` is the element name
/// (bookmarkStart / bookmarkEnd / proofErr / commentRange* / …); `attributes`
/// are its attributes in source order. Opaque — never semantically
/// interpreted; the reducer stamps a self-closing leaf element and the trial
/// gate proves byte equality. `RootAttribute` is reused as the generic
/// (prefix, localName, value) attribute triple.
public struct InlineMarker: Equatable, Sendable, Codable {
    public var localName: String
    public var attributes: [RootAttribute]

    public init(localName: String, attributes: [RootAttribute]) {
        self.localName = localName
        self.attributes = attributes
    }
}

/// One item in a paragraph's ordered inline content (`setParagraphContent`).
/// Exactly one of `run` / `marker` is set per `kind`. A struct (not an enum
/// with associated values) keeps the JSONL codec simple.
public struct InlineItem: Equatable, Sendable, Codable {
    public enum Kind: String, Sendable, Codable { case run, marker, hyperlink }
    public var kind: Kind
    public var run: RunPayload?
    public var marker: InlineMarker?
    public var hyperlink: HyperlinkPayload?
    /// Stable identity used by a following canonical insertTab/Break/NBH op.
    public var runID: UUID?

    public static func run(_ run: RunPayload, id: UUID? = nil) -> InlineItem {
        InlineItem(kind: .run, run: run, runID: id)
    }
    public static func marker(_ marker: InlineMarker) -> InlineItem {
        InlineItem(kind: .marker, marker: marker)
    }
    public static func hyperlink(_ hyperlink: HyperlinkPayload) -> InlineItem {
        InlineItem(kind: .hyperlink, hyperlink: hyperlink)
    }
    public init(kind: Kind, run: RunPayload? = nil, marker: InlineMarker? = nil,
                hyperlink: HyperlinkPayload? = nil, runID: UUID? = nil) {
        self.kind = kind
        self.run = run
        self.marker = marker
        self.hyperlink = hyperlink
        self.runID = runID
    }
}

/// Hyperlink container carried inside `setParagraphContent`.
public struct HyperlinkPayload: Equatable, Sendable, Codable {
    public enum TargetKind: String, Equatable, Sendable, Codable {
        case external, anchor
    }
    public var targetKind: TargetKind
    public var target: String
    public var relationshipId: String?
    public var runs: [RunPayload]
    /// Full ordered inline grammar for container hyperlinks. When absent,
    /// legacy payloads continue to use `runs`.
    public var items: [InlineItem]?

    public init(targetKind: TargetKind, target: String,
                relationshipId: String? = nil, runs: [RunPayload],
                items: [InlineItem]? = nil) {
        self.targetKind = targetKind
        self.target = target
        self.relationshipId = relationshipId
        self.runs = runs
        self.items = items
    }
}

/// A single document-root attribute carried by `setDocumentRoot`
/// (word-canonical-forms task 2.1). Order-significant — the array preserves
/// Word's declaration order. `prefix` is the namespace prefix (e.g. `xmlns`
/// for a namespace declaration, `mc` for `mc:Ignorable`); `nil` for an
/// unprefixed attribute.
public struct RootAttribute: Equatable, Sendable, Codable {
    public var prefix: String?
    public var localName: String
    public var value: String

    public init(prefix: String?, localName: String, value: String) {
        self.prefix = prefix
        self.localName = localName
        self.value = value
    }
}

/// Header/footer reference carried by `SectionPayload`
/// (↔ `<w:headerReference w:type r:id>` / `<w:footerReference …>`).
public struct HeaderFooterReference: Equatable, Sendable, Codable {
    /// ↔ `w:type` ("default" / "first" / "even").
    public var type: String
    /// ↔ `r:id`.
    public var relationshipId: String

    public init(type: String, relationshipId: String) {
        self.type = type
        self.relationshipId = relationshipId
    }
}

/// Section properties carried by `setSectionProperties`
/// (format-alignment-engine Phase B task 2.1, ↔ `<w:sectPr>`). All fields
/// optional — only specified fields are stamped, per the additive-only wire
/// discipline. Values are twentieths of a point unless noted.
public struct SectionPayload: Equatable, Sendable, Codable {
    /// ↔ `<w:pgSz w:w>`.
    public var pageWidth: Int?
    /// ↔ `<w:pgSz w:h>`.
    public var pageHeight: Int?
    /// ↔ `<w:pgSz w:orient>` ("portrait" / "landscape").
    public var orientation: String?
    /// ↔ `<w:pgSz w:code>` (page-size code; task 3.1).
    public var pageSizeCode: Int?
    /// ↔ `<w:pgMar w:top>`.
    public var marginTop: Int?
    /// ↔ `<w:pgMar w:right>`.
    public var marginRight: Int?
    /// ↔ `<w:pgMar w:bottom>`.
    public var marginBottom: Int?
    /// ↔ `<w:pgMar w:left>`.
    public var marginLeft: Int?
    /// ↔ `<w:pgMar w:header>`.
    public var marginHeader: Int?
    /// ↔ `<w:pgMar w:footer>`.
    public var marginFooter: Int?
    /// ↔ `<w:pgMar w:gutter>`.
    public var marginGutter: Int?
    /// ↔ `<w:cols w:num>`.
    public var columnCount: Int?
    /// ↔ `<w:cols w:space>`.
    public var columnSpace: Int?
    /// ↔ `<w:headerReference>*`.
    public var headerReferences: [HeaderFooterReference]?
    /// ↔ `<w:footerReference>*`.
    public var footerReferences: [HeaderFooterReference]?
    /// ↔ `<w:type w:val>` (section type "continuous"/"nextPage"…; before
    /// pgSz in CT_SectPr order; task 3.1).
    public var sectionType: String?
    // word-canonical-forms task 2.2 — sectPr element attributes, stamped on
    // `<w:sectPr>` before its children, order: rsidR, rsidSect.
    /// ↔ `<w:sectPr w:rsidR>`.
    public var rsidR: String?
    /// ↔ `<w:sectPr w:rsidRPr>` (order: rsidR, rsidRPr, rsidSect).
    public var rsidRPr: String?
    /// ↔ `<w:sectPr w:rsidSect>`.
    public var rsidSect: String?
    // word-canonical-forms task 3.1 — sectPr `<w:docGrid>` child (CJK line grid).
    /// ↔ `<w:docGrid w:type>`.
    public var docGridType: String?
    /// ↔ `<w:docGrid w:linePitch>`.
    public var docGridLinePitch: Int?

    public init(pageWidth: Int? = nil, pageHeight: Int? = nil, orientation: String? = nil,
                marginTop: Int? = nil, marginRight: Int? = nil, marginBottom: Int? = nil,
                marginLeft: Int? = nil, marginHeader: Int? = nil, marginFooter: Int? = nil,
                marginGutter: Int? = nil,
                columnCount: Int? = nil, columnSpace: Int? = nil,
                headerReferences: [HeaderFooterReference]? = nil,
                footerReferences: [HeaderFooterReference]? = nil,
                rsidR: String? = nil, rsidRPr: String? = nil, rsidSect: String? = nil,
                docGridType: String? = nil, docGridLinePitch: Int? = nil,
                pageSizeCode: Int? = nil, sectionType: String? = nil) {
        self.sectionType = sectionType
        self.pageWidth = pageWidth
        self.pageHeight = pageHeight
        self.orientation = orientation
        self.pageSizeCode = pageSizeCode
        self.marginTop = marginTop
        self.marginRight = marginRight
        self.marginBottom = marginBottom
        self.marginLeft = marginLeft
        self.marginHeader = marginHeader
        self.marginFooter = marginFooter
        self.marginGutter = marginGutter
        self.columnCount = columnCount
        self.columnSpace = columnSpace
        self.headerReferences = headerReferences
        self.footerReferences = footerReferences
        self.rsidR = rsidR
        self.rsidRPr = rsidRPr
        self.rsidSect = rsidSect
        self.docGridType = docGridType
        self.docGridLinePitch = docGridLinePitch
    }
}

/// Style definition carried by `defineStyle` (§4b, #128). `styleId` mirrors
/// `<w:style w:styleId>`; `fontSize` is in points.
public struct StylePayload: Equatable, Sendable, Codable {
    public var styleId: String
    public var name: String?
    public var font: String?
    public var fontSize: Int?
    public var color: String?
    public var bold: Bool?
    public var italic: Bool?

    public init(styleId: String, name: String? = nil, font: String? = nil,
                fontSize: Int? = nil, color: String? = nil,
                bold: Bool? = nil, italic: Bool? = nil) {
        self.styleId = styleId
        self.name = name
        self.font = font
        self.fontSize = fontSize
        self.color = color
        self.bold = bold
        self.italic = italic
    }
}

/// Run-level format descriptor for `setRunFormat`. Phase 2a covers the most
/// common boolean toggles + font-size; richer formatting expands additively
/// in Phase 2b/2c without breaking the JSONL contract (forward-compat).
public struct RunFormatPayload: Equatable, Sendable, Codable {
    public var bold: Bool?
    public var italic: Bool?
    public var underline: Bool?
    public var fontSizeHalfPoints: Int?
    public var color: String?

    public init(
        bold: Bool? = nil,
        italic: Bool? = nil,
        underline: Bool? = nil,
        fontSizeHalfPoints: Int? = nil,
        color: String? = nil
    ) {
        self.bold = bold
        self.italic = italic
        self.underline = underline
        self.fontSizeHalfPoints = fontSizeHalfPoints
        self.color = color
    }
}

// MARK: - JSONValue (free-form forward-compat payload)

/// Sendable, Equatable, Codable representation of an arbitrary JSON value.
///
/// Used to carry the payload of `Operation.unknown(opType:payload:)` —
/// preserves any extra fields beyond the four required JSONL discriminator
/// fields (`op_id`, `ts`, `source`, `op_type`) byte-equal across encode/decode
/// cycles. Indirect enum so deeply-nested structures don't blow the stack.
public indirect enum JSONValue: Equatable, Sendable, Codable {
    case null
    case bool(Bool)
    case int(Int)
    case double(Double)
    case string(String)
    case array([JSONValue])
    case object([String: JSONValue])

    public init(from decoder: Decoder) throws {
        let container = try decoder.singleValueContainer()
        if container.decodeNil() {
            self = .null
        } else if let v = try? container.decode(Bool.self) {
            self = .bool(v)
        } else if let v = try? container.decode(Int.self) {
            self = .int(v)
        } else if let v = try? container.decode(Double.self) {
            self = .double(v)
        } else if let v = try? container.decode(String.self) {
            self = .string(v)
        } else if let v = try? container.decode([JSONValue].self) {
            self = .array(v)
        } else if let v = try? container.decode([String: JSONValue].self) {
            self = .object(v)
        } else {
            throw DecodingError.dataCorruptedError(
                in: container,
                debugDescription: "JSONValue: unrecognized JSON kind"
            )
        }
    }

    public func encode(to encoder: Encoder) throws {
        var container = encoder.singleValueContainer()
        switch self {
        case .null: try container.encodeNil()
        case .bool(let v): try container.encode(v)
        case .int(let v): try container.encode(v)
        case .double(let v): try container.encode(v)
        case .string(let v): try container.encode(v)
        case .array(let v): try container.encode(v)
        case .object(let v): try container.encode(v)
        }
    }
}
