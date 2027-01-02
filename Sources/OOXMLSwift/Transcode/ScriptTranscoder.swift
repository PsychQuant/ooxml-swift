// ScriptTranscoder.swift
// word-aligned-state-sync Phase 4 tasks 5.1 / 5.2 / 5.4 — the bidirectional
// codec between `OperationLog` and canonical `.mdocx` Swift source
// (`ooxml-script-transcode` capability; surface per `mdocx-grammar`,
// op wire format per `ooxml-operation-log` — the single normative home).
//
// Projection contract (v0.34 vertical slice):
//
// - DSL form covers the bijective authoring subset: a swift-sourced
//   `appendParagraph(in: nil, payload-with-paraId)` becomes
//   `Paragraph(id: "...", style: .x) { "text" }` inside a synthesized
//   `Section(id: "main")` envelope. The Section wrapper is pure syntax —
//   it emits no operation, so log → script → log stays equivalent.
// - EVERY other op (mutations, word-sourced ops, component envelopes,
//   inline atoms, tables, unknown future ops, …) round-trips via the raw
//   escape line `// @op {canonical JSON fields}` — the forward-compat
//   mechanism the spec mandates for unknown op_types, extended to all
//   DSL-unrepresentable ops so round-trip holds for ARBITRARY logs.
//   Richer DSL-form coverage (setRuns bodies, components, tables) grows
//   in later Phase 4 iterations without breaking this contract.
// - Deterministic formatting: one op ↔ one block/line in log order,
//   4-space indent, no timestamps — adding one op to the log produces
//   exactly one inserted hunk in the exported source (task 5.4).
//
// The importer is a hand-written line-based parser over the CANONICAL
// grammar subset only. It is NOT a Swift compiler: any construct outside
// the canonical form (arbitrary expressions, side effects, unknown
// elements) throws `TranscodeError.unsupportedSyntax(line:column:reason:)`
// with a precise 1-based location.

import Foundation

// MARK: - TranscodeError

public enum TranscodeError: Error, Equatable {
    /// The source contains a construct outside the canonical exporter
    /// grammar. `line`/`column` are 1-based.
    case unsupportedSyntax(line: Int, column: Int, reason: String)
    /// A `// @op` raw line failed to parse back into an Operation.
    case malformedRawOp(line: Int, reason: String)
    /// A slot designation could not be honored (format-alignment-engine
    /// Phase D task 4.1). Strict mode never guesses: an unusable designation
    /// fails loudly instead of silently degrading to verbatim content.
    case slotDesignationFailure(name: String, reason: String)
    /// A raw-channel slot could not be applied at execution time
    /// (raw-channel-slot-support, #171): stale directive, paraId no longer
    /// unique, value outside XML 1.0, or post-surgery well-formedness
    /// failure. Import re-applies the designation guards — a silently
    /// unfilled or corrupted official form is worse than a loud stop.
    case rawSlotExecutionFailure(name: String, reason: String)
}

// MARK: - SlotDesignation (format-alignment-engine Phase D, task 4.1)

/// A named content slot: `name` becomes a Swift function parameter of the
/// emitted script; `paraId` designates the paragraph whose text the slot
/// replaces (`template-content-slots`, «Slot designation is explicit in
/// strict mode» — no inference).
public struct SlotDesignation: Equatable, Sendable {
    public let name: String
    public let paraId: String
    /// When set, the slot replaces only what follows this text in the
    /// paragraph: a form's label stays part of the form (macdoc#326). The
    /// text must occur exactly once.
    public let after: String?
    /// Whether the slot takes a list of strings and writes one paragraph per
    /// element (macdoc#327).
    public let isList: Bool

    /// `after` and `isList` exclude each other, and both are only for a
    /// paragraph of a `word/document.xml` that rides the raw channel.
    public init(name: String, paraId: String, after: String? = nil, isList: Bool = false) {
        self.name = name
        self.paraId = paraId
        self.after = after
        self.isList = isList
    }

    /// How the slot is applied to a carried document.xml.
    var rawExtent: RawSlot.Extent {
        isList ? .list : after.map { .after($0) } ?? .paragraph
    }
}

// MARK: - WordStyleMap

/// Bidirectional mapping between OOXML `styleId` strings and `WordStyle`
/// member names (`mdocx-grammar`: "Style references via typed enum").
/// Predefined pairs follow the spec's own example (`Heading1` ↔ `.heading1`);
/// everything else maps verbatim (member name == styleId) when the styleId
/// is a valid Swift identifier that doesn't collide with a predefined member.
public enum WordStyleMap {

    public static let predefined: [String: String] = {
        var map: [String: String] = [:]   // member -> styleId
        for i in 1...9 { map["heading\(i)"] = "Heading\(i)" }
        map["quote"] = "Quote"
        map["listItem"] = "ListItem"
        map["title"] = "Title"
        map["subtitle"] = "Subtitle"
        return map
    }()

    private static let identifierPattern = try! NSRegularExpression(
        // `\z`, not `$`: `$` also matches before a final line break.
        pattern: #"^[A-Za-z_][A-Za-z0-9_]*\z"#)

    public static func isIdentifier(_ s: String) -> Bool {
        identifierPattern.firstMatch(
            in: s, range: NSRange(s.startIndex..., in: s)) != nil
    }

    /// styleId → `.member` name, or nil when the styleId has no lossless
    /// DSL spelling (caller falls back to the raw `// @op` escape).
    public static func member(forStyleId styleId: String) -> String? {
        if let hit = predefined.first(where: { $0.value == styleId }) {
            return hit.key
        }
        guard isIdentifier(styleId) else { return nil }
        // A verbatim member must not collide with a predefined member,
        // or the reverse mapping would rewrite it (e.g. styleId "heading1"
        // verbatim would read back as "Heading1").
        guard predefined[styleId] == nil else { return nil }
        return styleId
    }

    /// `.member` name → verbatim styleId.
    public static func styleId(forMember member: String) -> String {
        predefined[member] ?? member
    }
}

// MARK: - ScriptExporter (task 5.1)

public enum ScriptExporter {

    /// Emits canonical `.mdocx` Swift source for the log. Deterministic:
    /// the same log always produces byte-identical output.
    /// Slot-parameterized export (format-alignment-engine Phase D task 4.1,
    /// design Q2 working answer: Swift function parameters). The designated
    /// paragraphs' text becomes function parameters — `func makeDocument(…)`
    /// with the extracted content as the call-site arguments — while every
    /// other op is emitted exactly as the canonical form. Empty `slots`
    /// delegates to the canonical exporter (no-designation invariant, 4.2).
    ///
    /// Strict-mode failures (unknown paraId, non-DSL-spellable paragraph,
    /// invalid slot name, duplicates) throw `slotDesignationFailure`.
    public static func exportSwift(log: OperationLog,
                                   slots: [SlotDesignation]) throws -> String {
        try exportSwift(log: log, slots: slots, template: nil)
    }

    /// `exportSwift(log:slots:)`, or with a `// @template` line in place of
    /// the log's operations (which are then the template's carried parts).
    static func exportSwift(log: OperationLog, slots: [SlotDesignation],
                            template: String?) throws -> String {
        guard !slots.isEmpty else { return exportSwift(log: log, template: template) }

        // Validate designations up front — strict mode fails loudly.
        var slotByParaId: [String: SlotDesignation] = [:]
        var seenNames: Set<String> = []
        var rawChannelParaIds: Set<String> = []
        let overwrites = SlotTextOverwrites(log: log)
        for slot in slots {
            guard WordStyleMap.isIdentifier(slot.name),
                  slot.name.first.map({ $0.isLowercase || $0 == "_" }) == true else {
                throw TranscodeError.slotDesignationFailure(
                    name: slot.name, reason: "slot name must be a lowercase Swift identifier")
            }
            guard seenNames.insert(slot.name).inserted else {
                throw TranscodeError.slotDesignationFailure(
                    name: slot.name, reason: "duplicate slot name")
            }
            guard slot.after == nil || !slot.isList else {
                throw TranscodeError.slotDesignationFailure(
                    name: slot.name, reason: "a slot cannot be a list and also start after a label")
            }
            // An empty paraId names no paragraph, and is never written in the
            // DSL form (#95).
            guard !slot.paraId.isEmpty else {
                throw TranscodeError.slotDesignationFailure(
                    name: slot.name, reason: "paragraph id must not be empty")
            }
            guard slotByParaId.updateValue(slot, forKey: slot.paraId) == nil else {
                throw TranscodeError.slotDesignationFailure(
                    name: slot.name, reason: "paragraph \(slot.paraId) designated twice")
            }
            // The designated paragraph must exist.
            let appendIndices = overwrites.appendIndices(paraId: slot.paraId)
            // A paraId on several paragraphs names none of them: the slot
            // would put one paragraph's text into all of them (#95).
            guard appendIndices.count <= 1 else {
                throw TranscodeError.slotDesignationFailure(
                    name: slot.name,
                    reason: "paragraph id \(slot.paraId) is carried by \(appendIndices.count) paragraphs — refusing to guess")
            }
            guard let targetEntry = appendIndices.first.map({ log.entries[$0] }) else {
                // Raw-channel fallback (raw-channel-slot-support, #171): a
                // document whose word/document.xml failed the DSL upgrade has
                // no paragraph-level ops — the paragraph may still live inside
                // the carried part's XML. Structure-aware location; exactly
                // one <w:p> carrier designates a raw-channel slot, everything
                // else fails loudly (closed refusal list, per spec).
                if let xml = RawChannelSlotSurgery.documentCarryXML(log: log) {
                    switch RawChannelSlotSurgery.locate(paraId: slot.paraId, in: xml) {
                    case .unique(let span):
                        let content = RawChannelSlotSurgery.parts(of: span, in: xml).content
                        if let label = slot.after {
                            if case .refused(let reason) = RawChannelSlotSurgery.cut(content, after: label) {
                                throw TranscodeError.slotDesignationFailure(name: slot.name, reason: reason)
                            }
                        } else if let reason = RawChannelSlotSurgery.refusalToReplace(content) {
                            throw TranscodeError.slotDesignationFailure(name: slot.name, reason: reason)
                        }
                        try requireReadableDirective(slot, form: .raw(slot.rawExtent))
                        rawChannelParaIds.insert(slot.paraId)
                        continue
                    case .duplicate(let count):
                        throw TranscodeError.slotDesignationFailure(
                            name: slot.name,
                            reason: "paragraph \(slot.paraId) is carried by \(count) <w:p> elements in the raw document.xml part — refusing to guess")
                    case .notOnParagraph(let carrier):
                        throw TranscodeError.slotDesignationFailure(
                            name: slot.name,
                            reason: "id \(slot.paraId) in the raw document.xml part is carried by <\(carrier)>, not a paragraph — refusing")
                    case .absent:
                        break
                    }
                }
                let rawNote = RawChannelSlotSurgery.documentCarryXML(log: log) == nil
                    ? " (document has no raw document.xml part)"
                    : " nor in the raw document.xml part"
                throw TranscodeError.slotDesignationFailure(
                    name: slot.name,
                    reason: "paragraph \(slot.paraId) not found in the DSL log\(rawNote)")
            }
            guard slot.rawExtent == .paragraph else {
                throw TranscodeError.slotDesignationFailure(
                    name: slot.name,
                    reason: "\(slot.isList ? "a list slot" : "a slot after a label") needs a paragraph of a word/document.xml that is carried whole; paragraph \(slot.paraId) is written as operations")
            }
            // Its text must be substitutable: either the paragraph is
            // DSL-spellable (script-text parameter, the plain path) OR it is a
            // raw-form paragraph whose text lives in setRuns or the
            // appendParagraph itself (op-level substitution). Multi-run text
            // uses a deterministic carrier run when a new binding is supplied;
            // the default binding keeps the original run partition unchanged.
            try requireNotOverwritten(
                slot, after: overwrites.lastSetRuns(paraId: slot.paraId) ?? appendIndices.first,
                overwrites: overwrites)
            if !isScriptTextSlot(targetEntry, paraId: slot.paraId, overwrites: overwrites) {
                guard opLevelSlotDefault(log: log, paraId: slot.paraId,
                                         overwrites: overwrites) != nil else {
                    throw TranscodeError.slotDesignationFailure(
                        name: slot.name,
                        reason: "paragraph \(slot.paraId) has no substitutable text (needs non-empty setRuns or appendParagraph text)")
                }
                try requireReadableDirective(slot, form: .opLevel)
            }
        }

        // Split slots into DSL-form (script-text parameter), op-level
        // (raw-form paragraph text substituted via a // @slot directive), and
        // raw-channel (paragraph inside a carried document.xml part,
        // substituted via a // @slot-raw directive).
        let rawSlots = slotByParaId.filter { rawChannelParaIds.contains($0.key) }
        let dslSlots = slotByParaId.filter {
            guard rawChannelParaIds.contains($0.key) == false else { return false }
            guard let index = overwrites.appendIndices(paraId: $0.key).first else { return false }
            return isScriptTextSlot(log.entries[index], paraId: $0.key, overwrites: overwrites)
        }
        let opLevelSlots = slotByParaId.filter {
            dslSlots[$0.key] == nil && rawChannelParaIds.contains($0.key) == false
        }

        // By entry, not by paraId: a removed paragraph may have carried the
        // same id before, and keeps its own text.
        let body = template != nil ? [] : emitBody(entries: log.entries, slotByEntry: dslSlots.reduce(into: [:]) {
            if let index = overwrites.appendIndices(paraId: $1.key).first { $0[index] = $1.value }
        })

        // Defaults = the extracted content (call site executes the verbatim
        // rebuild; callers substitute new values for new content).
        var defaults: [String: SlotValue] = [:]
        for (paraId, slot) in dslSlots {
            if let index = overwrites.appendIndices(paraId: paraId).first,
               case .appendParagraph(_, let payload) = log.entries[index].op {
                defaults[slot.name] = .text(payload.text)
            }
        }
        for (paraId, slot) in opLevelSlots {
            defaults[slot.name] = .text(opLevelSlotDefault(
                log: log, paraId: paraId, overwrites: overwrites) ?? "")
        }
        for (paraId, slot) in rawSlots {
            // Raw-channel default: the designated paragraph's concatenated
            // <w:t> text inside the carried document.xml, or the part of it
            // that the slot replaces.
            guard let xml = RawChannelSlotSurgery.documentCarryXML(log: log),
                  case .unique(let span) = RawChannelSlotSurgery.locate(paraId: paraId, in: xml)
            else { continue }
            let text = RawChannelSlotSurgery.paragraphText(in: span, xml: xml)
            switch slot.rawExtent {
            case .paragraph:
                defaults[slot.name] = .text(text)
            case .list:
                defaults[slot.name] = .list([text])
            case .after(let label):
                if case .found(let cut) = RawChannelSlotSurgery.cut(
                    RawChannelSlotSurgery.parts(of: span, in: xml).content, after: label) {
                    defaults[slot.name] = .text(cut.text)
                }
            }
        }

        var out: [String] = []
        out.append("// Generated by ScriptExporter (word-aligned-state-sync Phase 4).")
        out.append("// Canonical .mdocx form — round-trips via ScriptImporter.parse(source:).")
        out.append("// Slotted template (format-alignment-engine Phase D): named content")
        out.append("// slots are function parameters; call-site arguments carry the content.")
        out.append("import WordDSLSwift")
        out.append("")
        if let template { out.append(template) }
        // Op-level slot directives (task 3.2b): a formatted paragraph rides the
        // raw `// @op` escape, so its text has no DSL identifier position. The
        // `// @slot <name> <paraId>` directive tells the importer to substitute
        // the paragraph's text-bearing op with the call-site value. Emitted in
        // paraId order for deterministic output.
        for paraId in opLevelSlots.keys.sorted() {
            out.append(ScriptImporter.slotDirectiveLine(
                form: .opLevel, name: opLevelSlots[paraId]!.name, paraId: paraId))
        }
        // Raw-channel slot directives (raw-channel-slot-support, #171): the
        // paragraph lives inside a carried document.xml part, so its text has
        // neither a DSL position nor a text-bearing op. The
        // `// @slot-raw <name> <paraId>` directive tells the importer to
        // substitute the paragraph's text inside the carried XML; its
        // `-after` and `-list` forms, what follows a label or several
        // paragraphs.
        for paraId in rawSlots.keys.sorted() {
            out.append(ScriptImporter.slotDirectiveLine(
                form: .raw(rawSlots[paraId]!.rawExtent), name: rawSlots[paraId]!.name, paraId: paraId))
        }
        if template != nil || !opLevelSlots.isEmpty || !rawSlots.isEmpty { out.append("") }
        out.append("func makeDocument(")
        for (idx, slot) in slots.enumerated() {
            let comma = idx == slots.count - 1 ? "" : ","
            out.append("    \(slot.name): \(slot.isList ? "[String]" : "String")\(comma)")
        }
        out.append(") -> WordDocument {")
        out.append("    WordDocument {")
        out.append("    Section(id: \"main\") {")
        out.append(contentsOf: body)
        out.append("    }")
        out.append("    }")
        out.append("}")
        out.append("")
        out.append("let document = makeDocument(")
        for (idx, slot) in slots.enumerated() {
            let comma = idx == slots.count - 1 ? "" : ","
            out.append("    \(slot.name): \(literal(defaults[slot.name] ?? .text("")))\(comma)")
        }
        out.append(")")
        out.append("")
        return out.joined(separator: "\n")
    }

    /// Whether a slot on this paragraph is a parameter reference inside a
    /// `Paragraph(…)` block. That needs emitBody to write the block at all,
    /// which it does only for a swift-sourced entry with a lossless DSL
    /// spelling, and the block's text to be what the paragraph ends up with: a
    /// later `setRuns` replaces it, so the slot has to go there instead
    /// (#95). The DSL itself writes that pair for text that needs
    /// `xml:space="preserve"` (#259). Nor may the text hold a line break or a
    /// tab: the importer refuses those in a value it reads in a block, where
    /// it cannot tell the paragraph's own text from a new one (macdoc#325).
    /// Everything else uses a `// @slot` directive.
    private static func isScriptTextSlot(_ entry: LogEntry, paraId: String,
                                         overwrites: SlotTextOverwrites) -> Bool {
        guard entry.source == .swift, !paraId.isEmpty,
              case .appendParagraph(_, let payload) = entry.op,
              paragraphBlock(payload: payload, paraId: paraId, indent: 8) != nil,
              SlotValue.problem(in: payload.text) == nil
        else { return false }
        return overwrites.lastSetRuns(paraId: paraId) == nil
    }

    /// Refuses a slot whose text a later operation replaces or removes (#95):
    /// whatever the caller filled in would never reach the document.
    private static func requireNotOverwritten(_ slot: SlotDesignation, after index: Int?,
                                              overwrites: SlotTextOverwrites) throws {
        guard let index,
              let later = overwrites.first(after: index, paraId: slot.paraId) else { return }
        throw TranscodeError.slotDesignationFailure(
            name: slot.name,
            reason: "paragraph \(slot.paraId) gets its final content from a later `\(later.opType)` operation, which a slot cannot fill")
    }

    /// Refuses a name or paraId the directive line cannot carry: with
    /// surrounding spaces the importer would read another id back, and a line
    /// break or control character could end the comment and leave the rest as
    /// code in the script (#95).
    private static func requireReadableDirective(_ slot: SlotDesignation,
                                                 form: ScriptImporter.SlotForm) throws {
        guard ScriptImporter.slotDirectiveReadsBack(
            form: form, name: slot.name, paraId: slot.paraId) else {
            throw TranscodeError.slotDesignationFailure(
                name: slot.name,
                reason: "slot name \(quote(slot.name)) and paragraph id \(quote(slot.paraId)) cannot be written on a slot directive line")
        }
    }

    public static func exportSwift(log: OperationLog) -> String {
        exportSwift(log: log, template: nil)
    }

    private static func exportSwift(log: OperationLog, template: String?) -> String {
        let body = template == nil ? emitBody(entries: log.entries, slotByEntry: [:]) : []
        var out: [String] = []
        out.append("// Generated by ScriptExporter (word-aligned-state-sync Phase 4).")
        out.append("// Canonical .mdocx form — round-trips via ScriptImporter.parse(source:).")
        out.append("import WordDSLSwift")
        out.append("")
        if let template { out += [template, ""] }
        out.append("let document = WordDocument {")
        out.append("    Section(id: \"main\") {")
        out.append(contentsOf: body)
        out.append("    }")
        out.append("}")
        out.append("")
        return out.joined(separator: "\n")
    }

    /// Emits a script that refers to its template instead of carrying the
    /// template's parts (macdoc#329): one `// @template <path> sha256=<digest>`
    /// line stands for all of them, so the script holds only what can be
    /// edited. Running it needs the template at that path, unchanged; with the
    /// default values it rebuilds every part byte for byte.
    ///
    /// Every part counts as raw here, so a slot can be on any paragraph of
    /// `word/document.xml` that has a `w14:paraId`.
    ///
    /// - Parameters:
    ///   - template: the `.docx` file's bytes. The digest and the slots'
    ///     default values both come from them.
    ///   - templatePath: where the template is, relative to the folder the
    ///     script will be in. It must be in that folder or below it: a path
    ///     with a `..` step is refused.
    public static func exportTemplateReference(template: Data, templatePath: String,
                                               slots: [SlotDesignation] = []) throws -> String {
        let line = ScriptImporter.templateDirectiveLine(
            path: templatePath, sha256: SidecarStore.sha256Hex(of: template))
        guard ScriptImporter.templateDirectiveReadsBack(path: templatePath, line: line) else {
            throw TranscodeError.unsupportedSyntax(
                line: 1, column: 1,
                reason: "template path \(quote(templatePath)) cannot be written on a `// @template` line: it must be relative, without `..`, line breaks, control characters or surrounding spaces")
        }
        var log = OperationLog()
        for operation in RawPartChannel.carriedPartOps(from: try RawPartChannel.readAllParts(from: template)) {
            log.append(operation, source: .swift)
        }
        return try exportSwift(log: log, slots: slots, template: line)
    }

    /// Shared body emission for the canonical and slotted forms. A paragraph
    /// whose entry is designated emits its body as the slot's bare
    /// identifier instead of a quoted string literal.
    private static func emitBody(entries: [LogEntry],
                                 slotByEntry: [Int: SlotDesignation]) -> [String] {
        var body: [String] = []
        let canonicalIDByIndex = entries.indices.map { index in
            String(format: "00000000-0000-4000-8000-%012d", index + 1)
        }
        // A damaged log may contain duplicate op IDs. Keep reference lookup
        // deterministic (first producer wins) and give each emitted entry a
        // distinct canonical ID; never use Dictionary(uniqueKeysWithValues:),
        // whose duplicate-key precondition would terminate the process.
        var canonicalIDs: [String: String] = [:]
        for (index, entry) in entries.enumerated()
            where canonicalIDs[entry.opID.uuidString] == nil {
            canonicalIDs[entry.opID.uuidString] = canonicalIDByIndex[index]
        }

        let references = References(entries)
        var i = 0
        while i < entries.count {
            let entry = entries[i]

            // Component envelope projection: beginComponent … endComponent
            // becomes `<Type>(id: "…") { … }` (mdocx-grammar "reverse
            // direction reconstructs component invocation"). Nested
            // envelopes fall back to raw lines (post-v0.34 refinement).
            if case .beginComponent(let type, let id) = entry.op,
               entry.source == .swift,
               WordStyleMap.isIdentifier(type),
               let endIdx = entries[(i + 1)...].firstIndex(where: {
                   if case .endComponent(let eid) = $0.op { return eid == id }
                   return false
               }),
               !entries[(i + 1)..<endIdx].contains(where: {
                   if case .beginComponent = $0.op { return true }
                   return false
               }) {
                body.append("        \(type)(id: \(quote(id.raw))) {")
                for innerIndex in (i + 1)..<endIdx {
                    let inner = entries[innerIndex]
                    if case .appendParagraph(let c, let payload) = inner.op,
                       c == nil, inner.source == .swift,
                       let paraId = payload.paraId, !paraId.isEmpty,
                       let block = paragraphBlock(payload: payload, paraId: paraId, indent: 12,
                                                  slotName: slotByEntry[innerIndex]?.name) {
                        body.append(contentsOf: block)
                    } else {
                        body.append("            " + rawOpLine(
                            entry: inner,
                            canonicalID: canonicalIDByIndex[innerIndex],
                            canonicalIDs: canonicalIDs))
                    }
                }
                body.append("        }")
                i = endIdx + 1
                continue
            }

            if slotByEntry[i] == nil, let (block, count) = orderedParagraphBlock(
                entries: entries, at: i, references: references) {
                body.append(contentsOf: block)
                i += count
                continue
            }
            if case .appendParagraph(let container, let payload) = entry.op,
               container == nil,
               entry.source == .swift,
               let paraId = payload.paraId, !paraId.isEmpty,
               let block = paragraphBlock(payload: payload, paraId: paraId, indent: 8,
                                          slotName: slotByEntry[i]?.name) {
                body.append(contentsOf: block)
            } else {
                body.append("        " + rawOpLine(
                    entry: entry,
                    canonicalID: canonicalIDByIndex[i],
                    canonicalIDs: canonicalIDs))
            }
            i += 1
        }

        return body
    }

    /// DSL-form paragraph block, or nil when the payload has no lossless
    /// DSL spelling (non-identifier styleId etc.). A non-nil `slotName`
    /// spells the body as the slot's bare identifier (a function parameter
    /// reference) instead of the quoted text literal (Phase D task 4.1).
    private static func paragraphBlock(payload: ParagraphPayload, paraId: String,
                                       indent: Int, slotName: String? = nil) -> [String]? {
        // format-alignment-engine Phase B: the DSL block spells only
        // id/style/text. A payload carrying any extended pPr field
        // (alignment/spacing/indent/numPr) has no lossless DSL spelling yet —
        // fall back to the `// @op` escape so the fields survive round-trip.
        guard payload.alignment == nil,
              payload.spacingBefore == nil, payload.spacingAfter == nil,
              payload.spacingLine == nil, payload.spacingLineRule == nil,
              payload.indentLeft == nil, payload.indentRight == nil,
              payload.indentFirstLine == nil, payload.indentHanging == nil,
              payload.numId == nil, payload.numLevel == nil,
              // word-canonical-forms task 2.2/3.1: Word-authored paragraph
              // attrs + pPr/rPr have no lossless DSL spelling — fall back to
              // the // @op escape.
              payload.textId == nil, payload.rsidR == nil, payload.rsidRPr == nil,
              payload.rsidRDefault == nil, payload.rsidP == nil,
              payload.indentFirstLineChars == nil, payload.indentHangingChars == nil,
              payload.paragraphMarkRun == nil,
              // #234: the DSL has no spelling for the anchor-format flag; the
              // op escape keeps it (the reducer refuses it on an append).
              payload.inheritAnchorFormat == nil else { return nil }
        let pad = String(repeating: " ", count: indent)
        var head = "\(pad)Paragraph(id: \(quote(paraId))"
        if let styleId = payload.styleId {
            guard let member = WordStyleMap.member(forStyleId: styleId) else { return nil }
            head += ", style: .\(member)"
        }
        head += ") {"
        return [head,
                "\(pad)    \(slotName ?? quote(payload.text))",
                "\(pad)}"]
    }

    /// What the entries of a log refer to.
    private struct References {
        /// How often each element is addressed.
        var elements: [ElementID: Int] = [:]
        /// The operations that an undo or redo names.
        var operations = Set<UUID>()
        /// How many paragraphs are appended with each paraId.
        var paragraphs: [String: Int] = [:]

        init(_ entries: [LogEntry]) {
            for entry in entries {
                switch entry.op {
                case .undo(let id), .redo(let id): operations.insert(id)
                default: for id in OperationReducer.referencedElementIDs(in: entry.op) { elements[id, default: 0] += 1 }
                }
                if case .appendParagraph(_, let payload) = entry.op, let paraId = payload.paraId {
                    paragraphs[paraId, default: 0] += 1
                }
            }
        }
    }

    /// The block for a paragraph whose text has inline atoms in it, and how
    /// many entries it stands for: an empty `appendParagraph`, the runs and the
    /// atoms, as `OrderedInlineContent` writes them. Nil when the entries hold
    /// anything the block would lose: formatting, other content, or an
    /// operation elsewhere that refers to one of them. Nor when another
    /// paragraph has the same id, which the importer may refuse in such a block.
    private static func orderedParagraphBlock(entries: [LogEntry], at index: Int,
                                              references: References) -> (block: [String], count: Int)? {
        guard index + 2 < entries.count,
              case .appendParagraph(in: nil, let payload) = entries[index].op, payload.text.isEmpty,
              let paraId = payload.paraId, !paraId.isEmpty, references.paragraphs[paraId] == 1,
              case .setParagraphContent(let target, let items) = entries[index + 1].op,
              target.raw == "w14:paraId=\(paraId)",
              let frame = paragraphBlock(payload: payload, paraId: paraId, indent: 8) else { return nil }
        var atoms: [Operation] = []
        for entry in entries[(index + 2)...] {
            guard OrderedInlineContent.spelling(of: entry.op) != nil else { break }
            atoms.append(entry.op)
        }
        guard let (lines, used) = OrderedInlineContent.lines(items: items, atoms: atoms), used > 0 else { return nil }
        let range = index..<(index + 2 + used)
        guard entries[range].allSatisfy({ $0.source == .swift }) else { return nil }

        // The importer gives the runs and the operations new ids.
        let toRuns = items.reduce(0) { $0 + ($1.runID.flatMap { references.elements[ElementID(libraryUUID: $0)] } ?? 0) }
        guard toRuns == used, entries[range].allSatisfy({ !references.operations.contains($0.opID) }) else { return nil }
        return ([frame[0]] + lines.map { "            " + $0 } + [frame[2]], 2 + used)
    }

    /// The first top-level `appendParagraph` entry carrying `paraId`.
    static func firstAppendParagraph(log: OperationLog, paraId: String) -> LogEntry? {
        log.entries.first { entry in
            if case .appendParagraph(let c, let payload) = entry.op, c == nil,
               payload.paraId == paraId { return true }
            return false
        }
    }

    /// The substitutable text for an op-level slot, or nil when the paragraph
    /// has no text target, or a later operation replaces that text. The last
    /// `setRuns` is preferred and its default is the visible text joined in
    /// run order; otherwise a non-empty `appendParagraph` text is used. Import
    /// preserves the exact run partition for this default and uses a
    /// deterministic carrier only when a caller supplies different text.
    static func opLevelSlotDefault(log: OperationLog, paraId: String) -> String? {
        opLevelSlotDefault(log: log, paraId: paraId, overwrites: SlotTextOverwrites(log: log))
    }

    private static func opLevelSlotDefault(log: OperationLog, paraId: String,
                                           overwrites: SlotTextOverwrites) -> String? {
        guard let index = overwrites.lastSetRuns(paraId: paraId)
                ?? overwrites.appendIndices(paraId: paraId).first,
              overwrites.first(after: index, paraId: paraId) == nil else { return nil }
        let text: String
        switch log.entries[index].op {
        case .setRuns(_, let runs): text = runs.map(\.text).joined()
        case .appendParagraph(_, let payload): text = payload.text
        default: return nil
        }
        return text.isEmpty ? nil : text
    }

    /// `// @op {"op_id":...,"ts":...,"op_type":...,"source":...,<op fields>}` — canonical raw
    /// escape reusing the JSONL codec's field encoding (single source of
    /// truth for op shapes. Identity is retained because undo/redo and
    /// `lib:<producer-opID>` targets are referential.
    private static func rawOpLine(
        entry: LogEntry, canonicalID: String,
        canonicalIDs: [String: String]
    ) -> String {
        let (opType, fields) = JSONLLineCoder.encodeOp(entry.op)
        var parts: [String] = []
        parts.append("\"op_id\":\(quote(canonicalID))")
        parts.append("\"ts\":\(quote("1970-01-01T00:00:00Z"))")
        parts.append("\"op_type\":\(JSONLLineCoder.jsonString(opType))")
        parts.append("\"source\":\(quote(entry.source.rawValue))")
        for (key, value) in fields {
            let remapped = isReferenceField(opType: opType, key: key)
                ? remapReferenceString(in: value, canonicalIDs: canonicalIDs)
                : value
            parts.append("\(JSONLLineCoder.jsonKey(key)):\(remapped)")
        }
        return "// @op {\(parts.joined(separator: ","))}"
    }

    /// Remaps direct UUID/ElementID JSON string fields without touching user
    /// text that merely contains a UUID as a substring.
    private static func remapReferenceString(
        in encodedJSON: String, canonicalIDs: [String: String]
    ) -> String {
        guard let data = encodedJSON.data(using: .utf8),
              let string = try? JSONSerialization.jsonObject(
                with: data, options: [.fragmentsAllowed]) as? String else {
            return encodedJSON
        }
        if let replacement = canonicalIDs[string] {
            return JSONLLineCoder.jsonString(replacement)
        }
        let prefix = "lib:"
        if string.hasPrefix(prefix),
           let replacement = canonicalIDs[String(string.dropFirst(prefix.count))] {
            return JSONLLineCoder.jsonString(prefix + replacement)
        }
        return encodedJSON
    }

    /// Only these typed fields are operation/element references. Restricting
    /// alpha-renaming to this allow-list is essential: document text, URLs,
    /// XML, and unknown future payloads are opaque user data even when a
    /// string happens to look exactly like an operation UUID.
    private static func isReferenceField(opType: String, key: String) -> Bool {
        switch opType {
        case "insertParagraphAfter": return key == "after"
        case "insertParagraphBefore": return key == "before"
        case "removeParagraph", "removeTable", "beginComponent", "endComponent":
            return key == "id"
        case "setText", "setParagraphStyle", "setRunFormat", "removeNode",
             "updateAttribute", "wrapWithHyperlink", "setParagraphContent", "setRuns":
            return key == "target"
        case "insertTable", "insertBookmark": return key == "at"
        case "setCellText": return key == "table"
        case "insertRun", "appendTable", "appendParagraph", "insertTab",
             "insertBreak", "insertNoBreakHyphen":
            return key == "in"
        case "insertComment": return key == "anchor"
        case "undo", "redo": return key == "targetOpID"
        case "insertNode": return key == "parent"
        case "moveNode": return key == "sourceNode" || key == "destinationParent"
        case "insertSiblingAfter": return key == "after"
        case "setSectionProperties": return key == "at"
        default: return false
        }
    }

    /// A slot value as the call site spells it.
    private static func literal(_ value: SlotValue) -> String {
        switch value {
        case .text(let text): return quote(text)
        case .list(let texts): return "[" + texts.map(quote).joined(separator: ", ") + "]"
        }
    }

    static func quote(_ s: String) -> String {
        var escaped = ""
        // Iterate Unicode scalars, not grapheme clusters: Swift treats CRLF
        // as one Character, but each scalar needs its own source escape.
        for scalar in s.unicodeScalars {
            switch scalar.value {
            case 0x5C: escaped += "\\\\"  // backslash
            case 0x22: escaped += "\\\""  // quote
            case 0x0A: escaped += "\\n"
            case 0x0D: escaped += "\\r"
            case 0x09: escaped += "\\t"
            default: escaped.append(String(scalar))
            }
        }
        return "\"\(escaped)\""
    }
}

// MARK: - ScriptImporter (task 5.2)

public enum ScriptImporter {

    private enum Scope: Equatable {
        case top, document, section, component(id: String), paragraph
        /// Slotted-template form (format-alignment-engine Phase D task 4.1):
        /// inside `func makeDocument(` parameter list.
        case slotSignature
        /// Inside the makeDocument function body (wraps a `WordDocument {`).
        case functionBody
        /// Inside the `let document = makeDocument(` argument list.
        case callSite
    }

    private struct ParagraphState {
        var paraId: String
        var styleId: String?
        /// Strings, slot values and inline atoms, in the order written.
        var parts: [InlinePart] = []
        /// Slots the body refers to.
        var slotReferences: [SlotMention] = []
        var line: Int
    }

    private enum InlinePart {
        case text(String)
        case atom((ElementID) -> Operation)
    }

    /// The operations of a paragraph block, the one that holds the text at
    /// `textIndex`. Text alone is one `appendParagraph` with the strings
    /// joined. With atoms the block takes the form WordDSLSwift gives it: every
    /// string a run of its own, every atom in the run before it (#284).
    private static func operations(for paragraph: ParagraphState) -> (operations: [Operation], textIndex: Int) {
        func append(_ text: String) -> Operation {
            .appendParagraph(in: nil, paragraph: ParagraphPayload(
                text: text, styleId: paragraph.styleId, paraId: paragraph.paraId))
        }
        var texts: [String] = []
        var content = OrderedInlineContent()
        for part in paragraph.parts {
            switch part {
            case .text(let text):
                texts.append(text)
                content.append(text: text)
            case .atom(let make):
                content.append(atom: make)
            }
        }
        if texts.count == paragraph.parts.count { return ([append(texts.joined())], 0) }
        return ([append("")] + content.operations(
            target: ElementID(rawString: "w14:paraId=\(paragraph.paraId)")), 1)
    }

    /// Parses canonical `.mdocx` source back into an `OperationLog`.
    /// Accepts exactly the exporter's grammar subset plus hand-written
    /// scripts of the same shape; anything else throws
    /// `TranscodeError.unsupportedSyntax` with a 1-based location.
    public static func parse(source: String) throws -> OperationLog {
        try parseWithOrigins(source: source).log
    }

    /// `parse(source:)` with slot values supplied by the caller (macdoc#328).
    /// A value in `slotValues` replaces the script's own call-site argument of
    /// that name and is held to the same rules; every other slot keeps the
    /// script's value. A name the script does not declare throws
    /// `ScriptPipelineError.unknownSlotNames`.
    ///
    /// `templateLoader` returns the parts of the package that a script's
    /// `// @template` line refers to (macdoc#329), given the path and the
    /// SHA-256 digest written there. It must check the digest. Without a
    /// loader such a script is refused: `parse` does not know which folder the
    /// path is relative to.
    public static func parse(source: String,
                             slotValues: [String: SlotValue],
                             templateLoader: TemplateLoader? = nil) throws -> OperationLog {
        try parseWithOrigins(source: source, slotValues: slotValues,
                             templateLoader: templateLoader).log
    }

    public typealias TemplateLoader = (_ path: String, _ sha256: String) throws -> [String: Data]

    /// Where a log entry came from in the script source (#261). Lets a
    /// caller that replays the log name the script line of a failing
    /// operation.
    struct OpOrigin: Equatable {
        /// 1-based line the entry came from. For a `Paragraph(…) { … }`
        /// block, the line that opens it.
        var line: Int
        /// The `op_id` of a `// @op` line, spelled as the script spells it;
        /// nil when the line has none and the importer generated the ID.
        var scriptOpID: String?
    }

    /// `parse(source:)` plus, per log entry, the script line it came from:
    /// `origins[i]` belongs to `log.entries[i]`. Kept by position, not by op
    /// ID, so a script that repeats an `op_id` (a copied `// @op` line) still
    /// gets the right line for each entry. The slot passes at the end rebuild
    /// the log entry for entry and in order, so positions survive them.
    static func parseWithOrigins(
        source: String, slotValues: [String: SlotValue] = [:],
        templateLoader: TemplateLoader? = nil
    ) throws -> (log: OperationLog, origins: [OpOrigin]) {
        let source = try withLineFeeds(source)
        var log = OperationLog()
        var scopeStack: [Scope] = [.top]
        var paragraph: ParagraphState?
        var origins: [OpOrigin] = []
        var originsRecorded = 0
        var lineOpID: String?
        var blockOpeningLine: Int?
        // Entries appended since the last call came from `line`, or from the
        // block that `line` closed.
        func recordOrigins(line: Int) {
            for _ in log.entries[originsRecorded...] {
                origins.append(OpOrigin(line: blockOpeningLine ?? line,
                                        scriptOpID: lineOpID))
            }
            originsRecorded = log.entries.count
            lineOpID = nil
            blockOpeningLine = nil
        }

        // Slotted-template state (Phase D task 4.1): parameter names declared
        // by `func makeDocument(…)` and their call-site argument values.
        var slotNames: Set<String> = []
        var listNames: Set<String> = []
        // Where the `// @template` line was.
        var templateLine: Int?
        let slotBindings = collectSlotBindings(source: source)
            .merging(slotValues) { _, supplied in supplied }
        // Slot directives. Op-level slots (task 3.2b): `// @slot <name>
        // <paraId>` names the paragraph whose text-bearing op is substituted
        // after the log is built. Raw-channel slots (raw-channel-slot-support,
        // #171): `// @slot-raw` targets a paragraph inside a carried
        // document.xml part.
        let slotDirectives = try collectSlotDirectives(source: source)
        // What the signature declares, the call site supplies and the
        // paragraph bodies refer to, with where each was written (#95):
        // checked against the directives once the whole script is read.
        var slotParameters: [SlotMention] = []
        var callSiteArguments: [SlotMention] = []
        var slotBodyReferences: [SlotBodyReference] = []
        // The blocks whose content is an operation of its own, which finds the
        // paragraph by its id, and the entry that appends the paragraph.
        var contentBlocks: [(paragraph: ParagraphState, entryIndex: Int)] = []

        let lines = source.components(separatedBy: "\n")
        for (idx, rawLine) in lines.enumerated() {
            // Whatever the previous line appended belongs to that line
            // (`idx` is its 1-based number).
            recordOrigins(line: idx)
            let lineNo = idx + 1
            let line = rawLine.trimmingCharacters(in: .whitespaces)
            let column = (rawLine.count - rawLine.drop(while: { $0 == " " }).count) + 1

            if line.isEmpty { continue }

            // Raw op escape — decode via the JSONL codec (canonical shapes).
            if line.hasPrefix("// @op ") {
                let json = String(line.dropFirst("// @op ".count))
                let (entry, scriptOpID) = try decodeRawOp(json: json, line: lineNo)
                log.append(entry.op, source: entry.source,
                           opID: entry.opID, at: entry.timestamp)
                lineOpID = scriptOpID
                continue
            }
            // The `// @` prefix is reserved for directives (#95). One this
            // reader does not know is refused, never skipped as a comment:
            // skipping it leaves whatever it was meant to do undone while
            // the import still succeeds.
            if let directive = directive(in: line) {
                if directive.keyword == "template" {
                    guard scopeStack.last == .top else {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "`// @template` belongs at the top of the script, outside every block")
                    }
                    if let templateLine {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "a script has one template; line \(templateLine) already names it")
                    }
                    guard let template = template(in: directive.rest) else {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "malformed `// @template` line (expected `// @template <relative path without ..> sha256=<64 lowercase hex digits>`)")
                    }
                    guard let templateLoader else {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "the script refers to a template file, which only running it from its file can find")
                    }
                    templateLine = lineNo
                    for operation in RawPartChannel.carriedPartOps(
                        from: try templateLoader(template.path, template.sha256)) {
                        log.append(operation, source: .swift)
                    }
                    continue
                }
                if SlotForm.keywords.contains(String(directive.keyword)) {
                    continue                                   // read by collectSlotDirectives
                }
                switch directive.keyword {
                case "op":
                    throw TranscodeError.malformedRawOp(
                        line: lineNo,
                        reason: "expected `// @op {…}`: one space, then the JSON object")
                default:
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column,
                        reason: "unknown directive `// @\(directive.keyword)` — the `// @` prefix is reserved for \(reservedKeywords.map { "`// @\($0)`" }.joined(separator: ", "))")
                }
            }
            if let keyword = misspelledDirectiveKeyword(in: line) {
                throw TranscodeError.unsupportedSyntax(
                    line: lineNo, column: column,
                    reason: "write `// @\(keyword)` with exactly one space after the slashes — spelled this way the directive would be skipped as a comment")
            }
            if line.hasPrefix("//") { continue }               // ordinary comment
            if line == "import WordDSLSwift" { continue }

            // Slotted-template form (Phase D task 4.1).
            if line == "func makeDocument(" {
                guard scopeStack.last == .top else {
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column, reason: "unexpected function declaration here")
                }
                scopeStack.append(.slotSignature)
                continue
            }
            if scopeStack.last == .slotSignature {
                if line == ") -> WordDocument {" {
                    try checkSuppliedValues(slotValues, names: slotNames, listNames: listNames)
                    scopeStack.removeLast()
                    scopeStack.append(.functionBody)
                    continue
                }
                if let m = match(line, #"^([a-z_][A-Za-z0-9_]*): (String|\[String\]),?$"#) {
                    guard slotNames.insert(m[0]).inserted else {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "makeDocument declares parameter `\(m[0])` twice")
                    }
                    if m[1] == "[String]" { listNames.insert(m[0]) }
                    slotParameters.append(SlotMention(name: m[0], line: lineNo, column: column))
                    continue
                }
                throw TranscodeError.unsupportedSyntax(
                    line: lineNo, column: column,
                    reason: "slot signature accepts only `name: String` and `name: [String]` parameters")
            }
            if line == "WordDocument {", scopeStack.last == .functionBody {
                scopeStack.append(.document)
                continue
            }
            if line == "let document = makeDocument(", scopeStack.last == .top {
                scopeStack.append(.callSite)
                continue
            }
            if scopeStack.last == .callSite {
                if line == ")" {
                    scopeStack.removeLast()
                    continue
                }
                if let (name, value) = callSiteArgument(in: line) {
                    guard !callSiteArguments.contains(where: { $0.name == name }) else {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "call site passes argument `\(name)` twice")
                    }
                    if slotNames.contains(name), value.isList != listNames.contains(name) {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "argument `\(name)` must be \(listNames.contains(name) ? "a list of strings" : "one string"), as makeDocument declares it")
                    }
                    callSiteArguments.append(SlotMention(name: name, line: lineNo, column: column))
                    continue  // values pre-collected by collectSlotBindings
                }
                throw TranscodeError.unsupportedSyntax(
                    line: lineNo, column: column,
                    reason: "call site accepts only `name: \"value\"` and one-line `name: [\"value\", …]` arguments")
            }

            switch line {
            case "let document = WordDocument {":
                guard scopeStack.last == .top else {
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column, reason: "unexpected WordDocument declaration here")
                }
                scopeStack.append(.document)
                continue
            case "}":
                if paragraph != nil {
                    // close of a Paragraph body
                    let p = paragraph!
                    let (operations, textIndex) = operations(for: p)
                    slotBodyReferences += p.slotReferences.map {
                        SlotBodyReference(slot: $0, paraId: p.paraId,
                                          entryIndex: log.entries.count + textIndex)
                    }
                    if operations.count > 1 { contentBlocks.append((p, log.entries.count)) }
                    for operation in operations {
                        log.append(operation, source: .swift)
                    }
                    blockOpeningLine = p.line
                    paragraph = nil
                    if scopeStack.last == .paragraph { scopeStack.removeLast() }
                } else if case .component(let cid)? = scopeStack.last {
                    log.append(.endComponent(id: ElementID(rawString: cid)), source: .swift)
                    scopeStack.removeLast()
                } else if scopeStack.count > 1 {
                    scopeStack.removeLast()
                } else {
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column, reason: "unbalanced closing brace")
                }
                continue
            default:
                break
            }

            if let m = match(line, #"^Section\(id: "((?:[^"\\]|\\.)*)"\) \{$"#) {
                guard scopeStack.last == .document else {
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column, reason: "Section must be a direct child of WordDocument")
                }
                _ = m   // section id is envelope-only in this slice (no op emitted)
                scopeStack.append(.section)
                continue
            }

            // Component invocation: `<Type>(id: "…") {` with a non-reserved
            // capitalized identifier inside a Section (mdocx-grammar
            // component reconstruction).
            if scopeStack.last == .section,
               let m = match(line, #"^([A-Z][A-Za-z0-9_]*)\(id: "((?:[^"\\]|\\.)*)"\) \{$"#),
               !["Paragraph", "Section", "Table", "TableRow", "TableCell",
                 "Hyperlink", "Bookmark", "WordDocument", "Run"].contains(m[0]) {
                let componentID = unescape(m[1])
                log.append(.beginComponent(type: m[0],
                                           id: ElementID(rawString: componentID)),
                           source: .swift)
                scopeStack.append(.component(id: componentID))
                continue
            }

            if line.hasPrefix("Paragraph") {
                guard scopeStack.last == .section || isComponentScope(scopeStack.last) else {
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column, reason: "Paragraph must appear inside a Section")
                }
                if let m = match(line, #"^Paragraph\(id: "((?:[^"\\]|\\.)*)"\) \{$"#) {
                    paragraph = ParagraphState(paraId: unescape(m[0]), styleId: nil, line: lineNo)
                    scopeStack.append(.paragraph)
                    continue
                }
                if let m = match(line, #"^Paragraph\(id: "((?:[^"\\]|\\.)*)", style: \.([A-Za-z_][A-Za-z0-9_]*)\) \{$"#) {
                    paragraph = ParagraphState(
                        paraId: unescape(m[0]),
                        styleId: WordStyleMap.styleId(forMember: m[1]),
                        line: lineNo)
                    scopeStack.append(.paragraph)
                    continue
                }
                if match(line, #"^Paragraph\(id: "(?:[^"\\]|\\.)*", style: "(?:[^"\\]|\\.)*"\) \{$"#) != nil {
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column,
                        reason: "raw-string style is rejected — style references require a typed WordStyle value (`style: .heading1`)")
                }
                // The line has an `id:`; say what is actually wrong with it
                // (macdoc#324).
                if match(line, #"^Paragraph\(id: "(?:[^"\\]|\\.)*"(?:, style: \.[A-Za-z_][A-Za-z0-9_]*)?\) \{.*\}$"#) != nil {
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column,
                        reason: "the body of a Paragraph cannot share its line: put the content, and the closing `}`, on lines of their own")
                }
                if line.hasPrefix("Paragraph(id: \"") {
                    throw TranscodeError.unsupportedSyntax(
                        line: lineNo, column: column,
                        reason: "unsupported Paragraph form — write `Paragraph(id: \"…\") {` or `Paragraph(id: \"…\", style: .name) {`; no other argument is accepted (canonical subset)")
                }
                throw TranscodeError.unsupportedSyntax(
                    line: lineNo, column: column,
                    reason: "Paragraph requires an explicit `id:` argument (mandatory explicit identifiers)")
            }

            if scopeStack.last == .paragraph, paragraph != nil {
                if let m = match(line, #"^"((?:[^"\\]|\\.)*)"$"#) {
                    paragraph!.parts.append(.text(unescape(m[0])))
                    continue
                }
                // Inline atoms as standalone children (`mdocx-grammar`
                // "Special-character inline atoms"). They become operations at
                // the closing brace, after the paragraph's own: see
                // `operations(for:)`.
                let atomOps: [String: (ElementID) -> Operation] = [
                    "Tab()": { .insertTab(in: $0) },
                    "Break()": { .insertBreak(in: $0) },
                    "NoBreakHyphen()": { .insertNoBreakHyphen(in: $0) },
                ]
                if let makeOp = atomOps[line] {
                    paragraph!.parts.append(.atom(makeOp))
                    continue
                }
                // Slot reference (Phase D task 4.1): a bare identifier that
                // names a declared function parameter resolves to its
                // call-site argument value.
                if match(line, #"^[a-z_][A-Za-z0-9_]*$"#) != nil, slotNames.contains(line) {
                    guard let binding = slotBindings[line] else {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "slot `\(line)` has no call-site argument value")
                    }
                    guard case .text(let value) = binding else {
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "slot `\(line)` is a list; only a `\(SlotForm.raw(.list).spelling)` directive can place it")
                    }
                    if let problem = SlotValue.problem(in: value) {
                        // The script does not say whether this is the document's own text.
                        throw TranscodeError.unsupportedSyntax(
                            line: lineNo, column: column,
                            reason: "slot `\(line)`: \(problem). If the value was not changed, "
                                + "export the script from the original document again")
                    }
                    paragraph!.parts.append(.text(value))
                    paragraph!.slotReferences.append(
                        SlotMention(name: line, line: lineNo, column: column))
                    continue
                }
                throw TranscodeError.unsupportedSyntax(
                    line: lineNo, column: column,
                    reason: "only String literals and inline atoms (Tab()/Break()/NoBreakHyphen()) are accepted in this paragraph body (canonical subset)")
            }

            throw TranscodeError.unsupportedSyntax(
                line: lineNo, column: column,
                reason: "construct outside the canonical .mdocx transcoder grammar: \(line.prefix(60))")
        }

        recordOrigins(line: lines.count)

        guard scopeStack == [.top] else {
            throw TranscodeError.unsupportedSyntax(
                line: lines.count, column: 1, reason: "unterminated block at end of source")
        }

        try checkSuppliedValues(slotValues, names: slotNames, listNames: listNames)
        if let templateLine, let own = origins.first(where: { $0.line != templateLine }) {
            throw TranscodeError.unsupportedSyntax(
                line: own.line, column: 1,
                reason: "the script takes its content from the template on line \(templateLine), so it cannot have operations or paragraphs of its own")
        }

        // Directives, signature and call site must name the same slots
        // (#95) before anything is substituted.
        try checkSlotCorrespondence(parameters: slotParameters,
                                    listNames: listNames,
                                    arguments: callSiteArguments,
                                    directives: slotDirectives,
                                    bodyReferences: slotBodyReferences)
        let overwrites = SlotTextOverwrites(log: log)
        for (paragraph, entryIndex) in contentBlocks {
            guard let first = overwrites.appendIndices(paraId: paragraph.paraId).first,
                  first < entryIndex else { continue }
            throw TranscodeError.unsupportedSyntax(
                line: paragraph.line, column: 1,
                reason: "paragraph id \(ScriptExporter.quote(paragraph.paraId)) is already used on line \(origins[first].line); a paragraph with Tab(), Break() or NoBreakHyphen() needs an id of its own, or its content would replace that of the earlier one")
        }
        try checkBodySlotsSurvive(slotBodyReferences, bindings: slotBindings,
                                  overwrites: overwrites)

        // Op-level slot substitution (task 3.2b): rewrite each slotted
        // paragraph's text-bearing op with its call-site value.
        let opLevelSlots = slotDirectives.filter { $0.form == .opLevel }
        if !opLevelSlots.isEmpty {
            log = try applyOpLevelSlots(log, directives: opLevelSlots,
                                        bindings: slotBindings, overwrites: overwrites)
        }
        // Raw-channel slot substitution (raw-channel-slot-support, #171):
        // run-level surgery on the carried document.xml. A value equal to the
        // paragraph's current text leaves the part untouched (identity
        // shortcut), so an all-default execution stays byte-equal. Guards
        // re-apply at import time and post-surgery well-formedness is
        // verified — failures throw, never silently skip.
        let rawChannelSlots = slotDirectives.compactMap { directive -> RawSlot? in
            guard case .raw(let extent) = directive.form else { return nil }
            return RawSlot(name: directive.name, paraId: directive.paraId, extent: extent)
        }
        if !rawChannelSlots.isEmpty {
            log = try RawChannelSlotSurgery.apply(
                log, rawSlots: rawChannelSlots, bindings: slotBindings)
        }
        return (log, origins)
    }

    // MARK: helpers

    /// The source with LF line ends. CR LF is one `Character` and matches no
    /// "\n", so a script with CR LF line ends read as one line, a comment, and
    /// imported as an empty document. A CR on its own ends a line for the
    /// Swift compiler but not here, so it is refused; the exporter never
    /// writes one.
    private static func withLineFeeds(_ source: String) throws -> String {
        guard source.utf8.contains(0x0D) else { return source }
        var bytes: [UInt8] = []
        bytes.reserveCapacity(source.utf8.count)
        var line = 1, column = 1
        var iterator = source.utf8.makeIterator()
        var next = iterator.next()
        while let byte = next {
            next = iterator.next()
            if byte == 0x0D {
                guard next == 0x0A else {
                    throw TranscodeError.unsupportedSyntax(
                        line: line, column: column,
                        reason: "a carriage return without a line feed; save the script with LF or CR LF line ends")
                }
                continue
            }
            bytes.append(byte)
            if byte == 0x0A {
                line += 1
                column = 1
            } else if byte & 0xC0 != 0x80 {
                column += 1
            }
        }
        return String(decoding: bytes, as: UTF8.self)
    }

    /// Pre-pass over the source collecting `let document = makeDocument(…)`
    /// call-site arguments: `name: "value"` lines between the call open and
    /// its closing `)`. Returns an empty map for non-slotted scripts.
    private static func collectSlotBindings(source: String) -> [String: SlotValue] {
        var bindings: [String: SlotValue] = [:]
        var inCallSite = false
        for rawLine in source.components(separatedBy: "\n") {
            let line = rawLine.trimmingCharacters(in: .whitespaces)
            if line == "let document = makeDocument(" {
                inCallSite = true
                continue
            }
            guard inCallSite else { continue }
            if line == ")" {
                inCallSite = false
                continue
            }
            if let (name, value) = callSiteArgument(in: line) { bindings[name] = value }
        }
        return bindings
    }

    /// Reads `name: "value"` or `name: ["value", …]`, with an optional comma
    /// at the end; nil for any other line. Read by hand rather than with a
    /// regular expression, whose stack a long value exhausts.
    private static func callSiteArgument(in line: String) -> (name: String, value: SlotValue)? {
        guard let name = match(String(line.prefix(while: { $0 != ":" })), #"^([a-z_][A-Za-z0-9_]*)$"#)?[0]
        else { return nil }
        var rest = Substring(line).unicodeScalars.dropFirst(name.unicodeScalars.count)
        func take(_ token: String) -> Bool {
            guard rest.starts(with: token.unicodeScalars) else { return false }
            rest = rest.dropFirst(token.unicodeScalars.count)
            return true
        }
        func skipSpaces() { rest = rest.drop { $0 == " " } }
        func takeLiteral() -> String? {
            guard take("\"") else { return nil }
            var end = rest.startIndex
            while end < rest.endIndex, rest[end] != "\"" {
                if rest[end] == "\\" { end = rest.index(after: end) }
                guard end < rest.endIndex else { return nil }
                end = rest.index(after: end)
            }
            guard end < rest.endIndex else { return nil }
            let text = unescape(String(rest[..<end]))
            rest = rest[rest.index(after: end)...]
            return text
        }

        guard take(": ") else { return nil }
        let value: SlotValue
        if take("[") {
            var items: [String] = []
            skipSpaces()
            if !take("]") {
                repeat {
                    skipSpaces()
                    guard let item = takeLiteral() else { return nil }
                    items.append(item)
                    skipSpaces()
                } while take(",")
                guard take("]") else { return nil }
            }
            value = .list(items)
        } else {
            guard let text = takeLiteral() else { return nil }
            value = .text(text)
        }
        _ = take(",")
        return rest.isEmpty ? (name, value) : nil
    }

    /// Refuses a supplied value for a slot that the script does not declare,
    /// or declares with the other type (macdoc#328).
    private static func checkSuppliedValues(_ values: [String: SlotValue], names: Set<String>,
                                            listNames: Set<String>) throws {
        let unknown = Set(values.keys).subtracting(names)
        guard unknown.isEmpty else {
            throw ScriptPipelineError.unknownSlotNames(unknown.sorted())
        }
        for name in values.keys.sorted() where values[name]?.isList != listNames.contains(name) {
            throw ScriptPipelineError.wrongSlotValueType(name: name, expectsList: listNames.contains(name))
        }
    }

    /// A name written in the `makeDocument` signature or at the call site.
    private struct SlotMention {
        var name: String
        var line: Int
        var column: Int
    }

    /// A `Paragraph` body line that refers to a slot, and the log entry that
    /// carries the paragraph's text.
    private struct SlotBodyReference {
        var slot: SlotMention
        var paraId: String
        var entryIndex: Int
    }

    /// The slot directives, `// @<keyword> <name> <paraId>`:
    /// - `slot` (task 3.2b): the paragraph's text-bearing operation
    /// - `slot-raw` (raw-channel-slot-support, #171): a paragraph of the
    ///   carried document.xml
    /// - `slot-raw-after`, with a quoted label at the end (macdoc#326): what
    ///   follows the label in such a paragraph
    /// - `slot-raw-list` (macdoc#327): such a paragraph, then one more per
    ///   further element
    enum SlotForm: Equatable {
        case opLevel
        case raw(RawSlot.Extent)

        static let keywords: Set<String> = ["slot", "slot-raw", "slot-raw-after", "slot-raw-list"]

        var keyword: String {
            switch self {
            case .opLevel: return "slot"
            case .raw(.paragraph): return "slot-raw"
            case .raw(.after): return "slot-raw-after"
            case .raw(.list): return "slot-raw-list"
            }
        }

        var spelling: String { "// @\(keyword)" }
    }

    /// Every keyword that `// @` may start.
    private static let reservedKeywords = ["op", "slot", "slot-raw", "slot-raw-after", "slot-raw-list", "template"]

    private struct SlotDirective {
        var form: SlotForm
        var name: String
        var paraId: String
        /// 1-based script line.
        var line: Int

        var spelling: String { form.spelling }
    }

    /// Splits a trimmed `// @<keyword> <rest>` line; nil for any other line.
    /// The keyword runs to the first space or tab.
    private static func directive(in line: String) -> (keyword: Substring, rest: Substring)? {
        guard line.hasPrefix("// @") else { return nil }
        let body = line.dropFirst("// @".count)
        let keyword = body.prefix { $0 != " " && $0 != "\t" }
        return (keyword, body.dropFirst(keyword.count))
    }

    /// The keyword when a `//` comment starts with a directive but not behind the exact `// @` prefix (`//@op`, `//  @op`);
    /// nil for any other line. Such a line is a mistyped directive, not prose
    /// (#95). `///` documentation comments are left alone.
    private static func misspelledDirectiveKeyword(in line: String) -> String? {
        guard line.hasPrefix("//"), let m = match(line, #"^//[ \t]*@([A-Za-z0-9_-]+)"#),
              reservedKeywords.contains(m[0]) else { return nil }
        return m[0]
    }

    /// What a slot directive says after its keyword, or nil when it is not of
    /// that keyword's shape. `// @slot` keeps everything after the name as the
    /// paraId, as it always has; the others take exactly their tokens.
    private static func slotDirective(
        keyword: Substring, rest: Substring
    ) -> (form: SlotForm, name: String, paraId: String)? {
        let tokens = rest.split(separator: " ", maxSplits: keyword == "slot" ? 1 : 2,
                                omittingEmptySubsequences: true)
        guard tokens.count >= 2 else { return nil }
        let (name, paraId) = (String(tokens[0]), String(tokens[1]))
        switch (keyword, tokens.count) {
        case ("slot", 2): return (.opLevel, name, paraId)
        case ("slot-raw", 2): return (.raw(.paragraph), name, paraId)
        case ("slot-raw-list", 2): return (.raw(.list), name, paraId)
        case ("slot-raw-after", 3):
            guard let label = match(String(tokens[2]), #"^"((?:[^"\\]|\\.)*)"$"#) else { return nil }
            return (.raw(.after(unescape(label[0]))), name, paraId)
        default: return nil
        }
    }

    /// The directive line binding slot `name` to paragraph `paraId`.
    static func slotDirectiveLine(form: SlotForm, name: String, paraId: String) -> String {
        var line = "\(form.spelling) \(name) \(paraId)"
        if case .raw(.after(let label)) = form { line += " \(ScriptExporter.quote(label))" }
        return line
    }

    /// Whether the importer reads `slotDirectiveLine` back as the same
    /// directive, and the line stays one comment line.
    static func slotDirectiveReadsBack(form: SlotForm, name: String, paraId: String) -> Bool {
        let written = slotDirectiveLine(form: form, name: name, paraId: paraId)
        guard isOneCommentLine(written),
              let (keyword, rest) = directive(in: written.trimmingCharacters(in: .whitespaces)),
              let read = slotDirective(keyword: keyword, rest: rest)
        else { return false }
        return read.form == form && read.name == name && read.paraId == paraId
    }

    /// Swift ends a `//` comment at a carriage return as well as at a line
    /// feed, so what follows either would be code when the script is compiled.
    /// Every line break (U+2028 and U+2029 too) and control character is
    /// refused.
    private static func isOneCommentLine(_ line: String) -> Bool {
        !line.unicodeScalars.contains {
            CharacterSet.newlines.contains($0) || $0.properties.generalCategory == .control
        }
    }

    /// The path and digest of a `// @template` line's text after its keyword
    /// (macdoc#329). The path may contain spaces, so the digest is taken from
    /// the end. An absolute path, and one with a `..` step, is refused: a
    /// script and its template move together, and a script's text must not be
    /// able to name a file outside the folder it is in.
    private static func template(in rest: Substring) -> (path: String, sha256: String)? {
        guard let m = match(String(rest), #"^ (\S|\S.*\S) sha256=([0-9a-f]{64})$"#),
              !m[0].hasPrefix("/"),
              !m[0].split(separator: "/").contains("..") else { return nil }
        return (m[0], m[1])
    }

    static func templateDirectiveLine(path: String, sha256: String) -> String {
        "// @template \(path) sha256=\(sha256)"
    }

    /// Whether the importer reads a `// @template` line back as this path.
    static func templateDirectiveReadsBack(path: String, line: String) -> Bool {
        guard isOneCommentLine(line), let (_, rest) = directive(in: line) else { return false }
        return template(in: rest)?.path == path
    }

    /// Pre-pass collecting the slot directives, in source order. A directive that cannot be read THROWS, as does a second
    /// directive for the same paragraph (#95; for `// @slot-raw`, verify round
    /// 2, N1): a mangled or shadowed directive would otherwise leave its
    /// makeDocument parameter unconsumed and render an unfilled document
    /// byte-equal to a correct all-default run. One slot name on several
    /// directives is fine: every paragraph named takes the same value.
    private static func collectSlotDirectives(source: String) throws -> [SlotDirective] {
        var directives: [SlotDirective] = []
        for (idx, rawLine) in source.components(separatedBy: "\n").enumerated() {
            let line = rawLine.trimmingCharacters(in: .whitespaces)
            guard let (keyword, rest) = directive(in: line),
                  SlotForm.keywords.contains(String(keyword)) else { continue }
            guard let (form, name, paraId) = slotDirective(keyword: keyword, rest: rest) else {
                let label = keyword == "slot-raw-after" ? " \"<label>\"" : ""
                throw TranscodeError.unsupportedSyntax(
                    line: idx + 1, column: 1,
                    reason: "malformed // @\(keyword) directive (expected `// @\(keyword) <name> <paraId>\(label)`): \(line.prefix(60))")
            }
            let found = SlotDirective(form: form, name: name, paraId: paraId, line: idx + 1)
            if let earlier = directives.first(where: { $0.paraId == found.paraId }) {
                throw TranscodeError.unsupportedSyntax(
                    line: found.line, column: 1,
                    reason: "paragraph \(found.paraId) is already bound to slot `\(earlier.name)` by the \(earlier.spelling) directive on line \(earlier.line)")
            }
            // One slot name on several directives is allowed: each names its
            // own paragraph and all of them take the same call-site value, as
            // they did before #95.
            directives.append(found)
        }
        return directives
    }

    /// The slot names of a slotted script must agree in all three places
    /// they are written (#95): every directive names a `makeDocument`
    /// parameter, every call-site argument names one, and every parameter has
    /// a call-site argument and something that consumes it — a slot directive,
    /// or a `Paragraph` body that refers to it.
    /// Anything else used to import "successfully" with the slot not applied.
    /// For the same reason a paragraph takes its slot from its body or from a
    /// directive, never both: the directive would replace the body's value.
    private static func checkSlotCorrespondence(
        parameters: [SlotMention],
        listNames: Set<String>,
        arguments: [SlotMention],
        directives: [SlotDirective],
        bodyReferences: [SlotBodyReference]
    ) throws {
        let declared = Set(parameters.map(\.name))
        for directive in directives where !declared.contains(directive.name) {
            throw TranscodeError.unsupportedSyntax(
                line: directive.line, column: 1,
                reason: "\(directive.spelling) directive names slot `\(directive.name)`, which is not a makeDocument parameter")
        }
        for directive in directives
            where (directive.form == .raw(.list)) != listNames.contains(directive.name) {
            throw TranscodeError.unsupportedSyntax(
                line: directive.line, column: 1,
                reason: "\(directive.spelling) directive names slot `\(directive.name)`, which makeDocument declares as `\(listNames.contains(directive.name) ? "[String]" : "String")`")
        }
        for directive in directives {
            if let reference = bodyReferences.first(where: { $0.paraId == directive.paraId }) {
                throw TranscodeError.unsupportedSyntax(
                    line: directive.line, column: 1,
                    reason: "paragraph \(directive.paraId) already takes slot `\(reference.slot.name)` in its body on line \(reference.slot.line); a \(directive.spelling) directive would replace that value")
            }
        }
        for argument in arguments where !declared.contains(argument.name) {
            throw TranscodeError.unsupportedSyntax(
                line: argument.line, column: argument.column,
                reason: "call-site argument `\(argument.name)` matches no makeDocument parameter")
        }
        let supplied = Set(arguments.map(\.name))
        let consumed = Set(bodyReferences.map(\.slot.name)).union(directives.map(\.name))
        for parameter in parameters {
            guard supplied.contains(parameter.name) else {
                throw TranscodeError.unsupportedSyntax(
                    line: parameter.line, column: parameter.column,
                    reason: "makeDocument parameter `\(parameter.name)` has no call-site argument")
            }
            guard consumed.contains(parameter.name) else {
                throw TranscodeError.unsupportedSyntax(
                    line: parameter.line, column: parameter.column,
                    reason: "makeDocument parameter `\(parameter.name)` is not bound: no `// @slot` or `// @slot-raw…` directive names it and no Paragraph body refers to it")
            }
        }
    }

    /// A slot value written in a `Paragraph` body must still be there at the
    /// end of the script (#95). An empty value loses nothing, and is what
    /// exporters up to 3.22.0 wrote for a paragraph whose text is in a later
    /// `setRuns`; those scripts keep importing as long as the slot is left
    /// alone.
    private static func checkBodySlotsSurvive(
        _ references: [SlotBodyReference],
        bindings: [String: SlotValue],
        overwrites: SlotTextOverwrites
    ) throws {
        for reference in references where bindings[reference.slot.name] != .text("") {
            guard let later = overwrites.first(after: reference.entryIndex,
                                               paraId: reference.paraId) else { continue }
            throw TranscodeError.unsupportedSyntax(
                line: reference.slot.line, column: reference.slot.column,
                reason: "the value of slot `\(reference.slot.name)` would be lost: a later `\(later.opType)` operation replaces the content of paragraph \(reference.paraId). Bind a paragraph whose text is in `setRuns` with `// @slot \(reference.slot.name) \(reference.paraId)`, or export the script again")
        }
    }

    /// Rewrites each op-level-slotted paragraph's text-bearing op with its
    /// call-site value. The substitution target mirrors the exporter's choice
    /// (`ScriptExporter.opLevelSlotDefault`): the paragraph's non-empty
    /// `setRuns` text if present, otherwise its non-empty appendParagraph text.
    /// A default binding leaves setRuns byte-for-byte unchanged. A changed
    /// binding keeps every run and formatting field, puts the new text into the
    /// first non-whitespace run, and clears text from the remaining runs.
    ///
    /// A directive whose paragraph has no such op in the script THROWS (#95):
    /// it used to leave the log as it was, so the slot was silently not
    /// applied. So does a changed value that a later op would replace.
    private static func applyOpLevelSlots(
        _ log: OperationLog,
        directives: [SlotDirective],
        bindings: [String: SlotValue],
        overwrites: SlotTextOverwrites
    ) throws -> OperationLog {
        let opSlots = directives.reduce(into: [String: String]()) { $0[$1.paraId] = $1.name }
        func requireWritable(_ value: String, paraId: String) throws {
            guard let problem = SlotValue.problem(in: value),
                  let directive = directives.first(where: { $0.paraId == paraId }) else { return }
            throw TranscodeError.unsupportedSyntax(
                line: directive.line, column: 1,
                reason: "slot `\(directive.name)`: \(problem)")
        }
        func requireNotOverwritten(_ paraId: String, after index: Int) throws {
            guard let later = overwrites.first(after: index, paraId: paraId),
                  let directive = directives.first(where: { $0.paraId == paraId }) else { return }
            throw TranscodeError.unsupportedSyntax(
                line: directive.line, column: 1,
                reason: "the value of slot `\(directive.name)` would be lost: a later `\(later.opType)` operation replaces the content of paragraph \(paraId)")
        }
        // A paraId on several paragraphs would take the value in all of them.
        for directive in directives {
            let count = overwrites.appendIndices(paraId: directive.paraId).count
            guard count <= 1 else {
                throw TranscodeError.unsupportedSyntax(
                    line: directive.line, column: 1,
                    reason: "// @slot directive binds slot `\(directive.name)` to paragraph id \(directive.paraId), which \(count) paragraphs carry — refusing to guess")
            }
        }
        // paraIds whose text-bearing op took its binding.
        var applied: Set<String> = []
        // The one entry that takes each designated paragraph's value: setRuns
        // is a sequential overwrite operation, so its last occurrence, else
        // the appendParagraph. Earlier and undone history is replayed verbatim
        // and must never be rewritten by a slot binding.
        let targetIndex = opSlots.keys.reduce(into: [String: Int]()) {
            $0[$1] = overwrites.lastSetRuns(paraId: $1) ?? overwrites.appendIndices(paraId: $1).first
        }
        var rebuilt = OperationLog()
        for (index, entry) in log.entries.enumerated() {
            var op = entry.op
            switch op {
            case .setRuns(let target, let runs):
                if let pid = paraId(fromTarget: target), let name = opSlots[pid],
                   targetIndex[pid] == index, !runs.isEmpty,
                   case .text(let value)? = bindings[name] {
                    applied.insert(pid)
                    let original = runs.map(\.text).joined()
                    if !SlotValue.isSame(value, original) {
                        try requireWritable(value, paraId: pid)
                        try requireNotOverwritten(pid, after: index)
                        // Carrier-run heuristic: the new text goes into the
                        // first run whose text is not all (Unicode) whitespace,
                        // falling back to the first non-empty run, then the
                        // first run. Every other run is kept but blanked, so
                        // the substituted text takes the carrier's formatting.
                        // Limit: a binding is plain text, so the caller has no
                        // way to pick a different run or keep mixed formatting.
                        let carrier = runs.firstIndex {
                            !$0.text.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty
                        } ?? runs.firstIndex { !$0.text.isEmpty } ?? runs.startIndex
                        var replaced = runs
                        for runIndex in replaced.indices { replaced[runIndex].text = "" }
                        replaced[carrier].text = value
                        if value.first.map(isXMLWhitespace) == true
                            || value.last.map(isXMLWhitespace) == true {
                            replaced[carrier].preserveSpace = true
                        }
                        op = .setRuns(target: target, runs: replaced)
                    }
                }
            case .appendParagraph(let container, let payload):
                if container == nil, let pid = payload.paraId, let name = opSlots[pid],
                   targetIndex[pid] == index, case .text(let value)? = bindings[name] {
                    applied.insert(pid)
                    if !SlotValue.isSame(value, payload.text) {
                        try requireWritable(value, paraId: pid)
                        try requireNotOverwritten(pid, after: index)
                    }
                    var p = payload
                    p.text = value
                    op = .appendParagraph(in: nil, paragraph: p)
                }
            default:
                break
            }
            rebuilt.append(op, source: entry.source,
                           opID: entry.opID, at: entry.timestamp)
        }
        for directive in directives where !applied.contains(directive.paraId) {
            throw TranscodeError.unsupportedSyntax(
                line: directive.line, column: 1,
                reason: "// @slot directive binds slot `\(directive.name)` to paragraph \(directive.paraId), but the script has no text to substitute for it (needs a top-level appendParagraph with that paraId, or a setRuns on it that has runs)")
        }
        return rebuilt
    }

    /// Extracts the paraId from a `w14:paraId=<id>` op target, or nil.
    private static func paraId(fromTarget target: ElementID) -> String? {
        let prefix = "w14:paraId="
        guard target.raw.hasPrefix(prefix) else { return nil }
        return String(target.raw.dropFirst(prefix.count))
    }

    /// XML's whitespace-only characters; boundary occurrences require
    /// `xml:space="preserve"` on `<w:t>` to survive consumers faithfully.
    /// Checked per Unicode scalar, not by Character equality: Swift treats
    /// CRLF as a single Character, which equals neither "\r" nor "\n".
    private static func isXMLWhitespace(_ character: Character) -> Bool {
        character.unicodeScalars.allSatisfy { scalar in
            switch scalar.value {
            case 0x20, 0x09, 0x0A, 0x0D: true
            default: false
            }
        }
    }

    /// `scriptOpID` is the line's own `op_id` as written, nil without one.
    private static func decodeRawOp(
        json: String, line: Int
    ) throws -> (entry: LogEntry, scriptOpID: String?) {
        guard let data = json.data(using: .utf8),
              let obj = (try? JSONSerialization.jsonObject(with: data)) as? [String: Any],
              let opType = obj["op_type"] as? String else {
            throw TranscodeError.malformedRawOp(line: line, reason: "raw op line is not a JSON object with op_type")
        }
        let source = OpSource(rawValue: (obj["source"] as? String) ?? "swift") ?? .swift
        do {
            let op = try JSONLLineCoder.decodeOp(opType: opType, fullObject: obj, lineIndex: line)
            let opID: UUID
            if let rawID = obj["op_id"] as? String {
                guard let parsed = UUID(uuidString: rawID) else {
                    throw TranscodeError.malformedRawOp(
                        line: line, reason: "op_id is not a UUID")
                }
                opID = parsed
            } else {
                opID = UUID()
            }
            let timestamp: Date
            if let rawTimestamp = obj["ts"] as? String {
                guard let parsed = JSONLLineCoder.parseISO8601(rawTimestamp) else {
                    throw TranscodeError.malformedRawOp(
                        line: line, reason: "ts is not ISO-8601")
                }
                timestamp = parsed
            } else {
                timestamp = Date()
            }
            return (LogEntry(opID: opID, op: op, source: source, timestamp: timestamp),
                    obj["op_id"] as? String)
        } catch {
            if let transcode = error as? TranscodeError { throw transcode }
            throw TranscodeError.malformedRawOp(line: line, reason: "cannot decode op '\(opType)': \(error)")
        }
    }

    private static func isComponentScope(_ scope: Scope?) -> Bool {
        if case .component = scope { return true }
        return false
    }

    /// First-match capture groups (regex anchored by caller's pattern).
    private static func match(_ s: String, _ pattern: String) -> [String]? {
        guard let re = try? NSRegularExpression(pattern: pattern) else { return nil }
        let range = NSRange(s.startIndex..., in: s)
        guard let m = re.firstMatch(in: s, range: range) else { return nil }
        // By UTF-16 offset: a group that starts with a combining mark does not
        // start on a Character of `s`, and has no `Range<String.Index>` (#285).
        var groups: [String] = []
        for i in 1..<m.numberOfRanges {
            guard m.range(at: i).location != NSNotFound else { return nil }
            groups.append((s as NSString).substring(with: m.range(at: i)))
        }
        return groups
    }

    /// Reads by Unicode scalar, as `ScriptExporter.quote` writes: an escape
    /// next to a combining mark or a joiner is part of one Character with it
    /// (#285).
    private static func unescape(_ s: String) -> String {
        var out = String.UnicodeScalarView()
        var iterator = s.unicodeScalars.makeIterator()
        while let scalar = iterator.next() {
            if scalar == "\\", let next = iterator.next() {
                switch next {
                case "n": out.append("\n")
                case "r": out.append("\r")
                case "t": out.append("\t")
                default: out.append(next)   // \" \\ and anything else literal
                }
            } else {
                out.append(scalar)
            }
        }
        return String(out)
    }
}
