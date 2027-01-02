import Foundation

/// One `<Relationship>` row from `word/_rels/document.xml.rels`.
internal struct RelationshipDescriptor: Equatable {
    /// Relationship id, e.g., `"rId10"`. MUST match `^rId[0-9]+$` per OOXML.
    let id: String
    /// Type URL, e.g., `"http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"`.
    /// Decoded (PsychQuant/ooxml-swift#148) — used for comparison, e.g.
    /// `typedManagedTypes.contains(rel.type)`; never re-serialized directly
    /// when `verbatimAttributesXML` is set (see below).
    let type: String
    /// Target path relative to the rels file, e.g., `"header1.xml"`,
    /// `"theme/theme1.xml"`, `"media/image1.png"`, `"https://example.com"`.
    /// Decoded, same caveat as `type`.
    let target: String
    /// `"External"` for hyperlinks pointing outside the package, otherwise `nil`.
    /// Decoded, same caveat as `type`.
    let targetMode: String?
    /// The exact attribute text (`Id="…" Type="…" Target="…" …`) this row
    /// had in the ORIGINAL rels file — nil for a descriptor the typed model
    /// authored fresh. When present, `serialize()` emits it byte-for-byte
    /// instead of re-escaping `type`/`target`/`targetMode`.
    ///
    /// PsychQuant/ooxml-swift#148: `type`/`target`/`targetMode` above are
    /// decoded once (the same "decode only for comparison" principle #142
    /// established for `Id`) precisely so `serialize()` does NOT have to
    /// escape already-escaped source text — that double escape is #148's
    /// bug (`Target="a&#47;&#62;b.xml"` gained one more `&amp;` layer on
    /// every save). Preserved (unmanaged-type) rows carry the original
    /// spelling through here verbatim; rows the typed model builds fresh
    /// leave this nil and go through the ordinary escape path below.
    let verbatimAttributesXML: String?

    init(id: String, type: String, target: String, targetMode: String?, verbatimAttributesXML: String? = nil) {
        self.id = id
        self.type = type
        self.target = target
        self.targetMode = targetMode
        self.verbatimAttributesXML = verbatimAttributesXML
    }
}

/// Merges typed-model relationships with preserved original relationships from
/// `archiveTempDir`'s `word/_rels/document.xml.rels` so unknown relationship
/// types (theme / webSettings / people / customXml / commentsExtensible /
/// commentsIds) survive round-trip — even when a legitimate edit (e.g.,
/// `addHeader`) triggers a rels rewrite.
///
/// **Algorithm**:
/// 1. Parse original rels into ordered list.
/// 2. For each original rel:
///    - If `rel.type ∈ typedManagedTypes` AND typed model still claims `rel.id`
///      → emit (typed model authoritative on target; ID preserved).
///    - If `rel.type ∈ typedManagedTypes` AND typed model dropped `rel.id`
///      → drop (deletion), unless the caller says that the typed model never
///      listed it (`keepsUnclaimed`).
///    - If `rel.type ∉ typedManagedTypes` → preserve verbatim (theme/webSettings/etc.).
/// 3. For each typed-model rel whose ID is NOT in original → append as new.
///
/// Exception to "emit the typed rel" in step 2 (PsychQuant/ooxml-swift#246):
/// for a type in `targetOnlyTypes` the original row is emitted verbatim while
/// the typed model still names the same target for it.
///
/// Added in v0.13.1 (closes che-word-mcp#35).
internal struct RelationshipsOverlay {

    private let originalRels: [RelationshipDescriptor]

    init(originalRelsXML: String) {
        self.originalRels = Self.parseRels(originalRelsXML)
    }

    /// Compute the merged `word/_rels/document.xml.rels` body.
    ///
    /// - Parameters:
    ///   - typedRels: rels the writer wants to emit, derived from the typed
    ///     model's current state (headers/footers/images/etc.).
    ///   - typedManagedTypes: relationship type URLs the typed model owns. An
    ///     original rel matching this set BUT not in `typedRels` is interpreted
    ///     as a deletion (e.g., `delete_header` removed this rel).
    ///   - targetOnlyTypes: managed types of which the typed model carries the
    ///     id and the target and nothing else (hyperlinks: a
    ///     `HyperlinkReference` is an id and a URL). While the typed rel still
    ///     names the same target as the original row, the original row is
    ///     emitted verbatim — its own `TargetMode` (or the absence of one),
    ///     attribute order and escaping — instead of a row rebuilt from the
    ///     typed model, which would have to invent everything but the target
    ///     (PsychQuant/ooxml-swift#246). Once the target differs, the typed
    ///     rel is emitted as for any other managed type.
    ///   - keepsUnclaimed: asked for an original rel of a managed type that
    ///     `typedRels` does not claim. True keeps the row verbatim: the typed
    ///     model never listed it, so its absence is not a deletion
    ///     (PsychQuant/ooxml-swift#201, #203).
    /// - Returns: Complete XML document for `word/_rels/document.xml.rels`.
    func merge(
        typedRels: [RelationshipDescriptor],
        typedManagedTypes: Set<String>,
        targetOnlyTypes: Set<String> = [],
        keepsUnclaimed: (RelationshipDescriptor) -> Bool = { _ in false }
    ) -> String {
        var merged: [RelationshipDescriptor] = []
        // First-wins, never `Dictionary(uniqueKeysWithValues:)` (#139): that
        // initializer traps on a duplicate key, and relationship ids come from
        // a file on disk — a package declaring `rId5` twice (or `rId5` and
        // `rId&#53;`, which the reader decodes to the same id) must not be able
        // to terminate the process. Duplicates are refused with a named error
        // in `DocxWriter.writeDocumentRelationships` before this runs, so the merged
        // output below is never actually written for such a document; this
        // loop only guarantees that the library itself cannot trap.
        var typedById: [String: RelationshipDescriptor] = [:]
        for rel in typedRels where typedById[rel.id] == nil { typedById[rel.id] = rel }
        var emittedIds = Set<String>()

        // Pass 1: walk original rels in order. Preserve unknown types verbatim;
        // re-emit managed types only if typed model still has them.
        for rel in originalRels {
            if typedManagedTypes.contains(rel.type) {
                if let typed = typedById[rel.id] {
                    // #246: both sides are decoded, so this compares targets,
                    // not spellings; `rel` then goes out through its
                    // `verbatimAttributesXML`, exactly like an unmanaged row.
                    let untouched = targetOnlyTypes.contains(rel.type)
                        && typed.type == rel.type && typed.target == rel.target
                    merged.append(untouched ? rel : typed)
                    emittedIds.insert(rel.id)
                } else if keepsUnclaimed(rel) {
                    merged.append(rel)
                    emittedIds.insert(rel.id)
                }
                // Otherwise the typed model deleted this managed rel — drop.
            } else {
                merged.append(rel)
                emittedIds.insert(rel.id)
            }
        }

        // Pass 2: append typed rels not already emitted (newly added parts).
        // `insert` rather than `contains` so a typed id that appears twice is
        // emitted once here too — first-wins on both passes (#139).
        for rel in typedRels where emittedIds.insert(rel.id).inserted {
            merged.append(rel)
        }

        return Self.serialize(merged)
    }

    /// The ids the merge will index by — the regex-parsed RAW attribute text,
    /// in order. Exposed so `DocxWriter` can refuse a package whose raw ids
    /// differ from what the reader decodes (#139 / #142).
    static func rawIds(inRelsXML xml: String) -> [String] {
        parseRels(xml).map(\.id)
    }

    // MARK: - Parsing

    private static func parseRels(_ xml: String) -> [RelationshipDescriptor] {
        var result: [RelationshipDescriptor] = []
        // Match `<Relationship ... />` (self-closing) — the only standard form
        // for rels files. `[^>]*?` matches lazily so the trailing `/` is not
        // captured into the attrs group; we deliberately do NOT exclude `/`
        // because Type URLs like "http://schemas..." contain forward slashes.
        // The element name ends at whitespace, `/` or `>` — `<Relationship-2` is
        // another element, exactly as the diagnosis regex in DocxWriter and the
        // XML parser see it (verify R8 logic NEW-L3: `\b` matched before `-`).
        let pattern = #"<Relationship(?=[\s/>])([^>]*?)/>"#
        guard let regex = try? NSRegularExpression(pattern: pattern) else { return result }
        let nsString = xml as NSString
        for match in regex.matches(in: xml, range: NSRange(location: 0, length: nsString.length))
        where match.numberOfRanges >= 2 {
            let attrs = nsString.substring(with: match.range(at: 1))
            guard let id = attribute(attrs, name: "Id"),
                  let rawType = attribute(attrs, name: "Type"),
                  let rawTarget = attribute(attrs, name: "Target"),
                  !isPresentButUnreadable(attrs, name: "TargetMode")     // optional, so the id gate cannot see it (verify R10 DA N-DA10-1)
            else { continue }
            let rawTargetMode = attribute(attrs, name: "TargetMode")
            // #148: decode Type/Target/TargetMode once here — the same
            // "decode for comparison" principle #142 applied to `Id` — so
            // `typedManagedTypes.contains(rel.type)` compares semantics, not
            // spellings. `verbatimAttributesXML` (the untouched captured
            // text) is what actually reaches `serialize()` for a preserved
            // row, so this decode never risks re-escaping already-escaped
            // source text (`id` itself is deliberately left as the raw
            // spelling — `rawIds(inRelsXML:)` below depends on comparing
            // that raw view against the XML parser's decoded view).
            let type = DocxWriter.decodedAttributeValue(rawType) ?? rawType
            let target = DocxWriter.decodedAttributeValue(rawTarget) ?? rawTarget
            let targetMode = rawTargetMode.flatMap { DocxWriter.decodedAttributeValue($0) ?? $0 }
            result.append(RelationshipDescriptor(
                id: id, type: type, target: target, targetMode: targetMode,
                verbatimAttributesXML: attrs
            ))
        }
        return result
    }

    /// The value of the attribute called `name` in a start tag's attribute
    /// text, read the way the merge has always read it: only the exact
    /// `Name="value"` form is readable. The text is walked attribute by
    /// attribute, so every OTHER attribute's value is skipped whole, whatever
    /// it contains — `Target='x Id="HIJACK"'` is a Target, not an Id (verify R8
    /// requirements N-R8-2; the diagnosis in `DocxWriter` skips values the
    /// same way, so the two scans define "the Id" identically). A `Name='v'`
    /// or `Name = "v"` occurrence is present but unreadable: nil. For `Id` /
    /// `Type` / `Target` the tag is then skipped and the merge refuses the
    /// package instead of reading a neighbour (#142); the optional
    /// `TargetMode` is checked with `isPresentButUnreadable` so an unreadable
    /// one is refused too, not read as absent (verify R10 DA N-DA10-1).
    /// `xmlns:Id` / `data-Id` are other names and never match.
    static func attribute(_ attrs: String, name: String) -> String? {
        guard let tokens = tokenize(attrs) else { return nil }              // an unterminated value: the tag text is cut, nothing in it is trusted
        guard let token = tokens.first(where: { $0.name == name }) else { return nil }
        return token.readable ? token.value : nil
    }

    /// Whether `name` occurs in the tag text in a form the text scan cannot
    /// read. `attribute(_:name:)` answers nil for both "absent" and
    /// "unreadable"; for an optional attribute the difference is the whole
    /// point — an unreadable `TargetMode` was read as absent, and one legal
    /// edit silently turned an external link into an internal part path
    /// (verify R10 DA N-DA10-1). A cut tag counts as unreadable.
    static func isPresentButUnreadable(_ attrs: String, name: String) -> Bool {
        guard let tokens = tokenize(attrs) else { return true }
        return tokens.contains { $0.name == name && !$0.readable }
    }


    /// One attribute of a start tag as the text scan sees it: `readable` only
    /// for the exact `Name="value"` form. Returns nil when a value has no
    /// closing quote — the tag regex is lazy up to `/>`, so a `/>` inside a
    /// value cuts the attribute text mid-value, and a tokenizer that returned
    /// the prefix let the merge write a truncated Target and drop TargetMode
    /// (verify R9 logic / requirements N-R9-1: three R8 refusals had become
    /// silent corruption). Nil → the tag is skipped → the merge refuses.
    struct AttributeToken: Equatable { var name: String; var value: String; var readable: Bool }

    /// The attributes the merge reads. An unreadable one of THESE skips the tag
    /// (and the id gate then refuses the package); any other attribute being
    /// unreadable changes nothing (verify R11 DA N-DA11-3).
    static let gatedAttributeNames: Set<String> = ["Id", "Type", "Target", "TargetMode"]
    static func tokenize(_ attrs: String) -> [AttributeToken]? {
        var tokens: [AttributeToken] = []
        var i = attrs.startIndex
        while i < attrs.endIndex {
            while i < attrs.endIndex, attrs[i].isWhitespace { i = attrs.index(after: i) }
            guard i < attrs.endIndex else { break }
            let nameStart = i
            while i < attrs.endIndex, !attrs[i].isWhitespace, attrs[i] != "=" { i = attrs.index(after: i) }
            let attrName = String(attrs[nameStart..<i])
            if attrName.isEmpty { i = attrs.index(after: i); continue }          // a stray character; keep walking
            var readable = false
            if i < attrs.endIndex, attrs[i] == "=" {
                let afterEquals = attrs.index(after: i)
                readable = afterEquals < attrs.endIndex && attrs[afterEquals] == "\""
            }
            while i < attrs.endIndex, attrs[i].isWhitespace { i = attrs.index(after: i) }
            guard i < attrs.endIndex, attrs[i] == "=" else { tokens.append(AttributeToken(name: attrName, value: "", readable: false)); continue }
            i = attrs.index(after: i)
            while i < attrs.endIndex, attrs[i].isWhitespace { i = attrs.index(after: i) }
            guard i < attrs.endIndex, attrs[i] == "\"" || attrs[i] == "'" else { tokens.append(AttributeToken(name: attrName, value: "", readable: false)); continue }
            let quote = attrs[i]; i = attrs.index(after: i)
            let valueStart = i
            while i < attrs.endIndex, attrs[i] != quote { i = attrs.index(after: i) }
            guard i < attrs.endIndex else { return nil }                        // no closing quote: cut mid-value
            tokens.append(AttributeToken(name: attrName, value: String(attrs[valueStart..<i]), readable: readable))
            i = attrs.index(after: i)
        }
        return tokens
    }

    // MARK: - Serialization

    private static func serialize(_ rels: [RelationshipDescriptor]) -> String {
        var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        xml += "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        for rel in rels {
            if let verbatim = rel.verbatimAttributesXML {
                // #148: reproduce the original row's exact bytes. `type`/
                // `target`/`targetMode` on this descriptor are DECODED (for
                // comparison elsewhere) — escaping them again here would
                // re-escape text that is already escaped in the source file,
                // corrupting it a little more on every save.
                xml += "<Relationship \(verbatim)/>"
            } else {
                xml += "<Relationship Id=\"\(escape(rel.id))\""
                xml += " Type=\"\(escape(rel.type))\""
                xml += " Target=\"\(escape(rel.target))\""
                if let mode = rel.targetMode {
                    xml += " TargetMode=\"\(escape(mode))\""
                }
                xml += "/>"
            }
        }
        xml += "</Relationships>"
        return xml
    }

    /// PsychQuant/ooxml-swift#165 追蹤（R2 review finding F2）：委派給已修好
    /// \n/\r/\t 跳脫（且多帶 `'`）的共用函式——`Id`／`Type`／`Target`／
    /// `TargetMode` 都是屬性值。
    private static func escape(_ s: String) -> String {
        return escapeXMLAttribute(s)
    }
}
