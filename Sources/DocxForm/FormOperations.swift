// FormOperations.swift — the string-level operations of `macdoc word form
// apply` (macdoc#249, change docx-form-normalization).
//
// Each operation checks its own preconditions against the current part, so a
// precondition that only becomes false after an earlier step still fails
// loudly instead of editing the wrong element.

import Foundation

enum FormOperations {
    /// Children of a run that leave it empty (closed list; see the spec).
    /// Anything else inside a run — text, a tab, a drawing, a field character,
    /// a deleted-text record — is content.
    static let emptyRunChildren: Set<String> = ["w:rPr", "w:lastRenderedPageBreak"]

    /// Revision markers of a paragraph-mark `w:rPr`; copies must not carry them.
    static let revisionMarks: Set<String> = ["w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange"]

    // MARK: Lookup

    static func locate(_ id: String, in index: XMLTagIndex) throws -> Int {
        switch FormLocator.paragraph(withId: id, in: index) {
        case .found(let p): return p
        case .notFound: throw FormError.paragraphNotFound(id)
        case .ambiguous(let count): throw FormError.paragraphAmbiguous(id, count: count)
        case .notOnParagraph(let carrier): throw FormError.notOnParagraph(id, carrier: carrier)
        }
    }

    // MARK: Preconditions

    static func checkField(_ id: String, in index: XMLTagIndex) throws {
        let p = try locate(id, in: index)
        guard FormClassifier.enclosingCell(of: p, in: index) != nil else { throw FormError.notInTableCell(id) }
    }

    static func checkTick(_ id: String, in index: XMLTagIndex) throws {
        let p = try locate(id, in: index)
        // numId 0 means "numbering removed", so it is not a list bullet to tick.
        guard FormLocator.ownNumbering(of: p, in: index) != nil else { throw FormError.noOwnNumbering(id) }
    }

    static func checkRemove(_ id: String, in index: XMLTagIndex) throws {
        let p = try locate(id, in: index)
        if ownSectPr(of: p, in: index) != nil { throw FormError.carriesSectionBreak(id) }
        // Fields and comment references are checked by the plan against the
        // union of everything it deletes (FormRanges.checkPairedMarkup).
        // Cells (and text boxes) must keep at least one paragraph and end with
        // one. Their blocks are counted through content-control and custom-XML
        // wrappers, so a wrapped paragraph is guarded like a direct one.
        guard let container = blockContainer(of: p, in: index),
              ["w:tc", "w:txbxContent"].contains(index.tags[container].name) else { return }
        let blocks = flattenBlocks(index.children(of: container), in: index)
        guard blocks.contains(p) else { return }
        if blocks.filter({ index.tags[$0].name == "w:p" }).count <= 1 { throw FormError.onlyParagraphInCell(id) }
        if let last = blocks.filter({ $0 != p }).last, index.tags[last].name != "w:p" {
            throw FormError.cellWouldEndWithoutParagraph(id)
        }
    }

    /// Block-level wrappers that do not change which container a paragraph belongs to.
    static let blockWrappers: Set<String> = ["w:sdt", "w:sdtContent", "w:customXml"]

    /// Nearest ancestor that is not a block wrapper.
    static func blockContainer(of element: Int, in index: XMLTagIndex) -> Int? {
        var current = index.tags[element].parent
        while let c = current, blockWrappers.contains(index.tags[c].name) { current = index.tags[c].parent }
        return current
    }

    /// Paragraphs and tables among `elements`, looking through block wrappers,
    /// in document order.
    static func flattenBlocks(_ elements: [Int], in index: XMLTagIndex) -> [Int] {
        var out: [Int] = []
        for e in elements {
            switch index.tags[e].name {
            case "w:p", "w:tbl": out.append(e)
            case "w:sdt": out += flattenBlocks(index.children(of: e).filter { index.tags[$0].name == "w:sdtContent" }, in: index)
            case "w:sdtContent", "w:customXml": out += flattenBlocks(index.children(of: e), in: index)
            default: break
            }
        }
        return out
    }

    /// Body-level children that are neither content nor wrappers: range
    /// markers and the wrappers' own property elements (closed list).
    static let nonBlockElements: Set<String> = [
        "w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart", "w:commentRangeEnd",
        "w:moveFromRangeStart", "w:moveFromRangeEnd", "w:moveToRangeStart", "w:moveToRangeEnd",
        "w:permStart", "w:permEnd", "w:proofErr",
        "w:customXmlInsRangeStart", "w:customXmlInsRangeEnd", "w:customXmlDelRangeStart", "w:customXmlDelRangeEnd",
        "w:customXmlMoveFromRangeStart", "w:customXmlMoveFromRangeEnd",
        "w:customXmlMoveToRangeStart", "w:customXmlMoveToRangeEnd",
        "w:sdtPr", "w:sdtEndPr", "w:customXmlPr", "w:sectPr",
    ]

    /// Content blocks among `elements`, looking through block wrappers, in
    /// document order. Unlike `flattenBlocks`, every element that is not a
    /// range marker counts — `w:altChunk`, math, anything not listed — so a
    /// block of an unforeseen kind is never mistaken for nothing.
    static func contentBlocks(_ elements: [Int], in index: XMLTagIndex) -> [Int] {
        var out: [Int] = []
        for e in elements {
            let name = index.tags[e].name
            switch name {
            case "w:sdt": out += contentBlocks(index.children(of: e).filter { index.tags[$0].name == "w:sdtContent" }, in: index)
            case "w:sdtContent", "w:customXml": out += contentBlocks(index.children(of: e), in: index)
            default: if !nonBlockElements.contains(name) { out.append(e) }
            }
        }
        return out
    }

    static func checkTruncate(_ id: String, in index: XMLTagIndex) throws -> (paragraph: Int, body: Int) {
        let p = try locate(id, in: index)
        guard let body = index.tags[p].parent, index.tags[body].name == "w:body" else {
            throw FormError.notBodyChild(id)
        }
        // Nothing but range markers before the cut means every content block
        // would go; that is the same as cutting at the first child.
        let before = index.children(of: body).filter { index.tags[$0].start < index.tags[p].start }
        if contentBlocks(before, in: index).isEmpty { throw FormError.firstBodyChild(id) }
        return (p, body)
    }

    /// Start of the body's closing tag.
    static func bodyEnd(of body: Int, in index: XMLTagIndex) -> Int {
        index.tags[index.tags[body].match!].start
    }

    /// The byte range `--truncate-from` deletes: from the paragraph to the
    /// start of the body's closing tag.
    static func truncationRange(from id: String, in index: XMLTagIndex) throws -> Range<Int> {
        let (p, body) = try checkTruncate(id, in: index)
        return index.tags[p].start..<bodyEnd(of: body, in: index)
    }

    // MARK: Structure helpers

    static func ownPPr(of p: Int, in index: XMLTagIndex) -> Int? { index.child(of: p, named: "w:pPr") }

    static func ownNumPr(of p: Int, in index: XMLTagIndex) -> Int? {
        ownPPr(of: p, in: index).flatMap { index.child(of: $0, named: "w:numPr") }
    }

    static func ownSectPr(of p: Int, in index: XMLTagIndex) -> Int? {
        ownPPr(of: p, in: index).flatMap { index.child(of: $0, named: "w:sectPr") }
    }

    static func ownRPr(of element: Int, in index: XMLTagIndex) -> Int? { index.child(of: element, named: "w:rPr") }

    static func explicitSize(of rPr: Int?, in index: XMLTagIndex) -> Int? {
        guard let rPr, let sz = index.child(of: rPr, named: "w:sz"),
              let value = index.attribute("w:val", of: sz) else { return nil }
        return Int(value)
    }

    /// True unless the paragraph is provably empty. Empty is defined by a
    /// closed list: its own `w:pPr` shows nothing (see `markShowsContent`),
    /// and apart from that the paragraph holds only `w:proofErr` markers and
    /// runs whose children are `w:rPr`, `w:lastRenderedPageBreak` or a `w:t`
    /// with no text. Everything else — bookmarks, comment ranges, tracked
    /// changes, hyperlinks, fields, drawings, symbols — counts as content, so
    /// it is never deleted.
    static func hasContent(_ p: Int, in index: XMLTagIndex) -> Bool {
        for child in index.children(of: p) {
            switch index.tags[child].name {
            case "w:pPr":
                if markShowsContent(child, in: index) { return true }
            case "w:proofErr":
                continue
            case "w:r":
                for runChild in index.children(of: child) {
                    let name = index.tags[runChild].name
                    if emptyRunChildren.contains(name) { continue }
                    if name == "w:t", index.text(of: runChild).isEmpty { continue }
                    return true
                }
            default:
                return true
            }
        }
        return false
    }

    /// True when a paragraph's own `w:pPr` carries something the reader sees
    /// or a revision would lose (macdoc#253): numbering (a visible bullet — a
    /// `w:numPr` without `w:numId` may take its id from the style, and only
    /// `w:numId` 0 removes numbering), `w:pPrChange`, or a revision marker in
    /// the paragraph-mark `w:rPr`.
    static func markShowsContent(_ pPr: Int, in index: XMLTagIndex) -> Bool {
        if let numPr = index.child(of: pPr, named: "w:numPr") {
            let numId = index.child(of: numPr, named: "w:numId").flatMap { index.attribute("w:val", of: $0) }
            if numId != "0" { return true }
        }
        if index.child(of: pPr, named: "w:pPrChange") != nil { return true }
        if let mark = ownRPr(of: pPr, in: index),
           index.children(of: mark).contains(where: { revisionMarks.contains(index.tags[$0].name) }) {
            return true
        }
        return false
    }

    /// True when the paragraph's style gives it numbering, so an otherwise
    /// empty paragraph still shows a bullet (macdoc#260). The paragraph's own
    /// `w:numPr` wins over the style and is judged by `markShowsContent`.
    /// Without a readable styles part a paragraph that names a style counts as
    /// numbered: keeping an empty line is the smaller mistake.
    static func styleShowsNumbering(_ p: Int, styles: StyleNumbering?, in index: XMLTagIndex) -> Bool {
        guard ownNumPr(of: p, in: index) == nil else { return false }
        let styleId = ownPPr(of: p, in: index)
            .flatMap { index.child(of: $0, named: "w:pStyle") }
            .flatMap { index.attribute("w:val", of: $0) }
        guard let styles else { return styleId != nil }
        return styles.numbers(styleId: styleId)
    }

    /// Names of the elements a cell holds at block level: everything reached
    /// without entering a paragraph (macdoc#261).
    static func blockLevelNames(of tc: Int, in index: XMLTagIndex) -> Set<String> {
        var names: Set<String> = []
        var pending = [tc]
        while let element = pending.popLast() {
            for child in index.children(of: element) where index.tags[child].name != "w:p" {
                names.insert(index.tags[child].name)
                pending.append(child)
            }
        }
        return names
    }

    /// A paragraph opening tag rebuilt as an open tag (expands `<w:p …/>`).
    static func openTag(of p: Int, in index: XMLTagIndex) -> String {
        let tag = index.tags[p]
        guard tag.kind == .selfClosing else { return index.openingTagString(p) }
        return index.string(tag.start..<tag.attributes.upperBound) + ">"
    }

    // MARK: Field size

    /// Sizes contributed by the designated fields: one for each own run with
    /// text, or the paragraph mark's for a field without any. Where no `w:sz`
    /// is written the styles decide (macdoc#374); without a readable styles
    /// part that run contributes nothing.
    static func collectFieldSizes(_ ids: [String], styles: StyleSizes?,
                                  in index: XMLTagIndex) throws -> (sizes: [Int], evidence: FieldSizeEvidence) {
        var sizes: [Int] = []
        var (explicit, inherited, unknown) = (0, 0, 0)
        // Read once for each table: a look at its properties costs as much as it has rows.
        var tableProperties: [Int: Int?] = [:]
        for id in ids {
            let before = sizes.count
            let p = try locate(id, in: index)
            let pPr = ownPPr(of: p, in: index)
            func style(_ name: String, of properties: Int?) -> String? {
                properties.flatMap { index.child(of: $0, named: name) }.flatMap { index.attribute("w:val", of: $0) }
            }
            let table = index.ancestor(of: p, named: "w:tbl").flatMap { tbl -> Int? in
                if let known = tableProperties[tbl] { return known }
                let properties = index.child(of: tbl, named: "w:tblPr")
                tableProperties[tbl] = .some(properties)
                return properties
            }
            let textRuns = FormLocator.ownRuns(of: p, in: index)
                .filter { !FormLocator.runText($0, in: index).isEmpty }
            let properties = textRuns.isEmpty
                ? [pPr.flatMap { ownRPr(of: $0, in: index) }]
                : textRuns.map { ownRPr(of: $0, in: index) }
            let own = properties.map { explicitSize(of: $0, in: index) }
            sizes += zip(own, properties).compactMap { size, rPr in
                size ?? styles?.size(character: style("w:rStyle", of: rPr), paragraph: style("w:pStyle", of: pPr),
                                     table: style("w:tblStyle", of: table))
            }
            if own.contains(where: { $0 != nil }) { explicit += 1 }
            if own.contains(nil) {
                if sizes.count - before == own.count { inherited += 1 } else { unknown += 1 }
            }
        }
        return (sizes, FieldSizeEvidence(totalFields: ids.count, fieldsWithExplicitSize: explicit,
                                         fieldsWithInheritedSize: inherited, fieldsWithUnknownSize: unknown,
                                         sampleCount: sizes.count))
    }

    /// Most common value, ties to the larger value; nil when empty.
    static func mode(_ values: [Int]) -> Int? {
        var counts: [Int: Int] = [:]
        for v in values { counts[v, default: 0] += 1 }
        return counts.max { a, b in a.value != b.value ? a.value < b.value : a.key < b.key }?.key
    }

    // MARK: Field normalization

    /// Tidies each field in order and returns the skipped cleanups (macdoc#253),
    /// so the caller can report them. Fields in different cells touch
    /// different bytes, so they share one edit of the part; a second field of
    /// a cell sees that cell as the first one left it (macdoc#265).
    static func normalizeFields(_ ids: [String], halfPoints: Int, protected: Set<String>,
                                styles: StyleNumbering?, editor: inout XMLEditor) throws -> [CleanupSkip] {
        var skips: [CleanupSkip] = []
        var batch: [Edit] = []
        var cells: Set<Int> = []
        for id in ids {
            try checkField(id, in: editor.index)
            let cell = FormClassifier.enclosingCell(of: try locate(id, in: editor.index), in: editor.index)!
            if !cells.insert(cell).inserted {
                try editor.apply(batch)
                batch = []
                cells = [FormClassifier.enclosingCell(of: try locate(id, in: editor.index), in: editor.index)!]
            }
            let field = try fieldEdits(id, halfPoints: halfPoints, protected: protected, styles: styles, in: editor.index)
            batch += field.edits
            if let skip = field.skip { skips.append(skip) }
        }
        try editor.apply(batch)
        return skips
    }

    /// The edits that tidy one field, and the skipped cleanup when the cell
    /// holds a structure that stops the removal of empty siblings (macdoc#253).
    private static func fieldEdits(_ id: String, halfPoints: Int, protected: Set<String>, styles: StyleNumbering?,
                                   in index: XMLTagIndex) throws -> (edits: [Edit], skip: CleanupSkip?) {
        try checkField(id, in: index)
        let p = try locate(id, in: index)
        var edits: [Edit] = []

        // Paragraph properties: no style, no indent, left aligned, sized mark.
        let jc = "<w:jc w:val=\"left\"/>"
        if let pPr = ownPPr(of: p, in: index) {
            var fragment = try Fragment.setChild(index.elementString(pPr),
                                                 removing: ["w:pStyle", "w:ind", "w:jc"],
                                                 insert: jc, followers: Fragment.afterJc)
            fragment = try Fragment.updateChild(fragment, named: "w:rPr", followers: Fragment.afterParagraphMarkRPr) {
                try Fragment.rPrWithSize($0, halfPoints: halfPoints)
            }
            edits.append(.replace(index.elementRange(pPr), with: fragment))
        } else {
            let pPr = "<w:pPr>" + jc + (try Fragment.rPrWithSize(nil, halfPoints: halfPoints)) + "</w:pPr>"
            if index.tags[p].kind == .selfClosing {
                edits.append(.replace(index.elementRange(p), with: openTag(of: p, in: index) + pPr + "</w:p>"))
            } else {
                edits.append(.insert(pPr, at: index.tags[p].end))
            }
        }

        // Every run of the paragraph carries the size.
        for r in FormLocator.ownRuns(of: p, in: index) where index.tags[r].kind == .open {
            if let rPr = ownRPr(of: r, in: index) {
                edits.append(.replace(index.elementRange(rPr),
                                      with: try Fragment.rPrWithSize(index.elementString(rPr), halfPoints: halfPoints)))
            } else {
                edits.append(.insert(try Fragment.rPrWithSize(nil, halfPoints: halfPoints), at: index.tags[r].end))
            }
        }

        // A content control's own run properties format what Word writes when
        // a value is picked, so they carry the size too; one without them is
        // left without (macdoc#253).
        for sdt in FormLocator.ownElements(named: "w:sdt", of: p, in: index) {
            guard let sdtPr = index.child(of: sdt, named: "w:sdtPr"),
                  let rPr = ownRPr(of: sdtPr, in: index) else { continue }
            edits.append(.replace(index.elementRange(rPr),
                                  with: try Fragment.rPrWithSize(index.elementString(rPr), halfPoints: halfPoints)))
        }

        // The enclosing cell is vertically centred.
        let tc = FormClassifier.enclosingCell(of: p, in: index)!
        let vAlign = "<w:vAlign w:val=\"center\"/>"
        if let tcPr = index.child(of: tc, named: "w:tcPr") {
            edits.append(.replace(index.elementRange(tcPr),
                                  with: try Fragment.setChild(index.elementString(tcPr), removing: ["w:vAlign"],
                                                              insert: vAlign, followers: Fragment.afterVAlign)))
        } else {
            edits.append(.insert("<w:tcPr>" + vAlign + "</w:tcPr>", at: index.tags[tc].end))
        }

        // Paragraphs without content in the same cell push the value off centre.
        // The spec skips the cleanup when the cell holds one of these
        // structures at block level; the skip is returned so it is never
        // silent (macdoc#253). One inside a paragraph, such as an inline
        // drop-down, has no say in how the cell ends (macdoc#261).
        let present = blockLevelNames(of: tc, in: index)
        let reasons = CleanupSkip.Reason.allCases.filter { present.contains($0.elementName) }
        let removable = index.children(of: tc).filter { sibling in
            guard sibling != p, index.tags[sibling].name == "w:p" else { return false }
            if let siblingId = index.attribute("w14:paraId", of: sibling), protected.contains(siblingId) { return false }
            return ownSectPr(of: sibling, in: index) == nil && !hasContent(sibling, in: index)
                && !styleShowsNumbering(sibling, styles: styles, in: index)
        }
        if reasons.isEmpty {
            for sibling in removable { edits.append(.remove(index.elementRange(sibling))) }
        }
        // Only a skip that left an empty paragraph behind is reported (macdoc#253 verify R1).
        return (edits, reasons.isEmpty || removable.isEmpty ? nil : CleanupSkip(paragraphId: id, reasons: reasons))
    }

    // MARK: Box glyph font

    /// Re-fonts box glyphs in every eligible run of the part; returns the
    /// number of runs holding a box glyph that were left alone because they
    /// carry other content.
    static func uniformCheckboxes(font: String, editor: inout XMLEditor) throws -> Int {
        let index = editor.index
        var edits: [Edit] = []
        var skipped = 0
        for r in index.elements(named: "w:r") where index.tags[r].kind == .open {
            let kids = index.children(of: r)
            let texts = kids.filter { index.tags[$0].name == "w:t" }
            let text = texts.map { index.text(of: $0) }.joined()
            guard FormClassifier.containsBoxGlyph(text) else { continue }
            let others = kids.filter { index.tags[$0].name != "w:t" && index.tags[$0].name != "w:rPr" }
            guard texts.count == 1, others.isEmpty else { skipped += 1; continue }
            // A native checkbox content control redraws its glyph from the
            // fonts in w14:checkedState / w14:uncheckedState when toggled, so
            // re-fonting the run alone would not hold; leave it and count it.
            if insideCheckboxControl(r, in: index) { skipped += 1; continue }

            let opening = index.openingTagString(r)
            let rPr = ownRPr(of: r, in: index).map { index.elementString($0) }
            let boxRPr = try Fragment.rPrWithFont(rPr, font: font)
            let segments = splitBoxes(text)
            // Splitting would copy a tracked formatting change (and its w:id)
            // into every piece; leave such a run alone and count it instead.
            if segments.count > 1, let props = ownRPr(of: r, in: index), index.child(of: props, named: "w:rPrChange") != nil {
                skipped += 1
                continue
            }
            let rebuilt: String
            if segments.count == 1 {
                rebuilt = opening + boxRPr + index.elementString(texts[0]) + "</w:r>"
            } else {
                rebuilt = segments.map { segment in
                    opening + (segment.isBox ? boxRPr : (rPr ?? "")) + textElement(segment.text) + "</w:r>"
                }.joined()
            }
            edits.append(.replace(index.elementRange(r), with: rebuilt))
        }
        try editor.apply(edits)
        return skipped
    }

    /// True when an enclosing `w:sdt` declares `w14:checkbox` in its `w:sdtPr`.
    static func insideCheckboxControl(_ element: Int, in index: XMLTagIndex) -> Bool {
        var current = index.tags[element].parent
        while let c = current {
            if index.tags[c].name == "w:sdt", let sdtPr = index.child(of: c, named: "w:sdtPr"),
               index.child(of: sdtPr, named: "w14:checkbox") != nil {
                return true
            }
            current = index.tags[c].parent
        }
        return false
    }

    struct Segment: Equatable {
        let text: String
        let isBox: Bool
    }

    /// Maximal runs of box glyphs and of other text, in order.
    static func splitBoxes(_ text: String) -> [Segment] {
        var out: [Segment] = []
        var current = String.UnicodeScalarView()
        var currentIsBox: Bool?
        for scalar in text.unicodeScalars {
            let isBox = FormClassifier.boxGlyphs.contains(scalar)
            if let c = currentIsBox, c != isBox {
                out.append(Segment(text: String(current), isBox: c))
                current = String.UnicodeScalarView()
            }
            currentIsBox = isBox
            current.append(scalar)
        }
        if let c = currentIsBox { out.append(Segment(text: String(current), isBox: c)) }
        return out
    }

    static func textElement(_ text: String) -> String {
        let needsPreserve = text.first.map { $0 == " " || $0 == "\t" } == true
            || text.last.map { $0 == " " || $0 == "\t" } == true
        return (needsPreserve ? "<w:t xml:space=\"preserve\">" : "<w:t>") + XMLText.escapeText(text) + "</w:t>"
    }

    // MARK: List tick

    static func tickList(_ id: String, editor: inout XMLEditor) throws {
        try checkTick(id, in: editor.index)
        let index = editor.index
        let p = try locate(id, in: index)
        let pPr = ownPPr(of: p, in: index)!
        let runProperties: String
        if let first = FormLocator.firstTextRun(of: p, in: index) {
            runProperties = try ownRPr(of: first, in: index)
                .map { try Fragment.removeChildren(index.elementString($0), named: ["w:rPrChange"]) } ?? ""
        } else if let mark = ownRPr(of: pPr, in: index) {
            runProperties = try Fragment.removeChildren(index.elementString(mark), named: revisionMarks)
        } else {
            runProperties = ""
        }
        let tick = "<w:r>" + runProperties + "<w:t>\u{25A0}</w:t></w:r>"
        try editor.apply([
            .replace(index.elementRange(pPr),
                     with: try Fragment.removeChildren(index.elementString(pPr), named: ["w:numPr"])),
            .insert(tick, at: index.elementRange(pPr).upperBound),
        ])
    }

    // MARK: Insert

    static func insertParagraphs(after id: String, texts: [String], editor: inout XMLEditor) throws {
        for text in texts where !XMLText.isAllowed(text) { throw FormError.invalidText(id) }
        let index = editor.index
        let anchor = try locate(id, in: index)
        // The copy keeps the anchor's look but none of its one-off structure:
        // no numbering, section break, page break before, or revision marks
        // (copied revision marks would duplicate their w:id).
        let pPr = try ownPPr(of: anchor, in: index).map { element -> String in
            var fragment = try Fragment.removeChildren(index.elementString(element),
                                                       named: ["w:numPr", "w:sectPr", "w:pPrChange", "w:pageBreakBefore"])
            if try Fragment.child(fragment, named: "w:rPr") != nil {
                fragment = try Fragment.updateChild(fragment, named: "w:rPr", followers: []) {
                    try Fragment.removeChildren($0 ?? "<w:rPr></w:rPr>", named: revisionMarks)
                }
            }
            return fragment
        } ?? ""
        let rPr = try FormLocator.firstTextRun(of: anchor, in: index)
            .flatMap { ownRPr(of: $0, in: index) }
            .map { try Fragment.removeChildren(index.elementString($0), named: ["w:rPrChange"]) } ?? ""
        // An anchor that ends a section keeps the inserted paragraphs in its
        // section: the break moves from the anchor to the last inserted
        // paragraph, instead of the new text starting the next section.
        var edits: [Edit] = []
        var lastPPr = pPr
        if let own = ownSectPr(of: anchor, in: index), let anchorPPr = ownPPr(of: anchor, in: index), !texts.isEmpty {
            edits.append(.replace(index.elementRange(anchorPPr),
                                  with: try Fragment.removeChildren(index.elementString(anchorPPr), named: ["w:sectPr"])))
            lastPPr = try Fragment.setChild(pPr.isEmpty ? "<w:pPr></w:pPr>" : pPr, removing: [],
                                            insert: index.elementString(own), followers: ["w:pPrChange"])
        }
        let paragraphs = texts.enumerated().map { offset, text in
            "<w:p>" + (offset == texts.count - 1 ? lastPPr : pPr) + "<w:r>" + rPr + textElement(text) + "</w:r></w:p>"
        }.joined()
        edits.append(.insert(paragraphs, at: index.elementRange(anchor).upperBound))
        try editor.apply(edits)
    }
}
