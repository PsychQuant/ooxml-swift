// RawSlot.swift
// The two raw-channel slots that are not "the whole paragraph": the text after
// a label (macdoc#326), and a list that becomes one paragraph per element
// (macdoc#327).

import Foundation

/// A slot on a paragraph of the carried `word/document.xml`.
struct RawSlot: Equatable {
    /// What the slot's value replaces.
    enum Extent: Equatable {
        /// All of the paragraph's text (`// @slot-raw`).
        case paragraph
        /// What follows this text in the paragraph (`// @slot-raw-after`).
        case after(String)
        /// The paragraph, and new ones after it (`// @slot-raw-list`).
        case list
    }

    var name: String
    var paraId: String
    var extent: Extent
}

// MARK: - The text after a label

extension RawChannelSlotSurgery {

    /// A paragraph divided where a label ends.
    struct LabelCut {
        /// The paragraph's content up to the end of the label. The run the
        /// label ends in is closed there if it goes on.
        let kept: String
        /// The text that follows the label.
        let text: String
        /// The format for whatever replaces that text.
        let format: RunFormat
        /// The range markers and comment references that follow the label,
        /// verbatim: their other half may be in what is kept.
        let markers: String
    }

    enum LabelSearch {
        case found(LabelCut)
        /// Why the label does not say where to cut.
        case refused(String)
    }

    /// Finds where `label` ends in a paragraph. It may span several runs, but
    /// must occur exactly once, and end in a run that is a direct child of the
    /// paragraph and outside any field: cutting a hyperlink, a content control,
    /// a tracked insertion or a field in two would break it.
    static func cut(_ content: String, after label: String) -> LabelSearch {
        let wanted = Array(label.unicodeScalars)
        guard !wanted.isEmpty else { return .refused("the label is empty") }
        var text: [(scalar: Unicode.Scalar, end: String.Index, element: TextElement)] = []
        for element in textElements(in: content) {
            text += decoded(content[element.content]).map { ($0.scalar, $0.end, element) }
        }
        let quoted = "\"\(ZipHelper.displayName(label))\""
        let matches = text.count < wanted.count ? [] : (0...(text.count - wanted.count)).filter { start in
            wanted.indices.allSatisfy { text[start + $0].scalar == wanted[$0] }
        }
        guard let match = matches.first else { return .refused("the paragraph has no text \(quoted)") }
        guard matches.count == 1 else {
            return .refused("the text \(quoted) occurs \(matches.count) times in the paragraph — refusing to guess")
        }

        let last = text[match + wanted.count - 1]
        let element = last.element
        guard let run = siblingElements(in: content, from: content.startIndex)
                .first(where: { $0.range.contains(element.range.lowerBound) }),
              run.name == "w:r", let runTag = scanTag(in: content, from: run.range.lowerBound) else {
            return .refused("the text \(quoted) ends inside a hyperlink, content control, field or tracked change, which cannot be cut in two")
        }
        let children = siblingElements(in: content, from: runTag.end)
        guard let own = children.firstIndex(where: { $0.range.lowerBound == element.range.lowerBound }) else {
            return .refused("the text \(quoted) ends inside a drawing or text box, which cannot be cut in two")
        }
        guard !content[element.content].contains("<") else {
            return .refused("the text \(quoted) is written as CDATA or has a comment in it, which cannot be cut in two")
        }
        // A field may start or end in another paragraph. An `end` whose
        // `begin` is not in this one before the label closes such a field and
        // stays; one after the label, or a `begin` there without its `end`,
        // would be lost.
        let open = fields(in: content[..<last.end]).unclosed
        let replacedFields = fields(in: content[last.end...])
        guard open == 0, replacedFields == (0, 0) else {
            return .refused("the text \(quoted) ends inside a field, or a field that starts after it goes on into another paragraph; a field cannot be cut in two")
        }

        let rest = text[(match + wanted.count)...]
        let rPr = children.first.flatMap { $0.name == "w:rPr" ? String(content[$0.range]) : nil } ?? ""
        let endsElement = last.end == element.content.upperBound
        var kept = String(content[..<run.range.upperBound])
        var replaced: [TextRun] = []
        if !endsElement || own != children.index(before: children.endIndex) {
            // The run goes on after the label: divide it.
            kept = endsElement
                ? String(content[..<element.range.upperBound])
                : String(content[..<last.end]) + "</w:t>"
            if !endsElement, last.scalar.properties.isWhitespace,
               let tag = scanTag(in: content, from: element.range.lowerBound),
               attributeValue(named: "xml:space", inTag: content[tag.attrStart..<tag.gtIndex]) != "preserve" {
                // The space was inside the text and is now at its end, where
                // Word drops it without this attribute, the only one of `w:t`.
                kept = content[..<element.range.lowerBound] + "<w:t xml:space=\"preserve\">"
                    + content[tag.end..<last.end] + "</w:t>"
            }
            kept += "</w:r>"
            var own = String.UnicodeScalarView()
            own.append(contentsOf: rest.prefix { $0.end <= run.range.upperBound }.map(\.scalar))
            replaced.append(TextRun(range: last.end..<run.range.upperBound, text: String(own),
                                    rPr: removingChildren(of: rPr, named: ["w:rPrChange"])))
        }
        let after = String(content[run.range.upperBound...])
        replaced += textRuns(in: after).filter { !isCommentReference(after[$0.range]) }
        var following = String.UnicodeScalarView()
        following.append(contentsOf: rest.map(\.scalar))
        return .found(LabelCut(
            kept: kept, text: String(following),
            format: RunFormat(replaced)
                ?? RunFormat(text: removingChildren(of: rPr, named: ["w:rPrChange"]), blank: nil),
            markers: markers(in: String(content[last.end...]))))
    }

    /// Rebuilds the paragraph with what follows `label` replaced, or returns
    /// nil when `value` is what already follows it. Everything up to the end
    /// of the label keeps its bytes.
    static func substituted(span: ParagraphSpan, xml: String, after label: String,
                            value: String, slotName: String) throws -> String? {
        let (openingTag, content) = parts(of: span, in: xml)
        switch cut(content, after: label) {
        case .refused(let reason):
            throw TranscodeError.rawSlotExecutionFailure(name: slotName, reason: reason)
        case .found(let cut):
            if SlotValue.isSame(cut.text, value) { return nil }
            try requireWritable(value, slotName: slotName)
            return openingTag + cut.kept
                + runs(for: value, format: cut.format, startsParagraph: false) + cut.markers + "</w:p>"
        }
    }

    /// How many complex fields `content` starts without ending, and how many
    /// parts it holds (code, `separate`, `end`) of fields that started before
    /// it.
    private static func fields(in content: Substring) -> (unclosed: Int, unopened: Int) {
        var (unclosed, unopened) = (0, 0)
        var scanner = MarkupScanner(content.base, in: content.startIndex..<content.endIndex)
        while let tag = scanner.next() {
            guard tag.kind != .close else { continue }
            switch tag.name {
            case "w:instrText", "w:delInstrText": if unclosed == 0 { unopened += 1 }
            case "w:fldChar":
                switch attributeValue(named: "w:fldCharType", inTag: content.base[tag.attrStart..<tag.gtIndex]) {
                case "begin": unclosed += 1
                case "separate": if unclosed == 0 { unopened += 1 }
                case "end": if unclosed > 0 { unclosed -= 1 } else { unopened += 1 }
                default: break
                }
            default: break
            }
        }
        return (unclosed, unopened)
    }

    /// Why the whole text of a paragraph cannot be replaced, or nil when it
    /// can. A field that starts or ends in another paragraph would keep only
    /// the half that is there.
    static func refusalToReplace(_ content: String) -> String? {
        fields(in: content[...]) == (0, 0) ? nil
            : "the paragraph holds one part of a field that starts or ends in another paragraph; replacing its text would cut the field in two"
    }

    /// Whether a run holds a comment reference and no text.
    private static func isCommentReference(_ run: Substring) -> Bool {
        var scanner = MarkupScanner(run.base, in: run.startIndex..<run.endIndex)
        while let tag = scanner.next() {
            if tag.name == "w:commentReference" { return textElements(in: String(run)).isEmpty }
        }
        return false
    }

    /// The range markers in `content`, at any depth, and its comment
    /// references, in document order. A reference keeps its run, or gets a
    /// plain one when it shares its run with text that is replaced. Of
    /// alternative content only the first version counts: the others say the
    /// same again, and a marker's id must not repeat (#298).
    private static func markers(in content: String) -> String {
        var out = ""
        var scanner = MarkupScanner(content)
        while let tag = scanner.next() {
            if tag.name == "mc:AlternateContent", tag.kind == .open,
               let span = elementSpan(name: "mc:AlternateContent", openingAt: tag.range.lowerBound, in: content) {
                let block = String(content[span])
                if let first = childElements(of: block).first { out += markers(in: String(block[first.range])) }
                scanner.move(to: span.upperBound)
                continue
            }
            guard tag.kind != .close,
                  ["w:r", "w:commentReference"].contains(tag.name) || isRangeMarker(tag.name),
                  let span = elementSpan(name: String(tag.name), openingAt: tag.range.lowerBound, in: content)
            else { continue }
            if tag.name == "w:r", !isCommentReference(content[span]) { continue }
            out += tag.name == "w:commentReference" ? "<w:r>\(content[span])</w:r>" : String(content[span])
            scanner.move(to: span.upperBound)
        }
        return out
    }

    /// `bookmarkStart`, `commentRangeEnd`, `moveFromRangeStart` and the like:
    /// empty elements that mark one end of a range by id.
    private static func isRangeMarker(_ name: Substring) -> Bool {
        ["w:bookmarkStart", "w:bookmarkEnd", "w:permStart", "w:permEnd"].contains(name)
            || (name.hasPrefix("w:") && (name.hasSuffix("RangeStart") || name.hasSuffix("RangeEnd")))
    }
}

// MARK: - One paragraph per element

extension RawChannelSlotSurgery {

    /// The designated paragraph with the first element filled in, followed by
    /// one new paragraph per further element; nil when there is only one
    /// element and the paragraph already says it.
    ///
    /// A new paragraph looks like the designated one and copies none of its
    /// one-off structure, as with `word form apply --insert-after`: no
    /// numbering, section break, page break before, or revision marks. A
    /// section break moves to the last paragraph, so the new text stays in its
    /// section.
    static func expanded(span: ParagraphSpan, xml: String, slot: RawSlot, texts: [String],
                         paraIds: inout GeneratedParaIds) throws -> String? {
        let first = texts.first ?? ""
        let sameText = SlotValue.isSame(paragraphText(in: span, xml: xml), first)
        if sameText, texts.count <= 1 { return nil }
        let content = parts(of: span, in: xml).content
        if sameText, let reason = refusalToReplace(content) {
            // `substituted` asks this itself.
            throw TranscodeError.rawSlotExecutionFailure(name: slot.name, reason: reason)
        }
        var paragraph = sameText
            ? String(xml[span.range])
            : try substituted(span: span, xml: xml, value: first, slotName: slot.name)
        guard texts.count > 1 else { return paragraph }

        let pPr = leadingPropertiesBlock(name: "w:pPr", in: content)
        let sectPr = childElements(of: pPr).first { $0.name == "w:sectPr" }.map { String(pPr[$0.range]) }
        if sectPr != nil, let old = paragraph.range(of: pPr, options: .literal) {
            paragraph.replaceSubrange(old, with: removingChildren(of: pPr, named: ["w:sectPr"]))
        }

        var copied = removingChildren(
            of: pPr, named: ["w:numPr", "w:sectPr", "w:pPrChange", "w:pageBreakBefore"])
        if let mark = childElements(of: copied).first(where: { $0.name == "w:rPr" }) {
            copied.replaceSubrange(mark.range, with: removingChildren(
                of: String(copied[mark.range]), named: markRevisions))
        }
        let own = runFormat(of: content)
        let format = RunFormat(text: removingChildren(of: own.text, named: ["w:rPrChange"]), blank: own.blank)
        for (offset, text) in texts.enumerated().dropFirst() {
            try requireWritable(text, slotName: slot.name)
            var properties = copied
            if offset == texts.count - 1, let sectPr, let close = properties.lastIndex(of: "<") {
                // After the mark's rPr, and before the pPrChange that a copy
                // does not have.
                properties.insert(contentsOf: sectPr, at: close)
            }
            paragraph += "<w:p w14:paraId=\"\(paraIds.next(after: slot.paraId, offset: offset))\">"
                + properties + (text.isEmpty ? "" : runs(for: text, format: format)) + "</w:p>"
        }
        return paragraph
    }

    /// Hands out `w14:paraId`s for new paragraphs: the same ones each time the
    /// script runs, and none that any carried part already has.
    struct GeneratedParaIds {
        private var used: Set<String> = []

        init(log: OperationLog) {
            for entry in log.entries {
                guard case .carryPart(_, let xml) = entry.op else { continue }
                var i = xml.startIndex
                while let name = xml.range(of: "w14:paraId", options: .literal, range: i..<xml.endIndex) {
                    let value = xml[name.upperBound...].drop { $0 == "=" || $0.isWhitespace }
                    i = name.upperBound
                    guard let quote = value.first, quote == "\"" || quote == "'" else { continue }
                    used.insert(value.dropFirst().prefix { $0 != quote }.uppercased())
                }
            }
        }

        mutating func next(after anchor: String, offset: Int) -> String {
            let digest = SidecarStore.sha256Hex(of: Data("\(anchor)/\(offset)".utf8))
            var number = (UInt32(digest.prefix(8), radix: 16) ?? 0) & 0x7FFF_FFFF
            while true {
                // Word requires a value above 0 and below 0x80000000.
                let id = String(format: "%08X", number)
                if number != 0, used.insert(id).inserted { return id }
                number = (number + 1) & 0x7FFF_FFFF
            }
        }
    }
}
