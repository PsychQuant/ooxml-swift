// FormBoxTick.swift — ticking one box inside a paragraph, in place
// (macdoc#259, macdoc#330).
//
// A tick replaces one character (or the code point of one `w:sym`) and nothing
// else, so the box and its label keep their own runs and sizes.

import Foundation

/// One box to tick: the box glyphs □ ■ ☐ ☑ ☒ and the Wingdings box symbols of
/// a paragraph are counted together from 1 in document order, ticked ones
/// included, so a box keeps its number whatever the others hold.
public struct BoxTick: Equatable {
    public let paragraphId: String
    /// nil when the paragraph has only one box left to tick.
    public let ordinal: Int?

    public init(paragraphId: String, ordinal: Int? = nil) {
        self.paragraphId = paragraphId
        self.ordinal = ordinal
    }

    /// Why a tick is refused.
    public enum Problem: Equatable, CustomStringConvertible {
        /// The paragraph holds no box: it is not a `checkbox-line`.
        case noBox
        /// No ordinal was given and several boxes are not ticked yet.
        case ambiguous(boxes: Int, unticked: Int)
        /// No ordinal was given and every box is ticked already.
        case allTicked(boxes: Int)
        case outOfRange(ordinal: Int, boxes: Int)
        case alreadyTicked(ordinal: Int)
        /// The box belongs to a checkbox content control, whose own state
        /// would no longer match the glyph.
        case insideCheckboxControl(ordinal: Int)
        /// The box sits in `mc:AlternateContent`, where Word may show another
        /// alternative than the one that would change.
        case insideAlternateContent(ordinal: Int)

        public var description: String {
            switch self {
            case .noBox:
                return "段落裡沒有方框（□ ■ ☐ ☑ ☒，或 Wingdings 的 F06F、F0FE 符號）"
            case .ambiguous(let boxes, let unticked):
                return "段落有 \(boxes) 個方框，其中 \(unticked) 個未勾，請指定要勾第幾個（從 1 起算，已勾的也算）"
            case .allTicked(let boxes):
                return "段落的 \(boxes) 個方框都已經勾選"
            case .outOfRange(let ordinal, let boxes):
                return "沒有第 \(ordinal) 個方框，段落有 \(boxes) 個方框（從 1 起算）"
            case .alreadyTicked(let ordinal):
                return "第 \(ordinal) 個方框已經勾選"
            case .insideCheckboxControl(let ordinal):
                return "第 \(ordinal) 個方框屬於核取方塊內容控制項（w14:checkbox），只換字元會和控制項記錄的狀態不一致；請在 Word 裡點選它"
            case .insideAlternateContent(let ordinal):
                return "第 \(ordinal) 個方框在 mc:AlternateContent 裡，Word 顯示的可能是另一個版本；請在 Word 裡勾選"
            }
        }
    }
}

extension FormOperations {
    /// Ticked counterpart of each unticked glyph; both are 3 bytes in UTF-8.
    private static let tickedGlyphs: [Unicode.Scalar: Unicode.Scalar] = [
        "\u{25A1}": "\u{25A0}", "\u{2610}": "\u{2611}",
    ]

    /// Where one box of a paragraph is.
    struct Box: Equatable {
        /// The `w:t` or `w:sym` that holds it.
        let element: Int
        /// The scalar's position in the decoded text; nil for a `w:sym`.
        let scalar: Int?
        let isTicked: Bool
    }

    /// A tick whose box was found: paragraph and 1-based ordinal.
    struct ResolvedTick: Equatable {
        let paragraphId: String
        let ordinal: Int

        func shifted(by offset: Int) -> ResolvedTick {
            ResolvedTick(paragraphId: paragraphId, ordinal: ordinal + offset)
        }
    }

    /// Every box of the paragraph itself, in document order.
    static func ownBoxes(of p: Int, in index: XMLTagIndex) -> [Box] {
        index.descendants(of: p).flatMap { element -> [Box] in
            let name = index.tags[element].name
            guard name == "w:t" || name == "w:sym", index.ancestor(of: element, named: "w:p") == p else { return [] }
            if name == "w:sym" {
                return FormClassifier.boxSymbol(element, in: index)
                    .map { [Box(element: element, scalar: nil, isTicked: $0 == .ticked)] } ?? []
            }
            return index.text(of: element).unicodeScalars.enumerated().compactMap { offset, scalar in
                guard FormClassifier.boxGlyphs.contains(scalar) else { return nil }
                return Box(element: element, scalar: offset, isTicked: tickedGlyphs[scalar] == nil)
            }
        }
    }

    /// Finds the box a tick names, or refuses it.
    static func resolve(_ tick: BoxTick, in index: XMLTagIndex) throws -> ResolvedTick {
        let id = tick.paragraphId
        let boxes = ownBoxes(of: try locate(id, in: index), in: index)
        func refuse(_ problem: BoxTick.Problem) -> FormError { .cannotTickBox(id, problem) }
        guard !boxes.isEmpty else { throw refuse(.noBox) }
        let position: Int
        if let ordinal = tick.ordinal {
            guard (1...boxes.count).contains(ordinal) else {
                throw refuse(.outOfRange(ordinal: ordinal, boxes: boxes.count))
            }
            position = ordinal - 1
        } else {
            let unticked = boxes.indices.filter { !boxes[$0].isTicked }
            guard let only = unticked.first else { throw refuse(.allTicked(boxes: boxes.count)) }
            guard unticked.count == 1 else {
                throw refuse(.ambiguous(boxes: boxes.count, unticked: unticked.count))
            }
            position = only
        }
        let box = boxes[position]
        if box.isTicked { throw refuse(.alreadyTicked(ordinal: position + 1)) }
        if insideCheckboxControl(box.element, in: index) { throw refuse(.insideCheckboxControl(ordinal: position + 1)) }
        if insideAlternateContent(box.element, in: index) { throw refuse(.insideAlternateContent(ordinal: position + 1)) }
        return ResolvedTick(paragraphId: id, ordinal: position + 1)
    }

    /// True when `mc:AlternateContent` lies between the element and its
    /// paragraph. One around the paragraph itself (a text box) does not count
    /// here: the paragraph was named by its own id.
    private static func insideAlternateContent(_ element: Int, in index: XMLTagIndex) -> Bool {
        var current = index.tags[element].parent
        while let c = current, index.tags[c].name != "w:p" {
            if index.tags[c].name == "mc:AlternateContent" { return true }
            current = index.tags[c].parent
        }
        return false
    }

    /// Ticks the boxes in one batch; a box named twice is ticked once.
    static func tickBoxes(_ ticks: [ResolvedTick], editor: inout XMLEditor) throws {
        let index = editor.index
        var edits: [Edit] = []
        var glyphs: [Int: Set<Int>] = [:]
        var symbols: Set<Int> = []
        for tick in ticks {
            let resolved = try resolve(BoxTick(paragraphId: tick.paragraphId, ordinal: tick.ordinal), in: index)
            let box = ownBoxes(of: try locate(tick.paragraphId, in: index), in: index)[resolved.ordinal - 1]
            if let scalar = box.scalar {
                glyphs[box.element, default: []].insert(scalar)
            } else {
                symbols.insert(box.element)
            }
        }
        for sym in symbols {
            guard let value = index.attributeValueRange("w:char", of: sym) else { continue }
            edits.append(.replace(value, with: FormClassifier.BoxSymbol.ticked.rawValue))
        }
        for (element, positions) in glyphs { edits += tickEdits(in: element, at: positions, index: index) }
        try editor.apply(edits)
    }

    /// The edits that tick the scalars at `positions` of a `w:t`: one glyph's
    /// bytes each when the text is written plainly. When it holds an entity,
    /// a comment or CDATA the decoded positions do not map to bytes, so the
    /// element's content is written again instead.
    private static func tickEdits(in element: Int, at positions: Set<Int>, index: XMLTagIndex) -> [Edit] {
        let content = index.contentRange(element)
        let raw = Array(index.string(content).unicodeScalars)
        let isPlain = !raw.contains("&") && !raw.contains("<")
        guard isPlain else {
            let text = String(String.UnicodeScalarView(index.text(of: element).unicodeScalars.enumerated().map {
                positions.contains($0.offset) ? tickedGlyphs[$0.element] ?? $0.element : $0.element
            }))
            return [.replace(content, with: XMLText.escapeText(text))]
        }
        var edits: [Edit] = []
        var offset = content.lowerBound
        for (position, scalar) in raw.enumerated() {
            let width = String(scalar).utf8.count
            if positions.contains(position), let ticked = tickedGlyphs[scalar] {
                edits.append(.replace(offset..<(offset + width), with: String(ticked)))
            }
            offset += width
        }
        return edits
    }
}
