// FormBoxTick.swift — ticking one box inside a paragraph, in place
// (macdoc#259, macdoc#330).
//
// A tick replaces one character (or the code point of one `w:sym`) and nothing
// else, so the box and its label keep their own runs and sizes.

import Foundation

/// One box to tick: the box glyphs □ ■ ☐ ☑ ☒ and the Wingdings box symbols of
/// a paragraph are counted together from 1 in document order, ticked ones
/// included, so a box keeps its number whatever the others hold. A box written
/// once per alternative of an `mc:AlternateContent` counts once for each; one
/// that a tracked change deleted or moved away does not count.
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
    /// Ticked counterpart of each unticked glyph.
    private static let tickedGlyphs: [Unicode.Scalar: Unicode.Scalar] = [
        "\u{25A1}": "\u{25A0}", "\u{2610}": "\u{2611}",
    ]

    /// Where one box of a paragraph is.
    struct Box: Equatable {
        /// The `w:t` or `w:sym` that holds it.
        let element: Int
        /// The bytes a tick replaces: the glyph, or the value of `w:char`.
        let bytes: Range<Int>
        /// What a tick puts there; nil when the box is ticked already.
        let ticked: String?
    }

    /// A tick whose box was found: paragraph and 1-based ordinal.
    struct ResolvedTick: Equatable {
        let paragraphId: String
        let ordinal: Int

        func shifted(by offset: Int) -> ResolvedTick {
            ResolvedTick(paragraphId: paragraphId, ordinal: ordinal + offset)
        }
    }

    /// Every box of the paragraph itself, in document order. What a tracked
    /// change deleted or moved away is no longer a box of the paragraph.
    static func ownBoxes(of p: Int, in index: XMLTagIndex) -> [Box] {
        index.descendants(of: p).flatMap { element -> [Box] in
            let name = index.tags[element].name
            guard name == "w:t" || name == "w:sym", index.ancestor(of: element, named: "w:p") == p,
                  !isInside(["w:del", "w:moveFrom"], element, in: index) else { return [] }
            if name == "w:sym" {
                guard let symbol = FormClassifier.boxSymbol(element, in: index),
                      let value = index.attributeValueRange("w:char", of: element) else { return [] }
                return [Box(element: element, bytes: value,
                            ticked: symbol == .ticked ? nil : FormClassifier.BoxSymbol.ticked.rawValue)]
            }
            guard FormClassifier.containsBoxGlyph(index.text(of: element)) else { return [] }
            return index.scalars(of: element).compactMap { scalar, bytes in
                guard FormClassifier.boxGlyphs.contains(scalar) else { return nil }
                return Box(element: element, bytes: bytes, ticked: tickedGlyphs[scalar].map { String($0) })
            }
        }
    }

    /// True when one of `names` lies between the element and its paragraph.
    /// One around the paragraph itself (a text box in `mc:AlternateContent`)
    /// does not count: the paragraph was named by its own id.
    private static func isInside(_ names: Set<String>, _ element: Int, in index: XMLTagIndex) -> Bool {
        var current = index.tags[element].parent
        while let c = current, index.tags[c].name != "w:p" {
            if names.contains(index.tags[c].name) { return true }
            current = index.tags[c].parent
        }
        return false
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
            let unticked = boxes.indices.filter { boxes[$0].ticked != nil }
            guard let only = unticked.first else { throw refuse(.allTicked(boxes: boxes.count)) }
            guard unticked.count == 1 else {
                throw refuse(.ambiguous(boxes: boxes.count, unticked: unticked.count))
            }
            position = only
        }
        let box = boxes[position]
        if box.ticked == nil { throw refuse(.alreadyTicked(ordinal: position + 1)) }
        if insideCheckboxControl(box.element, in: index) { throw refuse(.insideCheckboxControl(ordinal: position + 1)) }
        if isInside(["mc:AlternateContent"], box.element, in: index) { throw refuse(.insideAlternateContent(ordinal: position + 1)) }
        return ResolvedTick(paragraphId: id, ordinal: position + 1)
    }

    /// Ticks the boxes in one batch; a box named twice is ticked once.
    static func tickBoxes(_ ticks: [ResolvedTick], editor: inout XMLEditor) throws {
        let index = editor.index
        var edits: [Int: Edit] = [:]
        for tick in ticks {
            let resolved = try resolve(BoxTick(paragraphId: tick.paragraphId, ordinal: tick.ordinal), in: index)
            let box = ownBoxes(of: try locate(tick.paragraphId, in: index), in: index)[resolved.ordinal - 1]
            if let ticked = box.ticked { edits[box.bytes.lowerBound] = .replace(box.bytes, with: ticked) }
        }
        try editor.apply(Array(edits.values))
    }
}
