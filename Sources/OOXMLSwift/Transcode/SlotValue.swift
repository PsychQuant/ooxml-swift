// SlotValue.swift
// What a slot takes: one string, or for a list slot a list of them
// (macdoc#327), and what either may contain (macdoc#325).

/// The value of one slot, as `slotValues` supplies it to
/// `scriptPipelineExecute` and `ScriptImporter.parse(source:slotValues:)`.
/// Written as a string or an array literal: `["title": "…", "body": ["…", "…"]]`.
public enum SlotValue: Equatable, Sendable, ExpressibleByStringLiteral, ExpressibleByArrayLiteral {
    case text(String)
    /// For a slot declared as a list: one paragraph per element.
    case list([String])

    public init(stringLiteral value: String) { self = .text(value) }
    public init(arrayLiteral elements: String...) { self = .list(elements) }

    var isList: Bool {
        if case .list = self { return true }
        return false
    }

    /// Why one paragraph cannot take `value`, or nil when it can. It is one
    /// line of text: `<w:t>` has no line break or tab of its own (those are
    /// `<w:br/>` and `<w:tab/>`), and Word shows either character as a single
    /// space without saying so.
    ///
    /// Only a value that differs from the paragraph's own text is checked, so
    /// a document that already has such a character still replays unchanged.
    static func problem(in value: String) -> String? {
        for scalar in value.unicodeScalars {
            switch scalar {
            case "\n", "\r":
                return "value contains a line break — one paragraph holds one line of text; use one slot, or one element of a list slot, per paragraph"
            case "\t":
                return "value contains a tab character — one slot holds one line of text, and a tab in it would show as a space"
            default:
                continue
            }
        }
        return nil
    }
}
