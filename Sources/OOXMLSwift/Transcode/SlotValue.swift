// SlotValue.swift
// What a slot value may contain, whichever of the three slot forms takes it
// (macdoc#325).

enum SlotValue {

    /// Why one slot cannot take `value`, or nil when it can. A slot is one
    /// line of text in one paragraph: `<w:t>` has no line break or tab of its
    /// own (those are `<w:br/>` and `<w:tab/>`), and Word shows either
    /// character as a single space without saying so.
    ///
    /// Only a value that differs from the paragraph's own text is checked, so
    /// a document that already has such a character still replays unchanged.
    static func problem(in value: String) -> String? {
        for scalar in value.unicodeScalars {
            switch scalar {
            case "\n", "\r":
                return "value contains a line break — one slot holds one line of text; use one slot per paragraph"
            case "\t":
                return "value contains a tab character — one slot holds one line of text, and a tab in it would show as a space"
            default:
                continue
            }
        }
        return nil
    }
}
