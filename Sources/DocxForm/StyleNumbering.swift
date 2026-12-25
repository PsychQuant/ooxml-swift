// StyleNumbering.swift — which paragraph styles of `word/styles.xml` carry
// numbering (macdoc#260).
//
// A paragraph can show a bullet or a number it does not name itself: its
// style, or a style that one is based on, does. The cleanup of a field's cell
// asks here before it takes such a paragraph for an empty one.

import Foundation

struct StyleNumbering {
    private struct Style {
        /// `w:numId` of the style's own `w:pPr/w:numPr`.
        let numId: String?
        let basedOn: String?
    }

    /// styleId → paragraph style; the first definition of an id counts.
    private var styles: [String: Style] = [:]
    private var defaultStyle: String?

    /// nil when the part cannot be read, by the same two checks the numbering
    /// part goes through (see `FormClassifier.numberingLevels`).
    init?(xml: [UInt8]) {
        guard let index = try? XMLTagIndex(xml), (try? FormPlan.checkWellFormed(xml)) != nil else { return nil }
        for style in index.elements(named: "w:style") {
            guard (index.attribute("w:type", of: style) ?? "paragraph") == "paragraph",
                  let id = index.attribute("w:styleId", of: style), styles[id] == nil else { continue }
            let numPr = index.child(of: style, named: "w:pPr").flatMap { index.child(of: $0, named: "w:numPr") }
            styles[id] = Style(numId: numPr.flatMap { index.child(of: $0, named: "w:numId") }
                                   .flatMap { index.attribute("w:val", of: $0) },
                               basedOn: index.child(of: style, named: "w:basedOn")
                                   .flatMap { index.attribute("w:val", of: $0) })
            if defaultStyle == nil, let flag = index.attribute("w:default", of: style), ["1", "true", "on"].contains(flag) {
                defaultStyle = id
            }
        }
    }

    /// Whether a paragraph naming `styleId` (nil: naming none) gets numbering
    /// from its style. The nearest `w:numId` up the `w:basedOn` chain decides,
    /// and 0 there means the numbering was removed. A style that is not in the
    /// part counts as the default one, and a chain that loops ends unnumbered.
    func numbers(styleId: String?) -> Bool {
        var current = styleId.flatMap { styles[$0] == nil ? nil : $0 } ?? defaultStyle
        var visited: Set<String> = []
        while let id = current, visited.insert(id).inserted, let style = styles[id] {
            if let numId = style.numId { return numId != "0" }
            current = style.basedOn
        }
        return false
    }
}
