// StyleSizes.swift — the size of text that carries no `w:sz` of its own
// (macdoc#374).

import Foundation

struct StyleSizes {
    private struct Style {
        let halfPoints: Int?
        let basedOn: String?
    }

    /// Style type → styleId → style; the first definition of an id counts.
    private var styles: [String: [String: Style]] = [:]
    private var defaults: [String: String] = [:]
    private var documentDefault: Int?

    /// nil when the part cannot be read, as for `StyleNumbering`.
    init?(xml: [UInt8]) {
        guard let index = try? XMLTagIndex(xml), (try? FormPlan.checkWellFormed(xml)) != nil else { return nil }
        documentDefault = index.elements(named: "w:rPrDefault").first
            .flatMap { Self.size(of: $0, in: index) }
        for style in index.elements(named: "w:style") {
            let type = index.attribute("w:type", of: style) ?? "paragraph"
            guard let id = index.attribute("w:styleId", of: style), styles[type]?[id] == nil else { continue }
            styles[type, default: [:]][id] = Style(
                halfPoints: Self.size(of: style, in: index),
                basedOn: index.child(of: style, named: "w:basedOn").flatMap { index.attribute("w:val", of: $0) })
            if defaults[type] == nil, let flag = index.attribute("w:default", of: style), ["1", "true", "on"].contains(flag) {
                defaults[type] = id
            }
        }
    }

    /// A size outside the range a field may get counts as none.
    private static func size(of element: Int, in index: XMLTagIndex) -> Int? {
        FormOperations.explicitSize(of: FormOperations.ownRPr(of: element, in: index), in: index)
            .flatMap { (2...3276).contains($0) ? $0 : nil }
    }

    /// The size, in half-points, of text in these styles: the character style
    /// decides, then the paragraph style, the table style, the document
    /// defaults, and 10 pt, which is what Word shows when none of them has a
    /// size. A table style counts with its size for the whole table; sizes it
    /// has for single rows or columns do not.
    func size(character: String?, paragraph: String?, table: String?) -> Int {
        (character == nil ? nil : own("character", character))
            ?? own("paragraph", paragraph) ?? own("table", table) ?? documentDefault ?? 20
    }

    /// The nearest size up the `w:basedOn` chain. A style that is not in the
    /// part counts as the default one of its type.
    private func own(_ type: String, _ styleId: String?) -> Int? {
        guard let known = styles[type] else { return nil }
        var current = styleId.flatMap { known[$0] == nil ? nil : $0 } ?? defaults[type]
        var visited: Set<String> = []
        while let id = current, visited.insert(id).inserted, let style = known[id] {
            if let size = style.halfPoints { return size }
            current = style.basedOn
        }
        return nil
    }
}
