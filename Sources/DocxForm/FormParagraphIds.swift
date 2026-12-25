// FormParagraphIds.swift — paragraphs without a `w14:paraId` (macdoc#373).
//
// Every operation of `macdoc word form` names paragraphs by that id. Files
// saved by old versions of Word or by other programs have none, so there is
// nothing to name until ids are added.

import Foundation

public enum FormParagraphIds {
    private static let w14 = "http://schemas.microsoft.com/office/word/2010/wordml"
    private static let compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006"

    /// How many `w:p` carry no `w14:paraId`. `FormClassifier.classify` leaves
    /// them out.
    public static func countMissing(documentXML: [UInt8]) throws -> Int {
        missing(in: try XMLEditor(documentXML).index).count
    }

    /// Gives every paragraph that has no `w14:paraId` one and returns how many
    /// were added. Only those opening tags change, and the root element's when
    /// the `w14` prefix has to be declared or listed in `mc:Ignorable`; with
    /// nothing to add the bytes come back as they were. The same input gives
    /// the same ids. `avoiding` holds the ids of the package's other parts.
    public static func fill(documentXML: [UInt8], avoiding: Set<String> = []) throws -> (documentXML: [UInt8], added: Int) {
        var editor = try XMLEditor(documentXML)
        let index = editor.index
        let paragraphs = missing(in: index)
        guard !paragraphs.isEmpty else { return (documentXML, 0) }

        var used = Set(avoiding.map { $0.uppercased() })
        for i in index.tags.indices where index.tags[i].kind != .close {
            if let id = index.attribute("w14:paraId", of: i) { used.insert(id.uppercased()) }
            guard let namespace = index.attribute("xmlns:w14", of: i), namespace != w14 else { continue }
            throw FormError.malformedPart("<\(index.tags[i].name)> 把 w14 宣告成別的命名空間（\(namespace)），無法加上 w14:paraId")
        }
        var edits = try rootEdits(in: index)
        // Word requires a value above 0 and below 80000000.
        var next = 0x1000_0000
        for p in paragraphs {
            var id: String
            repeat {
                next += 1
                id = String(format: "%08X", next)
            } while used.contains(id)
            edits.append(.insert(" w14:paraId=\"\(id)\"", at: index.tags[p].attributes.lowerBound))
        }
        try editor.apply(edits)
        try FormPlan.checkWellFormed(editor.bytes)
        return (editor.bytes, paragraphs.count)
    }

    private static func missing(in index: XMLTagIndex) -> [Int] {
        index.elements(named: "w:p").filter { index.attribute("w14:paraId", of: $0) == nil }
    }

    /// Declares `w14` on the root element, and lists it as ignorable: a
    /// program that does not know the namespace refuses the file otherwise.
    private static func rootEdits(in index: XMLTagIndex) throws -> [Edit] {
        guard let root = index.tags.indices.first(where: { index.tags[$0].kind != .close }) else { return [] }
        var added = ""
        func declare(_ prefix: String, _ namespace: String) throws {
            switch index.attribute("xmlns:\(prefix)", of: root) {
            case namespace?: return
            case nil: added += " xmlns:\(prefix)=\"\(namespace)\""
            case let other?:
                throw FormError.malformedPart("根元素把 \(prefix) 宣告成別的命名空間（\(other)），無法加上 w14:paraId")
            }
        }
        // Ids are looked up as `w14:paraId`, so another prefix for the
        // namespace would leave a paragraph with two.
        let opening = index.openingTagString(root)
        if let other = prefixes(boundTo: w14, in: opening).first(where: { $0 != "w14" }) {
            throw FormError.malformedPart("根元素用 \(other) 當 w14 命名空間的前綴，無法加上 w14:paraId")
        }
        try declare("w14", w14)
        // Several prefixes may be bound to the namespace; the list is written once.
        let candidates = prefixes(boundTo: compatibility, in: opening)
        let compatibilityPrefix = candidates.first { index.attribute("\($0):Ignorable", of: root) != nil }
            ?? candidates.first ?? "mc"
        try declare(compatibilityPrefix, compatibility)
        var edits: [Edit] = []
        if let range = index.attributeValueRange("\(compatibilityPrefix):Ignorable", of: root) {
            let listed = XMLText.decode(index.string(range)).split { $0.isWhitespace }
            if !listed.contains("w14") {
                edits.append(.insert(listed.isEmpty ? "w14" : " w14", at: range.upperBound))
            }
        } else {
            added += " \(compatibilityPrefix):Ignorable=\"w14\""
        }
        if !added.isEmpty { edits.append(.insert(added, at: index.tags[root].attributes.upperBound)) }
        return edits
    }

    /// The prefixes that an opening tag binds to `namespace`.
    private static func prefixes(boundTo namespace: String, in opening: String) -> [String] {
        let pattern = "\\sxmlns:([^\\s=]+)\\s*=\\s*[\"']" + NSRegularExpression.escapedPattern(for: namespace) + "[\"']"
        guard let regex = try? NSRegularExpression(pattern: pattern) else { return [] }
        return regex.matches(in: opening, range: NSRange(opening.startIndex..., in: opening)).compactMap {
            Range($0.range(at: 1), in: opening).map { String(opening[$0]) }
        }
    }
}
