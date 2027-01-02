// OrderedInlineContent.swift
// PsychQuant/ooxml-swift#284 — a paragraph's text with tabs and line breaks in
// it, as operations and as the lines of a `Paragraph` block.

import Foundation

/// Unformatted text and inline atoms (`Tab()`, `Break()`, `NoBreakHyphen()`)
/// in order. The operations are the ones WordDSLSwift emits for the same block:
/// `setParagraphContent` with one run per string, then one operation per atom
/// on the run before it, which the reducer puts at the end of that run.
struct OrderedInlineContent {
    private var items: [InlineItem] = []
    private var atoms: [Operation] = []
    private let paraId: String?

    /// With `paraId`, which no other paragraph may have, the ids of the runs
    /// are the same every time.
    init(paraId: String? = nil) { self.paraId = paraId }

    mutating func append(text: String) {
        items.append(.run(Self.payload(text), id: paraId.map { Self.runID("\(items.count)/\($0)") } ?? UUID()))
    }

    /// Two FNV-1a hashes, marked as a name-based UUID (version 8).
    private static func runID(_ name: String) -> UUID {
        func hash(_ start: UInt64) -> [UInt8] {
            let value = name.utf8.reduce(start) { ($0 ^ UInt64($1)) &* 0x0000_0100_0000_01B3 }
            return (0..<8).map { UInt8(truncatingIfNeeded: value >> (56 - 8 * $0)) }
        }
        var b = hash(0xCBF2_9CE4_8422_2325) + hash(0x6C62_272E_07BB_0142)
        b[6] = b[6] & 0x0F | 0x80
        b[8] = b[8] & 0x3F | 0x80
        return UUID(uuid: (b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7],
                           b[8], b[9], b[10], b[11], b[12], b[13], b[14], b[15]))
    }

    mutating func append(atom: (ElementID) -> Operation) {
        if items.isEmpty { append(text: "") }
        atoms.append(atom(ElementID(libraryUUID: items[items.count - 1].runID!)))
    }

    /// The operations that fill the paragraph `target`.
    func operations(target: ElementID) -> [Operation] {
        [.setParagraphContent(target: target, items: items)] + atoms
    }

    private static func payload(_ text: String) -> RunPayload {
        RunPayload(text: text, preserveSpace: Run.needsXMLSpacePreserve(text) ? true : nil)
    }

    // MARK: - Lines

    /// How the DSL writes the atom that `operation` inserts, and where.
    static func spelling(of operation: Operation) -> (line: String, target: ElementID)? {
        switch operation {
        case .insertTab(let target): return ("Tab()", target)
        case .insertBreak(let target): return ("Break()", target)
        case .insertNoBreakHyphen(let target): return ("NoBreakHyphen()", target)
        default: return nil
        }
    }

    /// The lines that yield `items` and as many of `atoms` as belong to them,
    /// or nil when an item is not a plain run. `atoms` start with the ones that
    /// may belong; the first that does not ends the paragraph.
    static func lines(items: [InlineItem], atoms: [Operation]) -> (lines: [String], used: Int)? {
        var lines: [String] = []
        var used = 0
        var seen = Set<UUID>()
        for (index, item) in items.enumerated() {
            guard item.kind == .run, let run = item.run, run == payload(run.text),
                  let id = item.runID, seen.insert(id).inserted else { return nil }
            var own: [String] = []
            while used < atoms.count, let atom = spelling(of: atoms[used]), atom.target == ElementID(libraryUUID: id) {
                own.append(atom.line)
                used += 1
            }
            // An atom at the start has an empty run to itself, which the
            // reader of the script adds.
            if !(index == 0 && run.text.isEmpty && !own.isEmpty) { lines.append(ScriptExporter.quote(run.text)) }
            lines += own
        }
        // A tab or break of one of these runs, but out of order.
        if used < atoms.count, let atom = spelling(of: atoms[used]),
           seen.contains(where: { ElementID(libraryUUID: $0) == atom.target }) { return nil }
        return (lines, used)
    }
}
