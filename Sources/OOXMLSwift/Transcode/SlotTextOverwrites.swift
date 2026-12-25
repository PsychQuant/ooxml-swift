// SlotTextOverwrites.swift
// PsychQuant/ooxml-swift#95: a slot value put into an operation is lost when
// a later operation in the same log replaces the paragraph's content or
// removes the paragraph. The exporter and the importer both ask here, so what
// one refuses the other does too.

import Foundation

/// The operations of a log that put text into a paragraph, replace its whole
/// content or remove it, addressed by `w14:paraId`. An undone operation is not
/// replayed, so it is left out: a slot must never be bound to one.
///
/// Closed list of overwriting operations: `setRuns`, `setText`,
/// `setParagraphContent`, `removeParagraph` and `removeNode`. An operation
/// that addresses a run inside the paragraph, or an ancestor of it, is not
/// recognised.
///
/// A paragraph that was removed and then appended again under the same id is a
/// new paragraph: `appendIndices` and `lastSetRuns` answer for that one.
/// `first(after:)` still reports the removal, because a slot in the removed
/// paragraph loses its value there.
struct SlotTextOverwrites {

    private struct Overwrite {
        var index: Int
        var op: Operation
    }

    /// Both by paraId, in log order.
    private var overwrites: [String: [Overwrite]] = [:]
    private var appends: [String: [Int]] = [:]

    init(log: OperationLog) {
        // A log whose undo/redo entries do not resolve fails at replay; until
        // then every entry counts.
        let active = (try? OperationReducer.activeEntryIndices(in: log))
            ?? Set(log.entries.indices)
        let prefix = "w14:paraId="
        // Appended paragraphs of each id that a later operation removed.
        var removals: [String: Int] = [:]
        for (index, entry) in log.entries.enumerated() where active.contains(index) {
            switch entry.op {
            case .setRuns(let id, _), .setText(let id, _), .setParagraphContent(let id, _),
                 .removeParagraph(let id), .removeNode(let id):
                guard id.raw.hasPrefix(prefix) else { continue }
                let paraId = String(id.raw.dropFirst(prefix.count))
                overwrites[paraId, default: []].append(Overwrite(index: index, op: entry.op))
                switch entry.op {
                case .removeParagraph, .removeNode: removals[paraId, default: 0] += 1
                default: break
                }
            case .appendParagraph(in: nil, let payload):
                guard let paraId = payload.paraId else { continue }
                if let removed = removals[paraId], removed >= appends[paraId, default: []].count {
                    appends[paraId] = nil
                    removals[paraId] = nil
                }
                appends[paraId, default: []].append(index)
            default:
                continue
            }
        }
    }

    /// The first operation after the entry at `index` that replaces the
    /// content of `paraId` or removes it.
    func first(after index: Int, paraId: String) -> (index: Int, opType: String)? {
        overwrites[paraId]?.first { $0.index > index }
            .map { ($0.index, JSONLLineCoder.encodeOp($0.op).0) }
    }

    /// Index of the last `setRuns` on `paraId`: the one whose runs a slot
    /// fills when there is any. One that addressed a paragraph removed before
    /// the id was appended again is not it.
    func lastSetRuns(paraId: String) -> Int? {
        let start = appendIndices(paraId: paraId).first ?? -1
        return overwrites[paraId]?.last {
            if case .setRuns = $0.op { return $0.index > start }
            return false
        }?.index
    }

    /// Indices of the top-level `appendParagraph` entries that carry `paraId`,
    /// without the ones removed before the id was appended again.
    /// More than one means the id does not say which paragraph is meant.
    func appendIndices(paraId: String) -> [Int] {
        appends[paraId] ?? []
    }
}
