// SlotTextOverwrites.swift
// PsychQuant/ooxml-swift#95: a slot value put into an operation is lost when
// a later operation in the same log replaces the paragraph's content or
// removes the paragraph. The exporter and the importer both ask here, so what
// one refuses the other does too.

import Foundation

/// The operations of a log that replace a paragraph's whole content or remove
/// the paragraph, addressed by `w14:paraId`.
///
/// Closed list: `setRuns`, `setText`, `setParagraphContent`,
/// `removeParagraph` and `removeNode`. An operation that addresses a run
/// inside the paragraph, or an ancestor of it, is not recognised.
struct SlotTextOverwrites {

    private struct Overwrite {
        var index: Int
        var paraId: String
        var opType: String
    }

    private let overwrites: [Overwrite]

    init(log: OperationLog) {
        // An undone operation is not replayed and overwrites nothing. A log
        // whose undo/redo entries do not resolve fails at replay; until then
        // every entry counts.
        let active = (try? OperationReducer.activeEntryIndices(in: log))
            ?? Set(log.entries.indices)
        let prefix = "w14:paraId="
        overwrites = log.entries.enumerated().compactMap { index, entry in
            let target: ElementID
            switch entry.op {
            case .setRuns(let id, _), .setText(let id, _), .setParagraphContent(let id, _),
                 .removeParagraph(let id), .removeNode(let id):
                target = id
            default:
                return nil
            }
            guard active.contains(index), target.raw.hasPrefix(prefix) else { return nil }
            return Overwrite(index: index,
                             paraId: String(target.raw.dropFirst(prefix.count)),
                             opType: JSONLLineCoder.encodeOp(entry.op).0)
        }
    }

    /// The first such operation on `paraId` after the entry at `index`.
    func first(after index: Int, paraId: String) -> (index: Int, opType: String)? {
        overwrites.first { $0.index > index && $0.paraId == paraId }
            .map { ($0.index, $0.opType) }
    }
}
