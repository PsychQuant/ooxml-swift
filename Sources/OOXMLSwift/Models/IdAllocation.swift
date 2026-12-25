import Foundation

/// Shared rule for handing out the next numeric id (comment, footnote,
/// endnote, content control, numbering, header file index).
///
/// The ids already in use come from the file, so they can be anything an
/// `Int` holds. `max + 1` traps when the largest one is `Int.max`
/// (PsychQuant/che-word-mcp#275 for revision ids, #232 for the rest), and a
/// trap takes the whole host process down. Below the ceiling the result is
/// `max + 1` as before. Ids at or above the ceiling are left out of the
/// maximum, so the result continues after the largest ordinary id.
enum IdAllocation {
    /// Ids at or above this are treated as "near the ceiling". The same
    /// threshold `WordDocument.allocateRevisionId()` uses; the headroom lets a
    /// caller add small offsets to the result without overflowing.
    static let ceiling = Int.max / 2

    /// `max(used) + 1`, or `whenEmpty` when nothing is in use, but never
    /// below `floor`.
    ///
    /// When an id in use is at or above `ceiling`, the maximum is taken over
    /// the ids below `ceiling` only (`whenEmpty` when there is none), and the
    /// result moves up past any id that is in use. Continuing after the
    /// largest ordinary id, instead of filling the lowest gap, keeps the
    /// result clear of low ids that a caller's scan may not have seen.
    static func nextId(after used: [Int], whenEmpty: Int, floor: Int) -> Int {
        guard let maxId = used.max() else { return max(floor, whenEmpty) }
        if maxId < ceiling { return max(floor, maxId + 1) }
        let ordinaryMax = used.lazy.filter { $0 < ceiling }.max()
        var candidate = max(floor, ordinaryMax.map { $0 + 1 } ?? whenEmpty)
        let taken = Set(used)
        while taken.contains(candidate) { candidate += 1 }
        return candidate
    }
}
