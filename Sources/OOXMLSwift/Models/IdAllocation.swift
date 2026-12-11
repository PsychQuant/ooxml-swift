import Foundation

/// Shared rule for handing out the next numeric id (comment, footnote,
/// endnote, content control, numbering).
///
/// The ids already in use come from the file, so they can be anything an
/// `Int` holds. `max + 1` traps when the largest one is `Int.max`
/// (PsychQuant/che-word-mcp#275 for revision ids, #232 for the rest), and a
/// trap takes the whole host process down. Below the ceiling the result is
/// `max + 1` as before; at or above it, the smallest id not in use.
enum IdAllocation {
    /// Ids at or above this are treated as "near the ceiling". The same
    /// threshold `WordDocument.allocateRevisionId()` uses; the headroom lets a
    /// caller add small offsets to the result without overflowing.
    static let ceiling = Int.max / 2

    /// `max(used) + 1`, or `whenEmpty` when nothing is in use, but never
    /// below `floor`. When the largest id in use is at or above `ceiling`,
    /// the smallest id `>= floor` that is not in use.
    static func nextId(after used: [Int], whenEmpty: Int, floor: Int) -> Int {
        guard let maxId = used.max() else { return max(floor, whenEmpty) }
        if maxId < ceiling { return max(floor, maxId + 1) }
        let taken = Set(used)
        var candidate = floor
        while taken.contains(candidate) { candidate += 1 }
        return candidate
    }
}
