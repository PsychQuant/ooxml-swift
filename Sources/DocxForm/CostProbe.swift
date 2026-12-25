// CostProbe.swift — counts the whole-part passes of a plan (macdoc#265), so a
// test can hold their number without measuring time. Nothing is counted
// unless a test sets `counts`.

enum CostProbe {
    final class Counts: @unchecked Sendable {
        /// `XMLTagIndex` builds, of the main part and of property fragments alike.
        var tagIndexes = 0
        /// Edit batches applied to the part or to a fragment.
        var editBatches = 0
        /// `FormRanges.MarkerTable` builds.
        var markerTables = 0
    }

    @TaskLocal static var counts: Counts?
}
