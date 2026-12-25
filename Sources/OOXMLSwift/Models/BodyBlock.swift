import Foundation

// MARK: - BodyBlock (PsychQuant/ooxml-swift#290)

/// A paragraph, table or other body child as it stands in one view of the
/// tracked changes.
///
/// A paragraph whose mark is not part of the view does not end there: its
/// content runs on into the next paragraph, whose properties apply to both.
public struct BodyBlock: Equatable {
    /// Position of `child` in the listed array.
    public var index: Int
    public var child: BodyChild
    /// Paragraphs directly before `child` that run on into it, in order.
    public var joined: [Paragraph]
    public var view: RevisionView

    /// `child`, when it is a paragraph.
    public var paragraph: Paragraph? {
        if case .paragraph(let paragraph) = child { return paragraph }
        return nil
    }

    /// Content of the joined paragraphs followed by that of `paragraph`.
    /// Container indexes are unique within the block. Empty when `child` is
    /// not a paragraph.
    public func inlineFragments() -> [InlineFragment] {
        guard let paragraph else { return [] }
        var result: [InlineFragment] = []
        var firstIndex = 0
        for part in joined + [paragraph] {
            var nextIndex = firstIndex
            for var fragment in part.inlineFragments(showing: view) {
                for container in fragment.containers.indices {
                    fragment.containers[container].index += firstIndex
                    nextIndex = max(nextIndex, fragment.containers[container].index + 1)
                }
                result.append(fragment)
            }
            firstIndex = nextIndex
        }
        return result
    }
}

extension Array where Element == BodyChild {
    /// The children as they stand in `view`, in order.
    ///
    /// A paragraph whose mark is not part of the view is joined with the next
    /// one. When something else follows, or nothing, there is no paragraph to
    /// join: it is listed on its own, or left out if it has no content in
    /// `view`.
    ///
    /// Content controls and tables are listed as they are; list their
    /// children separately. Tracked insertion and deletion of table rows is
    /// not applied.
    public func blocks(showing view: RevisionView) -> [BodyBlock] {
        var blocks: [BodyBlock] = []
        var joined: [Paragraph] = []
        for (index, child) in enumerated() {
            let block = BodyBlock(index: index, child: child, joined: joined, view: view)
            if case .paragraph(let paragraph) = child, !paragraph.isMarkVisible(in: view) {
                if index + 1 < count, case .paragraph = self[index + 1] {
                    joined.append(paragraph)
                    continue
                }
                if block.inlineFragments().isEmpty {
                    joined = []
                    continue
                }
            }
            blocks.append(block)
            joined = []
        }
        return blocks
    }
}
