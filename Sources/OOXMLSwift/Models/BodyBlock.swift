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
    /// one. Markers between the two, such as the end of a bookmark, are listed
    /// before the joined paragraph. When something else follows, or nothing,
    /// there is no paragraph to join: it is listed on its own, or left out if
    /// it has no content in `view`.
    ///
    /// Content controls and tables are listed as they are; list their
    /// children separately. Tracked insertion and deletion of table rows is
    /// not applied.
    public func blocks(showing view: RevisionView) -> [BodyBlock] {
        // Whether a paragraph follows, with nothing but markers before it.
        var precedesParagraph = [Bool](repeating: false, count: count)
        for index in indices.dropLast().reversed() {
            switch self[index + 1] {
            case .paragraph: precedesParagraph[index] = true
            case let child where child.isMarker: precedesParagraph[index] = precedesParagraph[index + 1]
            default: break
            }
        }

        var blocks: [BodyBlock] = []
        var joined: [Paragraph] = []
        for (index, child) in enumerated() {
            guard case .paragraph(let paragraph) = child else {
                // `joined` is only kept across markers.
                blocks.append(BodyBlock(index: index, child: child, joined: [], view: view))
                continue
            }
            let endsHere = paragraph.isMarkVisible(in: view)
            if !endsHere, precedesParagraph[index] {
                joined.append(paragraph)
                continue
            }
            let block = BodyBlock(index: index, child: child, joined: joined, view: view)
            joined = []
            if endsHere || !block.inlineFragments().isEmpty { blocks.append(block) }
        }
        return blocks
    }
}

private extension BodyChild {
    var isMarker: Bool {
        switch self {
        case .bookmarkMarker: return true
        case .rawBlockElement(let element): return InlineFragmentReader.markers.contains(element.name)
        case .paragraph, .table, .contentControl: return false
        }
    }
}
