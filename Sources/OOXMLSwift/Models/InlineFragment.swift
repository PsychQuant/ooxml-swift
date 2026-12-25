import Foundation

// MARK: - InlineFragment (PsychQuant/ooxml-swift#290)

/// One piece of a paragraph's inline content, in source order.
///
/// The typed model stores inline content by kind: runs, hyperlinks, content
/// controls and simple fields each have their own array, and a tracked change
/// around anything but plain runs stays raw XML. Reading text from those
/// arrays loses the order and misses the raw parts.
/// `Paragraph.inlineFragments()` flattens all of it into one ordered list.
///
/// Read-only: fragments are computed from the model on every call. Changing
/// one does not change the document.
public struct InlineFragment: Equatable {
    public enum Content: Equatable {
        /// Literal text, never empty. Non-breaking and soft hyphens
        /// (`w:noBreakHyphen`, `w:softHyphen`) are part of the text, as
        /// U+2011 and U+00AD.
        case text(String)
        /// `w:br` or `w:cr`.
        case lineBreak(InlineBreakKind)
        /// `w:tab` or `w:ptab`.
        case tab
        /// `w:sym`: a character addressed by font and code. `code` is the
        /// hexadecimal value as written in the file, e.g. `F0FE`.
        case symbol(font: String?, code: String?)
        /// `m:oMath`, or `m:oMathPara` when `isDisplay` is true. The XML is
        /// verbatim, so its namespace prefixes may be declared only on the
        /// part's root element.
        case formula(xml: String, isDisplay: Bool)
        /// A `w:drawing` that is one picture. Charts, shapes, text boxes and
        /// groups are `.unsupported`, also when they contain pictures.
        case drawing(Drawing)
        /// The mark of a footnote, endnote or comment.
        case reference(InlineReferenceKind, id: Int?)
        /// Part of a field's instruction (`w:instrText`). Word does not
        /// display it; see `isFieldCode`.
        case fieldCode(String)
        /// An element this interface does not interpret, by local name, with
        /// its verbatim XML.
        case unsupported(name: String, xml: String)
    }

    public var content: Content

    /// Direct formatting of the run the content came from. `nil` for content
    /// outside a run, such as a formula placed directly in the paragraph.
    public var formatting: RunProperties?

    /// `Run.semantic` of the run a `.text` fragment came from, e.g. inline
    /// code in a document built in memory. The annotations `DocxReader` puts
    /// on runs with a picture or a formula are left out: they describe that
    /// content, not the text next to it.
    public var semantic: SemanticAnnotation?

    /// Hyperlinks, fields and content controls around the fragment, outermost
    /// first.
    public var containers: [InlineContainer]

    /// Tracked insertions, deletions and moves around the fragment, outermost
    /// first. Empty when the content is not part of a tracked change.
    public var revisions: [InlineRevision]

    public init(
        content: Content,
        formatting: RunProperties? = nil,
        semantic: SemanticAnnotation? = nil,
        containers: [InlineContainer] = [],
        revisions: [InlineRevision] = []
    ) {
        self.content = content
        self.formatting = formatting
        self.semantic = semantic
        self.containers = containers
        self.revisions = revisions
    }

    /// True for content in the instruction part of a field, which Word shows
    /// only when field codes are switched on. This includes the result of a
    /// field nested in another field's instruction.
    public var isFieldCode: Bool {
        if case .fieldCode = content { return true }
        return containers.contains {
            if case .field(_, part: .instruction) = $0.kind { return true }
            return false
        }
    }

    /// Whether the fragment is present in `view`.
    public func isVisible(in view: RevisionView) -> Bool {
        view.shows(revisions)
    }
}

/// `w:br w:type`.
public enum InlineBreakKind: Equatable, Sendable {
    case line
    case page
    case column
}

public enum InlineReferenceKind: Equatable, Sendable {
    case footnote
    case endnote
    case comment
}

/// An element that encloses inline content.
public struct InlineContainer: Equatable {
    public enum Kind: Equatable {
        /// `url` is the target of `relationshipId`, when the relationship is
        /// known.
        case hyperlink(relationshipId: String?, anchor: String?, url: String?, tooltip: String?)
        /// `w:fldSimple`, or a complex field (`w:fldChar`). For a complex
        /// field that starts in an earlier paragraph there is no container,
        /// and its instruction has only the parts present in the listed view.
        case field(instruction: String, part: InlineFieldPart)
        case contentControl(id: Int?, tag: String?, alias: String?, type: SDTType)
        /// `w:ruby`. The fragments are the base text.
        case ruby(annotation: String)
    }

    public var kind: Kind

    /// Distinguishes containers within one paragraph: fragments whose
    /// containers have the same `index` share the same element, so two
    /// adjacent links to one target can be told apart.
    public var index: Int

    public init(kind: Kind, index: Int) {
        self.kind = kind
        self.index = index
    }
}

public enum InlineFieldPart: Equatable, Sendable {
    /// Between `begin` and `separate`: not displayed.
    case instruction
    /// The displayed result.
    case result
}

/// A tracked change around inline content.
public struct InlineRevision: Equatable {
    /// `.insertion`, `.deletion`, `.moveFrom` or `.moveTo`.
    public var type: RevisionType
    /// `nil` when the file names no author and the revision is kept as raw
    /// XML. `DocxReader` fills in "Unknown" for the others.
    public var author: String?
    /// `nil` when the file gives no valid date and the revision is kept as
    /// raw XML. `DocxReader` fills in the time of reading for the others.
    public var date: Date?
    public var id: Int?

    public init(type: RevisionType, author: String? = nil, date: Date? = nil, id: Int? = nil) {
        self.type = type
        self.author = author
        self.date = date
        self.id = id
    }
}

/// How tracked insertions, deletions and moves are applied when reading.
/// Tracked formatting changes are not applied: `formatting` is always the
/// current one.
public enum RevisionView: Equatable, CaseIterable, Sendable {
    /// All tracked changes accepted.
    case accepted
    /// All tracked changes rejected.
    case original
    /// Both inserted and deleted content.
    case all

    func shows(_ revisions: [InlineRevision]) -> Bool {
        switch self {
        case .accepted:
            return !revisions.contains { $0.type == .deletion || $0.type == .moveFrom }
        case .original:
            return !revisions.contains { $0.type == .insertion || $0.type == .moveTo }
        case .all:
            return true
        }
    }
}

// MARK: - Paragraph

extension Paragraph {
    /// The paragraph's inline content in source order.
    ///
    /// Elements that carry no content are left out: bookmarks, comment,
    /// permission and move range markers, `w:proofErr`,
    /// `w:lastRenderedPageBreak`, and the marks Word places inside notes and
    /// comments (`w:footnoteRef`, `w:annotationRef`, `w:separator` and
    /// similar). A content control, field or hyperlink without content yields
    /// no fragment. Everything else that is not interpreted is listed as
    /// `.unsupported`.
    ///
    /// Smart tags, custom XML and text-direction elements are transparent:
    /// their content is listed without a container. For `mc:AlternateContent`
    /// only one branch is listed, the first one that can be read completely;
    /// when there is none, the element itself is `.unsupported`.
    ///
    /// - Parameter view: which side of the tracked changes to list. The
    ///   paragraph mark has its own revisions, see `isMarkVisible(in:)`.
    public func inlineFragments(showing view: RevisionView = .all) -> [InlineFragment] {
        let fragments = InlineFragmentReader.fragments(of: self, view: view)
        return view == .all ? fragments : fragments.filter { $0.isVisible(in: view) }
    }

    /// Tracked changes on the paragraph mark, outermost first. An inserted
    /// mark means the paragraph was split here; a deleted one means the
    /// paragraph is joined with the next.
    public var markRevisions: [InlineRevision] {
        InlineFragmentReader.markRevisions(of: self)
    }

    /// Whether the paragraph ends here in `view`. When false, its content
    /// runs on into the next paragraph.
    public func isMarkVisible(in view: RevisionView) -> Bool {
        view.shows(markRevisions)
    }
}
