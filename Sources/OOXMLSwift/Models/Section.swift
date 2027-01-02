import Foundation

// MARK: - Section Properties

/// 分節屬性（頁面設定）
public struct SectionProperties {
    /// v0.31.1+ (Spectra `sibling-types-tree-projection-impl`,
    /// `word-aligned-state-sync` Phase 1 task 2.4): when non-nil, this
    /// SectionProperties is a tree-backed view over the wrapped `<w:sectPr>`
    /// element, used by the op log to address sections by identity.
    ///
    /// **Phase 1 stub (Decision 6)**: tree-backed mode is identity-only.
    /// The 12+ structured fields below (`pageSize`, `pageMargins`, etc.)
    /// remain as legacy stored properties; tree-backed mode does NOT
    /// auto-populate them from `<w:sectPr>` children. Reading a structured
    /// field on a tree-backed `SectionProperties` returns the same default
    /// that `SectionProperties()` would give. A separate Spectra change
    /// (`section-properties-tree-walking-impl`) will add full tree-walking
    /// parsers for those fields.
    ///
    /// `XmlNode` is a class, so two value-copies of the same tree-backed
    /// SectionProperties share the same underlying tree state.
    public var xmlNode: XmlNode?

    public var pageSize: PageSize
    public var pageMargins: PageMargins
    public var orientation: PageOrientation
    public var headerReference: String?     // rId for header
    public var footerReference: String?     // rId for footer
    public var columns: Int                 // 欄數
    /// Gutter between columns, in twips (`<w:cols w:space>`).
    /// Defaults to the OOXML default of 720 so documents that never
    /// said otherwise emit exactly what they emitted before.
    /// che-word-mcp#176: this used to be a literal in `toXML()`, so any
    /// other gutter was replaced with 720 the moment a section was
    /// re-serialized — silently, on edits that never touched layout.
    public var columnSpacing: Int = 720

    /// PsychQuant/ooxml-swift#191: `<w:cols w:equalWidth>` — whether every
    /// column shares `columns`/`columnSpacing` uniformly (schema default
    /// `true`, matching this field's default so absence-of-attribute
    /// documents keep emitting the pre-#191 plain `<w:cols w:num w:space/>`
    /// form exactly). `false` requires `individualColumnWidths` to describe
    /// each column — Word itself always pairs `w:equalWidth="0"` with
    /// explicit `<w:col>` children.
    public var columnsEqualWidth: Bool = true

    /// PsychQuant/ooxml-swift#191: `<w:cols w:sep>` — whether a vertical
    /// separator line is drawn between columns. Schema default `false`.
    public var columnSeparator: Bool = false

    /// PsychQuant/ooxml-swift#191: individual `<w:col>` children of
    /// `<w:cols>` — populated only for unequal-width column layouts
    /// (`columnsEqualWidth == false`). Empty means "use `columns` /
    /// `columnSpacing` uniformly", matching pre-#191 behavior exactly.
    public var individualColumnWidths: [ColumnDefinition] = []

    /// PsychQuant/ooxml-swift#191: page border (`<w:pgBorders>`). `nil`
    /// means the section has no page border — matches pre-#191 behavior
    /// (the field didn't exist, so `toXML()` never emitted `<w:pgBorders>`).
    public var pageBorders: PageBorders?

    public var docGrid: DocumentGrid?       // 文件格線

    /// v0.16.0+ (#44 §4): per-type header/footer references
    public var headerReferences: HeaderFooterReferences = HeaderFooterReferences()
    public var footerReferences: HeaderFooterReferences = HeaderFooterReferences()
    public var lineNumbers: LineNumbers?
    public var verticalAlignment: SectionVerticalAlignment?
    public var pageNumberFormat: SectionPageNumberFormat?
    public var pageNumberStartValue: Int?
    public var titlePageDistinct: Bool = false
    public var sectionBreakType: SectionBreakType?

    /// PsychQuant/ooxml-swift#112: revision-save ids carried as direct
    /// attributes on `<w:sectPr>` itself (`w:rsidRPr`, `w:rsidDel`,
    /// `w:rsidR`, `w:rsidSect` — ECMA-376 `AG_SectPrAttributes`). No visual
    /// effect, but Word's compare/merge uses them to attribute edits across
    /// sessions; dropping them on every typed re-serialization discards that
    /// provenance. Carried opaquely (unqualified attribute local name →
    /// value) rather than as four named fields — same shape covers
    /// `w:rsidDel` and any future member of the same attribute group without
    /// a field per attribute. Keyed by local name (no `w:` prefix); emitted
    /// in a fixed canonical order, not dictionary iteration order.
    public var rsidAttributes: [String: String] = [:]

    /// PsychQuant/ooxml-swift#307: what this section was read from; nil for a
    /// section built by the caller. See `toXML()`.
    internal var source: SectionSource?

    public init(pageSize: PageSize = .letter,
         pageMargins: PageMargins = .normal,
         orientation: PageOrientation = .portrait,
         headerReference: String? = nil,
         footerReference: String? = nil,
         columns: Int = 1,
         columnSpacing: Int = 720,
         docGrid: DocumentGrid? = nil) {
        self.pageSize = pageSize
        self.pageMargins = pageMargins
        self.orientation = orientation
        self.headerReference = headerReference
        self.footerReference = footerReference
        self.columns = columns
        self.columnSpacing = columnSpacing
        self.docGrid = docGrid
    }

    /// v0.31.1+ Tree-backed initializer. Wraps an existing `<w:sectPr>` xmlNode
    /// so the op log can address this section by identity.
    ///
    /// **Phase 1 stub (Decision 6)**: the 12+ structured fields are NOT parsed
    /// from `<w:sectPr>` children — they are initialized to the same defaults
    /// `SectionProperties()` produces. Callers that need full structured-field
    /// access should continue to use Reader-produced detached values.
    /// `section-properties-tree-walking-impl` (a follow-up Spectra change) will
    /// add tree-walking parsers for those fields.
    ///
    /// Semantic validation (asserting the node is a `<w:sectPr>` element) is
    /// left to callers; this initializer accepts any element xmlNode so unit
    /// tests can synthesize fixtures without paying the schema-check cost.
    public init(xmlNode: XmlNode) {
        // Delegate to the no-arg convenience init so all 12+ structured fields
        // pick up the same defaults a detached `SectionProperties()` would.
        self.init()
        self.xmlNode = xmlNode
    }

    /// v0.31.1+ Stable identifier for this section.
    ///
    /// - Tree-backed: returns `xmlNode.stableID` if any OOXML stable-ID attribute
    ///   is present; otherwise falls back to `"lib:<UUID>"` when the reader
    ///   assigned a library-generated UUID; otherwise `nil`.
    /// - Detached (legacy): always returns `nil`.
    ///
    /// `<w:sectPr>` does not natively carry `w14:paraId` / `w:bookmarkId`; its
    /// stable ID typically comes from the `lib:` UUID fallback per Decision 2.
    public var id: String? {
        guard let node = xmlNode else { return nil }
        if let stable = node.stableID { return stable }
        if let lib = node.libraryUUID { return "lib:\(lib.uuidString)" }
        return nil
    }
}

// MARK: - Equatable (mode-aware identity vs content)

extension SectionProperties: Equatable {
    /// v0.31.1+ Custom Equatable replacing auto-synthesized conformance per
    /// `sibling-types-tree-projection-impl` Decision 5.
    ///
    /// Behavior depends on the storage mode of both sides:
    ///
    /// 1. **Both tree-backed**: identity equality on the wrapped `xmlNode`
    ///    reference (`===`). Op-log addresses sections by id (== identity);
    ///    content equality on different elements would silently merge log
    ///    entries that target different sections.
    /// 2. **Both detached**: content equality across the legacy stored fields,
    ///    preserving pre-v0.31.1 auto-synthesized behavior the che-word-mcp
    ///    test suite depends on.
    /// 3. **Mixed (one tree-backed, one detached)**: always `false`. The two
    ///    storage modes are not interchangeable; comparing across them is
    ///    almost certainly a caller mistake worth surfacing.
    public static func == (lhs: SectionProperties, rhs: SectionProperties) -> Bool {
        switch (lhs.xmlNode, rhs.xmlNode) {
        case let (a?, b?):
            return a === b
        case (nil, nil):
            return contentEquals(lhs, rhs)
        default:
            return false
        }
    }

    /// Detached-mode content equality across all legacy stored fields.
    /// Mirrors what auto-synthesized `Equatable` would have compared.
    private static func contentEquals(_ lhs: SectionProperties, _ rhs: SectionProperties) -> Bool {
        return lhs.pageSize == rhs.pageSize
            && lhs.pageMargins == rhs.pageMargins
            && lhs.orientation == rhs.orientation
            && lhs.headerReference == rhs.headerReference
            && lhs.footerReference == rhs.footerReference
            && lhs.columns == rhs.columns
            && lhs.docGrid == rhs.docGrid
            && lhs.headerReferences == rhs.headerReferences
            && lhs.footerReferences == rhs.footerReferences
            && lhs.lineNumbers == rhs.lineNumbers
            && lhs.verticalAlignment == rhs.verticalAlignment
            && lhs.pageNumberFormat == rhs.pageNumberFormat
            && lhs.pageNumberStartValue == rhs.pageNumberStartValue
            && lhs.titlePageDistinct == rhs.titlePageDistinct
            && lhs.sectionBreakType == rhs.sectionBreakType
            && lhs.rsidAttributes == rhs.rsidAttributes
            && lhs.columnSpacing == rhs.columnSpacing
            && lhs.columnsEqualWidth == rhs.columnsEqualWidth
            && lhs.columnSeparator == rhs.columnSeparator
            && lhs.individualColumnWidths == rhs.individualColumnWidths
            && lhs.pageBorders == rhs.pageBorders
            && (lhs.source?.unmodelled ?? []) == (rhs.source?.unmodelled ?? [])
    }
}

/// v0.16.0+ (#44 §4): per-type rId map for headers or footers (default / first / even).
public struct HeaderFooterReferences: Equatable {
    public var defaultRef: String?
    public var firstRef: String?
    public var evenRef: String?

    public init(defaultRef: String? = nil, firstRef: String? = nil, evenRef: String? = nil) {
        self.defaultRef = defaultRef
        self.firstRef = firstRef
        self.evenRef = evenRef
    }
}

/// v0.16.0+ (#44 §4): line numbering settings (`<w:lnNumType>`).
public struct LineNumbers: Equatable {
    public var countBy: Int
    public var start: Int?
    public var restart: LineNumberRestart

    public init(countBy: Int, start: Int? = nil, restart: LineNumberRestart = .continuous) {
        self.countBy = countBy
        self.start = start
        self.restart = restart
    }
}

/// v0.16.0+ (#44 §4): when line numbering restarts.
public enum LineNumberRestart: String {
    case continuous = "continuous"
    case newSection = "newSection"
    case newPage = "newPage"
}

/// v0.16.0+ (#44 §4): section content vertical alignment (`<w:vAlign>`).
/// Distinct from `Image.VerticalAlignment` (image positioning enum).
public enum SectionVerticalAlignment: String {
    case top = "top"
    case center = "center"
    case bottom = "bottom"
    case both = "both"
}

/// v0.16.0+ (#44 §4): page number format (`<w:pgNumType w:fmt>`).
/// Distinct from `Footer.PageNumberFormat` (footer-level format enum).
public enum SectionPageNumberFormat: String {
    case decimal = "decimal"
    case lowerRoman = "lowerRoman"
    case upperRoman = "upperRoman"
    case lowerLetter = "lowerLetter"
    case upperLetter = "upperLetter"
}

// MARK: - Page Size

/// 頁面大小
public struct PageSize: Equatable {
    public var width: Int   // twips (1/20 point)
    public var height: Int  // twips

    public init(width: Int, height: Int) {
        self.width = width
        self.height = height
    }

    // 常用紙張大小
    public static let letter = PageSize(width: 12240, height: 15840)     // 8.5 x 11 inches
    public static let a4 = PageSize(width: 11906, height: 16838)         // 210 x 297 mm
    public static let legal = PageSize(width: 12240, height: 20160)      // 8.5 x 14 inches
    public static let a3 = PageSize(width: 16838, height: 23811)         // 297 x 420 mm
    public static let a5 = PageSize(width: 8391, height: 11906)          // 148 x 210 mm
    public static let b5 = PageSize(width: 10319, height: 14570)         // 182 x 257 mm
    public static let executive = PageSize(width: 10800, height: 14400)  // 7.5 x 10 inches

    /// 從名稱建立頁面大小
    public static func from(name: String) -> PageSize? {
        switch name.lowercased() {
        case "letter": return .letter
        case "a4": return .a4
        case "legal": return .legal
        case "a3": return .a3
        case "a5": return .a5
        case "b5": return .b5
        case "executive": return .executive
        default: return nil
        }
    }

    /// 取得頁面名稱
    public var name: String {
        switch self {
        case .letter: return "Letter"
        case .a4: return "A4"
        case .legal: return "Legal"
        case .a3: return "A3"
        case .a5: return "A5"
        case .b5: return "B5"
        case .executive: return "Executive"
        default: return "Custom (\(widthInInches)\" x \(heightInInches)\")"
        }
    }

    /// 寬度（英寸）
    public var widthInInches: Double {
        Double(width) / 1440.0
    }

    /// 高度（英寸）
    public var heightInInches: Double {
        Double(height) / 1440.0
    }

    /// 橫向版本
    public var landscape: PageSize {
        PageSize(width: height, height: width)
    }
}

// MARK: - Page Margins

/// 頁邊距
public struct PageMargins: Equatable {
    public var top: Int      // twips
    public var right: Int    // twips
    public var bottom: Int   // twips
    public var left: Int     // twips
    public var header: Int   // twips (頁首距離)
    public var footer: Int   // twips (頁尾距離)
    public var gutter: Int   // twips (裝訂邊)

    public init(top: Int = 1440,
         right: Int = 1440,
         bottom: Int = 1440,
         left: Int = 1440,
         header: Int = 720,
         footer: Int = 720,
         gutter: Int = 0) {
        self.top = top
        self.right = right
        self.bottom = bottom
        self.left = left
        self.header = header
        self.footer = footer
        self.gutter = gutter
    }

    // 預設邊距
    public static let normal = PageMargins(top: 1440, right: 1440, bottom: 1440, left: 1440)
    public static let narrow = PageMargins(top: 720, right: 720, bottom: 720, left: 720)
    public static let moderate = PageMargins(top: 1440, right: 1080, bottom: 1440, left: 1080)
    public static let wide = PageMargins(top: 1440, right: 2880, bottom: 1440, left: 2880)

    /// 從名稱建立頁邊距
    public static func from(name: String) -> PageMargins? {
        switch name.lowercased() {
        case "normal": return .normal
        case "narrow": return .narrow
        case "moderate": return .moderate
        case "wide": return .wide
        default: return nil
        }
    }

    /// 取得邊距名稱
    public var name: String {
        switch self {
        case .normal: return "Normal"
        case .narrow: return "Narrow"
        case .moderate: return "Moderate"
        case .wide: return "Wide"
        default: return "Custom"
        }
    }
}

// MARK: - Page Orientation

/// 頁面方向
public enum PageOrientation: String {
    case portrait = "portrait"    // 直向
    case landscape = "landscape"  // 橫向
}

// MARK: - Document Grid

/// 文件格線（用於 CJK 文件）
public struct DocumentGrid: Equatable {
    public var linePitch: Int  // 行距（twips）
    public var charSpace: Int? // 字元間距

    /// #84: `<w:docGrid w:type>` — the grid mode (`lines`, `linesAndChars`,
    /// `snapToChars`, `default`). Absent means `default` (no grid), so dropping
    /// a source `w:type="lines"` silently turns the line grid off and changes
    /// CJK line layout. Kept optional so a source that omits it round-trips as
    /// omitted rather than gaining an invented mode.
    public var type: String?

    public init(linePitch: Int = 360, charSpace: Int? = nil, type: String? = nil) {
        self.linePitch = linePitch
        self.charSpace = charSpace
        self.type = type
    }
}

// MARK: - Columns

/// PsychQuant/ooxml-swift#191: one `<w:col>` child of `<w:cols>` — an
/// individual column's width and (optionally) the gutter after it. Only
/// meaningful when `SectionProperties.columnsEqualWidth == false`; `nil`
/// `spacing` means "omit `w:space`" (inherits no explicit gutter for this
/// column), matching the source exactly rather than inventing one.
public struct ColumnDefinition: Equatable {
    public var width: Int      // w:w — twips
    public var spacing: Int?   // w:space — twips

    public init(width: Int, spacing: Int? = nil) {
        self.width = width
        self.spacing = spacing
    }
}

// MARK: - Page Borders

/// PsychQuant/ooxml-swift#191: one side of `<w:pgBorders>` (`<w:top>`,
/// `<w:left>`, `<w:bottom>`, `<w:right>`). `style` is kept as the raw
/// `w:val` string rather than a constrained enum: page borders support a
/// much larger style vocabulary than table/paragraph borders (the ~150
/// named "art" border styles in addition to `single`/`double`/…), and
/// constraining it to a small enum would silently coerce any unrecognized
/// value to a default, losing fidelity for exactly the case this field
/// exists to preserve.
public struct PageBorderSide: Equatable {
    public var style: String   // w:val (ST_Border)
    public var size: Int       // w:sz — 1/8 pt (or art-border point size)
    public var color: String   // w:color
    public var space: Int      // w:space — distance from the page edge, points

    public init(style: String, size: Int, color: String, space: Int) {
        self.style = style
        self.size = size
        self.color = color
        self.space = space
    }
}

/// PsychQuant/ooxml-swift#191: `<w:pgBorders>` — a page border drawn around
/// every page (or a subset, per `display`) in the section. `nil` on
/// `SectionProperties.pageBorders` means the section has no page border.
public struct PageBorders: Equatable {
    public var top: PageBorderSide?
    public var left: PageBorderSide?
    public var bottom: PageBorderSide?
    public var right: PageBorderSide?

    /// `w:offsetFrom` — "page" (measure `space` from the page edge) or
    /// "text" (measure from the text margin).
    public var offsetFrom: String?
    /// `w:display` — "allPages", "firstPage", or "notFirstPage".
    public var display: String?
    /// `w:zOrder` — "front" or "back" relative to document content.
    public var zOrder: String?

    public init(top: PageBorderSide? = nil, left: PageBorderSide? = nil,
                bottom: PageBorderSide? = nil, right: PageBorderSide? = nil,
                offsetFrom: String? = nil, display: String? = nil, zOrder: String? = nil) {
        self.top = top
        self.left = left
        self.bottom = bottom
        self.right = right
        self.offsetFrom = offsetFrom
        self.display = display
        self.zOrder = zOrder
    }
}

// MARK: - Source Children

/// One child element of `<w:sectPr>` as text.
internal struct SectionChild: Equatable {
    /// Local name of a `w:` child; the qualified name of any other child.
    let name: String
    /// `w:type` of a header or footer reference. Up to three of each can occur
    /// and each is its own setting.
    var referenceType: String? = nil
    let xml: String

    /// True when both stand for the same setting of a section.
    func isSameSetting(as other: SectionChild) -> Bool {
        name == other.name && referenceType == other.referenceType
    }

    /// `EG_SectPrContents` and `CT_SectPr` positions. Header and footer
    /// references share one: the schema allows them in any order, and Word
    /// does mix them.
    static let schemaPosition: [String: Int] = [
        "headerReference": 1, "footerReference": 1, "footnotePr": 2, "endnotePr": 3,
        "type": 4, "pgSz": 5, "pgMar": 6, "paperSrc": 7, "pgBorders": 8,
        "lnNumType": 9, "pgNumType": 10, "cols": 11, "formProt": 12, "vAlign": 13,
        "noEndnote": 14, "titlePg": 15, "textDirection": 16, "bidi": 17,
        "rtlGutter": 18, "docGrid": 19, "printerSettings": 20, "sectPrChange": 21,
    ]

    /// Children that `SectionProperties` has typed fields for.
    static let modelledNames: Set<String> = [
        "headerReference", "footerReference", "type", "pgSz", "pgMar", "pgBorders",
        "lnNumType", "pgNumType", "cols", "vAlign", "titlePg", "docGrid",
    ]
}

/// PsychQuant/ooxml-swift#307: the children of the `<w:sectPr>` a
/// `SectionProperties` was read from, and what the typed fields would have
/// written for it at that moment. Comparing the latter with what they write
/// now tells which settings have changed; only those are written from the
/// typed fields.
internal struct SectionSource: Equatable {
    let children: [SectionChild]
    let typedAtRead: [SectionChild]
    /// `xmlns:*` attributes the children had in scope from `<w:sectPr>` or an
    /// ancestor below the root element, which the children's text lacks.
    var namespaceAttributes: String = ""

    /// The children no typed field holds.
    var unmodelled: [SectionChild] {
        children.filter { !SectionChild.modelledNames.contains($0.name) }
    }

    /// The XML of every child in schema order: the source child where the
    /// setting is unchanged (nothing where the source had none), the typed
    /// child where it changed. A child outside the schema stays after the
    /// child it followed.
    func merged(with typed: [SectionChild]) -> [String] {
        func setting(_ child: SectionChild, in list: [SectionChild]) -> SectionChild? {
            list.first { $0.isSameSetting(as: child) }
        }
        var placed: [(position: Int, xml: String)] = []
        var written: [SectionChild] = []
        var position = 0
        for child in children {
            position = SectionChild.schemaPosition[child.name] ?? position
            let before = setting(child, in: typedAtRead)
            let now = setting(child, in: typed)
            if before == now {
                placed.append((position, child.xml))
            } else if let now, setting(now, in: written) == nil {
                placed.append((position, now.xml))
                written.append(now)
            }
        }
        for now in typed where setting(now, in: children) == nil && setting(now, in: typedAtRead) != now {
            placed.append((SectionChild.schemaPosition[now.name] ?? 0, now.xml))
        }
        let ordered = placed.enumerated().sorted { lhs, rhs in
            lhs.element.position == rhs.element.position
                ? lhs.offset < rhs.offset
                : lhs.element.position < rhs.element.position
        }
        return ordered.map { $0.element.xml }
    }
}

// MARK: - Section Break

/// 分節符類型
public enum SectionBreakType: String {
    case nextPage = "nextPage"       // 下一頁
    case continuous = "continuous"   // 連續
    case evenPage = "evenPage"       // 偶數頁
    case oddPage = "oddPage"         // 奇數頁
}

// MARK: - Page Break

/// 分頁符
public struct PageBreak: Equatable {
    // 分頁符是簡單的 <w:br w:type="page"/> 元素
    // 放在 Run 內
}

// MARK: - XML Generation

extension PageBorderSide {
    /// PsychQuant/ooxml-swift#191: renders one `<w:top|left|bottom|right>`
    /// child of `<w:pgBorders>`.
    func toXML(name: String) -> String {
        "<w:\(name) w:val=\"\(escapeXMLAttribute(style))\" w:sz=\"\(size)\" "
            + "w:space=\"\(space)\" w:color=\"\(escapeXMLAttribute(color))\"/>"
    }
}

extension SectionProperties {
    /// PsychQuant/ooxml-swift#112: renders `rsidAttributes` as the opening
    /// `<w:sectPr ...>` tag's attribute list, in `AG_SectPrAttributes`
    /// schema-declaration order (`rsidRPr`, `rsidDel`, `rsidR`, `rsidSect`);
    /// any other key (should not occur per schema, but kept defensive rather
    /// than silently dropped) is appended afterward in alphabetical order.
    /// Empty dict (the overwhelming common case — no source rsids, or a
    /// programmatically-built document) yields `""`, so `<w:sectPr>` keeps
    /// emitting with no attributes exactly as before this field existed.
    private func rsidAttributesXML() -> String {
        guard !rsidAttributes.isEmpty else { return "" }
        let canonicalOrder = ["rsidRPr", "rsidDel", "rsidR", "rsidSect"]
        var parts: [String] = []
        for name in canonicalOrder {
            if let value = rsidAttributes[name] {
                parts.append("w:\(name)=\"\(escapeXMLAttribute(value))\"")
            }
        }
        for name in rsidAttributes.keys.sorted() where !canonicalOrder.contains(name) {
            parts.append("w:\(name)=\"\(escapeXMLAttribute(rsidAttributes[name]!))\"")
        }
        return " " + parts.joined(separator: " ")
    }

    /// 轉換為 XML（完整的 sectPr）
    ///
    /// A section that was read from a document writes back the source child
    /// for everything that has not changed since (PsychQuant/ooxml-swift#307),
    /// so a child or attribute the typed fields cannot hold is kept. Children
    /// come out in `EG_SectPrContents` order (PsychQuant/ooxml-swift#200).
    func toXML() -> String {
        let typed = typedChildren()
        let children = source?.merged(with: typed) ?? typed.map(\.xml)
        return "<w:sectPr\(source?.namespaceAttributes ?? "")\(rsidAttributesXML())>" + children.joined() + "</w:sectPr>"
    }

    /// The children the typed fields describe, in schema order.
    internal func typedChildren() -> [SectionChild] {
        var children: [SectionChild] = []
        func add(_ name: String, _ xml: String, type: String? = nil) {
            children.append(SectionChild(name: name, referenceType: type, xml: xml))
        }
        func addReference(_ name: String, _ type: String, _ id: String?) {
            guard let id else { return }
            add(name, "<w:\(name) w:type=\"\(type)\" r:id=\"\(escapeXMLAttribute(id))\"/>", type: type)
        }

        // v0.16.0+ (#44 §4): per-type header refs first, then default if no per-type set
        // v0.19.5+ (#56 R5 P0 #3): rId values are caller-controllable via
        // `set_section_header_footer_references`, route through escape.
        addReference("headerReference", "default", headerReferences.defaultRef ?? headerReference)
        addReference("headerReference", "first", headerReferences.firstRef)
        addReference("headerReference", "even", headerReferences.evenRef)
        addReference("footerReference", "default", footerReferences.defaultRef ?? footerReference)
        addReference("footerReference", "first", footerReferences.firstRef)
        addReference("footerReference", "even", footerReferences.evenRef)

        // v0.16.0+ (#44 §4): section break type, page number format, line numbers, vAlign, titlePg
        if let breakType = sectionBreakType {
            add("type", "<w:type w:val=\"\(breakType.rawValue)\"/>")
        }

        // 頁面大小
        var pgSzAttrs = "w:w=\"\(pageSize.width)\" w:h=\"\(pageSize.height)\""
        if orientation == .landscape {
            pgSzAttrs += " w:orient=\"landscape\""
        }
        add("pgSz", "<w:pgSz \(pgSzAttrs)/>")

        // 頁邊距
        add("pgMar", "<w:pgMar w:top=\"\(pageMargins.top)\" w:right=\"\(pageMargins.right)\" w:bottom=\"\(pageMargins.bottom)\" w:left=\"\(pageMargins.left)\" w:header=\"\(pageMargins.header)\" w:footer=\"\(pageMargins.footer)\" w:gutter=\"\(pageMargins.gutter)\"/>")

        // PsychQuant/ooxml-swift#191: page border. Schema position is right
        // after `pgMar` (there is no `paperSrc` field modeled between them)
        // and before `lnNumType` — `EG_SectPrContents`' sequence is …, pgSz,
        // pgMar, paperSrc, pgBorders, lnNumType, pgNumType, cols, ….
        if let pb = pageBorders {
            var pgBordersAttrs: [String] = []
            if let zOrder = pb.zOrder { pgBordersAttrs.append("w:zOrder=\"\(escapeXMLAttribute(zOrder))\"") }
            if let display = pb.display { pgBordersAttrs.append("w:display=\"\(escapeXMLAttribute(display))\"") }
            if let offsetFrom = pb.offsetFrom { pgBordersAttrs.append("w:offsetFrom=\"\(escapeXMLAttribute(offsetFrom))\"") }
            let attrsXML = pgBordersAttrs.isEmpty ? "" : " " + pgBordersAttrs.joined(separator: " ")
            var xml = "<w:pgBorders\(attrsXML)>"
            // CT_PageBorders sequence: top, left, bottom, right.
            if let top = pb.top { xml += top.toXML(name: "top") }
            if let left = pb.left { xml += left.toXML(name: "left") }
            if let bottom = pb.bottom { xml += bottom.toXML(name: "bottom") }
            if let right = pb.right { xml += right.toXML(name: "right") }
            xml += "</w:pgBorders>"
            add("pgBorders", xml)
        }

        // v0.16.0+ (#44 §4): line numbering
        if let ln = lineNumbers {
            var attrs = "w:countBy=\"\(ln.countBy)\""
            if let s = ln.start { attrs += " w:start=\"\(s)\"" }
            attrs += " w:restart=\"\(ln.restart.rawValue)\""
            add("lnNumType", "<w:lnNumType \(attrs)/>")
        }

        // v0.16.0+ (#44 §4): pgNumType — both start and fmt go on one element.
        // #307: a section can set the start page alone.
        var pgNumAttrs: [String] = []
        if let start = pageNumberStartValue { pgNumAttrs.append("w:start=\"\(start)\"") }
        if let fmt = pageNumberFormat { pgNumAttrs.append("w:fmt=\"\(fmt.rawValue)\"") }
        if !pgNumAttrs.isEmpty {
            add("pgNumType", "<w:pgNumType \(pgNumAttrs.joined(separator: " "))/>")
        }

        // 欄設定 — attribute order w:num before w:space matches the reducer's
        // canonical <w:cols> emit (authoring-canonical-conformance, design D1:
        // the authoring side conforms to the frozen transcoder form).
        //
        // PsychQuant/ooxml-swift#191: `w:equalWidth`/`w:sep` appended after
        // num/space (only when non-default, so the common equal-width /
        // no-separator case keeps emitting the exact pre-#191 tag), and
        // individual `<w:col>` children when the columns are unequal width.
        var colsAttrs = "w:num=\"\(columns)\" w:space=\"\(columnSpacing)\""
        if !columnsEqualWidth { colsAttrs += " w:equalWidth=\"0\"" }
        if columnSeparator { colsAttrs += " w:sep=\"1\"" }
        if individualColumnWidths.isEmpty {
            add("cols", "<w:cols \(colsAttrs)/>")
        } else {
            var xml = "<w:cols \(colsAttrs)>"
            for col in individualColumnWidths {
                var colAttrs = "w:w=\"\(col.width)\""
                if let spacing = col.spacing { colAttrs += " w:space=\"\(spacing)\"" }
                xml += "<w:col \(colAttrs)/>"
            }
            xml += "</w:cols>"
            add("cols", xml)
        }

        // v0.16.0+ (#44 §4): vertical alignment
        if let vAlign = verticalAlignment {
            add("vAlign", "<w:vAlign w:val=\"\(vAlign.rawValue)\"/>")
        }

        // v0.16.0+ (#44 §4): titlePg
        if titlePageDistinct {
            add("titlePg", "<w:titlePg/>")
        }

        // 文件格線
        if let grid = docGrid {
            var gridAttrs = ""
            if let type = grid.type { gridAttrs += "w:type=\"\(type)\" " }
            gridAttrs += "w:linePitch=\"\(grid.linePitch)\""
            if let charSpace = grid.charSpace {
                gridAttrs += " w:charSpace=\"\(charSpace)\""
            }
            add("docGrid", "<w:docGrid \(gridAttrs)/>")
        } else {
            add("docGrid", "<w:docGrid w:linePitch=\"360\"/>")
        }

        return children
    }

    /// 轉換為分節符 XML（放在段落內）
    func toSectionBreakXML(type: SectionBreakType = .nextPage) -> String {
        var xml = "<w:sectPr\(rsidAttributesXML())>"

        // 分節類型
        xml += "<w:type w:val=\"\(type.rawValue)\"/>"

        // 頁面大小
        var pgSzAttrs = "w:w=\"\(pageSize.width)\" w:h=\"\(pageSize.height)\""
        if orientation == .landscape {
            pgSzAttrs += " w:orient=\"landscape\""
        }
        xml += "<w:pgSz \(pgSzAttrs)/>"

        // 頁邊距
        xml += "<w:pgMar w:top=\"\(pageMargins.top)\" w:right=\"\(pageMargins.right)\" w:bottom=\"\(pageMargins.bottom)\" w:left=\"\(pageMargins.left)\" w:header=\"\(pageMargins.header)\" w:footer=\"\(pageMargins.footer)\" w:gutter=\"\(pageMargins.gutter)\"/>"

        xml += "</w:sectPr>"
        return xml
    }
}

extension PageBreak {
    /// 轉換為 XML
    func toXML() -> String {
        return "<w:r><w:br w:type=\"page\"/></w:r>"
    }
}
