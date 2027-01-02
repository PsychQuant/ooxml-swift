import Foundation

// MARK: - Helper Functions

/// XML 特殊字元跳脫。PsychQuant/ooxml-swift#165 追蹤（R2 review finding F2）：
/// 委派給已修好 \n/\r/\t 跳脫的共用函式——本檔案 12 個呼叫點裡有 11 個是
/// `w:author` 屬性值（`<w:ins>`/`<w:del>`/`<w:moveFrom>`/`<w:moveTo>`/
/// `<w:rPrChange>`/`<w:pPrChange>`/`<w:cellDel>`/`<w:cellMerge>`）。
private func escapeXML(_ string: String) -> String {
    return escapeXMLAttribute(string)
}

// MARK: - Revision Source

/// Where in the document a revision originated.
/// Used by `getRevisionsFull()` to disambiguate "body paragraph 5" from "footnote paragraph 5".
public enum RevisionSource: Equatable {
    case body
    case header(id: String)
    case footer(id: String)
    case footnote(id: Int)
    case endnote(id: Int)
}

// MARK: - Revision Types

/// 修訂類型
public enum RevisionType: String, Codable {
    case insertion = "ins"              // 插入
    case deletion = "del"               // 刪除
    case moveFrom = "moveFrom"          // 移動來源
    case moveTo = "moveTo"              // 移動目標
    case formatChange = "rPrChange"     // Run 格式變更
    case formatting = "rPrChange2"      // 格式變更（舊版相容）
    case paragraphChange = "pPrChange"  // 段落屬性變更
}

/// 修訂記錄
/// Wraps a value that does not take part in `==` (synthesized conformances
/// compare the wrapper, which always reports equal).
@propertyWrapper
public struct EqualityIgnored<Value>: Equatable {
    public var wrappedValue: Value
    public init(wrappedValue: Value) { self.wrappedValue = wrappedValue }
    public static func == (lhs: Self, rhs: Self) -> Bool { true }
}

public struct Revision: Equatable {
    /// PsychQuant/che-word-mcp#275 round 3: set when the revision came from a
    /// file or a generator, i.e. its markers live on runs / paragraph marks.
    /// accept / reject fall back to the recorded index and text only for
    /// revisions that never had markers (built directly through the model);
    /// an anchored revision whose markers are gone (its paragraph was
    /// deleted) is an orphan and touches nothing. Not part of `==`.
    @EqualityIgnored public internal(set) var isAnchored: Bool = false

    /// A copy marked as anchored.
    func anchored() -> Revision {
        var copy = self
        copy.isAnchored = true
        return copy
    }

    public var id: Int                     // 修訂 ID
    public var type: RevisionType          // 修訂類型
    public var author: String              // 作者
    public var date: Date                  // 日期
    public var content: String?            // 修訂內容（用於插入/刪除）
    public var previousFormat: RunProperties?  // 變更前格式（用於格式變更，結構化）
    public var previousFormatDescription: String?  // 變更前格式的人類可讀摘要（用於 formatChange / paragraphChange）
    public var source: RevisionSource = .body  // 修訂來源（body / header / footer / footnote / endnote）
    public var tableRow: Int? = nil            // 表格內修訂的 row index（0-based，nil = 非表格）
    public var tableColumn: Int? = nil         // 表格內修訂的 column index（0-based）
    public var cellParagraphIndex: Int? = nil   // 表格儲存格內的段落 index（0-based）

    // 舊版相容屬性
    public var paragraphIndex: Int = 0     // 段落索引
    public var originalText: String?       // 原始文字（刪除時）
    public var newText: String?            // 新文字（插入時）

    /// v0.19.4+ (#56 R3-NEW-4): true when this Revision was created by the
    /// Reader's `hasNonRunChild` raw-capture branch (paragraph carries the
    /// verbatim wrapper XML in `unrecognizedChildren` AND a typed Revision
    /// entry here). `accept_revision` / `reject_revision` use the flag to
    /// strip / unwrap the corresponding `unrecognizedChildren` entry instead
    /// of the run-text replacement applied to standard wrappers. Implements
    /// design Decision: P0-7 raw capture also populates typed `Revision` model.
    public var isMixedContentWrapper: Bool = false

    /// PsychQuant/ooxml-swift#231: true when this revision marks a paragraph
    /// mark and no text. Word gives the mark and the runs of an inserted
    /// paragraph separate ids, so such a paragraph has two revisions, and
    /// this is the one without text.
    public var isParagraphMark: Bool = false

    /// The attributes of the element this revision was read from
    /// (PsychQuant/ooxml-swift#231). Not part of `==`.
    @EqualityIgnored internal var sourceAttributes: RevisionSourceAttributes? = nil

    public init(id: Int, type: RevisionType, author: String, date: Date = Date(), content: String? = nil, previousFormat: RunProperties? = nil) {
        self.id = id
        self.type = type
        self.author = author
        self.date = date
        self.content = content
        self.previousFormat = previousFormat
    }

    /// 舊版相容初始化器
    public init(id: Int, type: RevisionType, author: String, paragraphIndex: Int,
         originalText: String? = nil, newText: String? = nil, date: Date = Date()) {
        self.id = id
        self.type = type
        self.author = author
        self.paragraphIndex = paragraphIndex
        self.originalText = originalText
        self.newText = newText
        self.date = date
        self.content = newText ?? originalText
    }
}

// MARK: - Tracked Content

/// 追蹤修訂的 Run（可包含插入或刪除標記）
public struct TrackedRun: Equatable {
    public var run: Run                    // 原始 Run
    public var revision: Revision?         // 關聯的修訂（如果有）
    public var isDeleted: Bool             // 是否為刪除內容

    public init(run: Run, revision: Revision? = nil, isDeleted: Bool = false) {
        self.run = run
        self.revision = revision
        self.isDeleted = isDeleted
    }
}

/// 追蹤修訂的段落
public struct TrackedParagraph: Equatable {
    public var paragraph: Paragraph        // 原始段落
    public var trackedRuns: [TrackedRun]   // 帶修訂標記的 Runs
    public var paragraphRevision: Revision? // 段落級別的修訂（如整段插入/刪除）

    public init(paragraph: Paragraph, trackedRuns: [TrackedRun]? = nil, paragraphRevision: Revision? = nil) {
        self.paragraph = paragraph
        self.trackedRuns = trackedRuns ?? paragraph.runs.map { TrackedRun(run: $0) }
        self.paragraphRevision = paragraphRevision
    }
}

// MARK: - Revision Manager

/// 修訂管理器
public class RevisionManager {
    public var isTrackingEnabled: Bool = false
    public var currentAuthor: String = "Unknown"
    public var revisions: [Revision] = []
    private var nextRevisionId: Int = 0

    /// 建立新修訂
    func createRevision(type: RevisionType, content: String? = nil, previousFormat: RunProperties? = nil) -> Revision {
        let revision = Revision(
            id: nextRevisionId,
            type: type,
            author: currentAuthor,
            date: Date(),
            content: content,
            previousFormat: previousFormat
        )
        nextRevisionId += 1
        revisions.append(revision)
        return revision
    }

    /// 接受修訂
    func acceptRevision(id: Int) -> Bool {
        guard let index = revisions.firstIndex(where: { $0.id == id }) else {
            return false
        }
        revisions.remove(at: index)
        return true
    }

    /// 拒絕修訂
    func rejectRevision(id: Int) -> Bool {
        guard let index = revisions.firstIndex(where: { $0.id == id }) else {
            return false
        }
        revisions.remove(at: index)
        return true
    }

    /// 取得所有修訂
    func getAllRevisions() -> [Revision] {
        return revisions
    }

    /// 依作者篩選修訂
    func getRevisions(byAuthor author: String) -> [Revision] {
        return revisions.filter { $0.author == author }
    }

    /// 依類型篩選修訂
    func getRevisions(byType type: RevisionType) -> [Revision] {
        return revisions.filter { $0.type == type }
    }
}

// MARK: - XML Generation

extension Revision {
    /// 產生修訂開始標籤
    func toOpeningXML() -> String {
        "<w:\(elementName) \(attributesXML)>"
    }

    /// PsychQuant/che-word-mcp#275: self-closing marker for a revised
    /// paragraph mark — `<w:pPr><w:rPr><w:ins …/></w:rPr></w:pPr>`. Only
    /// insertion and deletion apply to a paragraph mark (CT_ParaRPr's
    /// track-change group); other types return nil.
    func toMarkerXML() -> String? {
        switch type {
        case .insertion, .deletion: return "<w:\(elementName) \(attributesXML)/>"
        default: return nil
        }
    }

    private var elementName: String {
        switch type {
        case .insertion: return "ins"
        case .deletion: return "del"
        case .moveFrom: return "moveFrom"
        case .moveTo: return "moveTo"
        case .formatChange, .formatting: return "rPrChange"
        case .paragraphChange: return "pPrChange"
        }
    }

    /// The attributes as read, with the current id, while the author and date
    /// are still those that were read. So an attribute the model does not
    /// hold is kept, and a missing date stays missing.
    private var attributesXML: String {
        if let source = sourceAttributes, source.author == author, source.date == date {
            return source.xml(id: id)
        }
        let dateString = ISO8601DateFormatter().string(from: date)
        return "w:id=\"\(id)\" w:author=\"\(escapeXML(author))\" w:date=\"\(dateString)\""
    }

    /// 產生修訂結束標籤
    func toClosingXML() -> String {
        "</w:\(elementName)>"
    }
}

/// The attributes of a revision element as `DocxReader` read them, in order
/// (PsychQuant/ooxml-swift#231), with the author and date the model got from
/// them.
struct RevisionSourceAttributes {
    /// Qualified names and values.
    let attributes: [(name: String, value: String)]
    let author: String
    let date: Date

    func xml(id: Int) -> String {
        var parts: [String] = []
        if !attributes.contains(where: { $0.name == "w:id" }) { parts.append("w:id=\"\(id)\"") }
        for attribute in attributes {
            let value = attribute.name == "w:id" ? String(id) : escapeXML(attribute.value)
            parts.append("\(attribute.name)=\"\(value)\"")
        }
        return parts.joined(separator: " ")
    }
}

extension TrackedRun {
    /// 產生帶修訂標記的 Run XML
    func toXML() -> String {
        var xml = ""

        if let revision = revision {
            xml += revision.toOpeningXML()
        }

        if isDeleted {
            // 刪除的文字使用 w:delText
            let deletedRun = run
            xml += "<w:r>"
            let propsXML = deletedRun.properties.toXML()
            if !propsXML.isEmpty {
                xml += "<w:rPr>\(propsXML)</w:rPr>"
            }
            xml += "<w:delText xml:space=\"preserve\">\(escapeXML(deletedRun.text))</w:delText>"
            xml += "</w:r>"
        } else {
            xml += run.toXML()
        }

        if let revision = revision {
            xml += revision.toClosingXML()
        }

        return xml
    }
}

extension TrackedParagraph {
    /// 產生帶修訂標記的段落 XML
    func toXML() -> String {
        var xml = ""

        // 如果整個段落是新插入的
        if let revision = paragraphRevision, revision.type == .insertion {
            xml += revision.toOpeningXML()
        }

        xml += "<w:p>"

        // 段落屬性
        let propsXML = paragraph.properties.toXML()
        if !propsXML.isEmpty {
            xml += "<w:pPr>\(propsXML)</w:pPr>"
        }

        // 輸出所有帶修訂的 Runs
        for trackedRun in trackedRuns {
            xml += trackedRun.toXML()
        }

        xml += "</w:p>"

        if let revision = paragraphRevision, revision.type == .insertion {
            xml += revision.toClosingXML()
        }

        return xml
    }
}

// MARK: - Format Change Support

extension RunProperties {
    /// 產生 rPrChange 內的舊格式 XML
    func toChangeXML() -> String {
        // rPrChange embeds the same CT_RPr grammar as a live run. Reuse the
        // canonical emitter so ordering, escaping, and on/off presence cannot
        // drift through a second hand-written path.
        "<w:rPr>\(toXML())</w:rPr>"
    }
}

// MARK: - Paragraph Format Change

/// 段落格式變更記錄
public struct ParagraphFormatChange: Equatable {
    public var id: Int
    public var author: String
    public var date: Date
    public var previousProperties: ParagraphProperties

    func toXML() -> String {
        let dateFormatter = ISO8601DateFormatter()
        let dateString = dateFormatter.string(from: date)

        return """
        <w:pPrChange w:id="\(id)" w:author="\(escapeXML(author))" w:date="\(dateString)">
            \(previousProperties.toXML())
        </w:pPrChange>
        """
    }
}

// MARK: - Move Tracking

/// 移動追蹤（用於追蹤剪下貼上）
public struct MoveTracking: Equatable {
    public var moveId: String              // 移動配對 ID
    public var fromRevision: Revision      // 來源修訂
    public var toRevision: Revision        // 目標修訂

    /// 產生移動來源範圍 XML
    func toMoveFromRangeXML() -> String {
        return """
        <w:moveFromRangeStart w:id="\(fromRevision.id)" w:name="\(escapeXMLAttribute(moveId))"/>
        """
    }

    func toMoveFromRangeEndXML() -> String {
        return """
        <w:moveFromRangeEnd w:id="\(fromRevision.id)"/>
        """
    }

    /// 產生移動目標範圍 XML
    func toMoveToRangeXML() -> String {
        return """
        <w:moveToRangeStart w:id="\(toRevision.id)" w:name="\(escapeXMLAttribute(moveId))"/>
        """
    }

    func toMoveToRangeEndXML() -> String {
        return """
        <w:moveToRangeEnd w:id="\(toRevision.id)"/>
        """
    }
}

// MARK: - Table Revision

/// 表格修訂（插入/刪除列）
public struct TableRowRevision: Equatable {
    public var id: Int
    public var type: RevisionType
    public var author: String
    public var date: Date

    func toTrPrXML() -> String {
        let dateFormatter = ISO8601DateFormatter()
        let dateString = dateFormatter.string(from: date)

        switch type {
        case .insertion:
            return "<w:ins w:id=\"\(id)\" w:author=\"\(escapeXML(author))\" w:date=\"\(dateString)\"/>"
        case .deletion:
            return "<w:del w:id=\"\(id)\" w:author=\"\(escapeXML(author))\" w:date=\"\(dateString)\"/>"
        default:
            return ""
        }
    }
}

/// 儲存格修訂
public struct TableCellRevision: Equatable {
    public var id: Int
    public var author: String
    public var date: Date
    public var isMerged: Bool              // 是否為合併變更
    public var isDeleted: Bool             // 是否為刪除

    func toTcPrXML() -> String {
        let dateFormatter = ISO8601DateFormatter()
        let dateString = dateFormatter.string(from: date)

        if isDeleted {
            return "<w:cellDel w:id=\"\(id)\" w:author=\"\(escapeXML(author))\" w:date=\"\(dateString)\"/>"
        } else if isMerged {
            return "<w:cellMerge w:id=\"\(id)\" w:author=\"\(escapeXML(author))\" w:date=\"\(dateString)\"/>"
        }
        return ""
    }
}

// MARK: - Revision Error

public enum RevisionError: Error, LocalizedError {
    case notFound(Int)
    case trackChangesDisabled
    case cannotAccept(String)
    case cannotReject(String)
    /// v0.19.5+ (#56 R5 P1 #5): aggregate failure raised by
    /// `acceptAllRevisions`/`rejectAllRevisions` when one or more
    /// per-revision helpers threw. The associated value is the list of
    /// failing revision ids in the order encountered. Successful sibling
    /// revisions are still applied — partial-success semantics — so the
    /// caller can decide whether to retry the failing ones, surface a
    /// warning, or roll back.
    case partialFailure([Int])

    public var errorDescription: String? {
        switch self {
        case .notFound(let id):
            return "Revision with id \(id) not found"
        case .trackChangesDisabled:
            return "Track changes is not enabled"
        case .cannotAccept(let reason):
            return "Cannot accept revision: \(reason)"
        case .cannotReject(let reason):
            return "Cannot reject revision: \(reason)"
        case .partialFailure(let ids):
            return "Partial revision failure: \(ids.count) revision(s) failed (ids: \(ids))"
        }
    }
}

// MARK: - Track Changes Settings

/// 修訂追蹤設定
public struct TrackChangesSettings: Equatable {
    public var enabled: Bool = false           // 是否啟用修訂追蹤
    public var author: String = "Unknown"      // 修訂作者
    public var dateTime: Date?                 // 修訂時間（啟用追蹤時才設定）

    public init(enabled: Bool = false, author: String = "Unknown") {
        self.enabled = enabled
        self.author = author
    }
}

// MARK: - Revisions Collection

/// 修訂集合
public struct RevisionsCollection: Equatable {
    public var revisions: [Revision] = []
    public var settings: TrackChangesSettings = TrackChangesSettings()

    /// PsychQuant/che-word-mcp#275 round 4: every revision id in the file the
    /// document was read from, including ones the model keeps only as raw
    /// XML. `allocateRevisionId` never hands one out. Not part of `==`.
    @EqualityIgnored public internal(set) var reservedIds: Set<Int> = []
}
