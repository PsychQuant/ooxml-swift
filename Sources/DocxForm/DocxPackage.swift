// DocxPackage.swift — zip-level read and atomic rewrite for form
// normalization (macdoc#249, change docx-form-normalization).
//
// Only `word/document.xml` changes; every other entry is copied with its
// uncompressed content unchanged and in its original order. The output is
// written to a temporary file in a private directory next to the destination
// and renamed into place, so a failure never leaves a half-written file at the
// output path.

import Foundation
import ZIPFoundation

public enum DocxPackageError: Error, Equatable, CustomStringConvertible {
    case unreadable(String)
    case missingPart(String)
    case tooLarge(limit: Int64)
    /// More entries than `DocxPackage.maxEntries` (macdoc#252).
    case tooManyEntries(limit: Int)
    /// An entry name that could lead an extractor astray: absolute, with a
    /// segment that is or can turn into `..`, or with a control character (the
    /// closed list is on `DocxPackage.isSuspicious`; macdoc#252, macdoc#266).
    case suspiciousEntryName(String)
    /// Two entries with one name, ASCII case aside; programs differ in which
    /// of the two they read (macdoc#266).
    case duplicateEntryName(String)
    case outputExists(String)
    case writeFailed(String)

    public var description: String {
        switch self {
        case .unreadable(let detail): return "無法讀取 .docx 封裝：\(detail)"
        case .missingPart(let path): return "封裝裡沒有 \(path)"
        case .tooLarge(let limit): return "封裝解壓後超過 \(Self.sizeText(limit))，拒絕處理"
        case .tooManyEntries(let limit): return "封裝有超過 \(limit) 個 entry，拒絕處理"
        case .suspiciousEntryName(let path):
            return "封裝裡的 entry 名稱 \(DocxPackage.visible(path)) 是絕對路徑、含有 ..（或只由點與空白組成、會被當成 .. 的一段）或控制字元，拒絕處理（輸出會原樣保留這個名稱，交給下一個解壓它的程式）"
        case .duplicateEntryName(let path):
            return "封裝裡有兩個以上名為 \(DocxPackage.visible(path)) 的 entry（大小寫不同也算同名），不同程式讀到的內容會不同，拒絕處理"
        case .outputExists(let path): return "輸出檔案已存在: \(path)（使用 --force 覆寫）"
        case .writeFailed(let detail): return "寫出失敗（未留下任何輸出）：\(detail)"
        }
    }

    /// The limit in the largest unit that states it exactly: a caller may
    /// choose one that is no whole number of megabytes (#240). `read` treats
    /// a negative limit as 0, so it is shown as 0.
    private static func sizeText(_ limit: Int64) -> String {
        let bytes = max(0, limit)
        if bytes > 0, bytes % 1_048_576 == 0 { return "\(bytes / 1_048_576) MB" }
        if bytes > 0, bytes % 1024 == 0 { return "\(bytes / 1024) KB" }
        return "\(bytes) 個位元組"
    }
}

public enum DocxPackage {
    public struct Entry: Equatable {
        public let path: String
        public let data: Data
        public let isDirectory: Bool
        public let modificationDate: Date?

        public init(path: String, data: Data, isDirectory: Bool = false, modificationDate: Date? = nil) {
            self.path = path
            self.data = data
            self.isDirectory = isDirectory
            self.modificationDate = modificationDate
        }
    }

    public static let documentPart = "word/document.xml"
    public static let numberingPart = "word/numbering.xml"
    public static let stylesPart = "word/styles.xml"

    /// Exclusive rename (fails with EEXIST when the destination exists). A seam
    /// so tests can simulate filesystems without RENAME_EXCL support.
    static var exclusiveRename: (String, String) -> Int32 = { from, to in
        renamex_np(from, to, UInt32(RENAME_EXCL))
    }

    /// Total uncompressed bytes accepted when reading a package.
    public static let maxTotalBytes: Int64 = 512 * 1_048_576
    /// Entries accepted in one package. A Word document has tens to a few
    /// hundred; the cap keeps a package of countless tiny entries from being
    /// held and walked in memory (macdoc#252).
    public static let maxEntries = 10_000

    /// Entry names refused outright (closed list, #252; nothing is refused by
    /// resemblance): a name starting with `/` or `\`, a name starting with an
    /// ASCII letter and `:` (a Windows drive), a name holding a control
    /// character (Unicode category Cc; a NUL can hide a `..`), and a name with
    /// a segment, between `/` or `\` separators, made of dots and spaces only
    /// with at least two dots: `..` itself, and the spellings Windows trims to
    /// it, such as `.. ` or `...` (macdoc#266). The rewrite copies names as they are, so
    /// the output would hand such a name to whatever extracts it next.
    ///
    /// The name is read as Unicode scalars, not as Characters: a combining
    /// mark after a separator joins it into one Character that equals neither
    /// `/` nor `\`, while an extractor reading the bytes still sees the
    /// separator (macdoc#252 verify R1).
    static func isSuspicious(_ path: String) -> Bool {
        let scalars = Array(path.unicodeScalars)
        guard let first = scalars.first else { return false }
        if first == "/" || first == "\\" { return true }
        if scalars.count >= 2, scalars[1] == ":", ("A"..."Z").contains(first) || ("a"..."z").contains(first) {
            return true
        }
        if scalars.contains(where: { $0.properties.generalCategory == .control }) { return true }
        return scalars.split(omittingEmptySubsequences: false, whereSeparator: { $0 == "/" || $0 == "\\" })
            .contains { segment in
                segment.allSatisfy { $0 == "." || $0 == " " } && segment.filter { $0 == "." }.count >= 2
            }
    }

    /// Entry names as the package format compares them: byte by byte, ASCII
    /// letters without case. Consumers differ on whether `./a/b`, `a//b` and
    /// `a\b` name the same part as `a/b`, so they count as the same (#298). A
    /// folder entry keeps the separator at its end.
    private static func comparisonKey(_ path: String) -> [UInt8] {
        let slash = UInt8(ascii: "/"), dot = UInt8(ascii: ".")
        let bytes = path.utf8.map { byte -> UInt8 in
            if byte == UInt8(ascii: "\\") { return slash }
            return (UInt8(ascii: "A")...UInt8(ascii: "Z")).contains(byte) ? byte + 32 : byte
        }
        let segments = bytes.split(separator: slash).filter { !$0.elementsEqual([dot]) }
        return Array(segments.joined(separator: [slash])) + (bytes.last == slash ? [slash] : [])
    }

    /// Every entry, in archive order.
    public static func read(from url: URL, limit: Int64 = maxTotalBytes, maxEntries: Int = maxEntries) throws -> [Entry] {
        try read(from: url, only: nil, limit: limit, maxEntries: maxEntries)
    }

    /// Only the entries named in `paths`, in archive order; a name that is not
    /// in the package is absent from the result. The entry-count and name
    /// checks (duplicates included) cover the whole archive; the size limit counts only what is
    /// extracted (macdoc#252, used by `word form classify`).
    public static func readParts(from url: URL, paths: [String], limit: Int64 = maxTotalBytes,
                                 maxEntries: Int = maxEntries) throws -> [Entry] {
        try read(from: url, only: Set(paths), limit: limit, maxEntries: maxEntries)
    }

    private static func read(from url: URL, only wanted: Set<String>?, limit: Int64, maxEntries: Int) throws -> [Entry] {
        let archive: Archive
        do {
            archive = try Archive(url: url, accessMode: .read)
        } catch {
            throw DocxPackageError.unreadable(error.localizedDescription)
        }
        // Declared sizes come from the archive and can be forged; add them
        // with overflow detection so a huge value cannot wrap below the cap.
        let cap = UInt64(max(0, limit))
        var declared: UInt64 = 0
        var count = 0
        var names: Set<[UInt8]> = []
        for entry in archive {
            count += 1
            if count > maxEntries { throw DocxPackageError.tooManyEntries(limit: maxEntries) }
            if isSuspicious(entry.path) { throw DocxPackageError.suspiciousEntryName(entry.path) }
            guard names.insert(comparisonKey(entry.path)).inserted else {
                throw DocxPackageError.duplicateEntryName(entry.path)
            }
            if let wanted, !wanted.contains(entry.path) { continue }
            let (sum, overflow) = declared.addingReportingOverflow(entry.uncompressedSize)
            if overflow || sum > cap { throw DocxPackageError.tooLarge(limit: limit) }
            declared = sum
        }
        var entries: [Entry] = []
        var actual: Int64 = 0
        for entry in archive {
            if let wanted, !wanted.contains(entry.path) { continue }
            let date = entry.fileAttributes[.modificationDate] as? Date
            if entry.type == .directory {
                entries.append(Entry(path: entry.path, data: Data(), isDirectory: true, modificationDate: date))
                continue
            }
            // A symbolic-link entry cannot be copied faithfully; refusing beats
            // silently dropping it from an output that claims to keep every part.
            guard entry.type == .file else {
                throw DocxPackageError.unreadable("不支援的 entry 類型（\(entry.type)）：\(entry.path)")
            }
            var data = Data()
            do {
                _ = try archive.extract(entry, skipCRC32: false) { chunk in
                    actual += Int64(chunk.count)
                    if actual > max(0, limit) { throw DocxPackageError.tooLarge(limit: limit) }
                    data.append(chunk)
                }
            } catch let error as DocxPackageError {
                throw error
            } catch {
                throw DocxPackageError.unreadable(error.localizedDescription)
            }
            entries.append(Entry(path: entry.path, data: data, modificationDate: date))
        }
        return entries
    }

    /// Writes a new archive at `url`, which must not exist.
    public static func write(_ entries: [Entry], to url: URL) throws {
        let archive: Archive
        do {
            archive = try Archive(url: url, accessMode: .create)
        } catch {
            throw DocxPackageError.writeFailed(error.localizedDescription)
        }
        do {
            for entry in entries {
                let date = entry.modificationDate ?? Date()
                if entry.isDirectory {
                    try archive.addEntry(with: entry.path, type: .directory, uncompressedSize: Int64(0),
                                         modificationDate: date, provider: { _, _ in Data() })
                    continue
                }
                let data = entry.data
                try archive.addEntry(with: entry.path, type: .file, uncompressedSize: Int64(data.count),
                                     modificationDate: date, compressionMethod: .deflate,
                                     provider: { position, size in
                                         let start = Int(position)
                                         return data.subdata(in: start..<min(start + size, data.count))
                                     })
            }
        } catch {
            throw DocxPackageError.writeFailed(error.localizedDescription)
        }
    }

    /// True when anything occupies `path`, including a symbolic link whose
    /// target is missing (lstat does not follow the link).
    static func pathExists(_ path: String) -> Bool {
        var info = stat()
        return lstat(path, &info) == 0
    }

    /// Without force the rename itself refuses an existing destination
    /// (RENAME_EXCL), so a file created after the first check is never replaced.
    /// Filesystems without exclusive rename (exFAT, FAT, some network volumes)
    /// return ENOTSUP or EINVAL; there an existence check immediately before a
    /// plain rename is the best available, and the race window remains.
    static func moveIntoPlace(_ temp: URL, _ output: URL, force: Bool) throws {
        if force {
            guard rename(temp.path, output.path) == 0 else {
                throw DocxPackageError.writeFailed(String(cString: strerror(errno)))
            }
            return
        }
        if exclusiveRename(temp.path, output.path) == 0 { return }
        let code = errno
        if code == EEXIST { throw DocxPackageError.outputExists(output.path) }
        guard code == ENOTSUP || code == EINVAL else {
            throw DocxPackageError.writeFailed(String(cString: strerror(code)))
        }
        if pathExists(output.path) { throw DocxPackageError.outputExists(output.path) }
        guard rename(temp.path, output.path) == 0 else {
            throw DocxPackageError.writeFailed(String(cString: strerror(errno)))
        }
    }

    /// Prefix of the private staging directory `rewriteDocument` creates next
    /// to the output when the caller names none. It names the library, not a
    /// caller (#240).
    public static let defaultStagingPrefix = ".docx-form-"

    /// Longest staging prefix accepted, in UTF-8 bytes. With the 36-character
    /// UUID after it the directory name stays far below the 255-byte limit of
    /// one path component.
    static let maxStagingPrefixBytes = 64

    /// Name of the staging directory for one rewrite: `prefix` followed by a
    /// fresh UUID. The prefix becomes part of one path component, so it is
    /// refused when it is empty, longer than `maxStagingPrefixBytes`, or holds
    /// a `/` or a NUL (either would move or cut the path), a `\` (a separator
    /// to other systems, see `isSuspicious`) or another control character
    /// (Unicode category Cc: U+0000 to U+001F and U+007F to U+009F); a
    /// caller's prefix can therefore never place the directory anywhere but
    /// next to the output.
    static func stagingDirectoryName(prefix: String) throws -> String {
        guard !prefix.isEmpty else {
            throw DocxPackageError.writeFailed("暫存目錄前綴不可為空")
        }
        guard prefix.utf8.count <= maxStagingPrefixBytes else {
            throw DocxPackageError.writeFailed("暫存目錄前綴超過 \(maxStagingPrefixBytes) 個位元組")
        }
        guard !prefix.unicodeScalars.contains(where: { $0 == "/" || $0 == "\\" || $0.properties.generalCategory == .control }) else {
            throw DocxPackageError.writeFailed("暫存目錄前綴不可包含 /、\\ 或控制字元")
        }
        return prefix + UUID().uuidString
    }

    /// `text` with the scalars that show nothing on screen (unassigned,
    /// private use, format) written as `\u{…}`.
    fileprivate static func visible(_ text: String) -> String {
        text.unicodeScalars.map { scalar in
            switch scalar.properties.generalCategory {
            case .unassigned, .privateUse, .format, .control, .lineSeparator, .paragraphSeparator:
                return "\\u{" + String(format: "%04X", scalar.value) + "}"
            default: return String(scalar)
            }
        }.joined()
    }

    /// The error for a staging directory that could not be created. EILSEQ is
    /// about a name; when the output's folder exists, that is the one name
    /// added here, and the UUID in it is plain ASCII, so the prefix is named.
    static func stagingFailure(code: Int32, prefix: String, folderExists: Bool) -> DocxPackageError {
        let reason = String(cString: strerror(code))
        guard code == EILSEQ, folderExists else { return .writeFailed(reason) }
        return .writeFailed("檔案系統不接受暫存目錄前綴 \(visible(prefix))：\(reason)")
    }

    /// Reads `input`, replaces `word/document.xml` with `transform`'s result,
    /// and writes the package to `output` atomically. Without `force` an
    /// existing output is refused before any work and again just before the
    /// rename. On any failure the output path is left as it was.
    ///
    /// `limit` and `maxEntries` are passed to `read` unchanged, so a caller
    /// that takes its paths from an untrusted source can accept less than the
    /// defaults (#240). `stagingPrefix` names the private directory created
    /// next to the output while the package is written; it is removed before
    /// this function returns, and only an interrupted process leaves it
    /// behind. A prefix that is empty, longer than 64 UTF-8 bytes, or holds a
    /// `/`, a `\` or a control character is refused before anything is read
    /// or written. Any other prefix the filesystem does not accept (APFS
    /// refuses unassigned code points, for one) fails when the directory is
    /// created, after `transform` ran, with an error that names the prefix.
    public static func rewriteDocument(input: URL, output: URL, force: Bool,
                                       limit: Int64 = maxTotalBytes, maxEntries: Int = maxEntries,
                                       stagingPrefix: String = defaultStagingPrefix,
                                       transform: (_ documentXML: Data, _ entries: [Entry]) throws -> Data) throws {
        let fm = FileManager.default
        let stagingName = try stagingDirectoryName(prefix: stagingPrefix)
        if !force, pathExists(output.path) { throw DocxPackageError.outputExists(output.path) }
        // The permission bits are taken once, before the package is read, and
        // only the rwx bits: setuid, setgid and sticky are never copied.
        let mode = (try? fm.attributesOfItem(atPath: input.path)[.posixPermissions] as? NSNumber)
            .map { $0.intValue & 0o777 }
        let entries = try read(from: input, limit: limit, maxEntries: maxEntries)
        guard let document = entries.first(where: { $0.path == documentPart }) else {
            throw DocxPackageError.missingPart(documentPart)
        }
        let newDocument = try transform(document.data, entries)
        let rewritten = entries.map { entry in
            entry.path == documentPart
                ? Entry(path: entry.path, data: newDocument, isDirectory: false, modificationDate: entry.modificationDate)
                : entry
        }
        // The package is written inside a private staging directory next to
        // the output: created 0700, so the content is never readable by other
        // users while it is written, and the file inside has a short fixed
        // name, so a long output name cannot push it past the name limit. It
        // sits on the output's filesystem, so the final rename stays atomic.
        let staging = output.deletingLastPathComponent().appendingPathComponent(stagingName)
        guard mkdir(staging.path, 0o700) == 0 else {
            let code = errno
            throw stagingFailure(code: code, prefix: stagingPrefix,
                                 folderExists: pathExists(staging.deletingLastPathComponent().path))
        }
        defer { try? fm.removeItem(at: staging) }
        let temp = staging.appendingPathComponent("out.docx")
        try write(rewritten, to: temp)
        // The output keeps the input's permission bits (a 0600 form stays 0600).
        if let mode {
            do {
                try fm.setAttributes([.posixPermissions: mode], ofItemAtPath: temp.path)
            } catch {
                throw DocxPackageError.writeFailed(error.localizedDescription)
            }
        }
        try moveIntoPlace(temp, output, force: force)
    }
}
