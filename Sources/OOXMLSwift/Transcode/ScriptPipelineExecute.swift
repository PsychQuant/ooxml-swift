import Foundation
import ZIPFoundation
#if canImport(System)
import System
#endif

/// Result of executing a `.mdocx.swift` rebuild script.
///
/// Both optional fields follow one rule: **absence means the thing did not
/// happen**, never "happened and the answer was no".
///
/// - `verified` is nil when verification did not run, which is NOT the same
///   as "ran and failed". A caller that only inspects `brokenParts` must not
///   be able to read an unverified run as a clean one.
/// - `written` is nil when nothing was published. Naming the requested output
///   path unconditionally would be a positive false claim — worse than a
///   missing signal — because that path may still hold its original bytes.
public struct ScriptExecuteResult: Sendable {
    /// Path the rebuilt docx was published to; nil when nothing was published.
    public let written: String?
    /// Stage-B verdict when verification was requested; nil when it was not.
    public let verified: Bool?
    /// Part paths that failed byte equality (empty unless verified == false).
    public let brokenParts: [String]

    public init(written: String?, verified: Bool?, brokenParts: [String]) {
        self.written = written
        self.verified = verified
        self.brokenParts = brokenParts
    }
}

public enum ScriptPipelineError: LocalizedError {
    case fileNotFound(String)
    case outputExists(String)
    case outputIsDirectory(String)
    /// `slotValues` names slots the script does not declare: all of them,
    /// sorted (macdoc#328).
    case unknownSlotNames([String])
    /// `slotValues` has a list for a slot that takes one string, or the other
    /// way round (macdoc#327).
    case wrongSlotValueType(name: String, expectsList: Bool)
    /// The script has operations this version cannot carry out: their
    /// `op_type`s, in script order, each once (macdoc#324).
    case unknownOperations([String])
    /// The template the script refers to is not the file it was made from
    /// (macdoc#329). `path` is where it was looked for.
    case templateChanged(path: String, expectedSHA256: String, actualSHA256: String)
    /// The output path is the script's own template, which writing would
    /// destroy.
    case outputIsTemplate(String)
    /// The folder the output would go into does not exist. The value is the
    /// folder's path.
    case outputDirectoryMissing(String)
    /// The folder the output would go into cannot be written to. The value is
    /// the folder's path.
    case outputDirectoryNotWritable(String)
    /// The file system does not accept the output's name or path because of
    /// its length.
    case outputNameTooLong(String)
    /// Writing the output failed for another reason. `reason` names the
    /// system's error and no other path.
    case outputWriteFailed(path: String, reason: String)
    /// A file the run needs (the script, its template, the reference) exists
    /// but cannot be read.
    case inputUnreadable(path: String, reason: String)

    public var errorDescription: String? {
        switch self {
        case .fileNotFound(let path):
            return "找不到輸入檔案: \(path)"
        case .outputExists(let path):
            // Deliberately carries no advice about HOW to permit overwriting:
            // the CLI would say `--force` and the MCP tool would say the
            // `overwrite` argument. Face-specific wording belongs on the face.
            return "輸出檔案已存在: \(path)"
        case .outputIsDirectory(let path):
            // Says DIRECTORY, and offers no overwrite advice on purpose. The
            // old message called this an existing 檔案, which steered the
            // operator into passing the very flag that destroyed the tree.
            return "輸出路徑是一個目錄，不是檔案: \(path)"
        case .unknownSlotNames(let names):
            return "腳本沒有宣告這些 slot: \(Self.list(names))"
        case .wrongSlotValueType(let name, let expectsList):
            return "slot 的值型別不符: \(Self.list([name])) 要的是\(expectsList ? "字串清單" : "一個字串")"
        case .unknownOperations(let types):
            return "腳本含有不支援的操作（op_type）: \(Self.list(types))"
        case .templateChanged(let path, let expected, let actual):
            return "範本檔案和產生腳本時不同: \(path)（腳本記錄的 SHA-256 是 \(expected)，檔案是 \(actual)）"
        case .outputIsTemplate(let path):
            return "輸出路徑就是腳本的範本，寫出會覆蓋它: \(path)"
        case .outputDirectoryMissing(let path):
            return "輸出資料夾不存在: \(path)"
        case .outputDirectoryNotWritable(let path):
            return "沒有寫入輸出資料夾的權限: \(path)"
        case .outputNameTooLong(let path):
            return "輸出檔名或路徑太長，檔案系統不接受: \(path)"
        case .outputWriteFailed(let path, let reason):
            return "無法寫出檔案: \(path)（\(reason)）"
        case .inputUnreadable(let path, let reason):
            return "無法讀取檔案: \(path)（\(reason)）"
        }
    }
}

extension ScriptPipelineError {
    /// Both lists come from a file, so each name is escaped and shortened.
    private static func list(_ names: [String]) -> String {
        names.map { ZipHelper.displayName($0) }.joined(separator: "、")
    }
}

/// Runs `read` on the file at `path` and turns a file-system or ZIP error into
/// `ScriptPipelineError.inputUnreadable` (#108). The library's own errors,
/// such as `WordError`, already say what is wrong and pass through.
private func readingInput<T>(_ path: String, _ read: () throws -> T) throws -> T {
    do {
        return try read()
    } catch is Archive.ArchiveError {
        throw ScriptPipelineError.inputUnreadable(path: path, reason: "not a readable ZIP package")
    } catch let error where isFileSystemError(error) {
        throw ScriptPipelineError.inputUnreadable(path: path, reason: ZipHelper.describeWithoutPaths(error))
    }
}

/// Runs `write`, which puts the output at `output` or its staging file beside
/// it, and turns a file-system error into one that names the output the
/// caller asked for (#108). The staging file is not the caller's business.
private func writingOutput<T>(to output: URL, path: String, _ write: () throws -> T) throws -> T {
    do {
        return try write()
    } catch let error where isFileSystemError(error) {
        let folder = output.deletingLastPathComponent().path
        // Asked of the folder, not read off the error: the package is put
        // together in the temporary directory first, and a failure there has
        // the same codes.
        guard FileManager.default.fileExists(atPath: folder) else {
            throw ScriptPipelineError.outputDirectoryMissing(folder)
        }
        guard FileManager.default.isWritableFile(atPath: folder) else {
            throw ScriptPipelineError.outputDirectoryNotWritable(folder)
        }
        if pathIsTooLong(output) { throw ScriptPipelineError.outputNameTooLong(path) }
        let code = error as NSError
        if code.domain == NSCocoaErrorDomain, code.code == CocoaError.Code.fileWriteFileExists.rawValue {
            throw ScriptPipelineError.outputExists(path)
        }
        throw ScriptPipelineError.outputWriteFailed(path: path, reason: ZipHelper.describeWithoutPaths(error))
    }
}

private func isFileSystemError(_ error: Error) -> Bool {
    if error is CocoaError || error is POSIXError { return true }
    let domain = (error as NSError).domain
    return domain == NSCocoaErrorDomain || domain == NSPOSIXErrorDomain
}

/// Whether the file system refuses to look `url` up because of its length.
/// The limit differs between volumes, so it is asked, not computed.
private func pathIsTooLong(_ url: URL) -> Bool {
    var status = stat()
    return lstat(url.path, &status) != 0 && errno == ENAMETOOLONG
}

/// Whether two paths lead to one existing file, through links, letter case or
/// `..` alike.
private func isSameFile(_ a: URL, _ b: URL) -> Bool {
    func identity(_ url: URL) -> [NSNumber]? {
        let path = url.resolvingSymlinksInPath().path
        guard let attributes = try? FileManager.default.attributesOfItem(atPath: path),
              let volume = attributes[.systemNumber] as? NSNumber,
              let file = attributes[.systemFileNumber] as? NSNumber else { return nil }
        return [volume, file]
    }
    guard let first = identity(a), let second = identity(b) else { return false }
    return first == second
}

/// The full path of a script's template, or nil when `path` leads out of the
/// script's folder. The path comes from the script's text, so it is checked
/// here as well as by the importer before any file is touched: a script must
/// not be able to ask about, or read, files elsewhere on the machine.
private func templatePath(_ path: String, inFolderOf script: URL) -> String? {
    let folder = script.deletingLastPathComponent()
    let joined = folder.appendingPathComponent(path).path
    #if canImport(System)
    let candidate = FilePath(joined)
    if candidate.lexicallyNormalized().starts(with: FilePath(folder.path).lexicallyNormalized()) {
        return candidate.string
    }
    return nil
    #else
    let base = folder.standardizedFileURL.path
    let normalized = URL(fileURLWithPath: joined).standardizedFileURL.path
    return normalized.hasPrefix(base.hasSuffix("/") ? base : base + "/") ? joined : nil
    #endif
}

/// Rewrites every run-only op ID in a replay failure message as the script's
/// own reference for that operation (#261): the `op_id` when the script wrote
/// one, and the script line either way. Text that names no replayed op is
/// returned unchanged. `origins` is positional (`origins[i]` belongs to
/// `log.entries[i]`); when it does not line up with the log the operation is
/// named by its position in the script instead of by a line.
func describingScriptOperations(
    in message: String,
    replayOpIDs: [UUID],
    log: OperationLog,
    origins: [ScriptImporter.OpOrigin]
) -> String {
    var result = message
    let originsLineUp = origins.count == log.entries.count
    for (index, replayID) in replayOpIDs.enumerated() where index < log.entries.count {
        let token = replayID.uuidString
        guard result.contains(token) else { continue }
        let reference: String
        switch originsLineUp ? origins[index] : nil {
        case let origin?:
            // Spelled as in the script, so searching the script finds it.
            reference = origin.scriptOpID.map { "\($0) (script line \(origin.line))" }
                ?? "at script line \(origin.line)"
        case nil:
            reference = "#\(index + 1) of \(log.entries.count) in the script"
        }
        result = result.replacingOccurrences(of: token, with: reference)
    }
    return result
}

/// `.mdocx.swift` script → rebuilt docx. When `verifyAgainst` names a
/// reference docx, the rebuilt XML part set is compared for Stage-B byte
/// equality and the verdict (with broken part paths) rides the result.
///
/// This is the single execution entry point for the script pipeline: both
/// the `macdoc word render` CLI command and che-word-mcp's `execute_script`
/// tool call it rather than reimplementing the orchestration. Keeping one
/// implementation is what makes the two faces agree by construction instead
/// of by convention — and that is why the overwrite gate below lives HERE
/// rather than on either wrapper. A guard bolted onto one face is, by
/// definition, outside the parity the shared implementation buys; that is
/// exactly how the MCP face came to have no overwrite protection at all.
///
/// Ordering contract: the reference is read and pinned in memory BEFORE the
/// output is written. This (a) makes `outputPath == verifyAgainst` compare
/// against the PRE-write reference bytes instead of the run's own output
/// (which would be a guaranteed false-positive `verified: true`), and
/// (b) surfaces a mistyped reference path before any write side effect.
/// The staging write below independently protects (a) as well; both are kept
/// so the invariant does not rest on a single mechanism.
///
/// Publication contract: the rebuilt package is written to a staging path in
/// the output's own directory and moved onto `outputPath` only once the
/// verdict passes, or when no verification was asked for. A failing verdict
/// therefore leaves `outputPath` exactly as it was found — holding its former
/// contents, or holding nothing. Same-directory staging keeps that final move
/// atomic; staging under the system temporary directory would frequently
/// cross a filesystem boundary and degrade the move into a copy.
///
/// - Parameter overwrite: permits replacing an existing file at `outputPath`.
///   Defaults to refusing, so a caller who forgets it is protected rather
///   than destructive. Note that supplying one path as both `outputPath` and
///   `verifyAgainst` necessarily targets an existing file and therefore
///   requires this to be set.
/// - Parameter slotValues: values for the script's slots, by name. Each one
///   replaces the script's own call-site argument and is held to the same
///   rules; slots not named keep the script's value. A name the script does
///   not declare throws `ScriptPipelineError.unknownSlotNames`.
///
/// A script that refers to its template (`// @template`, macdoc#329) finds it
/// in the folder the script is in or below it, not relative to the working
/// directory. The file must have the digest the script records, and `outputPath` must not be
/// that file, whatever `overwrite` says.
///
/// A file-system failure is a `ScriptPipelineError` like every other refusal
/// here, and names a path the caller gave, never the staging file (#108).
///
/// An operation whose `op_type` this version does not know throws
/// `ScriptPipelineError.unknownOperations`: the replay would skip it, and the
/// document would lack whatever it was meant to add without anyone being told
/// (macdoc#324).
public func scriptPipelineExecute(
    scriptPath: String,
    outputPath: String,
    verifyAgainst: String? = nil,
    overwrite: Bool = false,
    formattingProfile: DocumentFormattingProfile? = nil,
    slotValues: [String: SlotValue] = [:]
) throws -> ScriptExecuteResult {
    let fm = FileManager.default
    let scriptURL = URL(fileURLWithPath: scriptPath)
    let outputURL = URL(fileURLWithPath: outputPath)

    // --- Guards, cheapest first. Nothing below here has a side effect until
    // the staging write, and none of these guards costs a parse or a replay.
    guard fm.fileExists(atPath: scriptURL.path) else {
        throw ScriptPipelineError.fileNotFound(scriptPath)
    }
    if let referencePath = verifyAgainst,
       !fm.fileExists(atPath: URL(fileURLWithPath: referencePath).path) {
        throw ScriptPipelineError.fileNotFound(referencePath)
    }
    // Type-aware on purpose. `fileExists(atPath:)` alone answers "is something
    // here", and both this gate and the publish below then treat that as "a
    // file is here" — so a directory was refused with a message calling it a
    // 檔案, and `overwrite` went on to replace the whole tree with the rebuilt
    // docx, reporting success. Measured against the 0.6.0 release too, so this
    // long predates the staging rework. The two-argument form is already the
    // idiom elsewhere in this package (see ZipHelper).
    var outputIsDirectory: ObjCBool = false
    let outputPresent = fm.fileExists(atPath: outputURL.path, isDirectory: &outputIsDirectory)
    if outputPresent, outputIsDirectory.boolValue {
        // Refused regardless of `overwrite`: that flag means "replace the
        // existing FILE", and no reading of it authorises deleting a directory.
        throw ScriptPipelineError.outputIsDirectory(outputPath)
    }
    guard overwrite || !outputPresent else {
        throw ScriptPipelineError.outputExists(outputPath)
    }

    let outputFolder = outputURL.deletingLastPathComponent().path
    var folderIsDirectory: ObjCBool = false
    guard fm.fileExists(atPath: outputFolder, isDirectory: &folderIsDirectory), folderIsDirectory.boolValue else {
        throw ScriptPipelineError.outputDirectoryMissing(outputFolder)
    }
    if pathIsTooLong(outputURL) { throw ScriptPipelineError.outputNameTooLong(outputPath) }

    let source = try readingInput(scriptPath) { try String(contentsOf: scriptURL, encoding: .utf8) }
    let (log, origins) = try ScriptImporter.parseWithOrigins(
        source: source, slotValues: slotValues,
        templateLoader: { path, sha256 in
            guard let found = templatePath(path, inFolderOf: scriptURL) else {
                throw ScriptPipelineError.fileNotFound(path)
            }
            let templateURL = URL(fileURLWithPath: found)
            guard fm.fileExists(atPath: templateURL.path) else {
                throw ScriptPipelineError.fileNotFound(templateURL.path)
            }
            if isSameFile(templateURL, outputURL) {
                throw ScriptPipelineError.outputIsTemplate(outputPath)
            }
            // Hashed and read from the same bytes: the file may change in
            // between.
            let template = try readingInput(templateURL.path) { try Data(contentsOf: templateURL) }
            let actual = SidecarStore.sha256Hex(of: template)
            guard actual == sha256 else {
                throw ScriptPipelineError.templateChanged(
                    path: templateURL.path, expectedSHA256: sha256, actualSHA256: actual)
            }
            return try readingInput(templateURL.path) { try RawPartChannel.readAllParts(from: template) }
        })
    var unknownOperations: [String] = []
    for entry in log.entries {
        if case .unknown(let opType, _) = entry.op, !unknownOperations.contains(opType) {
            unknownOperations.append(opType)
        }
    }
    guard unknownOperations.isEmpty else {
        throw ScriptPipelineError.unknownOperations(unknownOperations)
    }

    // Pin the reference BEFORE any write (see ordering contract above).
    var reference: [String: Data]?
    if let referencePath = verifyAgainst {
        reference = try readingInput(referencePath) {
            try RawPartChannel.readAllParts(from: URL(fileURLWithPath: referencePath))
        }
    }

    var document = WordDocument.emptyAuthoringDocument()
    // #261: the replay runs under op IDs generated here, as it always has
    // (IDs derived from them, such as a comment's paraId, are unchanged). A
    // failure names the op by that run-only ID, which appears nowhere in the
    // script, so the ID is translated back to the script's own `op_id` and
    // line before the error leaves this function.
    let replayOpIDs = log.entries.map { _ in UUID() }
    do {
        try document.apply(operations: log.entries.map(\.op), opIDs: replayOpIDs)
    } catch EditError.operationLogFailure(let underlying) {
        throw EditError.operationLogFailure(
            underlying: describingScriptOperations(
                in: underlying, replayOpIDs: replayOpIDs, log: log, origins: origins))
    }
    if let formattingProfile {
        try document.applyFormattingProfile(formattingProfile, context: .existingDocument)
    }

    // Staging lives beside the output so the publish below is a rename, not
    // a cross-device copy. Removed on every path — including the failing
    // verdict, which is the whole point of staging in the first place.
    // The name does not contain the output's own (#108): that made the
    // staging name longer than the output's, so an output name the file
    // system accepts could still fail.
    let stagingURL = outputURL
        .deletingLastPathComponent()
        .appendingPathComponent(".mdocx-staging-\(UUID().uuidString)")
    defer { try? fm.removeItem(at: stagingURL) }
    try writingOutput(to: outputURL, path: outputPath) { try document.writeAuthoringPackage(to: stagingURL) }

    // The branch is on `overwrite`, NOT on whether the output currently
    // exists. Branching on existence re-opens the gate at write time: if the
    // gate passed because nothing was there, and a file appeared during the
    // parse/replay/stage window, an existence-branch would take the
    // `replaceItemAt` path — which succeeds unconditionally on a plain file —
    // and silently destroy it despite the caller having asked us not to
    // overwrite anything. Measured: replaceItemAt replaced a concurrently
    // created file without error. Keying on `overwrite` means the refusing
    // caller always takes `moveItem`, which fails when the destination exists,
    // so the concurrent file survives.
    func publish() throws {
        // Re-checked at write time: the gate above runs before the replay, so a
        // directory created during that window would otherwise reach
        // replaceItemAt — which accepts a directory destination and succeeds.
        var isDirNow: ObjCBool = false
        if fm.fileExists(atPath: outputURL.path, isDirectory: &isDirNow), isDirNow.boolValue {
            throw ScriptPipelineError.outputIsDirectory(outputPath)
        }
        try writingOutput(to: outputURL, path: outputPath) {
            if overwrite, fm.fileExists(atPath: outputURL.path) {
                try fm.replaceFile(at: outputURL, with: stagingURL)
            } else {
                try fm.moveItem(at: stagingURL, to: outputURL)
            }
        }
    }

    guard let reference else {
        try publish()
        return ScriptExecuteResult(written: outputPath, verified: nil, brokenParts: [])
    }

    let rebuilt = try RawPartChannel.readAllParts(from: stagingURL)
    let broken = PartFidelity.compareParts(reference: reference, rebuilt: rebuilt)
        .filter { !$0.isEqual }
        .map(\.partPath)
        .sorted()

    guard broken.isEmpty else {
        // Publish nothing. `written` is nil rather than the requested path,
        // because that path was not written.
        return ScriptExecuteResult(written: nil, verified: false, brokenParts: broken)
    }
    try publish()
    return ScriptExecuteResult(written: outputPath, verified: true, brokenParts: [])
}
