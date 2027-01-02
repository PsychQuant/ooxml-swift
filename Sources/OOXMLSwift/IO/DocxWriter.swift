import Foundation

/// DOCX 檔案寫入器
public struct DocxWriter {

    /// 將 WordDocument 寫入 .docx 檔案
    ///
    /// **Overlay mode** (v0.12.0+): when `document.archiveTempDir != nil`,
    /// the writer overwrites typed-model parts directly into the preserved
    /// tempDir (rather than rebuilding from a scratch tempDir), then zips
    /// the merged result. This preserves all OOXML parts the typed model
    /// does not manage (theme/, webSettings.xml, people.xml, glossary/,
    /// etc.) byte-for-byte.
    ///
    /// **Scratch mode**: when `archiveTempDir == nil` (initializer-built
    /// documents), behavior is unchanged from prior releases — writer builds
    /// a fresh scratch tempDir from typed model only.
    ///
    /// **Atomic-rename save** (v0.13.2+, closes che-word-mcp#36): bytes are
    /// written to `<url>.tmp.<UUID>` first, fsync'd, then `replaceItemAt`
    /// performs an atomic POSIX rename. The target at `url` is observable
    /// only as the full original or the full new bytes — never partial,
    /// zero-byte, or absent. Any throw (during ZIP, temp write, or rename)
    /// leaves the original at `url` byte-preserved; the temp file is cleaned
    /// up via `defer`.
    public static func write(_ document: WordDocument, to url: URL) throws {
        _ = try write(document, to: url, expectedDocxSHA256: nil)
    }

    /// Sync-aware atomic write. The generation check is intentionally made
    /// after ZIP creation, temp-file write, and fsync — immediately before
    /// the target rename — so almost all expensive work is outside the
    /// compare-and-replace window. The optional hook is test-only injection
    /// passed by value (no global mutable state).
    internal static func write(
        _ document: WordDocument,
        to url: URL,
        expectedDocxSHA256: String?,
        immediatelyBeforeGenerationCheck: (() throws -> Void)? = nil
    ) throws -> String {
        // Phase 1: compute new bytes BEFORE touching `url`. If serialization
        // throws here, the original at `url` is untouched.
        let data: Data
        if let archiveTempDir = document.archiveTempDir {
            try writeAllParts(document, to: archiveTempDir, overlayMode: true)
            data = try ZipHelper.zipToData(archiveTempDir)
        } else {
            data = try writeData(document)
        }

        // Phase 2: atomic-rename save.
        let tempURL = url.appendingPathExtension("tmp.\(UUID().uuidString)")
        defer { try? FileManager.default.removeItem(at: tempURL) }

        try data.write(to: tempURL)

        // fsync to flush kernel buffers — guarantees bytes are on disk before
        // the rename makes them the canonical target.
        let handle = try FileHandle(forWritingTo: tempURL)
        try handle.synchronize()
        try handle.close()

        try immediatelyBeforeGenerationCheck?()
        if WordLock.isLockedByWord(url) {
            throw SyncError.fileLockedByWord(
                lockURL: WordLock.lockFileURL(for: url))
        }
        if let expectedDocxSHA256 {
            let actual = SidecarStore.sha256Hex(of: try Data(contentsOf: url))
            guard actual == expectedDocxSHA256 else {
                throw SyncError.externalGenerationChanged(
                    expectedSHA256: expectedDocxSHA256,
                    actualSHA256: actual)
            }
        }

        // POSIX `rename(2)` (same volume) or copy+delete fallback (cross-volume).
        // Atomic at the kernel level: external observers see either the original
        // bytes or the new bytes at `url`, never an intermediate state.
        try FileManager.default.replaceFile(at: url, with: tempURL)
        // Return the digest of the bytes we prepared and renamed. Re-reading
        // the live URL here would let a post-rename external replacement be
        // mistaken for this writer's generation by rollback code.
        return SidecarStore.sha256Hex(of: data)
    }

    /// 將 WordDocument 壓縮成 in-memory .docx bytes（不落地）
    ///
    /// In-memory variant always uses scratch mode (no source archive to
    /// preserve from). Callers wanting overlay-mode preservation MUST use
    /// `write(_:to:)` instead.
    public static func writeData(_ document: WordDocument) throws -> Data {
        let tempDir = FileManager.default.temporaryDirectory
            .appendingPathComponent("che-word-mcp")
            .appendingPathComponent(UUID().uuidString)

        try FileManager.default.createDirectory(at: tempDir, withIntermediateDirectories: true)
        defer { ZipHelper.cleanup(tempDir) }

        try writeAllParts(document, to: tempDir, overlayMode: false)
        return try ZipHelper.zipToData(tempDir)
    }

    /// Materializes legacy typed mutations into lossless trees without
    /// touching the document's preserved archive. Operation replay uses this
    /// bridge only when a typed mutation made a previously loaded tree stale.
    /// Overlay documents are staged from an isolated archive copy so package
    /// metadata and unknown children follow the same preservation path as a
    /// real save.
    internal static func materializeTypedTrees(
        _ document: WordDocument,
        parts: Set<String>
    ) throws -> [String: XmlTree] {
        guard !parts.isEmpty else { return [:] }
        let root = FileManager.default.temporaryDirectory
            .appendingPathComponent("che-word-mcp")
            .appendingPathComponent("typed-tree-refresh-\(UUID().uuidString)")
        let staging = root.appendingPathComponent("package")
        try FileManager.default.createDirectory(
            at: root, withIntermediateDirectories: true)
        defer { ZipHelper.cleanup(root) }

        let overlayMode = document.archiveTempDir != nil
        if let archive = document.archiveTempDir {
            try FileManager.default.copyItem(at: archive, to: staging)
        } else {
            try FileManager.default.createDirectory(
                at: staging, withIntermediateDirectories: true)
        }
        try writeAllParts(document, to: staging, overlayMode: overlayMode)

        var result: [String: XmlTree] = [:]
        for part in parts {
            guard isSafeRelativeOOXMLPath(part) else {
                throw EditError.operationLogFailure(
                    underlying: "unsafe typed part path: \(part)")
            }
            let fileURL = staging.appendingPathComponent(part)
            guard FileManager.default.fileExists(atPath: fileURL.path) else {
                continue // Binary/new absent parts have no XmlTree projection.
            }
            let data = try Data(contentsOf: fileURL)
            let mustBeXML = document.xmlTrees[part] != nil
                || part == "[Content_Types].xml"
                || part.hasSuffix(".xml")
                || part.hasSuffix(".rels")
            if mustBeXML {
                result[part] = try XmlTreeReader.parse(data)
            }
        }
        return result
    }

    /// 將 WordDocument 的所有 OOXML parts 寫到指定目錄（共享 pipeline）
    ///
    /// - Parameters:
    ///   - overlayMode: when `true`, `[Content_Types].xml` is computed via
    ///     `ContentTypesOverlay` to preserve original Override entries for
    ///     unknown parts (theme, webSettings, etc.). When `false`, all
    ///     part XMLs are emitted from typed model only (scratch mode).
    /// PsychQuant/ooxml-swift#196: scans every location that serializes
    /// tables — body, headers, footers, footnotes, endnotes — for a table
    /// whose OWN nesting depth (`Table.measuredNestingDepth()`) exceeds
    /// `Table.maxSerializationDepth`, and throws BEFORE any bytes are
    /// written if one is found. Read-only; zero side effects either way.
    ///
    /// `Table.toXML(depth:)`'s own guard (added by #195) stays in place as
    /// a last-resort defense against stack overflow — it silently
    /// truncates the excess nesting rather than throwing, because by the
    /// time it runs mid-serialization there is no way to fail loud without
    /// leaving a half-written package. This scan is the loud version: it
    /// runs first, reads only, and either refuses cleanly or lets the
    /// write proceed exactly as before. Before this scan existed, a table
    /// built past the limit produced a package that silently dropped the
    /// excess nested tables while `DocxWriter.write` still reported
    /// success — the exact silent-data-loss shape #196 exists to close.
    ///
    /// Only reachable via a table built directly through the public struct
    /// API (`TableCell.nestedTables` is a plain array setter with no depth
    /// validation of its own) or `resyncBodyFromDocumentTree()` (re-types
    /// `Table(xmlNode:)` values straight from a live tree, bypassing
    /// `parseTable` entirely) — `DocxReader.parseTable`'s own
    /// `MAX_TABLE_NEST_DEPTH = 5` guard means anything read from disk
    /// through the normal reader path can never arrive here already too
    /// deep (5 < `Table.maxSerializationDepth` == 10).
    ///
    /// `word/comments.xml` is not scanned: `Comment.text` is a plain
    /// `String` (see `Comment.swift`) — `CommentsCollection` has no
    /// `[BodyChild]`/`Table` surface to walk, so it cannot carry a table at
    /// any depth.
    private static func validateTableNestingDepthBeforeWrite(_ document: WordDocument) throws {
        var worstDepth = 0

        func scanBodyChildren(_ children: [BodyChild]) {
            for child in children {
                switch child {
                case .table(let table):
                    worstDepth = max(worstDepth, table.measuredNestingDepth())
                case .contentControl(_, let inner):
                    scanBodyChildren(inner)
                case .paragraph, .bookmarkMarker, .rawBlockElement:
                    continue
                }
            }
        }

        scanBodyChildren(document.body.children)
        for header in document.headers { scanBodyChildren(header.bodyChildren) }
        for footer in document.footers { scanBodyChildren(footer.bodyChildren) }
        for footnote in document.footnotes.footnotes { scanBodyChildren(footnote.bodyChildren) }
        for endnote in document.endnotes.endnotes { scanBodyChildren(endnote.bodyChildren) }

        guard worstDepth <= Table.maxSerializationDepth else {
            throw WordError.nestedTooDeep(depth: worstDepth, max: Table.maxSerializationDepth)
        }
    }

    private static func writeAllParts(_ source: WordDocument, to tempDir: URL, overlayMode: Bool) throws {
        // PsychQuant/ooxml-swift#196: depth scan runs BEFORE anything else in
        // this function — including `createDirectoryStructure` — so a
        // document that would exceed `Table.maxSerializationDepth` is
        // refused with zero filesystem side effects, not just zero written
        // part bytes.
        try validateTableNestingDepthBeforeWrite(source)

        // Local materialization copy: parts emitted through the typed-writer
        // bridge get their fresh tree written back here so every part that
        // reaches the package comes out of serialize(xmlTrees[part]). The
        // caller's document is unchanged (same staleness contract as 0.x).
        var document = source
        try createDirectoryStructure(at: tempDir)

        let hasNumbering = !document.numbering.abstractNums.isEmpty
        let hasHeaders = !document.headers.isEmpty
        let hasFooters = !document.footers.isEmpty
        let dirty = document.modifiedParts
        // v1.0 (word-aligned-state-sync task 6.2): every XML part emitted by
        // a typed writer this save is re-treed at the end of this function —
        // the bytes that reach the package always come out of
        // XmlTreeWriter.serialize. Collect the paths as branches run.
        var typedWrittenParts: [String] = []

        // A comments / footnotes / endnotes part is written when the typed
        // model holds entries for it. An empty list in overlay mode means one
        // of two things: the model emptied the part (the last comment was
        // deleted), so the entries still in the source have to go, or the
        // model never read anything from it (a notes part with separators
        // only), so the source part stays as it is.
        func writesCollection(_ part: String, entry: String, isEmpty: Bool) -> Bool {
            guard overlayMode else { return !isEmpty }
            guard dirty.contains(part) else { return false }
            return !isEmpty || archivedPart(part, hasEntries: entry, in: document)
        }

        // v0.13.0+: in overlay mode every typed-part writer is gated by the
        // corresponding part path appearing in `dirty`. Scratch mode (no
        // archiveTempDir) writes everything unconditionally to preserve prior
        // behavior. The helper computes new typed parts not declared in the
        // original Content_Types so writeContentTypes still runs when the typed
        // model added (e.g.) a fresh header/footer/image even if the dirty set
        // doesn't explicitly contain `[Content_Types].xml`.
        let needsContentTypes = !overlayMode
            || dirty.contains("[Content_Types].xml")
            || hasNewTypedParts(document)
        let needsDocumentRels = !overlayMode
            || dirty.contains("word/_rels/document.xml.rels")
            || hasNewTypedRelationships(document)

        // PsychQuant/macdoc#196: the shared pre-write relationship gate runs
        // before the first part is written. The relationships this save
        // starts from are, in the precedence the writes below apply: a
        // refreshed live tree (written last), else the typed writer's output,
        // else the archive's own file.
        let relsPath = "word/_rels/document.xml.rels"
        var relsTree = document.treeFreshParts.contains(relsPath) && (!overlayMode || dirty.contains(relsPath))
            ? document.xmlTrees[relsPath] : nil
        if overlayMode, let tree = relsTree {
            // The tree is published as it is, and a part added through the
            // typed API after the last operation is not in it yet.
            relsTree = registeringNewParts(of: document, in: tree)
            document.xmlTrees[relsPath] = relsTree
        }
        if overlayMode { try refuseReplacingUnreadPart(document) }
        try source.validateRelationshipsBeforeWrite(rewritesRelationships: needsDocumentRels || relsTree != nil) {
            if let relsTree { return try XmlTreeWriter.serialize(relsTree) }
            if needsDocumentRels { return Data(try documentRelationshipsXML(document).utf8) }
            guard let archive = document.archiveTempDir else { return nil }
            let url = archive.appendingPathComponent(relsPath)
            return FileManager.default.fileExists(atPath: url.path) ? try Data(contentsOf: url) : nil
        }

        // A header or footer deleted from the model (che-word-mcp#303) leaves
        // the package with its relationship, which the merge below drops.
        let deletedParts = overlayMode && needsDocumentRels && relsTree == nil ? deletedContainerParts(of: document) : []
        defer {
            for part in deletedParts { try? FileManager.default.removeItem(at: tempDir.appendingPathComponent(part)) }
        }

        if needsContentTypes {
            try writeContentTypes(to: tempDir, document: document, overlayMode: overlayMode)
            typedWrittenParts.append(contentsOf: ["[Content_Types].xml"])
        }
        if !overlayMode {
            // Scratch mode emits a fresh _rels/.rels. Overlay mode keeps the
            // source's and adds a row only for a properties part this save
            // adds to the package.
            try writeRelationships(to: tempDir)
            typedWrittenParts.append(contentsOf: ["_rels/.rels"])
        } else {
            try registerNewPropertiesParts(of: &document, in: tempDir)
        }
        if needsDocumentRels {
            try writeDocumentRelationships(to: tempDir, document: document)
            typedWrittenParts.append(contentsOf: ["word/_rels/document.xml.rels"])
        }
        if !overlayMode || dirty.contains("word/document.xml") {
            // v1.0 task 6.2/6.3: for reducer-refreshed parts the live tree
            // IS the content source (unknown content the typed model can't
            // represent lives there). Parts mutated through the legacy
            // direct-typed surface re-emit via the typed writer + re-tree
            // bridge (rawChildren keeps their unknown rPr children alive
            // until that surface finishes migrating to ops).
            if !document.treeFreshParts.contains("word/document.xml") {
                try writeDocument(document, to: tempDir)
                typedWrittenParts.append(contentsOf: ["word/document.xml"])
            }
            try finalizePartFromTree("word/document.xml", document: &document, tempDir: tempDir)
        }
        if !overlayMode || dirty.contains("word/styles.xml") {
            if !document.treeFreshParts.contains("word/styles.xml") {
                try writeStyles(document.styles, latentStyles: document.latentStyles, to: tempDir)
                typedWrittenParts.append(contentsOf: ["word/styles.xml"])
            }
            try finalizePartFromTree("word/styles.xml", document: &document, tempDir: tempDir)
        }
        if !overlayMode || dirty.contains("word/settings.xml") {
            if !document.treeFreshParts.contains("word/settings.xml") {
                try writeSettings(document, to: tempDir)
                typedWrittenParts.append(contentsOf: ["word/settings.xml"])
            }
            try finalizePartFromTree("word/settings.xml", document: &document, tempDir: tempDir)
        }
        if !overlayMode || dirty.contains("word/fontTable.xml") {
            try writeFontTable(to: tempDir)
            typedWrittenParts.append(contentsOf: ["word/fontTable.xml"])
        }
        if !overlayMode || dirty.contains("docProps/core.xml") {
            if !document.treeFreshParts.contains("docProps/core.xml") {
                try writeCoreProperties(document.properties, fallback: document.timestampForUnsetProperties ?? Date(), to: tempDir)
                typedWrittenParts.append(contentsOf: ["docProps/core.xml"])
            }
            try finalizePartFromTree("docProps/core.xml", document: &document, tempDir: tempDir)
        }
        if !overlayMode || dirty.contains("docProps/app.xml") {
            try writeAppProperties(to: tempDir)
            typedWrittenParts.append(contentsOf: ["docProps/app.xml"])
        }

        if hasNumbering, !overlayMode || dirty.contains("word/numbering.xml") {
            if !document.treeFreshParts.contains("word/numbering.xml") {
                try writeNumbering(document.numbering, to: tempDir)
                typedWrittenParts.append(contentsOf: ["word/numbering.xml"])
            }
            try finalizePartFromTree("word/numbering.xml", document: &document, tempDir: tempDir)
        }
        if hasHeaders {
            for header in document.headers {
                if !overlayMode || dirty.contains("word/\(header.fileName)") {
                    if !document.treeFreshParts.contains("word/\(header.fileName)") {
                        try writeHeader(header, to: tempDir)
                        typedWrittenParts.append(contentsOf: [
                            "word/\(header.fileName)", "word/_rels/\(header.fileName).rels"])
                    }
                    try finalizePartFromTree("word/\(header.fileName)", document: &document, tempDir: tempDir)
                }
            }
        }
        if hasFooters {
            for footer in document.footers {
                if !overlayMode || dirty.contains("word/\(footer.fileName)") {
                    if !document.treeFreshParts.contains("word/\(footer.fileName)") {
                        try writeFooter(footer, to: tempDir)
                        typedWrittenParts.append(contentsOf: [
                            "word/\(footer.fileName)", "word/_rels/\(footer.fileName).rels"])
                    }
                    try finalizePartFromTree("word/\(footer.fileName)", document: &document, tempDir: tempDir)
                }
            }
        }
        if !document.images.isEmpty {
            // Image binary writing is per-image — only re-emit images whose
            // media path is dirty (covers new image insertion). Existing source
            // images are already in the preserved archive.
            if overlayMode {
                try writeNewImages(document.images, to: tempDir, dirty: dirty)
            } else {
                try writeImages(document.images, to: tempDir)
            }
        }
        if writesCollection("word/comments.xml", entry: "comment", isEmpty: document.comments.comments.isEmpty) {
            if !document.treeFreshParts.contains("word/comments.xml") {
                try writeComments(document.comments, to: tempDir)
                typedWrittenParts.append(contentsOf: ["word/comments.xml"])
            }
            try finalizePartFromTree("word/comments.xml", document: &document, tempDir: tempDir)
        }
        let replacesExtended = overlayMode && archivedExtendedCommentsAreStale(in: document)
        if let extXML = document.comments.toExtendedXML(evenWithoutState: replacesExtended),
           !overlayMode || overlayWrites("word/commentsExtended.xml", document) {
            try writeCommentsExtended(extXML, to: tempDir)
            typedWrittenParts.append(contentsOf: ["word/commentsExtended.xml"])
        }
        if writesCollection("word/footnotes.xml", entry: "footnote", isEmpty: document.footnotes.footnotes.isEmpty) {
            if !document.treeFreshParts.contains("word/footnotes.xml") {
                try writeFootnotes(document.footnotes, to: tempDir)
                typedWrittenParts.append(contentsOf: ["word/footnotes.xml", "word/_rels/footnotes.xml.rels"])
            }
            try finalizePartFromTree("word/footnotes.xml", document: &document, tempDir: tempDir)
        }
        if writesCollection("word/endnotes.xml", entry: "endnote", isEmpty: document.endnotes.endnotes.isEmpty) {
            if !document.treeFreshParts.contains("word/endnotes.xml") {
                try writeEndnotes(document.endnotes, to: tempDir)
                typedWrittenParts.append(contentsOf: ["word/endnotes.xml", "word/_rels/endnotes.xml.rels"])
            }
            try finalizePartFromTree("word/endnotes.xml", document: &document, tempDir: tempDir)
        }

        try retreeXMLParts(typedWrittenParts, in: tempDir)

        // v1.0.2 (7.6 verify P1): op-refreshed parts with NO typed-writer
        // branch (customXml/*, theme, webSettings, …) would otherwise never
        // reach the package. Idempotent for parts the branches above already
        // emitted (same serialize output).
        for part in document.treeFreshParts.sorted() {
            guard !overlayMode || dirty.contains(part),
                  let tree = document.xmlTrees[part] else { continue }
            let fileURL = tempDir.appendingPathComponent(part)
            try FileManager.default.createDirectory(
                at: fileURL.deletingLastPathComponent(), withIntermediateDirectories: true)
            try NamespaceDeclarationRepair.serialize(tree).write(to: fileURL)
        }
        // Use the caller's freshness flags: the local typed-to-tree bridge
        // above must not disguise a typed style edit as an authoritative op.
        try source.writeFormattingParts(to: tempDir)
    }

    /// v1.0 — single-write-path finalization for one XML part. Call AFTER
    /// the typed writer ran (for non-tree-fresh parts):
    /// - tree-fresh part (reducer-refreshed): serialize the live tree,
    ///   overwriting whatever the typed writer produced.
    /// - otherwise: MATERIALIZE the typed writer's file back into the tree
    ///   (parse -> xmlTrees[part] -> mark fresh) and re-emit from the tree.
    /// Either way the bytes that reach the package come out of
    /// XmlTreeWriter.serialize and the local document copy's tree matches
    /// what was written, except for the one thing
    /// `NamespaceDeclarationRepair` adds on the way out
    /// (PsychQuant/ooxml-swift#90): an `xmlns:*` declaration on the root
    /// start tag for a prefix the part uses and nothing binds. This is the
    /// chokepoint for every part written here, whichever path produced it:
    /// the typed writers, the surgical document writer (source root tag
    /// kept) and a reducer-refreshed tree (an appended paragraph carries
    /// `w14:paraId` whether or not the source root declared `w14`).
    private static func finalizePartFromTree(
        _ part: String, document: inout WordDocument, tempDir: URL
    ) throws {
        let fileURL = tempDir.appendingPathComponent(part)
        if document.treeFreshParts.contains(part), let tree = document.xmlTrees[part] {
            try FileManager.default.createDirectory(
                at: fileURL.deletingLastPathComponent(), withIntermediateDirectories: true)
            try NamespaceDeclarationRepair.serialize(tree).write(to: fileURL)
            return
        }
        guard FileManager.default.fileExists(atPath: fileURL.path) else { return }
        let bytes = try Data(contentsOf: fileURL)
        let tree = try XmlTreeReader.parse(bytes)
        document.xmlTrees[part] = tree
        document.treeFreshParts.insert(part)
        try NamespaceDeclarationRepair.serialize(tree).write(to: fileURL)
    }

    /// v1.0 task 6.2 — the tree is the ONLY write path. Every XML part a
    /// typed writer produced this save is round-tripped bytes -> XmlTree ->
    /// serialize before packaging, so the package bytes always come out of
    /// `XmlTreeWriter.serialize` (typed writers are materializers, not disk
    /// writers). Preserved (non-dirty) parts are never touched — verbatim
    /// preservation stays byte-exact.
    private static func retreeXMLParts(_ parts: [String], in tempDir: URL) throws {
        for part in Set(parts) {
            let fileURL = tempDir.appendingPathComponent(part)
            guard FileManager.default.fileExists(atPath: fileURL.path) else { continue }
            let bytes = try Data(contentsOf: fileURL)
            let tree = try XmlTreeReader.parse(bytes)
            try NamespaceDeclarationRepair.serialize(tree).write(to: fileURL)
        }
    }

    /// True when this save writes a part the source archive's
    /// `[Content_Types].xml` does not declare. Used to gate
    /// `writeContentTypes` in overlay mode.
    ///
    /// PsychQuant/ooxml-swift#203: compared against the list of parts the
    /// writer is about to write (`typedPartDescriptors`, limited to the dirty
    /// ones), not against a hand-kept list of part kinds. The list used to
    /// name headers, footers and images only, so the first comment, footnote,
    /// endnote or list definition was written without a content type unless
    /// the mutator had marked `[Content_Types].xml` itself. A part that is not
    /// dirty is not a reason to rewrite: an untouched package stays
    /// byte-identical even when its own declarations are incomplete.
    private static func hasNewTypedParts(_ document: WordDocument) -> Bool {
        guard let tempDir = document.archiveTempDir else { return false }
        let original: ContentTypesOverlay
        do {
            original = ContentTypesOverlay(originalContentTypesXML: try String(
                contentsOf: tempDir.appendingPathComponent("[Content_Types].xml"), encoding: .utf8))
        } catch {
            return true  // Original missing — must rewrite Content_Types
        }
        let containers = Set(document.headers.map { "/word/\($0.fileName)" } + document.footers.map { "/word/\($0.fileName)" })
        for part in typedPartDescriptors(for: document, overlayMode: true) where !original.declares(part.partName) {
            if containers.contains(part.partName) { return true }
            if overlayWrites(String(part.partName.dropFirst()), document) { return true }
        }
        for image in document.images where !original.declares("/word/media/\(image.fileName)") {
            // Media additions trigger via Default extension, but if the
            // extension is new (e.g., first .webp), Content_Types must update.
            if !original.declaresDefault(forExtension: (image.fileName as NSString).pathExtension) { return true }
        }
        return false
    }

    /// Whether an overlay save writes `part`, a path like `word/comments.xml`
    /// whose content the typed model holds. `commentsExtended.xml` describes
    /// the comments, so it is written whenever they are.
    private static func overlayWrites(_ part: String, _ document: WordDocument) -> Bool {
        if document.modifiedParts.contains(part) { return true }
        return part == "word/commentsExtended.xml" && document.modifiedParts.contains("word/comments.xml")
    }

    /// Whether the package an overlay save produces has `part`: this save
    /// writes it, or the source has it.
    private static func overlayPackageWillContain(_ part: String, _ document: WordDocument) -> Bool {
        if let singleton = singletonParts(of: document).first(where: { $0.path == part }) {
            if singleton.isPresent && overlayWrites(part, document) { return true }
        } else if document.modifiedParts.contains(part) {
            return true
        }
        guard let archive = document.archiveTempDir else { return false }
        return FileManager.default.fileExists(atPath: archive.appendingPathComponent(part).path)
    }

    /// Whether the source's copy of `part` holds at least one `entry` element
    /// (`comment`, `footnote`, `endnote`) that is not a separator note.
    private static func archivedPart(_ part: String, hasEntries entry: String, in document: WordDocument) -> Bool {
        guard let archive = document.archiveTempDir,
              let data = try? Data(contentsOf: archive.appendingPathComponent(part)),
              let root = try? XmlTreeReader.parse(data).root else { return false }
        return root.children.contains { node in
            guard node.kind == .element, node.localName == entry else { return false }
            let type = node.attributes.first { $0.localName == "type" }?.value
            return type == nil || type == "normal"
        }
    }

    /// Whether the source's `commentsExtended.xml` still marks a comment as
    /// resolved or as a reply when the model has no such comment any more: the
    /// last one was reopened or deleted. Keeping the part as it is would bring
    /// the old state back.
    private static func archivedExtendedCommentsAreStale(in document: WordDocument) -> Bool {
        guard !document.comments.hasExtendedComments,
              overlayWrites("word/commentsExtended.xml", document),
              let archive = document.archiveTempDir,
              let data = try? Data(contentsOf: archive.appendingPathComponent("word/commentsExtended.xml")),
              let root = try? XmlTreeReader.parse(data).root else { return false }
        // While comments.xml stays as it is, an entry the model matched with no
        // comment says something the model never read.
        let rewritesComments = document.modifiedParts.contains("word/comments.xml")
        let known = Set(document.comments.comments.compactMap(\.paraId))
        return root.children.contains { node in
            guard node.kind == .element, node.localName == "commentEx" else { return false }
            func value(_ name: String) -> String? { node.attributes.first { $0.localName == name }?.value }
            let hasState = value("paraIdParent") != nil || ["1", "true", "on"].contains(value("done") ?? "")
            return hasState && (rewritesComments || known.contains(value("paraId") ?? ""))
        }
    }

    /// The parts besides headers, footers, images and hyperlinks whose
    /// relationship from the main part the writer adds: one per type.
    private struct SingletonPart {
        var path: String
        var type: String
        /// The typed model holds content for the part.
        var isPresent: Bool
        var target: String { String(path.dropFirst("word/".count)) }
    }

    /// The ids the writer gives the fixed-identity parts when they are free.
    private static let fixedSlotLiterals = [
        "word/styles.xml": "rId1", "word/settings.xml": "rId2",
        "word/fontTable.xml": "rId3", "word/numbering.xml": "rId4",
    ]

    private static func singletonParts(of document: WordDocument) -> [SingletonPart] {
        [
            SingletonPart(path: "word/styles.xml", type: RelationshipType.styles.rawValue, isPresent: true),
            SingletonPart(path: "word/settings.xml", type: RelationshipType.settings.rawValue, isPresent: true),
            SingletonPart(path: "word/fontTable.xml", type: RelationshipType.fontTable.rawValue, isPresent: true),
            SingletonPart(path: "word/numbering.xml", type: RelationshipType.numbering.rawValue,
                          isPresent: !document.numbering.abstractNums.isEmpty),
            SingletonPart(path: "word/comments.xml", type: CommentsCollection.relationshipType,
                          isPresent: !document.comments.comments.isEmpty),
            SingletonPart(path: "word/commentsExtended.xml", type: CommentsCollection.extendedRelationshipType,
                          isPresent: document.comments.hasExtendedComments),
            SingletonPart(path: "word/footnotes.xml", type: FootnotesCollection.relationshipType,
                          isPresent: !document.footnotes.footnotes.isEmpty),
            SingletonPart(path: "word/endnotes.xml", type: EndnotesCollection.relationshipType,
                          isPresent: !document.endnotes.endnotes.isEmpty),
        ]
    }

    /// `DocxReader` reads comments and notes at fixed paths, so a source that
    /// keeps them in another part (`word/comments2.xml`) has entries the model
    /// never listed. Word follows one relationship per type: writing a second
    /// part would take the source's entries out of the document, and its
    /// references would point at the new ones. Refused before anything is
    /// written.
    private static func refuseReplacingUnreadPart(_ document: WordDocument) throws {
        let written = singletonParts(of: document).filter {
            fixedSlotLiterals[$0.path] == nil && $0.isPresent && overlayWrites($0.path, document)
        }
        guard !written.isEmpty, let archive = document.archiveTempDir,
              let data = try? Data(contentsOf: archive.appendingPathComponent("word/_rels/document.xml.rels")) else { return }
        let rows = PackageInspector.scanRelsDescriptors(data, part: "word/_rels/document.xml.rels").descriptors
        for part in written {
            let targets = rows.filter { $0.type == part.type && $0.targetMode != "External" }
                .map { ProfileXML.normalizedRelationshipTarget($0.target) }
            guard !targets.contains("/" + part.path), let other = targets.first(where: {
                FileManager.default.fileExists(atPath: archive.appendingPathComponent(String($0.dropFirst())).path)
            }) else { continue }
            throw WordError.invalidDocx(
                "the package keeps this content in \(other), which this library does not read; writing /\(part.path) would take the existing entries out of the document (PsychQuant/ooxml-swift#203). Re-save the file from Word first.")
        }
    }

    /// `tree` (the main part's relationships) with a row for every
    /// `singletonParts` entry this save writes that no row names.
    private static func registeringNewParts(of document: WordDocument, in tree: XmlTree) -> XmlTree {
        let rows = tree.root.children.filter { $0.kind == .element && $0.localName == "Relationship" }
        func value(_ row: XmlNode, _ name: String) -> String? { row.attributeValue(prefix: nil, localName: name) }
        let targets = Set(rows.map { ProfileXML.normalizedRelationshipTarget(value($0, "Target") ?? "") })
        let types = Set(rows.compactMap { value($0, "Type") })
        let missing = singletonParts(of: document).filter {
            $0.isPresent && overlayWrites($0.path, document) && !types.contains($0.type) && !targets.contains("/" + $0.path)
        }
        return adding(missing.map { ($0.type, $0.target) }, to: tree)
    }

    /// `tree` (a relationships part) with a row for each of `relationships`.
    private static func adding(_ relationships: [(type: String, target: String)], to tree: XmlTree) -> XmlTree {
        guard !relationships.isEmpty else { return tree }
        let rows = tree.root.children.filter { $0.kind == .element && $0.localName == "Relationship" }
        let allocator = RelationshipIdAllocator(
            originalRelsXML: "", additionalReservedIds: rows.compactMap { $0.attributeValue(prefix: nil, localName: "Id") })
        let result = tree.deepCopy()
        for relationship in relationships {
            result.root.children.append(.element(
                prefix: tree.root.prefix, localName: "Relationship", namespaceURI: ProfileXML.relationshipsNS,
                attributes: [XmlAttribute(localName: "Id", value: allocator.allocate()),
                             XmlAttribute(localName: "Type", value: relationship.type),
                             XmlAttribute(localName: "Target", value: relationship.target)]))
        }
        return result
    }

    /// The package finds `docProps/core.xml` and `docProps/app.xml` through
    /// `_rels/.rels`. A source without them has no row, so the first save that
    /// writes one adds it. A source whose row names another part keeps it.
    private static func registerNewPropertiesParts(of document: inout WordDocument, in tempDir: URL) throws {
        let part = "_rels/.rels"
        let written = [("docProps/core.xml", corePropertiesRelationshipType), ("docProps/app.xml", appPropertiesRelationshipType)]
            .filter { document.modifiedParts.contains($0.0) }
        guard !written.isEmpty else { return }
        let url = tempDir.appendingPathComponent(part)
        let isFresh = document.treeFreshParts.contains(part) && document.modifiedParts.contains(part)
        let source: XmlTree
        if isFresh, let tree = document.xmlTrees[part] {
            source = tree
        } else {
            guard let data = try? Data(contentsOf: url) else { return }
            source = try XmlTreeReader.parse(data)
        }
        let rows = source.root.children.filter { $0.kind == .element && $0.localName == "Relationship" }
        func kind(_ type: String) -> String { type.components(separatedBy: "/").last ?? type }
        let kinds = Set(rows.compactMap { $0.attributeValue(prefix: nil, localName: "Type") }.map(kind))
        let missing = written.filter { !kinds.contains(kind($0.1)) }
        guard !missing.isEmpty else { return }
        let tree = adding(missing.map { ($0.1, $0.0) }, to: source)
        // A tree an operation left is published at the end of the save.
        if isFresh { document.xmlTrees[part] = tree } else { try XmlTreeWriter.serialize(tree).write(to: url) }
    }

    /// Whether a source header or footer relationship is one `DocxReader`
    /// skips because of its target, so the typed model never listed it. Its
    /// absence from the model is then not a deletion.
    private static func readerSkipsContainerRelationship(target: String, targetMode: String?) -> Bool {
        !isSafeRelativeOOXMLPath(target) || targetMode == "External"
    }

    /// True when the typed model has relationships not declared in the source
    /// archive's `word/_rels/document.xml.rels` — used to gate
    /// `writeDocumentRelationships` in overlay mode.
    ///
    /// PsychQuant/ooxml-swift#142: this used to be a raw substring search
    /// (`originalRels.contains("Id=\"\(id)\"")`), which a commented-out decoy
    /// declaration (`<!-- Id="rId9" -->`) satisfies without there being any
    /// real relationship — the rels part was then never rewritten and the
    /// new relationship silently never got declared (macdoc#175's failure
    /// shape). Membership is now checked against `PackageInspector.scanRels`'s
    /// decoded id set, the same XML-parser-based scan `documentRelationshipsXML`
    /// already trusts elsewhere in this file — comments/CDATA are structure,
    /// not text, to it, and an entity-escaped id (`rId&#57;`) decodes before
    /// comparison instead of needing to match byte-for-byte.
    private static func hasNewTypedRelationships(_ document: WordDocument) -> Bool {
        guard let tempDir = document.archiveTempDir else { return false }
        let relsURL = tempDir.appendingPathComponent("word/_rels/document.xml.rels")
        guard let originalRelsData = try? Data(contentsOf: relsURL) else {
            return true  // No source rels — emit fresh
        }
        let scan = PackageInspector.scanRels(originalRelsData, part: "word/_rels/document.xml.rels")
        guard scan.parsed else { return true }  // let the stricter checks downstream name the exact reason
        let declaredIds = Set(scan.allIds)
        for header in document.headers where !declaredIds.contains(header.id) {
            return true
        }
        for footer in document.footers where !declaredIds.contains(footer.id) {
            return true
        }
        for image in document.images where !declaredIds.contains(image.id) {
            return true
        }
        for hyperlinkRef in document.hyperlinkReferences
        where !declaredIds.contains(hyperlinkRef.relationshipId) {
            return true
        }
        // PsychQuant/ooxml-swift#203: the parts Word finds by relationship
        // type. Only a part this save writes counts, as in `hasNewTypedParts`.
        let declared = PackageInspector.scanRelsDescriptors(originalRelsData, part: "word/_rels/document.xml.rels").descriptors
        let declaredParts = Set(declared.filter { $0.targetMode != "External" }
            .map { ProfileXML.normalizedRelationshipTarget($0.target) })
        for part in singletonParts(of: document)
        where part.isPresent && overlayWrites(part.path, document) && !declaredParts.contains("/" + part.path) {
            // These keep the source's relationship whatever it targets (see
            // `resolveSlot`), so a rewrite would change nothing.
            if fixedSlotLiterals[part.path] != nil, declared.contains(where: { $0.type == part.type }) { continue }
            return true
        }
        return false
    }

    /// Overlay-mode image writer — only emits media files that are in `dirty`
    /// (i.e., images added since `DocxReader.read()`). Existing source images
    /// remain in the preserved archive untouched.
    private static func writeNewImages(_ images: [ImageReference], to baseURL: URL, dirty: Set<String>) throws {
        for image in images where dirty.contains("word/media/\(image.fileName)") {
            let url = baseURL.appendingPathComponent("word/media/\(image.fileName)")
            try image.data.write(to: url)
        }
    }

    // MARK: - Directory Structure

    private static func createDirectoryStructure(at baseURL: URL) throws {
        let directories = [
            "_rels",
            "word",
            "word/_rels",
            "word/media",  // 圖片媒體目錄
            "docProps"
        ]

        for dir in directories {
            let dirURL = baseURL.appendingPathComponent(dir)
            try FileManager.default.createDirectory(at: dirURL, withIntermediateDirectories: true)
        }
    }

    // MARK: - Content Types

    private static func writeContentTypes(to baseURL: URL, document: WordDocument, overlayMode: Bool = false) throws {
        if overlayMode, document.archiveTempDir != nil {
            try writeContentTypesOverlay(to: baseURL, document: document)
            return
        }

        let hasNumbering = !document.numbering.abstractNums.isEmpty

        var xml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
            <Default Extension="png" ContentType="image/png"/>
            <Default Extension="jpeg" ContentType="image/jpeg"/>
            <Default Extension="jpg" ContentType="image/jpeg"/>
            <Default Extension="gif" ContentType="image/gif"/>
            <Default Extension="bmp" ContentType="image/bmp"/>
            <Default Extension="tiff" ContentType="image/tiff"/>
            <Default Extension="webp" ContentType="image/webp"/>
            <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
            <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
            <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
            <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
            <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
            <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
        """

        if hasNumbering {
            xml += """
                <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
            """
        }

        // 頁首
        for header in document.headers {
            xml += """
                <Override PartName="/word/\(header.fileName)" ContentType="\(Header.contentType)"/>
            """
        }

        // 頁尾
        for footer in document.footers {
            xml += """
                <Override PartName="/word/\(footer.fileName)" ContentType="\(Footer.contentType)"/>
            """
        }

        // 註解
        if !document.comments.comments.isEmpty {
            xml += """
                <Override PartName="/word/comments.xml" ContentType="\(CommentsCollection.contentType)"/>
            """
        }

        // commentsExtended（回覆和已解決狀態）
        if document.comments.hasExtendedComments {
            xml += """
                <Override PartName="/word/commentsExtended.xml" ContentType="\(CommentsCollection.extendedContentType)"/>
            """
        }

        // 腳註
        if !document.footnotes.footnotes.isEmpty {
            xml += """
                <Override PartName="/word/footnotes.xml" ContentType="\(FootnotesCollection.contentType)"/>
            """
        }

        // 尾註
        if !document.endnotes.endnotes.isEmpty {
            xml += """
                <Override PartName="/word/endnotes.xml" ContentType="\(EndnotesCollection.contentType)"/>
            """
        }

        xml += "</Types>"

        let url = baseURL.appendingPathComponent("[Content_Types].xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    /// Overlay-mode `[Content_Types].xml`: read original from preserved
    /// archive tempDir, compute typed-parts list, merge via
    /// `ContentTypesOverlay`, write merged result. Preserves Overrides for
    /// theme / webSettings / people / glossary / etc. that the typed model
    /// does not manage.
    private static func writeContentTypesOverlay(to baseURL: URL, document: WordDocument) throws {
        guard let archiveTempDir = document.archiveTempDir else {
            // Caller verified non-nil; defensive fallback to scratch mode.
            try writeContentTypes(to: baseURL, document: document, overlayMode: false)
            return
        }
        let originalCT = (try? String(
            contentsOf: archiveTempDir.appendingPathComponent("[Content_Types].xml"),
            encoding: .utf8
        )) ?? ""
        let overlay = ContentTypesOverlay(originalContentTypesXML: originalCT)
        // A part the source already declares keeps the content type it has
        // there: the main part of a template or a macro-enabled document has
        // another one than the typed list names.
        var parts = typedPartDescriptors(for: document, overlayMode: true).map {
            PartDescriptor(partName: $0.partName, contentType: overlay.contentType(of: $0.partName) ?? $0.contentType)
        }
        // A part the typed model reads as empty (a notes part with only
        // separators) or never read (a header behind an absolute Target) is
        // not a deleted part: while it is in the package it keeps its
        // declaration (PsychQuant/ooxml-swift#203).
        let unreadContainers = unreadContainerParts(originalCTSource: archiveTempDir)
        let emitted = Set(parts.map(\.partName))
        for partName in overlay.declaredPartNames where !emitted.contains(partName) {
            let isSingleton = singletonParts(of: document).contains { "/" + $0.path == partName }
            guard isSingleton || unreadContainers.contains(partName),
                  overlayPackageWillContain(String(partName.dropFirst()), document),
                  let contentType = overlay.contentType(of: partName) else { continue }
            parts.append(PartDescriptor(partName: partName, contentType: contentType))
        }
        let merged = overlay.merge(
            typedParts: parts,
            typedManagedPatterns: typedManagedPatternsForOverlay(document)
        )
        let url = baseURL.appendingPathComponent("[Content_Types].xml")
        try merged.write(to: url, atomically: true, encoding: .utf8)
    }

    /// The header and footer parts of the source that `DocxReader` skips
    /// because of their relationship's target.
    private static func unreadContainerParts(originalCTSource archive: URL) -> Set<String> {
        let part = "word/_rels/document.xml.rels"
        guard let data = try? Data(contentsOf: archive.appendingPathComponent(part)) else { return [] }
        let containerTypes = [Header.relationshipType, Footer.relationshipType]
        return Set(PackageInspector.scanRelsDescriptors(data, part: part).descriptors
            .filter { containerTypes.contains($0.type) && $0.targetMode != "External"
                && readerSkipsContainerRelationship(target: $0.target, targetMode: $0.targetMode) }
            .map { ProfileXML.normalizedRelationshipTarget($0.target) })
    }

    /// The header and footer parts of the source that `DocxReader` read and the
    /// model no longer has, each with its relationships part.
    private static func deletedContainerParts(of document: WordDocument) -> [String] {
        let part = "word/_rels/document.xml.rels"
        guard let archive = document.archiveTempDir,
              let data = try? Data(contentsOf: archive.appendingPathComponent(part)) else { return [] }
        let containerTypes = [Header.relationshipType, Footer.relationshipType]
        let rows = PackageInspector.scanRelsDescriptors(data, part: part).descriptors
        let containers = rows.filter {
            containerTypes.contains($0.type) && !readerSkipsContainerRelationship(target: $0.target, targetMode: $0.targetMode)
        }
        let inUse = Set((document.headers.map(\.fileName) + document.footers.map(\.fileName)).map { "/word/\($0)" }
            + rows.filter { !containerTypes.contains($0.type) }.map { ProfileXML.normalizedRelationshipTarget($0.target) })
        return Set(containers.map { ProfileXML.normalizedRelationshipTarget($0.target) }).subtracting(inUse).sorted().flatMap { target in
            let path = String(target.dropFirst()) as NSString
            return [path as String, "\(path.deletingLastPathComponent)/_rels/\(path.lastPathComponent).rels"]
        }
    }

    /// Compute the PartDescriptors the writer is about to emit (typed model
    /// state). In overlay mode a part besides a header or footer is listed
    /// only when the written package will contain it: the source may have no
    /// font table, and the writer does not add one.
    private static func typedPartDescriptors(for document: WordDocument, overlayMode: Bool) -> [PartDescriptor] {
        var parts: [PartDescriptor] = [
            PartDescriptor(partName: "/word/document.xml",
                           contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
            PartDescriptor(partName: "/word/styles.xml",
                           contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"),
            PartDescriptor(partName: "/word/settings.xml",
                           contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"),
            PartDescriptor(partName: "/word/fontTable.xml",
                           contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"),
            PartDescriptor(partName: "/docProps/core.xml",
                           contentType: "application/vnd.openxmlformats-package.core-properties+xml"),
            PartDescriptor(partName: "/docProps/app.xml",
                           contentType: "application/vnd.openxmlformats-officedocument.extended-properties+xml")
        ]
        if !document.numbering.abstractNums.isEmpty {
            parts.append(PartDescriptor(
                partName: "/word/numbering.xml",
                contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
            ))
        }
        for header in document.headers {
            parts.append(PartDescriptor(partName: "/word/\(header.fileName)", contentType: Header.contentType))
        }
        for footer in document.footers {
            parts.append(PartDescriptor(partName: "/word/\(footer.fileName)", contentType: Footer.contentType))
        }
        if !document.comments.comments.isEmpty {
            parts.append(PartDescriptor(partName: "/word/comments.xml", contentType: CommentsCollection.contentType))
        }
        if document.comments.hasExtendedComments {
            parts.append(PartDescriptor(partName: "/word/commentsExtended.xml",
                                        contentType: CommentsCollection.extendedContentType))
        }
        if !document.footnotes.footnotes.isEmpty {
            parts.append(PartDescriptor(partName: "/word/footnotes.xml",
                                        contentType: FootnotesCollection.contentType))
        }
        if !document.endnotes.endnotes.isEmpty {
            parts.append(PartDescriptor(partName: "/word/endnotes.xml",
                                        contentType: EndnotesCollection.contentType))
        }
        guard overlayMode else { return parts }
        let containers = Set(document.headers.map { "/word/\($0.fileName)" } + document.footers.map { "/word/\($0.fileName)" })
        return parts.filter {
            containers.contains($0.partName) || overlayPackageWillContain(String($0.partName.dropFirst()), document)
        }
    }

    /// PartName patterns the typed model owns. Overlay drops original Overrides
    /// matching these patterns when the typed parts list omits them (= deletion).
    private static func typedManagedPatternsForOverlay(_ document: WordDocument) -> [String] {
        return [
            "/word/document.xml",
            "/word/styles.xml",
            "/word/settings.xml",
            "/word/fontTable.xml",
            "/word/numbering.xml",
            "/word/header",   // prefix: header1.xml, header2.xml, ...
            "/word/footer",   // prefix: footer1.xml, footer2.xml, ...
            "/word/comments.xml",
            "/word/commentsExtended.xml",
            "/word/footnotes.xml",
            "/word/endnotes.xml",
            "/docProps/core.xml",
            "/docProps/app.xml"
        ]
    }

    // MARK: - Relationships

    private static let corePropertiesRelationshipType =
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
    private static let appPropertiesRelationshipType =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"

    private static func writeRelationships(to baseURL: URL) throws {
        let xml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
            <Relationship Id="rId2" Type="\(corePropertiesRelationshipType)" Target="docProps/core.xml"/>
            <Relationship Id="rId3" Type="\(appPropertiesRelationshipType)" Target="docProps/app.xml"/>
        </Relationships>
        """

        let url = baseURL.appendingPathComponent("_rels/.rels")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    /// Type URLs the typed model owns. An original rel of one of these types
    /// will be re-emitted from the typed model's authoritative state; an
    /// original rel of any OTHER type is preserved verbatim by overlay merge
    /// (theme / webSettings / customXml / commentsExtensible / commentsIds /
    /// people / etc.). Added in v0.13.1 (closes che-word-mcp#35).
    private static let typedManagedRelationshipTypes: Set<String> = [
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Header.relationshipType,
        Footer.relationshipType,
        Hyperlink.relationshipType,
        CommentsCollection.relationshipType,
        CommentsCollection.extendedRelationshipType,
        FootnotesCollection.relationshipType,
        EndnotesCollection.relationshipType,
    ]

    /// One `Id` attribute of one `<Relationship …>` start tag, with the facts
    /// the text scan (`RelationshipsOverlay`, #142) trips over.
    struct RelationshipIdOccurrence: Equatable {
        var spelling: String            // the value between the quotes, verbatim
        var quote: String               // `"` or `'`
        var decoded: String             // what the XML parser delivers
        var whitespaceAroundEquals: Bool
        var selfClosing: Bool
        var greaterThanInsideAValue: Bool   // a `>` inside an attribute value ends the text scan's tag early
        var unreadableSiblingAttribute: String?   // another attribute of the tag spelled in a form the text scan cannot read (single-quoted / spaced)
    }

    /// The first attribute in `tagText` (an attribute-text fragment of the
    /// tag) whose spelling the text scan cannot read (`Name='v'`, `Name = "v"`),
    /// or nil — found by walking the fragment attribute by attribute, the same
    /// way the text scan does, so an `a='b'` inside another attribute's VALUE
    /// is never named (verify R9 logic: a regex over the raw text named it).
    /// Only the four attributes the merge actually reads can make it skip a
    /// tag, so only those may be named as the cause. Naming any unreadable
    /// attribute named a bystander and attached a false "so it skips the whole
    /// tag" to it: `xmlns:foo='urn:x'` on its own saves fine, and a user who
    /// followed that message would fix it and get the same refusal again
    /// (verify R11 DA N-DA11-3, logic N-L11C-1).
    static func firstUnreadableAttribute(in tagText: String) -> String? {
        guard let tokens = RelationshipsOverlay.tokenize(tagText) else { return nil }
        return tokens.first { !$0.readable && RelationshipsOverlay.gatedAttributeNames.contains($0.name) }?.name
    }

    /// Why the relationship merge's text scan (`RelationshipsOverlay.rawIds`,
    /// #142) did not see a relationship the XML parser did: the facts about the
    /// tag that declares it, looked up by the parsed id.
    ///
    /// Only the `Id` attribute of a `<Relationship …>` start tag is read —
    /// whitespace before `Id` (so `data-Id` / `foo.Id` / `r:Id` are other
    /// attributes), and every attribute VALUE before and after it is skipped
    /// as a quoted string, so an `Id='…'` written inside a `Target` value is
    /// data, not an attribute (verify R7 codex R7-2/R7-7, logic N-L3-R7).
    /// Nothing else in the text is ever consulted for a cause. Comments, CDATA
    /// and processing instructions cannot be in the text this is asked about:
    /// the structural gate refused them first; a DTD, the reader refused.
    /// Computed ONCE per rels: each distinct spelling decoded once with the
    /// quote it was written with; a spelling without a reference is decoded
    /// without a parser (attribute whitespace normalization is the only change
    /// possible); parser decodes stop at `decodeBudget` and a spelling past
    /// 4 KB is not decoded (verify R7: "past the cap nothing is computed" must
    /// hold for the map too); the scan stops as soon as every id in `wanted`
    /// has an occurrence. Membership per id is a set: k spellings of one id
    /// cost k, not k² (codex R7-2).
    static let decodeBudget = 200
    static let relationshipIdRegex: NSRegularExpression? = try? NSRegularExpression(
        pattern: #"<Relationship(?=[\s/>])((?:"[^"]*"|'[^']*'|[^>"'])*?)\sId(\s*)=(\s*)(["'])(.*?)\4((?:"[^"]*"|'[^']*'|[^>"'])*?)(/?)>"#,
        options: [.dotMatchesLineSeparators])

    static func relationshipIdOccurrences(inRaw raw: String, wanted: Set<String>? = nil) -> [String: [RelationshipIdOccurrence]] {
        guard let regex = relationshipIdRegex else { return [:] }
        let ns = raw as NSString
        var decodedBySpelling: [String: String?] = [:]
        var result: [String: [RelationshipIdOccurrence]] = [:], seen: [String: Set<String>] = [:]
        var decodesLeft = decodeBudget, remaining = wanted
        for m in regex.matches(in: raw, range: NSRange(location: 0, length: ns.length)) {
            if let remaining, remaining.isEmpty { break }
            let quote = ns.substring(with: m.range(at: 4)), spelling = ns.substring(with: m.range(at: 5))
            let key = quote + spelling
            let decoded: String?
            if let cached = decodedBySpelling[key] { decoded = cached }
            else if !spelling.contains("&") { decoded = normalizedAttributeWhitespace(spelling); decodedBySpelling[key] = decoded }
            else if spelling.utf8.count > 4096 || decodesLeft == 0 { decoded = nil; decodedBySpelling[key] = nil }
            else { decodesLeft -= 1; decoded = decodedAttributeValue(spelling, quote: quote); decodedBySpelling[key] = decoded }
            guard let decoded else { continue }
            if let wanted, !wanted.contains(decoded) { continue }
            let before = ns.substring(with: m.range(at: 1)), after = ns.substring(with: m.range(at: 6))
            let occurrence = RelationshipIdOccurrence(
                spelling: spelling, quote: quote, decoded: decoded,
                whitespaceAroundEquals: m.range(at: 2).length > 0 || m.range(at: 3).length > 0,
                selfClosing: m.range(at: 7).length > 0,
                greaterThanInsideAValue: before.contains(">") || after.contains(">"),
                unreadableSiblingAttribute: firstUnreadableAttribute(in: before) ?? firstUnreadableAttribute(in: after))
            if seen[decoded, default: []].insert(key).inserted { result[decoded, default: []].append(occurrence) }
            remaining?.remove(decoded)
        }
        return result
    }

    /// The spellings a text scan cannot read (they differ from what the parser
    /// delivers), by decoded id — the view the tests pin.
    static func rawSpellingsByDecodedId(inRaw raw: String, wanted: Set<String>? = nil) -> [String: [String]] {
        relationshipIdOccurrences(inRaw: raw, wanted: wanted).compactMapValues { occurrences in
            let differing = occurrences.filter { $0.spelling != $0.decoded }.map(\.spelling)
            return differing.isEmpty ? nil : differing
        }
    }

    /// Attribute-value normalization (XML 1.0 §3.3.3) for a value with no
    /// reference: each TAB, LF, CR becomes a space.
    static func normalizedAttributeWhitespace(_ raw: String) -> String {
        String(raw.map { $0 == "\t" || $0 == "\n" || $0 == "\r" || $0 == "\r\n" ? " " : $0 })
    }

    /// What an XML parser delivers for the attribute value `raw` (the value
    /// between the quotes, verbatim, written with `quote`) — the same libxml2
    /// the reader uses. A DTD-declared entity cannot occur: the reader refuses
    /// any part with a DTD before this is asked.
    static func decodedAttributeValue(_ raw: String, quote: String = "\"") -> String? {
        final class Grab: NSObject, XMLParserDelegate {
            var value: String?
            func parser(_ parser: XMLParser, didStartElement elementName: String, namespaceURI: String?, qualifiedName: String?, attributes: [String: String]) { value = attributes["a"] }
        }
        let grab = Grab()
        let parser = XMLParser(data: Data(("<x a=" + quote + raw + quote + "/>").utf8))
        parser.delegate = grab
        parser.shouldResolveExternalEntities = false
        return parser.parseWholeDocument() ? grab.value : nil
    }

    /// A raw spelling or a decoded id as it may appear in an error message —
    /// `ZipHelper.displayName`'s discipline (control characters, U+2028/2029,
    /// zero-width and bidi controls escaped; 120 scalars; 480 rendered chars).
    /// A decoded id can carry a newline (`&#10;`), so ids are text too
    /// (verify R9 security N-S9-1).
    static func displaySpelling(_ spelling: String) -> String { ZipHelper.displayName(spelling) }

    /// The cause, derived from the tag that declares `id` and from nothing
    /// else in the file (verify R7 logic N-L3-R7: a per-id scan of the whole
    /// text let an `Id='…'` inside another attribute's value stand in for the
    /// real cause).
    static func relsSpellingCause(forParsedId id: String, occurrences: [String: [RelationshipIdOccurrence]]) -> String {
        guard let occurrence = occurrences[id]?.first else { return "a spelling the text scan does not recognise" }
        if occurrence.spelling.contains("&") { return "written with a character or entity reference (`\(displaySpelling(occurrence.spelling))` in the file)" }
        if occurrence.spelling != occurrence.decoded { return "written with whitespace the parser normalizes (`\(displaySpelling(occurrence.spelling))` in the file)" }
        if occurrence.quote == "'" { return "single-quoted attribute values" }
        if occurrence.whitespaceAroundEquals { return "whitespace around `=`" }
        if !occurrence.selfClosing { return "the <Relationship> element is not self-closing (`…></Relationship>`)" }
        if occurrence.greaterThanInsideAValue { return "an attribute value containing `>`, which ends the text scan's tag early" }
        if let sibling = occurrence.unreadableSiblingAttribute { return "the tag's `\(displaySpelling(sibling))` attribute is single-quoted or spaced, which the text scan cannot read, so it skips the whole tag" }   // the name is attacker text too (verify R10 security N-S10-1)
        return "a spelling the text scan does not recognise"
    }

    private static func writeDocumentRelationships(to baseURL: URL, document: WordDocument) throws {
        let xml = try documentRelationshipsXML(document)
        let url = baseURL.appendingPathComponent("word/_rels/document.xml.rels")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    /// The `word/_rels/document.xml.rels` the typed writer would emit for
    /// `document`, computed without writing (the pre-write relationship gate
    /// validates it before any part is written — PsychQuant/macdoc#196).
    private static func documentRelationshipsXML(_ document: WordDocument) throws -> String {
        let originalRelsXML: String
        var originalRelsExists = false
        if let archiveTempDir = document.archiveTempDir {
            let url = archiveTempDir.appendingPathComponent("word/_rels/document.xml.rels")
            originalRelsExists = FileManager.default.fileExists(atPath: url.path)
            if originalRelsExists {
                // A rels file that exists but cannot be read as UTF-8 must not
                // quietly become "no rels": that is scratch mode, which drops
                // every relationship the typed model does not manage (#139).
                guard let text = try? String(contentsOf: url, encoding: .utf8) else {
                    throw WordError.invalidDocx("the package's word/_rels/document.xml.rels is not readable as UTF-8; refusing to serialize rather than drop its relationships (PsychQuant/ooxml-swift#139).")
                }
                originalRelsXML = text
            } else {
                originalRelsXML = ""
            }
        } else {
            originalRelsXML = ""
        }

        // Read the original rels with the inspector's parser, not the overlay's
        // regex: `rId9` and `rId&#57;` are one id once decoded (#137), and the
        // decoded form is what the reader — and therefore the model — holds.
        // Computed BEFORE slot resolution below (#83/#140/#149) so every id the
        // package already uses — not just the ones the typed model itself
        // claims — is known before any fixed-identity id is chosen.
        let originalScan = PackageInspector.scanRels(Data(originalRelsXML.utf8), part: "word/_rels/document.xml.rels")
        let originalDescriptors: [(id: String, type: String, target: String, targetMode: String?)] =
            originalRelsExists
                ? PackageInspector.scanRelsDescriptors(Data(originalRelsXML.utf8), part: "word/_rels/document.xml.rels").descriptors
                : []

        // Build allocator for newly-needed rIds (comments/footnotes/endnotes
        // when typed model has them but original rels doesn't), reserving
        // every id the package or the typed model already uses.
        var reservedIds = Set(originalScan.allIds)
        for header in document.headers { reservedIds.insert(header.id) }
        for footer in document.footers { reservedIds.insert(footer.id) }
        for image in document.images { reservedIds.insert(image.id) }
        for hyperlinkRef in document.hyperlinkReferences { reservedIds.insert(hyperlinkRef.relationshipId) }
        let allocator = RelationshipIdAllocator(
            originalRelsXML: originalRelsXML,
            additionalReservedIds: Array(reservedIds)
        )

        // #83 / #140 / #149: the writer's four fixed-identity parts (styles /
        // settings / fontTable / numbering-when-present) used to hardcode
        // rId1..rId4 regardless of what the SOURCE package actually used —
        // #83's own suggested fix. Prefer the source's own relationship for
        // that managed TYPE (matched by `Type`, never assumed by id — a
        // python-docx-authored document numbers these differently and #83
        // reported styles/numbering silently dropped or remapped as a
        // result); fall back to the historical literal only when nothing
        // else already claims it; allocate a fresh id only on an actual
        // collision (#140's image-at-rId1 repro, and its second comment's
        // insert-image-then-create-numbering repro; #149's fontTable
        // colliding with an unmanaged original relationship at its
        // historical slot). None of these four types is ever referenced by
        // id from `word/document.xml` (Word finds each by relationship
        // Type), so renumbering one changes nothing else.
        //
        // PsychQuant/ooxml-swift#203: comments, commentsExtended, footnotes
        // and endnotes resolve the same way, so a source relationship keeps
        // its id instead of getting a new one on every rewrite. They have no
        // historical literal.
        func resolveSlot(_ part: SingletonPart, literalDefault: String?) -> RelationshipDescriptor? {
            guard part.isPresent else { return nil }
            let sameType = originalDescriptors.filter { $0.type == part.type }
            func namesPart(_ row: (id: String, type: String, target: String, targetMode: String?)) -> Bool {
                row.targetMode != "External" && ProfileXML.normalizedRelationshipTarget(row.target) == "/" + part.path
            }
            if let found = sameType.first(where: namesPart) ?? sameType.first {
                reservedIds.insert(found.id)
                allocator.reserve(found.id)
                // The fixed slots and numbering keep the source's target. The
                // others are read and written at a fixed path, so their
                // relationship has to name it.
                let keepsTarget = literalDefault != nil || namesPart(found)
                return RelationshipDescriptor(id: found.id, type: part.type,
                                              target: keepsTarget ? found.target : part.target,
                                              targetMode: keepsTarget ? found.targetMode : nil)
            }
            if document.archiveTempDir != nil {
                // Declared under another type (the strict namespace), or not
                // part of the package this save produces: nothing to add.
                if originalDescriptors.contains(where: namesPart) { return nil }
                guard overlayPackageWillContain(part.path, document) else { return nil }
            }
            let id: String
            if let literalDefault, !reservedIds.contains(literalDefault) { id = literalDefault } else { id = allocator.allocate() }
            reservedIds.insert(id)
            allocator.reserve(id)
            return RelationshipDescriptor(id: id, type: part.type, target: part.target, targetMode: nil)
        }
        let singletons = singletonParts(of: document)
        let fixedRels = singletons.compactMap { part in
            fixedSlotLiterals[part.path].flatMap { resolveSlot(part, literalDefault: $0) }
        }
        let collectionRels = singletons.filter { fixedSlotLiterals[$0.path] == nil }
            .compactMap { resolveSlot($0, literalDefault: nil) }

        let typedRels = buildTypedRelationships(
            document: document, sourceRels: originalDescriptors, fixedRels: fixedRels, collectionRels: collectionRels)

        // #139: OPC scopes relationship ids per part, so `word/_rels/document.xml.rels`
        // may not declare one twice. Refuse loudly instead of emitting a package
        // whose duplicate silently loses a relationship — and instead of the
        // trap `RelationshipsOverlay.merge` used to hit. This is now a defensive
        // backstop rather than the common case: slot resolution above already
        // avoids the id a legitimate document is using for something else, so
        // reaching this with a slot collision means the SAME id is independently
        // claimed by two different typed-model entries (e.g. two images) or by
        // a pathological direct mutation of the model — not by an ordinary edit.
        var seenRelIds = Set<String>(), flaggedRelIds = Set<String>(), duplicateRelIds: [String] = []
        for rel in typedRels where !seenRelIds.insert(rel.id).inserted && flaggedRelIds.insert(rel.id).inserted {
            duplicateRelIds.append(rel.id)
        }
        // Which of the two it is decides whose fault the message names (verify
        // R3 B17): an id the model itself carries twice is the document's;
        // any other duplicate can only be a model id meeting a writer slot.
        // The two causes are not exclusive: two images both using rId1 are a
        // model duplicate AND a slot collision, and both are reported.
        let fixedSlotIds = Set(fixedRels.map(\.id))
        var modelIds: [String] = []
        for header in document.headers { modelIds.append(header.id) }
        for footer in document.footers { modelIds.append(footer.id) }
        for image in document.images { modelIds.append(image.id) }
        for hyperlinkRef in document.hyperlinkReferences { modelIds.append(hyperlinkRef.relationshipId) }
        var seenModelIds = Set<String>(), modelDuplicateIds = Set<String>()
        for id in modelIds where !seenModelIds.insert(id).inserted { modelDuplicateIds.insert(id) }
        let slotCollisionIds = Set(modelIds).intersection(fixedSlotIds)
        if originalRelsExists && !originalScan.parsed {
            // The merge below is a regex over these bytes; a package whose rels
            // the strict scan cannot read is one the merge cannot be trusted on.
            throw WordError.invalidDocx(
                "the package's word/_rels/document.xml.rels could not be scanned (not well-formed, not UTF-8, or refused by the inspector's pre-check); "
                + "refusing to merge relationships into it (PsychQuant/ooxml-swift#139).")
        }
        let originalDuplicates = originalScan.duplicateIds
        if !originalDuplicates.isEmpty {
            throw WordError.invalidDocx(
                "the package's word/_rels/document.xml.rels declares \(originalDuplicates.count) relationship \(originalDuplicates.count == 1 ? "id" : "ids") twice: "
                + originalDuplicates.map(Self.displaySpelling).joined(separator: ", ")
                + ". OPC scopes relationship ids per part; this document cannot be re-serialized without losing a relationship (PsychQuant/ooxml-swift#139).")
        }
        // The overlay indexes the original rels with a regex over the raw text
        // (#142), while the model — and the checks above — hold parsed ids.
        // The two views must describe the same relationships or the merge
        // cannot be trusted. Refuse when the parser reported lexical structure
        // the text scan cannot see the way the parser does (a comment, a CDATA
        // section, a processing instruction, a namespace-prefixed element —
        // it would read a commented-out declaration as live, or miss a live
        // one), and refuse when the two id lists differ, naming the spelling
        // that caused it per id. 3.6.4 merged anyway and silently dropped, or
        // invented, relationships on every one of those shapes.
        if originalRelsExists {
            let raw = originalRelsXML
            if !originalScan.structure.isEmpty {
                throw WordError.invalidDocx(
                    "the package's word/_rels/document.xml.rels contains \(originalScan.structure.joined(separator: ", ")), which the relationship merge (a text scan, PsychQuant/ooxml-swift#142) cannot read the way the XML parser does; refusing to merge into it. Re-save the file from Word first.")
            }
            let rawOriginalIds = RelationshipsOverlay.rawIds(inRelsXML: raw)
            if rawOriginalIds != originalScan.allIds {
                func counts(_ ids: [String]) -> [String: Int] { ids.reduce(into: [:]) { $0[$1, default: 0] += 1 } }
                let rawCounts = counts(rawOriginalIds), parsedCounts = counts(originalScan.allIds)
                var causes: [String] = [], explained = Set<String>(), explainedRawSpellings = Set<String>(), omitted = 0
                let causeCap = 20
                // The ids the parser sees more often than the text scan does — only
                // the first `causeCap` of them get a spelling looked up, and the one
                // pass over the text stops as soon as it has served them.
                let deficit = originalScan.allIds.filter { (rawCounts[$0] ?? 0) < (parsedCounts[$0] ?? 0) }
                var firstDeficit: [String] = [], seenDeficit = Set<String>()
                for id in deficit where seenDeficit.insert(id).inserted && firstDeficit.count < causeCap { firstDeficit.append(id) }
                let occurrences = Self.relationshipIdOccurrences(inRaw: raw, wanted: Set(firstDeficit))
                // The cause is computed lazily: past the cap nothing is scanned
                // (verify R6 DA: every cause after the twentieth cost a regex pass
                // over the whole rels, so an N-id rels was O(N²) — 3.9 s at 800).
                func addCause(_ text: @autoclosure () -> String) { if causes.count < causeCap { causes.append(text()) } else { omitted += 1 } }
                for id in originalScan.allIds where (rawCounts[id] ?? 0) < (parsedCounts[id] ?? 0) && explained.insert(id).inserted {
                    addCause("\(Self.displaySpelling(id)): \(Self.relsSpellingCause(forParsedId: id, occurrences: occurrences))")
                    explainedRawSpellings.formUnion((occurrences[id] ?? []).map(\.spelling))
                }
                for id in rawOriginalIds where (parsedCounts[id] ?? 0) < (rawCounts[id] ?? 0) && !explainedRawSpellings.contains(id) && explained.insert(id).inserted {
                    let seenByParser = parsedCounts[id] ?? 0
                    addCause(seenByParser == 0
                        ? "\(Self.displaySpelling(id)): seen by the text scan but not by the XML parser"          // a raw "id" may be a 100 KB reference (codex R7-3)
                        : "\(Self.displaySpelling(id)): seen \(rawCounts[id] ?? 0) times by the text scan, \(seenByParser) by the XML parser")
                }
                if omitted > 0 { causes.append("…and \(omitted) more") }
                let detail: String
                if !causes.isEmpty {
                    let counts = rawOriginalIds.count == originalScan.allIds.count
                        ? "the text scan and the XML parser both see \(originalScan.allIds.count) \(originalScan.allIds.count == 1 ? "relationship" : "relationships"), but not the same ones"
                        : "the text scan sees \(rawOriginalIds.count) \(rawOriginalIds.count == 1 ? "relationship" : "relationships"), the XML parser \(originalScan.allIds.count)"
                    detail = counts + " — " + causes.joined(separator: "; ")
                } else {
                    // Same multiset, different order (codex R7-3): capped like the causes.
                    let pairs = zip(rawOriginalIds, originalScan.allIds).filter { $0 != $1 }
                    detail = pairs.prefix(causeCap).map { "the text scan reads \(Self.displaySpelling($0)) where the XML parser reads \(Self.displaySpelling($1))" }.joined(separator: "; ")
                        + (pairs.count > causeCap ? "; …and \(pairs.count - causeCap) more" : "")
                }
                throw WordError.invalidDocx(
                    "the relationship merge's text view of word/_rels/document.xml.rels does not match the XML parser's view — \(detail). "
                    + "This writer cannot merge such a package safely (PsychQuant/ooxml-swift#142); re-save the file from Word first.")
            }
        }
        if !duplicateRelIds.isEmpty {
            let fromModel = duplicateRelIds.filter { modelDuplicateIds.contains($0) }
            let fromSlots = duplicateRelIds.filter { slotCollisionIds.contains($0) }
            var causes: [String] = []
            if !fromModel.isEmpty {
                causes.append("The document model carries \(fromModel.map(Self.displaySpelling).joined(separator: ", ")) more than once; OPC scopes relationship ids per part, so the package cannot be written without losing a relationship")
            }
            if !fromSlots.isEmpty {
                let plural = fromSlots.count > 1
                let alsoModelDuplicate = !modelDuplicateIds.isEmpty            // any model duplicate at all, not only on the colliding id (verify R6)
                // PsychQuant/ooxml-swift#83/#140/#149: slot resolution above
                // already prefers the source's own id for styles/settings/
                // fontTable/numbering and falls back to allocating a fresh
                // id rather than forcing the historical rId1..rId4 literal —
                // reaching this branch means the SAME id is independently
                // claimed by two different typed-model entries (e.g. two
                // images sharing an id), not an ordinary slot collision.
                causes.append("\(fromSlots.map(Self.displaySpelling).joined(separator: ", ")) \(plural ? "are" : "is") used by the document and \(plural ? "also collide" : "also collides") with one of styles/settings/fontTable/numbering's resolved ids. "
                    + (alsoModelDuplicate ? "That collision on its own is the writer's limitation (PsychQuant/ooxml-swift#140)"
                                          : "The document is well-formed; it is the writer that could not resolve this collision (PsychQuant/ooxml-swift#140)"))
            }
            let count = duplicateRelIds.count
            throw WordError.invalidDocx(
                "word/_rels/document.xml.rels would declare \(count) relationship \(count == 1 ? "id" : "ids") twice: "
                + duplicateRelIds.map(Self.displaySpelling).joined(separator: ", ") + ". "
                + causes.map { $0 + "." }.joined(separator: " "))
        }

        let xml: String
        if document.archiveTempDir != nil && !originalRelsXML.isEmpty {
            // Overlay mode: merge typed rels into original to preserve unknown
            // types (theme / webSettings / people / customXml / etc.).
            let overlay = RelationshipsOverlay(originalRelsXML: originalRelsXML)
            // #246: a hyperlink relationship read from the source is listed
            // by the typed model as an id and a URL only; while that URL is
            // unchanged the source row itself is kept.
            // The same holds for the other types: a row whose target the
            // typed model still names is kept as the source wrote it.
            let singletons = singletonParts(of: document)
            xml = overlay.merge(
                typedRels: typedRels,
                typedManagedTypes: Self.typedManagedRelationshipTypes,
                targetOnlyTypes: Self.typedManagedRelationshipTypes,
                keepsUnclaimed: { row in
                    // A managed row the typed model does not claim is a
                    // deletion only if the model ever listed it
                    // (PsychQuant/ooxml-swift#201, #203).
                    switch row.type {
                    case Header.relationshipType, Footer.relationshipType:
                        return readerSkipsContainerRelationship(target: row.target, targetMode: row.targetMode)
                    case RelationshipType.image.rawValue:
                        return document.imageTargetContainmentFailures[row.id] != nil
                    default:
                        // A second row of a type the model claims once, or a
                        // part it reads as empty. Dropped only when the part
                        // is gone from the package.
                        guard let part = singletons.first(where: { $0.type == row.type }) else { return false }
                        if part.isPresent || row.targetMode == "External" { return true }
                        let path = ProfileXML.normalizedRelationshipTarget(row.target).dropFirst()
                        return overlayPackageWillContain(String(path), document)
                    }
                }
            )
        } else {
            // Scratch mode (no source archive): emit fresh rels from typed model only.
            xml = serializeScratchRels(typedRels)
        }
        return xml
    }

    /// Collect all rels the typed model wants to emit. Used by both overlay
    /// merge (where these go through `RelationshipsOverlay`) and scratch mode.
    ///
    /// `fixedRels` (styles / settings / fontTable / numbering) and
    /// `collectionRels` (comments / commentsExtended / footnotes / endnotes)
    /// are resolved by the caller (`documentRelationshipsXML`), so this
    /// function stays a pure "what does the typed model want" collector
    /// (PsychQuant/ooxml-swift#83/#140/#149/#203).
    private static func buildTypedRelationships(
        document: WordDocument,
        sourceRels: [(id: String, type: String, target: String, targetMode: String?)],
        fixedRels: [RelationshipDescriptor],
        collectionRels: [RelationshipDescriptor]
    ) -> [RelationshipDescriptor] {
        var rels = fixedRels
        for header in document.headers {
            rels.append(RelationshipDescriptor(
                id: header.id, type: Header.relationshipType,
                target: header.fileName, targetMode: nil
            ))
        }
        for footer in document.footers {
            rels.append(RelationshipDescriptor(
                id: footer.id, type: Footer.relationshipType,
                target: footer.fileName, targetMode: nil
            ))
        }
        for image in document.images {
            // The typed model keeps a file name only. A source row whose
            // target ends in that name is the same image wherever its media
            // folder is, so its target stays.
            let type = RelationshipType.image.rawValue
            let source = sourceRels.first {
                $0.id == image.id && $0.type == type && ($0.target as NSString).lastPathComponent == image.fileName
            }
            rels.append(RelationshipDescriptor(
                id: image.id, type: type,
                target: source?.target ?? "media/\(image.fileName)", targetMode: source?.targetMode
            ))
        }
        for hyperlinkRef in document.hyperlinkReferences {
            rels.append(RelationshipDescriptor(
                id: hyperlinkRef.relationshipId, type: Hyperlink.relationshipType,
                target: hyperlinkRef.url, targetMode: "External"
            ))
        }
        rels.append(contentsOf: collectionRels)
        return rels
    }

    /// Scratch-mode rels serializer (no source archive). Preserves the exact
    /// pre-v0.13.1 output for `create_document` callers.
    private static func serializeScratchRels(_ rels: [RelationshipDescriptor]) -> String {
        var xml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        """
        for rel in rels {
            xml += "\n    <Relationship Id=\"\(rel.id)\" Type=\"\(rel.type)\" Target=\"\(escapeXML(rel.target))\""
            if let mode = rel.targetMode {
                xml += " TargetMode=\"\(mode)\""
            }
            xml += "/>"
        }
        xml += "\n</Relationships>"
        return xml
    }

    // MARK: - Document

    /// Recursive XML serialization for BodyChild including block-level SDTs
    /// (#44 task 3.4). Block-level SDTs emit `<w:sdt><w:sdtPr/><w:sdtContent>...children...</w:sdtContent></w:sdt>`
    /// with children re-serialized via this same helper.
    ///
    /// v0.19.5+ (#56 R5-CONT P1 #9): promoted to `internal` so container
    /// `toXML()` (Header / Footer / Footnote / Endnote) can reuse the
    /// `.contentControl` emit path. Pre-fix containers had
    /// `case .contentControl: break` (or `return ""`) which silently
    /// dropped any block-level SDT inside a header / footer / note on
    /// save (verify R5 P1 #9 / Logic L6 / Codex P2).
    static func xmlForBodyChild(_ child: BodyChild) throws -> String {
        switch child {
        case .paragraph(let para):
            // v0.21.4+ (#6, F8): use throwing emit so `AlternateContent`
            // dirty-tracking refusal surfaces at save time rather than silently
            // writing stale rawXML.
            return try para.toXMLThrowing()
        case .table(let table):
            return table.toXML()
        case .contentControl(let metadata, let children):
            var xml = "<w:sdt>"
            xml += metadata.sdt.toSdtPrXML()
            xml += "<w:sdtContent>"
            for c in children { xml += try xmlForBodyChild(c) }
            xml += "</w:sdtContent></w:sdt>"
            return xml
        case .bookmarkMarker(let marker):
            // v0.19.6+ (PsychQuant/che-word-mcp#58): body-level bookmark
            // start/end (e.g., TOC `_Toc<digits>` anchor wrapping multiple
            // paragraphs).
            switch marker.kind {
            case .start:
                let nameAttr = marker.name.map { " w:name=\"\(escapeXMLAttribute($0))\"" } ?? ""
                return "<w:bookmarkStart w:id=\"\(marker.id)\"\(nameAttr)/>"
            case .end:
                return "<w:bookmarkEnd w:id=\"\(marker.id)\"/>"
            }
        case .rawBlockElement(let raw):
            // v0.19.6+ (#212): unrecognized direct child of <w:body> (other
            // EG_BlockLevelElts members, vendor extensions). Captured raw XML
            // emitted verbatim — same architectural pattern as `Run.rawElements`.
            return raw.xml
        }
    }

    private static func writeDocument(_ document: WordDocument, to baseURL: URL) throws {
        // PsychQuant/ooxml-swift#133: when the live tree is untouched
        // since read, rewrite only the body blocks whose typed serialization
        // changed and keep the source bytes of everything else.
        if let surgical = try BodySurgery.surgicalDocumentXML(document) {
            try surgical.write(to: baseURL.appendingPathComponent("word/document.xml"), options: .atomic)
            return
        }
        // v0.19.0+ (PsychQuant/che-word-mcp#56): rebuild the <w:document> open
        // tag from `documentRootAttributes` so a no-op (or dirty-marked) round-trip
        // preserves every source xmlns:* + mc:Ignorable declaration. Falling back
        // to the hardcoded xmlns:w + xmlns:r pair only when the dictionary is
        // empty keeps create-from-scratch (`WordDocument()` initializer) behavior
        // unchanged.
        // authoring-canonical-conformance (design D2): no whitespace between
        // elements — the transcoder's `elementsOnly` treats whitespace-only
        // text nodes as foreign forms and the whole part falls to the raw
        // channel. The prolog keeps its `declaration + \n` shape (the
        // extractor's no-op default).
        // Verify #85 R1 finding 1: a captured legacy root (e.g. the old
        // minimal w+r create-from-scratch output) lacks xmlns:w14, but the
        // authoring chokepoints now stamp w14:paraId — emitting that without
        // the declaration reproduces the v3.12.0 "unbound prefix" failure
        // mode. Augment the declaration only; paragraphs are never backfilled.
        // This guard only sees paragraphs `getAllParagraphs()` reaches (not
        // nested tables, not raw block elements; PsychQuant/ooxml-swift#90).
        // It stays because it puts the declaration in the tag's sorted
        // position for the case it sees; whatever it misses is declared by
        // `NamespaceDeclarationRepair` in `finalizePartFromTree`.
        var rootAttrs = document.documentRootAttributes
        if !rootAttrs.isEmpty, rootAttrs["xmlns:w14"] == nil,
           document.getAllParagraphs().contains(where: { $0.w14ParaId != nil || $0.w14TextId != nil }) {
            rootAttrs["xmlns:w14"] = "http://schemas.microsoft.com/office/word/2010/wordml"
        }
        // #87: the dictionary has no order; the tree the document was read
        // into does.
        let sourceOrder = (document.xmlTrees["word/document.xml"]?.root.attributes ?? []).map { attribute -> String in
            guard let prefix = attribute.prefix, !prefix.isEmpty else { return attribute.localName }
            return prefix + ":" + attribute.localName
        }
        let rootOpenTag = try renderDocumentRootOpenTag(rootAttrs, sourceOrder: sourceOrder)
        var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            + rootOpenTag
            + "<w:body>"

        // 段落和表格
        for child in document.body.children {
            xml += try xmlForBodyChild(child)
        }

        // 分節屬性（頁面設定）- 使用文件的 sectionProperties
        xml += document.sectionProperties.toXML()

        xml += "</w:body></w:document>"

        let url = baseURL.appendingPathComponent("word/document.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    /// Render the `<w:document …>` open tag from the captured root attributes
    /// dictionary (PsychQuant/che-word-mcp#56). Falls back to the legacy
    /// 2-namespace template when the dictionary is empty so create-from-scratch
    /// `WordDocument()` documents still emit a valid root with no spurious
    /// declarations.
    ///
    /// Attribute emit order: `xmlns:w` first (so the default namespace is
    /// stable for downstream parsers), then `xmlns:r`, then every other
    /// namespace prefix in alphabetical order, then non-namespace attributes
    /// (`mc:Ignorable` etc.) in alphabetical order. Dictionaries do not preserve
    /// insertion order, so a deterministic emit order avoids spurious diffs in
    /// regression suites.
    /// authoring-canonical-conformance (design D4): the root open tag for
    /// create-from-scratch documents — the full Word-canonical namespace
    /// cloud (every xmlns declaration plus `mc:Ignorable`), captured verbatim
    /// (values AND order) from the real-Word `90_template_ja.docx` baseline.
    /// Provenance is asserted by the env-gated fixture test; do not edit by
    /// hand. Static literal only — never interpolate runtime values into
    /// this tag (this fallback path bypasses per-attribute escape and
    /// validateAttrName). Exported scripts of such documents carry one
    /// `setDocumentRoot` op (the cloud differs from the transcoder's minimal
    /// `w + w14` authoring default) — DSL upgrade and byte-equal are
    /// unaffected.
    static let wordCanonicalRootOpenTag = "<w:document xmlns:wpc=\"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas\" xmlns:cx=\"http://schemas.microsoft.com/office/drawing/2014/chartex\" xmlns:cx1=\"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex\" xmlns:cx2=\"http://schemas.microsoft.com/office/drawing/2015/10/21/chartex\" xmlns:cx3=\"http://schemas.microsoft.com/office/drawing/2016/5/9/chartex\" xmlns:cx4=\"http://schemas.microsoft.com/office/drawing/2016/5/10/chartex\" xmlns:cx5=\"http://schemas.microsoft.com/office/drawing/2016/5/11/chartex\" xmlns:cx6=\"http://schemas.microsoft.com/office/drawing/2016/5/12/chartex\" xmlns:cx7=\"http://schemas.microsoft.com/office/drawing/2016/5/13/chartex\" xmlns:cx8=\"http://schemas.microsoft.com/office/drawing/2016/5/14/chartex\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:aink=\"http://schemas.microsoft.com/office/drawing/2016/ink\" xmlns:am3d=\"http://schemas.microsoft.com/office/drawing/2017/model3d\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:oel=\"http://schemas.microsoft.com/office/2019/extlst\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:wp14=\"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:w10=\"urn:schemas-microsoft-com:office:word\" xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:w15=\"http://schemas.microsoft.com/office/word/2012/wordml\" xmlns:w16cex=\"http://schemas.microsoft.com/office/word/2018/wordml/cex\" xmlns:w16cid=\"http://schemas.microsoft.com/office/word/2016/wordml/cid\" xmlns:w16=\"http://schemas.microsoft.com/office/word/2018/wordml\" xmlns:w16du=\"http://schemas.microsoft.com/office/word/2023/wordml/word16du\" xmlns:w16sdtdh=\"http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash\" xmlns:w16sdtfl=\"http://schemas.microsoft.com/office/word/2024/wordml/sdtformatlock\" xmlns:w16se=\"http://schemas.microsoft.com/office/word/2015/wordml/symex\" xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\" xmlns:wpi=\"http://schemas.microsoft.com/office/word/2010/wordprocessingInk\" xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\" mc:Ignorable=\"w14 w15 w16se w16cid w16 w16cex w16sdtdh w16sdtfl w16du wp14\">"

    /// `sourceOrder` lists attribute names as the source had them (#87). The
    /// names it does not list follow: `xmlns:w`, `xmlns:r`, the other
    /// namespaces and then the other attributes, each group by name.
    static func renderDocumentRootOpenTag(_ attrs: [String: String], sourceOrder: [String] = []) throws -> String {
        if attrs.isEmpty {
            return wordCanonicalRootOpenTag
        }
        var xmlnsW: String? = nil
        var xmlnsR: String? = nil
        var otherXmlns: [(String, String)] = []
        var nonNamespace: [(String, String)] = []
        for (name, value) in attrs {
            // F12 — second-line defence on emit. Reader-side `splitAttributes`
            // is the primary gate; this catches names that bypassed it (e.g.,
            // post-load API mutation). Throws `XMLHardeningError.invalidAttributeName`.
            try DocxReader.validateAttrName(name, context: "document root")
            if name == "xmlns:w" {
                xmlnsW = value
            } else if name == "xmlns:r" {
                xmlnsR = value
            } else if name.hasPrefix("xmlns:") {
                otherXmlns.append((name, value))
            } else {
                nonNamespace.append((name, value))
            }
        }
        otherXmlns.sort { $0.0 < $1.0 }
        nonNamespace.sort { $0.0 < $1.0 }

        var ordered: [(String, String)] = []
        ordered.append(("xmlns:w", xmlnsW ?? "http://schemas.openxmlformats.org/wordprocessingml/2006/main"))
        ordered.append(("xmlns:r", xmlnsR ?? "http://schemas.openxmlformats.org/officeDocument/2006/relationships"))
        ordered += otherXmlns
        ordered += nonNamespace
        let fromSource = sourceOrder.compactMap { name in ordered.first { $0.0 == name } }
        let others = ordered.filter { !sourceOrder.contains($0.0) }
        let pieces = (fromSource + others).map { name, value in "\(name)=\"\(escapeAttr(value))\"" }
        return "<w:document " + pieces.joined(separator: " ") + ">"
    }

    /// Minimal XML attribute-value escape: `&` `<` `>` `"` may not appear
    /// unescaped inside a `"…"`-quoted value, and PsychQuant/ooxml-swift#165:
    /// `\n`/`\r`/`\t` must be written as character references or a
    /// conformant reader normalizes the literal character to a plain space
    /// on the very next parse (XML 1.0 §3.3.3).
    private static func escapeAttr(_ s: String) -> String {
        var result = ""
        result.reserveCapacity(s.count)
        for c in s.unicodeScalars {   // see `xmlEscaped`
            switch c {
            case "&": result += "&amp;"
            case "<": result += "&lt;"
            case ">": result += "&gt;"
            case "\"": result += "&quot;"
            case "\n": result += "&#10;"
            case "\r": result += "&#13;"
            case "\t": result += "&#9;"
            default: result.unicodeScalars.append(c)
            }
        }
        return result
    }

    // MARK: - Styles

    /// v0.16.0+ (#44 §8): emits styles.xml with optional `<w:latentStyles>`
    /// block injected after `<w:docDefaults>` and before `<w:style>` entries
    /// per ECMA-376 schema order.
    private static func writeStyles(_ styles: [Style], latentStyles: [LatentStyle], to baseURL: URL) throws {
        let xml = stylesXML(styles, latentStyles: latentStyles)
        let url = baseURL.appendingPathComponent("word/styles.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    /// Shared with formatting-profile finalization so later typed latent-style
    /// edits survive the same serialization path as ordinary style edits.
    internal static func stylesXML(_ styles: [Style], latentStyles: [LatentStyle]) -> String {
        var xml = styles.toStylesXML()
        if !latentStyles.isEmpty {
            // Insert latentStyles block after </w:docDefaults> and before first <w:style>.
            let block = renderLatentStylesBlock(latentStyles)
            if let range = xml.range(of: "</w:docDefaults>") {
                xml.replaceSubrange(range, with: "</w:docDefaults>\(block)")
            } else if let firstStyle = xml.range(of: "<w:style ") {
                xml.replaceSubrange(firstStyle, with: "\(block)<w:style ")
            } else {
                // No docDefaults nor styles — append before closing tag.
                if let endTag = xml.range(of: "</w:styles>") {
                    xml.replaceSubrange(endTag, with: "\(block)</w:styles>")
                }
            }
        }
        return xml
    }

    private static func renderLatentStylesBlock(_ entries: [LatentStyle]) -> String {
        var xml = "<w:latentStyles>"
        for e in entries {
            // v0.19.5+ (#56 R5 P0 #3): caller-controlled latent style name
            // routed through escapeXMLAttribute (MCP `set_latent_styles`).
            var attrs = "w:name=\"\(escapeXMLAttribute(e.name))\""
            if let p = e.uiPriority { attrs += " w:uiPriority=\"\(p)\"" }
            if e.semiHidden { attrs += " w:semiHidden=\"1\"" }
            if e.unhideWhenUsed { attrs += " w:unhideWhenUsed=\"1\"" }
            if e.qFormat { attrs += " w:qFormat=\"1\"" }
            xml += "<w:lsdException \(attrs)/>"
        }
        xml += "</w:latentStyles>"
        return xml
    }

    // MARK: - Numbering

    private static func writeNumbering(_ numbering: Numbering, to baseURL: URL) throws {
        let xml = numbering.toXML()
        let url = baseURL.appendingPathComponent("word/numbering.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    // MARK: - Header

    private static func writeHeader(_ header: Header, to baseURL: URL) throws {
        let xml = try header.toXML()
        let url = baseURL.appendingPathComponent("word/\(header.fileName)")
        try xml.write(to: url, atomically: true, encoding: .utf8)

        // v0.19.5+ (#56 R5-CONT P1 #8): emit per-container rels file
        // (`word/_rels/<header>.xml.rels`) when the header carries any
        // relationships. Pre-fix the writer never emitted these → URL
        // updates against container hyperlinks silently failed to persist.
        // v0.19.5+ (#56 R5-CONT-2 P1 #10): also remove stale rels file
        // when the collection has been emptied (e.g., last hyperlink in
        // the header was deleted via Document.deleteHyperlink). Without
        // this branch, overlay-mode preserves the prior rels file from
        // the source archive — Word and other validators would warn
        // about unused relationships referencing a non-existent target.
        let headerRelsURL = baseURL.appendingPathComponent("word/_rels/\(header.fileName).rels")
        if !header.relationships.relationships.isEmpty {
            try writeRelationshipsCollection(header.relationships, to: headerRelsURL)
        } else if FileManager.default.fileExists(atPath: headerRelsURL.path) {
            try? FileManager.default.removeItem(at: headerRelsURL)
        }
    }

    // MARK: - Footer

    private static func writeFooter(_ footer: Footer, to baseURL: URL) throws {
        let xml: String

        // 如果有指定頁碼格式，使用頁碼格式生成 XML
        // v0.19.5+ (#56 R5 P0 #6): condition checks bodyChildren.isEmpty, not
        // paragraphs.isEmpty. With bodyChildren containing only tables, the
        // computed `paragraphs` view is empty even though the footer has real
        // content — so the page-number fallback would overwrite tables.
        if let format = footer.pageNumberFormat {
            xml = footer.toXMLWithPageNumber(format: format, alignment: footer.pageNumberAlignment)
        } else if footer.bodyChildren.isEmpty {
            // 沒有任何 bodyChildren，也沒有頁碼格式，使用預設簡單頁碼
            xml = footer.toXMLWithPageNumber(format: .simple)
        } else {
            // 有 bodyChildren，使用一般 XML 輸出
            xml = try footer.toXML()
        }

        let url = baseURL.appendingPathComponent("word/\(footer.fileName)")
        try xml.write(to: url, atomically: true, encoding: .utf8)

        // v0.19.5+ (#56 R5-CONT P1 #8): emit per-container rels — see writeHeader.
        // v0.19.5+ (#56 R5-CONT-2 P1 #10): see writeHeader's stale-rels
        // removal — same rationale applies to footers.
        let footerRelsURL = baseURL.appendingPathComponent("word/_rels/\(footer.fileName).rels")
        if !footer.relationships.relationships.isEmpty {
            try writeRelationshipsCollection(footer.relationships, to: footerRelsURL)
        } else if FileManager.default.fileExists(atPath: footerRelsURL.path) {
            try? FileManager.default.removeItem(at: footerRelsURL)
        }
    }

    /// v0.19.5+ (#56 R5-CONT P1 #8): emit a `RelationshipsCollection` to a
    /// `word/_rels/*.xml.rels` file. Used for per-container rels (header,
    /// footer, footnotes, endnotes) so URL updates against container
    /// hyperlinks persist on save. The body's document.xml.rels is still
    /// emitted by `writeDocumentRelationships` (it carries header/footer
    /// part references and document-scope hyperlink rels).
    private static func writeRelationshipsCollection(_ collection: RelationshipsCollection, to url: URL) throws {
        var xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        xml += "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        for rel in collection.relationships {
            xml += "<Relationship Id=\"\(escapeXMLAttribute(rel.id))\""
            // v0.19.5+ (#56 R5-CONT-2 P1 #6): prefer `rawType` (the literal
            // source-attribute value) over `type.rawValue`. Unknown vendor
            // extension types preserve their original Type string instead
            // of being downgraded to "" via the `.unknown` enum case.
            // Falls back to `type.rawValue` only when rawType is empty
            // (defensive — init defaults rawType from type.rawValue).
            let typeStr = rel.rawType.isEmpty ? rel.type.rawValue : rel.rawType
            xml += " Type=\"\(escapeXMLAttribute(typeStr))\""
            xml += " Target=\"\(escapeXMLAttribute(rel.target))\""
            if let mode = rel.targetMode {
                xml += " TargetMode=\"\(escapeXMLAttribute(mode))\""
            }
            xml += "/>"
        }
        xml += "</Relationships>"
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    // MARK: - Images

    private static func writeImages(_ images: [ImageReference], to baseURL: URL) throws {
        for image in images {
            let url = baseURL.appendingPathComponent("word/media/\(image.fileName)")
            try image.data.write(to: url)
        }
    }

    // MARK: - Settings

    /// CT_Settings is an xsd:sequence — a synced flag must be inserted before
    /// the first present element that follows it in the schema order. Each set
    /// lists the schema successors of one flag; when none is present the flag
    /// is appended at the end of `<w:settings>` (Word tolerates trailing
    /// position better than a wrong mid-sequence position).
    ///
    /// The track-changes flag is `w:trackRevisions` (ECMA-376 Part 1
    /// §17.15.1.90). This is every `CT_Settings` child that follows it, in
    /// the order of the ISO/IEC 29500-4 transitional `wml.xsd`.
    private static let trackRevisionsSuccessors: Set<String> = [
        "doNotTrackMoves", "doNotTrackFormatting", "documentProtection",
        "autoFormatOverride", "styleLockTheme", "styleLockQFSet",
        "defaultTabStop", "autoHyphenation", "consecutiveHyphenLimit",
        "hyphenationZone", "doNotHyphenateCaps", "showEnvelope",
        "summaryLength", "clickAndTypeStyle", "defaultTableStyle",
        "evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting",
        "bookFoldPrintingSheets", "drawingGridHorizontalSpacing",
        "drawingGridVerticalSpacing", "displayHorizontalDrawingGridEvery",
        "displayVerticalDrawingGridEvery",
        "doNotUseMarginsForDrawingGridOrigin", "drawingGridHorizontalOrigin",
        "drawingGridVerticalOrigin", "doNotShadeFormData",
        "noPunctuationKerning", "characterSpacingControl", "printTwoOnOne",
        "strictFirstAndLastChars", "noLineBreaksAfter", "noLineBreaksBefore",
        "savePreviewPicture", "doNotValidateAgainstSchema", "saveInvalidXml",
        "ignoreMixedContent", "alwaysShowPlaceholderText",
        "doNotDemarcateInvalidXml", "saveXmlDataOnly", "useXSLTWhenSaving",
        "saveThroughXslt", "showXMLTags", "alwaysMergeEmptyNamespace",
        "updateFields", "hdrShapeDefaults", "footnotePr", "endnotePr",
        "compat", "docVars", "rsids", "mathPr", "attachedSchema",
        "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
        "doNotAutoCompressPictures", "forceUpgrade", "captions",
        "readModeInkLockDown", "smartTagType", "schemaLibrary",
        "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol",
        "listSeparator",
    ]

    /// `w:documentProtection` (ECMA-376 Part 1 §17.15.1.29) comes right
    /// after `doNotTrackMoves` and `doNotTrackFormatting`, which are the only
    /// elements between it and `trackRevisions`.
    private static let documentProtectionSuccessors: Set<String> =
        trackRevisionsSuccessors.subtracting(
            ["doNotTrackMoves", "doNotTrackFormatting", "documentProtection"])

    private static let evenAndOddHeadersSuccessors: Set<String> = [
        "bookFoldRevPrinting", "bookFoldPrinting", "bookFoldPrintingSheets",
        "drawingGridHorizontalSpacing", "drawingGridVerticalSpacing",
        "displayHorizontalDrawingGridEvery", "displayVerticalDrawingGridEvery",
        "doNotShadeFormData", "noPunctuationKerning",
        "characterSpacingControl", "printTwoOnOne", "savePreviewPicture",
        "updateFields", "hdrShapeDefaults", "footnotePr", "endnotePr",
        "compat", "rsids", "mathPr", "themeFontLang", "clrSchemeMapping",
        "shapeDefaults", "decimalSymbol", "listSeparator",
    ]

    /// word-aligned-state-sync Phase 1 task 2.5 (PsychQuant/ooxml-swift#221):
    /// settings.xml is tree-backed. When the document carries a parsed
    /// settings tree, dirty-settings serialization starts from that tree —
    /// preserving every child the typed model does not understand — and only
    /// syncs the typed settings (`<w:trackRevisions/>`,
    /// `<w:evenAndOddHeaders/>`, and since PsychQuant/ooxml-swift#113
    /// `<w:documentProtection>`) whose mutation APIs are the only way
    /// settings.xml becomes dirty. Scratch mode (no source archive, hence no
    /// tree) falls back to the minimal template plus the enabled flags.
    ///
    /// PsychQuant/ooxml-swift#227: the track-changes flag used to be written
    /// as `<w:trackChanges/>`, which is not a WordprocessingML element; Word
    /// ignored it and the document opened with Track Changes off. A legacy
    /// `<w:trackChanges>` left by an earlier version is removed whenever the
    /// part is rewritten: the reader already folded it into the typed flag
    /// (`settingsTrackRevisionsEnabled`), so the canonical element written
    /// here carries the same state.
    private static func writeSettings(_ document: WordDocument, to baseURL: URL) throws {
        let url = baseURL.appendingPathComponent("word/settings.xml")

        if let tree = document.xmlTrees["word/settings.xml"] {
            let copy = tree.deepCopy()
            if copy.root.children.contains(where: Self.isLegacyTrackChangesElement) {
                copy.root.children.removeAll(where: Self.isLegacyTrackChangesElement)
            }
            syncSettingsFlag(
                on: copy.root, localName: "trackRevisions",
                enabled: document.revisions.settings.enabled,
                successors: trackRevisionsSuccessors)
            syncDocumentProtection(on: copy.root, protection: document.documentProtection)
            syncSettingsFlag(
                on: copy.root, localName: "evenAndOddHeaders",
                enabled: document.evenAndOddHeaders,
                successors: evenAndOddHeadersSuccessors)
            let data = try XmlTreeWriter.serialize(copy)
            try data.write(to: url)
            return
        }

        let trackRevisionsLine = document.revisions.settings.enabled
            ? "\n    <w:trackRevisions/>" : ""
        let evenAndOddLine = document.evenAndOddHeaders
            ? "\n    <w:evenAndOddHeaders/>" : ""
        // #113: serialized by the tree writer, the same code that emits the
        // element on the tree-backed path above (attribute escaping included).
        let documentProtectionLine = try document.documentProtection.map { protection -> String in
            let element = protection.makeSettingsElement(
                prefix: "w", namespaceURI: wordprocessingMLNamespace, attributePrefix: "w")
            let data = try XmlTreeWriter.serialize(
                XmlTree(root: element, sourceBytes: Data(), synthesizedProlog: []))
            return "\n    " + String(decoding: data, as: UTF8.self)
        } ?? ""
        let xml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">\(trackRevisionsLine)\(documentProtectionLine)
            <w:defaultTabStop w:val="720"/>\(evenAndOddLine)
            <w:characterSpacingControl w:val="doNotCompress"/>
            <w:compat>
                <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
            </w:compat>
        </w:settings>
        """

        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    /// The pre-#227 spelling of the track-changes flag. Not a
    /// WordprocessingML element; only files saved by an earlier ooxml-swift
    /// carry it.
    private static func isLegacyTrackChangesElement(_ node: XmlNode) -> Bool {
        node.kind == .element && node.localName == "trackChanges"
    }

    /// Idempotent flag sync on a `<w:settings>` root: presence-with-true ↔
    /// `enabled`. Leaves the tree untouched when the flag already matches, so
    /// the no-op path keeps every node clean and serialization stays
    /// byte-equal via source-range blob copy.
    private static func syncSettingsFlag(
        on root: XmlNode,
        localName: String,
        enabled: Bool,
        successors: Set<String>
    ) {
        let existingIdx = root.children.firstIndex {
            $0.kind == .element && $0.localName == localName
        }

        if enabled {
            if let idx = existingIdx {
                let node = root.children[idx]
                if !node.settingsOnOffValue {
                    // e.g. <w:trackRevisions w:val="false"/> → drop val so bare
                    // presence means enabled.
                    node.attributes.removeAll { $0.localName == "val" }
                }
                return
            }
            let flag = XmlNode.element(
                prefix: "w", localName: localName,
                namespaceURI: "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
            if let insertAt = root.children.firstIndex(where: {
                $0.kind == .element && successors.contains($0.localName)
            }) {
                root.children.insert(flag, at: insertAt)
            } else {
                root.children.append(flag)
            }
        } else if let idx = existingIdx {
            root.children.remove(at: idx)
        }
    }

    private static let wordprocessingMLNamespace =
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    /// PsychQuant/ooxml-swift#113: brings `<w:documentProtection>` on a
    /// `<w:settings>` root in line with the typed value.
    ///
    /// - Same value as the element already holds: nothing is touched.
    /// - Different value: the element is updated where it stands; attributes
    ///   that did not change (the password hash, in particular) stay as read.
    /// - No element yet: one is inserted at its `CT_Settings` position.
    /// - `nil`: the element is removed.
    private static func syncDocumentProtection(on root: XmlNode, protection: DocumentProtection?) {
        func isProtection(_ node: XmlNode) -> Bool {
            node.kind == .element && node.localName == DocumentProtection.settingsElementName
        }
        guard let protection else {
            if root.children.contains(where: isProtection) {
                root.children.removeAll(where: isProtection)
            }
            return
        }

        // The part's own binding of the WordprocessingML namespace: the root
        // element's prefix (`w` in practice), which is also what the
        // attributes of its children are qualified with. A root in the
        // default namespace has no prefix; attributes cannot use the default
        // namespace, so look for a prefix declared for the same URI.
        let attributePrefix = root.prefix
            ?? root.attributes.first {
                $0.prefix == "xmlns" && $0.value == root.namespaceURI
            }?.localName
            ?? "w"

        if let existing = root.children.first(where: isProtection) {
            protection.update(settingsElement: existing, attributePrefix: attributePrefix)
            return
        }
        let element = protection.makeSettingsElement(
            prefix: root.prefix, namespaceURI: root.namespaceURI, attributePrefix: attributePrefix)
        if let insertAt = root.children.firstIndex(where: {
            $0.kind == .element && documentProtectionSuccessors.contains($0.localName)
        }) {
            root.children.insert(element, at: insertAt)
        } else {
            root.children.append(element)
        }
    }

    // MARK: - Font Table

    private static func writeFontTable(to baseURL: URL) throws {
        let xml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:font w:name="Calibri">
                <w:panose1 w:val="020F0502020204030204"/>
                <w:charset w:val="00"/>
                <w:family w:val="swiss"/>
                <w:pitch w:val="variable"/>
            </w:font>
            <w:font w:name="Times New Roman">
                <w:panose1 w:val="02020603050405020304"/>
                <w:charset w:val="00"/>
                <w:family w:val="roman"/>
                <w:pitch w:val="variable"/>
            </w:font>
            <w:font w:name="Calibri Light">
                <w:panose1 w:val="020F0302020204030204"/>
                <w:charset w:val="00"/>
                <w:family w:val="swiss"/>
                <w:pitch w:val="variable"/>
            </w:font>
        </w:fonts>
        """

        let url = baseURL.appendingPathComponent("word/fontTable.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    // MARK: - Core Properties

    private static func writeCoreProperties(_ props: DocumentProperties, fallback: Date, to baseURL: URL) throws {
        let dateFormatter = ISO8601DateFormatter()

        var xml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                           xmlns:dc="http://purl.org/dc/elements/1.1/"
                           xmlns:dcterms="http://purl.org/dc/terms/"
                           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
        """

        if let title = props.title {
            xml += "<dc:title>\(escapeXML(title))</dc:title>"
        }
        if let subject = props.subject {
            xml += "<dc:subject>\(escapeXML(subject))</dc:subject>"
        }
        if let creator = props.creator {
            xml += "<dc:creator>\(escapeXML(creator))</dc:creator>"
        } else {
            xml += "<dc:creator>che-word-mcp</dc:creator>"
        }
        if let keywords = props.keywords {
            xml += "<cp:keywords>\(escapeXML(keywords))</cp:keywords>"
        }
        if let description = props.description {
            xml += "<dc:description>\(escapeXML(description))</dc:description>"
        }
        if let lastModifiedBy = props.lastModifiedBy {
            xml += "<cp:lastModifiedBy>\(escapeXML(lastModifiedBy))</cp:lastModifiedBy>"
        }
        if let revision = props.revision {
            xml += "<cp:revision>\(revision)</cp:revision>"
        } else {
            xml += "<cp:revision>1</cp:revision>"
        }

        // PsychQuant/ooxml-swift#151: a document that carries its own
        // `created`/`modified` keeps them. Otherwise the caller's
        // `timestampForUnsetProperties` decides: the current time by default
        // (a new document's properties should say when it was made), or a
        // fixed value when the caller needs byte-reproducible output.
        let created = props.created ?? fallback
        xml += "<dcterms:created xsi:type=\"dcterms:W3CDTF\">\(dateFormatter.string(from: created))</dcterms:created>"

        let modified = props.modified ?? fallback
        xml += "<dcterms:modified xsi:type=\"dcterms:W3CDTF\">\(dateFormatter.string(from: modified))</dcterms:modified>"

        xml += "</cp:coreProperties>"

        let url = baseURL.appendingPathComponent("docProps/core.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    // MARK: - App Properties

    private static func writeAppProperties(to baseURL: URL) throws {
        let xml = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
            <Application>che-word-mcp</Application>
            <AppVersion>1.0.0</AppVersion>
        </Properties>
        """

        let url = baseURL.appendingPathComponent("docProps/app.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    // MARK: - Comments

    private static func writeComments(_ comments: CommentsCollection, to baseURL: URL) throws {
        let xml = comments.toXML()
        let url = baseURL.appendingPathComponent("word/comments.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    // MARK: - Comments Extended

    private static func writeCommentsExtended(_ xml: String, to baseURL: URL) throws {
        let url = baseURL.appendingPathComponent("word/commentsExtended.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)
    }

    // MARK: - Footnotes

    private static func writeFootnotes(_ footnotes: FootnotesCollection, to baseURL: URL) throws {
        let xml = try footnotes.toXML()
        let url = baseURL.appendingPathComponent("word/footnotes.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)

        // v0.19.5+ (#56 R5-CONT P1 #8): emit per-collection rels.
        // v0.19.5+ (#56 R5-CONT-2 P1 #10): stale rels removal — see writeHeader.
        let footnotesRelsURL = baseURL.appendingPathComponent("word/_rels/footnotes.xml.rels")
        if !footnotes.relationships.relationships.isEmpty {
            try writeRelationshipsCollection(footnotes.relationships, to: footnotesRelsURL)
        } else if FileManager.default.fileExists(atPath: footnotesRelsURL.path) {
            try? FileManager.default.removeItem(at: footnotesRelsURL)
        }
    }

    // MARK: - Endnotes

    private static func writeEndnotes(_ endnotes: EndnotesCollection, to baseURL: URL) throws {
        let xml = try endnotes.toXML()
        let url = baseURL.appendingPathComponent("word/endnotes.xml")
        try xml.write(to: url, atomically: true, encoding: .utf8)

        // v0.19.5+ (#56 R5-CONT P1 #8): emit per-collection rels.
        // v0.19.5+ (#56 R5-CONT-2 P1 #10): stale rels removal — see writeHeader.
        let endnotesRelsURL = baseURL.appendingPathComponent("word/_rels/endnotes.xml.rels")
        if !endnotes.relationships.relationships.isEmpty {
            try writeRelationshipsCollection(endnotes.relationships, to: endnotesRelsURL)
        } else if FileManager.default.fileExists(atPath: endnotesRelsURL.path) {
            try? FileManager.default.removeItem(at: endnotesRelsURL)
        }
    }

    // MARK: - Helpers

    /// PsychQuant/ooxml-swift#165 追蹤（R2 review finding F2）：委派給已修好
    /// \n/\r/\t 跳脫的共用函式——本函式同時用於屬性值（`Target=` at line 1112）
    /// 與元素文字內容（`<dc:title>` 等 docProps 節點），前者是真正的缺陷面。
    private static func escapeXML(_ string: String) -> String {
        return escapeXMLAttribute(string)
    }
}

// MARK: - Settings flag helpers (word-aligned-state-sync Phase 1 task 2.5)

extension XmlNode {
    /// OOXML `CT_OnOff` semantics for a settings flag element: bare presence
    /// means `true`; an explicit `val` of `"false"` / `"0"` / `"off"` means
    /// `false`. Shared by `DocxReader` (populate typed flags from the settings
    /// tree) and `DocxWriter.syncSettingsFlag` (flip a `val="false"` flag when
    /// the typed state enables it).
    var settingsOnOffValue: Bool {
        if let val = attributes.first(where: { $0.localName == "val" })?.value {
            return !(val == "false" || val == "0" || val == "off")
        }
        return true
    }

    /// On a `<w:settings>` root: whether the document tracks changes.
    ///
    /// The element is `w:trackRevisions` (ECMA-376 Part 1 §17.15.1.90), what
    /// Word writes. When it is present its value decides. `w:trackChanges`
    /// is read only when the canonical element is absent: ooxml-swift wrote
    /// that name before PsychQuant/ooxml-swift#227, so a file saved by an
    /// earlier version still reads as tracked.
    var settingsTrackRevisionsEnabled: Bool {
        let elements = children.filter { $0.kind == .element }
        if let canonical = elements.first(where: { $0.localName == "trackRevisions" }) {
            return canonical.settingsOnOffValue
        }
        return elements.contains { $0.localName == "trackChanges" && $0.settingsOnOffValue }
    }
}
