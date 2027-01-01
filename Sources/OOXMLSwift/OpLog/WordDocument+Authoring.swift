// WordDocument+Authoring.swift
// word-aligned-state-sync Phase 4 task 5.3 — public authoring entry points
// consumed by the WordDSLSwift module ("Build a docx end-to-end from a
// Swift script": no prior docx as input).
//
// WordDSLSwift lives in a separate module, so it cannot reach the internal
// `appendAndMaterialize` pipeline or `xmlTrees` setter directly. These
// wrappers expose exactly the authoring surface the DSL runtime needs:
// an empty tree-backed document, op application through the canonical
// log+reducer path, and a minimal-package serializer that writes the tree
// (preserving `w14:paraId` — the typed scratch writer would drop it).

import Foundation

extension WordDocument {

    /// An empty document whose `word/document.xml` tree exists and is ready
    /// for authoring ops (`appendParagraph(in: nil)` targets its `<w:body>`).
    public static func emptyAuthoringDocument() -> WordDocument {
        var doc = WordDocument()
        let body = XmlNode.element(
            prefix: "w", localName: "body",
            namespaceURI: "http://schemas.openxmlformats.org/wordprocessingml/2006/main")
        let root = XmlNode.element(
            prefix: "w", localName: "document",
            namespaceURI: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            attributes: [
                XmlAttribute(prefix: "xmlns", localName: "w",
                             value: "http://schemas.openxmlformats.org/wordprocessingml/2006/main"),
                XmlAttribute(prefix: "xmlns", localName: "w14",
                             value: "http://schemas.microsoft.com/office/word/2010/wordml"),
                XmlAttribute(prefix: "xmlns", localName: "r",
                             value: "http://schemas.openxmlformats.org/officeDocument/2006/relationships"),
            ],
            children: [body])
        doc.xmlTrees["word/document.xml"] = XmlTree.synthesized(root: root)
        return doc
    }

    /// Applies authoring operations through the canonical log + reducer
    /// pipeline (same path as `apply(_ edit:)` and the typed setters).
    /// Op IDs are generated here; callers relying on round-trip semantics
    /// may regenerate IDs per the `ooxml-script-transcode` contract.
    public mutating func apply(operations: [Operation], source: OpSource = .swift) throws {
        try appendAndMaterialize(operations, source: source)
        resyncBodyFromDocumentTree()
    }

    /// `apply(operations:)` with the op IDs chosen by the caller, so a caller
    /// that reports failures can map the ID in an error back to its own
    /// reference for the operation (#261). Timestamps and sources are
    /// assigned as in `apply(operations:)`.
    mutating func apply(operations: [Operation], opIDs: [UUID],
                        source: OpSource = .swift) throws {
        try appendAndMaterialize(operations, source: source, replayOpIDs: opIDs)
        resyncBodyFromDocumentTree()
    }

    /// Applies a fully formed operation log while preserving every entry's
    /// identity, timestamp, and source. Use this for script/JSONL replay:
    /// control operations and `lib:<producer-opID>` references rely on those
    /// stable IDs and cannot be reconstructed from a bare `[Operation]`.
    public mutating func apply(log: OperationLog) throws {
        try appendAndMaterialize(
            log.entries.map(\.op),
            replayOpIDs: log.entries.map(\.opID),
            replayTimestamps: log.entries.map(\.timestamp),
            replaySources: log.entries.map(\.source))
        resyncBodyFromDocumentTree()
    }

    /// Serializes a minimal, Word-valid package from the current trees:
    /// `[Content_Types].xml`, `_rels/.rels`, `word/_rels/document.xml.rels`,
    /// `word/document.xml` (tree-serialized — `w14:paraId` preserved), and
    /// `word/styles.xml` when a styles tree exists. Atomic single-file write
    /// (temp + rename).
    public func writeAuthoringPackage(to url: URL) throws {
        // PsychQuant/macdoc#196: shared pre-write relationship gate, before
        // any part is written, decided — like DocxWriter — from what this
        // writer will publish for the relationships part. Carried bytes are
        // published verbatim (untouched); a live tree is a rewrite exactly
        // when this session modified it (operations or a typed dirty mark);
        // a synthesized part registers styles at most once and is not read.
        let relsPath = "word/_rels/document.xml.rels"
        let carriedRels = carriedParts[relsPath]
        try validateRelationshipsBeforeWrite(
            rewritesRelationships: carriedRels == nil && modifiedParts.contains(relsPath)
        ) {
            if let carriedRels { return carriedRels }
            return try xmlTrees[relsPath].map { try XmlTreeWriter.serialize($0) }
        }
        let tempDir = FileManager.default.temporaryDirectory
            .appendingPathComponent("mdocx-authoring-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: tempDir, withIntermediateDirectories: true)
        defer { try? FileManager.default.removeItem(at: tempDir) }

        // Validated here regardless of how a path reached `carriedParts`
        // (PsychQuant/ooxml-swift#93). `apply(operations:)` already refuses an
        // unsafe `carryPart` path with `isSafeRelativeOOXMLPath` when a script
        // op-log populates it — but `SyncOrchestrator` also writes
        // `carriedParts` directly from parts read off a Word-written package
        // (`RawPartChannel.readAllParts`), a route that never goes through
        // that guard. This is the last place every path is still under this
        // library's control before a directory is created or a byte is
        // written, so it is checked here unconditionally rather than trusted
        // from upstream: `isSafeRelativeOOXMLPath` rejects `..`, absolute
        // paths, backslash and percent-encoded traversal, control characters,
        // and oversized paths; and — since none of that touches the file
        // system — a lexical containment check on the resulting URL is kept
        // alongside it as the second line, the same defense-in-depth shape
        // `ZipHelper`'s extraction uses.
        func write(_ content: Data, _ relativePath: String) throws {
            guard isSafeRelativeOOXMLPath(relativePath) else {
                throw WordError.invalidDocx("authoring package part path is not a safe relative OPC path: \(relativePath)")
            }
            let fileURL = tempDir.appendingPathComponent(relativePath)
            let root = tempDir.path + "/"
            guard fileURL.path.hasPrefix(root) else {
                throw WordError.invalidDocx("authoring package part path escapes the package root: \(relativePath)")
            }
            try FileManager.default.createDirectory(
                at: fileURL.deletingLastPathComponent(), withIntermediateDirectories: true)
            try content.write(to: fileURL)
        }

        // Raw carried parts first — the byte-equal floor (format-alignment-engine
        // Phase A, Decision 2). A carried part is written verbatim and takes
        // priority over any synthesized part of the same path below.
        for (partPath, bytes) in carriedParts {
            try write(bytes, partPath)
        }

        // word/document.xml — from the tree unless carried verbatim.
        if carriedParts["word/document.xml"] == nil {
            guard let docTree = xmlTrees["word/document.xml"] else {
                throw WordError.parseError("authoring package requires a word/document.xml tree")
            }
            // PsychQuant/ooxml-swift#90: an appended paragraph carries
            // `w14:paraId` whether or not the source root declared `w14`.
            try write(try NamespaceDeclarationRepair.serialize(docTree), "word/document.xml")
        }

        // word/styles.xml — from the tree unless carried verbatim.
        let hasStyles = xmlTrees["word/styles.xml"] != nil || carriedParts["word/styles.xml"] != nil
        let hasComments = xmlTrees["word/comments.xml"] != nil
            || carriedParts["word/comments.xml"] != nil
        if carriedParts["word/styles.xml"] == nil, let stylesTree = xmlTrees["word/styles.xml"] {
            try write(try NamespaceDeclarationRepair.serialize(stylesTree), "word/styles.xml")
        }
        if carriedParts["word/comments.xml"] == nil,
           let commentsTree = xmlTrees["word/comments.xml"] {
            try write(try NamespaceDeclarationRepair.serialize(commentsTree), "word/comments.xml")
        }

        // [Content_Types].xml — synthesized only if not carried verbatim.
        if carriedParts["[Content_Types].xml"] == nil {
            let stylesOverride = hasStyles
                ? "\n    <Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>"
                : ""
            let commentsOverride = hasComments
                ? "\n    <Override PartName=\"/word/comments.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml\"/>"
                : ""
            try write(Data("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                    <Default Extension="xml" ContentType="application/xml"/>
                    <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>\(stylesOverride)\(commentsOverride)
                </Types>
                """.utf8), "[Content_Types].xml")
        }
        // _rels/.rels — synthesized only if not carried verbatim.
        if carriedParts["_rels/.rels"] == nil {
            try write(Data("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """.utf8), "_rels/.rels")
        }
        // word/_rels/document.xml.rels — synthesized only if not carried verbatim.
        if carriedParts["word/_rels/document.xml.rels"] == nil,
           let relsTree = xmlTrees["word/_rels/document.xml.rels"] {
            try write(try XmlTreeWriter.serialize(relsTree),
                      "word/_rels/document.xml.rels")
        } else if carriedParts["word/_rels/document.xml.rels"] == nil {
            let stylesRel = hasStyles
                ? "\n    <Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
                : ""
            let commentsRel = hasComments
                ? "\n    <Relationship Id=\"rIdComments\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"comments.xml\"/>"
                : ""
            try write(Data("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\(stylesRel)\(commentsRel)
                </Relationships>
                """.utf8), "word/_rels/document.xml.rels")
        }

        try writeFormattingParts(to: tempDir)
        let data = try ZipHelper.zipToData(tempDir)
        let tempFile = url.appendingPathExtension("tmp.\(UUID().uuidString)")
        defer { try? FileManager.default.removeItem(at: tempFile) }
        try data.write(to: tempFile)
        _ = try FileManager.default.replaceItemAt(url, withItemAt: tempFile,
                                                  backupItemName: nil, options: [])
    }
}
