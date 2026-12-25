// Issue240RewriteLimitAndStagingNameTests.swift — `rewriteDocument` takes the
// same read limits as `read` / `readParts`, and its staging directory is not
// named after one caller (#240).

import XCTest
import ZIPFoundation
@testable import DocxForm

final class Issue240RewriteLimitAndStagingNameTests: XCTestCase {
    private func tempDir() throws -> URL {
        let dir = FileManager.default.temporaryDirectory.appendingPathComponent("docxform-240-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: dir, withIntermediateDirectories: true)
        addTeardownBlock { try? FileManager.default.removeItem(at: dir) }
        return dir
    }

    /// Five entries; the image alone is 4096 bytes uncompressed.
    private func samplePackage(at url: URL) throws {
        let entries = [
            DocxPackage.Entry(path: "[Content_Types].xml", data: Data("<Types/>".utf8)),
            DocxPackage.Entry(path: "_rels/.rels", data: Data("<Relationships/>".utf8)),
            DocxPackage.Entry(path: "word/document.xml",
                              data: Data(TestXML.document(TestXML.paragraph("0000R001", TestXML.run("留"))))),
            DocxPackage.Entry(path: "word/styles.xml", data: Data("<w:styles xmlns:w=\"x\"><w:style/></w:styles>".utf8)),
            DocxPackage.Entry(path: "word/media/image1.png", data: Data((0..<4096).map { UInt8($0 % 251) })),
        ]
        try DocxPackage.write(entries, to: url)
    }

    /// Runs one rewrite and returns the name of the staging directory the
    /// temporary file sat in, observed through the rename seam.
    private func stagingNameObserved(_ body: () throws -> Void) rethrows -> String? {
        var observed: String?
        let saved = DocxPackage.exclusiveRename
        DocxPackage.exclusiveRename = { from, to in
            observed = ((from as NSString).deletingLastPathComponent as NSString).lastPathComponent
            return saved(from, to)
        }
        defer { DocxPackage.exclusiveRename = saved }
        try body()
        return observed
    }

    // MARK: - Read limits

    func testRewriteRefusesAPackageOverTheCallersLimit() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        var transformed = false
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                                             limit: 1024) { d, _ in
            transformed = true
            return d
        }) {
            XCTAssertEqual($0 as? DocxPackageError, .tooLarge(limit: 1024))
        }
        XCTAssertFalse(transformed, "the transform must not run on a refused package")
        XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: dir.path), ["in.docx"],
                       "no output and no staging directory")
    }

    func testRewriteRefusesAPackageOverTheCallersEntryCap() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                                             maxEntries: 4) { d, _ in d }) {
            XCTAssertEqual($0 as? DocxPackageError, .tooManyEntries(limit: 4))
        }
        XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: dir.path), ["in.docx"])
    }

    /// A refused package leaves an existing output alone, with or without force.
    func testRefusedPackageLeavesAnExistingOutputUnchanged() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        try Data("keep me".utf8).write(to: output)
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: true,
                                                             limit: 1024) { d, _ in d }) {
            XCTAssertEqual($0 as? DocxPackageError, .tooLarge(limit: 1024))
        }
        XCTAssertEqual(try Data(contentsOf: output), Data("keep me".utf8))
    }

    func testALimitThePackageFitsInIsAccepted() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                        limit: 1_048_576, maxEntries: 5) { d, _ in d }
        XCTAssertEqual(try DocxPackage.read(from: output).count, 5)
    }

    /// Callers that name no limit get what they got before: an ordinary
    /// package is rewritten whole.
    func testAnOrdinaryPackageIsRewrittenUnderTheDefaults() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        try DocxPackage.rewriteDocument(input: input, output: output, force: false) { d, _ in d }
        XCTAssertEqual(try DocxPackage.read(from: output).map(\.path), try DocxPackage.read(from: input).map(\.path))
    }

    /// A stored (uncompressed) zip built byte by byte: `DocxPackage.write` is
    /// slow at ten thousand entries and cannot declare a size that is not
    /// there. `declaredSize` replaces the uncompressed size in both headers.
    private func rawZip(_ files: [(name: String, data: Data, declaredSize: UInt32?)]) -> Data {
        func le16(_ v: Int) -> [UInt8] { [UInt8(v & 0xFF), UInt8(v >> 8 & 0xFF)] }
        func le32(_ v: UInt32) -> [UInt8] { (0..<4).map { UInt8(truncatingIfNeeded: v >> (8 * UInt32($0))) } }
        var out = Data()
        var central = Data()
        for file in files {
            let offset = UInt32(out.count)
            let name = Array(file.name.utf8)
            // Flags, method (stored), time, date (1980-01-01), then CRC and sizes.
            let common = le16(0) + le16(0) + le16(0) + le16(0x21) + le32(file.data.crc32(checksum: 0))
                + le32(UInt32(file.data.count)) + le32(file.declaredSize ?? UInt32(file.data.count))
                + le16(name.count) + le16(0)
            out.append(contentsOf: le32(0x0403_4B50) + le16(20) + common + name)
            out.append(file.data)
            central.append(contentsOf: le32(0x0201_4B50) + le16(20) + le16(20) + common)
            central.append(contentsOf: le16(0) + le16(0) + le16(0) + le32(0) + le32(offset) + name)
        }
        let centralOffset = UInt32(out.count)
        out.append(central)
        out.append(contentsOf: le32(0x0605_4B50) + le16(0) + le16(0) + le16(files.count) + le16(files.count))
        out.append(contentsOf: le32(UInt32(central.count)) + le32(centralOffset) + le16(0))
        return out
    }

    private struct ReachedTransform: Error {}

    /// With no argument the entry cap is `DocxPackage.maxEntries`: that many
    /// entries reach the transform, one more is refused.
    func testDefaultEntryCapIsTheReadDefault() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        let document = (name: DocxPackage.documentPart, data: Data("<a/>".utf8), declaredSize: UInt32?.none)
        func fill(_ count: Int) -> [(name: String, data: Data, declaredSize: UInt32?)] {
            [document] + (1..<count).map { ("e\($0).xml", Data(), nil) }
        }
        try rawZip(fill(10_000)).write(to: input)
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false) { _, entries in
            XCTAssertEqual(entries.count, 10_000)
            throw ReachedTransform()
        }) { XCTAssertTrue($0 is ReachedTransform, "\($0)") }
        try rawZip(fill(10_001)).write(to: input)
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false) { d, _ in d }) {
            XCTAssertEqual($0 as? DocxPackageError, .tooManyEntries(limit: 10_000))
        }
        XCTAssertEqual(DocxPackage.maxEntries, 10_000)
    }

    /// With no argument the size limit is `DocxPackage.maxTotalBytes`: a
    /// package declaring one byte more is refused, and the error carries the
    /// limit that was applied.
    func testDefaultSizeLimitIsTheReadDefault() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        let document = Data("<a/>".utf8)
        let rest = UInt32(DocxPackage.maxTotalBytes) - UInt32(document.count) + 1
        try rawZip([(DocxPackage.documentPart, document, nil), ("word/media/big.bin", Data("x".utf8), rest)])
            .write(to: input)
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false) { d, _ in d }) {
            XCTAssertEqual($0 as? DocxPackageError, .tooLarge(limit: 512 * 1_048_576))
        }
        XCTAssertEqual(DocxPackage.maxTotalBytes, 512 * 1_048_576)
    }

    /// The message names the limit that was applied, in the largest unit that
    /// states it exactly. Whole megabytes read as they always did.
    func testTooLargeMessageNamesTheAppliedLimitExactly() {
        for (limit, shown) in [(DocxPackage.maxTotalBytes, "512 MB"), (1_048_576, "1 MB"),
                               (1_572_864, "1536 KB"), (1024, "1 KB"),
                               (2999, "2999 個位元組"), (1_048_577, "1048577 個位元組"),
                               // A negative limit is read as 0.
                               (0, "0 個位元組"), (-1, "0 個位元組"), (Int64.min, "0 個位元組")] as [(Int64, String)] {
            XCTAssertEqual(DocxPackageError.tooLarge(limit: limit).description,
                           "封裝解壓後超過 \(shown)，拒絕處理", "\(limit)")
        }
    }

    /// A package that extracts to nothing fits under 0, and a negative limit
    /// is the same limit.
    func testANegativeLimitIsReadAsZero() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        try DocxPackage.write([DocxPackage.Entry(path: DocxPackage.documentPart, data: Data())], to: input)
        for limit in [0, -1, Int64.min] {
            XCTAssertEqual(try DocxPackage.read(from: input, limit: limit).count, 1, "\(limit)")
        }
        let filled = dir.appendingPathComponent("filled.docx")
        try samplePackage(at: filled)
        for limit in [0, -1, Int64.min] {
            XCTAssertThrowsError(try DocxPackage.read(from: filled, limit: limit)) {
                XCTAssertEqual($0 as? DocxPackageError, .tooLarge(limit: limit))
            }
        }
    }

    func testARefusedRewriteReportsTheCallersLimit() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        try samplePackage(at: input)
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: dir.appendingPathComponent("o.docx"),
                                                             force: false, limit: 2999) { d, _ in d }) {
            XCTAssertEqual("\($0)", "封裝解壓後超過 2999 個位元組，拒絕處理")
        }
    }

    // MARK: - Staging directory name

    func testDefaultStagingDirectoryIsNotNamedAfterACaller() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        let name = try stagingNameObserved {
            try DocxPackage.rewriteDocument(input: input, output: output, force: false) { d, _ in d }
        }
        let observed = try XCTUnwrap(name)
        XCTAssertFalse(observed.lowercased().contains("macdoc"), observed)
        XCTAssertTrue(observed.hasPrefix(DocxPackage.defaultStagingPrefix), observed)
        XCTAssertNotNil(UUID(uuidString: String(observed.dropFirst(DocxPackage.defaultStagingPrefix.count))), observed)
        XCTAssertEqual(DocxPackage.defaultStagingPrefix, ".docx-form-")
    }

    func testCallerPrefixNamesTheStagingDirectoryAndNothingIsLeftBehind() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        let name = try stagingNameObserved {
            try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                            stagingPrefix: ".che-word-mcp-form-") { d, _ in d }
        }
        let observed = try XCTUnwrap(name)
        XCTAssertTrue(observed.hasPrefix(".che-word-mcp-form-"), observed)
        XCTAssertNotNil(UUID(uuidString: String(observed.dropFirst(".che-word-mcp-form-".count))), observed)
        XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: dir.path).sorted(), ["in.docx", "out.docx"])
    }

    /// A failed run removes the staging directory under a caller's prefix too.
    func testFailedRunLeavesNoStagingDirectoryUnderACallerPrefix() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        try Data("keep me".utf8).write(to: output)
        let saved = DocxPackage.exclusiveRename
        DocxPackage.exclusiveRename = { _, _ in errno = EEXIST; return -1 }
        defer { DocxPackage.exclusiveRename = saved }
        // The first existence check is passed by removing the file, then the
        // seam reports that it appeared again before the rename.
        try FileManager.default.removeItem(at: output)
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                                             stagingPrefix: ".caller-") { d, _ in d }) {
            XCTAssertEqual($0 as? DocxPackageError, .outputExists(output.path))
        }
        XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: dir.path), ["in.docx"])
    }

    func testTwoRunsUseDifferentStagingDirectories() throws {
        let first = try DocxPackage.stagingDirectoryName(prefix: ".p-")
        let second = try DocxPackage.stagingDirectoryName(prefix: ".p-")
        XCTAssertNotEqual(first, second)
    }

    // MARK: - Unusable prefixes

    private func assertPrefixRefused(_ prefix: String, file: StaticString = #filePath, line: UInt = #line) throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        var transformed = false
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                                             stagingPrefix: prefix) { d, _ in
            transformed = true
            return d
        }, file: file, line: line) { error in
            guard case .writeFailed = error as? DocxPackageError else {
                return XCTFail("expected writeFailed, got \(error)", file: file, line: line)
            }
        }
        XCTAssertFalse(transformed, file: file, line: line)
        XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: dir.path), ["in.docx"],
                       "nothing may be created for a refused prefix", file: file, line: line)
    }

    func testEmptyPrefixIsRefused() throws {
        try assertPrefixRefused("")
    }

    /// A separator would move the staging directory away from the output.
    func testPrefixWithASeparatorIsRefused() throws {
        try assertPrefixRefused("../elsewhere-")
        try assertPrefixRefused("sub/")
        try assertPrefixRefused("/tmp/x-")
    }

    func testPrefixWithANulIsRefused() throws {
        try assertPrefixRefused(".a\u{0}b-")
    }

    /// A backslash is a separator to other systems (entry names are judged
    /// the same way), and control characters make a name nobody can type.
    func testPrefixWithABackslashOrControlCharacterIsRefused() throws {
        try assertPrefixRefused(#".a\b-"#)
        try assertPrefixRefused(".a\nb-")
        try assertPrefixRefused(".a\tb-")
        try assertPrefixRefused(".a\u{7F}b-")
        // C1 controls (U+0080 to U+009F) are control characters too.
        for value in UInt32(0x80)...0x9F {
            try assertPrefixRefused(".a\(Character(Unicode.Scalar(value)!))b-")
        }
    }

    /// Which characters a name may hold beyond the checked ones is the
    /// filesystem's decision, met when the directory is created. The error
    /// then names the prefix, and nothing is left behind.
    func testPrefixTheFilesystemRefusesIsNamedInTheError() throws {
        for (prefix, shown) in [(".a\u{FFFF}", ".a\\u{FFFF}"), (".表\u{0378}", ".表\\u{0378}")] {
            let dir = try tempDir()
            // Some filesystems accept any bytes; there is nothing to refuse there.
            let probe = dir.appendingPathComponent("probe" + prefix)
            if mkdir(probe.path, 0o700) == 0 { throw XCTSkip("this filesystem accepts the name") }
            let input = dir.appendingPathComponent("in.docx")
            try samplePackage(at: input)
            XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: dir.appendingPathComponent("o.docx"),
                                                                 force: false, stagingPrefix: prefix) { d, _ in d }) {
                guard case .writeFailed(let detail)? = $0 as? DocxPackageError else { return XCTFail("\($0)") }
                XCTAssertTrue(detail.contains("暫存目錄前綴") && detail.contains(shown), detail)
            }
            XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: dir.path), ["in.docx"])
        }
    }

    /// A failure that is not about the name does not blame the prefix.
    func testMissingOutputFolderDoesNotBlameThePrefix() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        try samplePackage(at: input)
        let output = dir.appendingPathComponent("missing").appendingPathComponent("o.docx")
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                                             stagingPrefix: ".p-") { d, _ in d }) {
            guard case .writeFailed(let detail)? = $0 as? DocxPackageError else { return XCTFail("\($0)") }
            XCTAssertFalse(detail.contains("前綴"), detail)
        }
    }

    /// Only a refused name in an existing folder is about the prefix. The
    /// codes are passed in: which filesystem returns EILSEQ, and when, varies.
    func testOnlyARefusedNameInAnExistingFolderNamesThePrefix() {
        func detail(_ code: Int32, folderExists: Bool) -> String {
            DocxPackage.stagingFailure(code: code, prefix: ".a\u{FFFF}", folderExists: folderExists).description
        }
        XCTAssertTrue(detail(EILSEQ, folderExists: true).contains("前綴 .a\\u{FFFF}"))
        XCTAssertFalse(detail(EILSEQ, folderExists: false).contains("前綴"))
        XCTAssertFalse(detail(EACCES, folderExists: true).contains("前綴"))
    }

    /// Characters that only look like a separator stay inside one name.
    func testLookAlikeSeparatorsStayInOneComponent() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        let name = try stagingNameObserved {
            try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                            stagingPrefix: ".a\u{2215}b\u{FF0F}-") { d, _ in d }
        }
        XCTAssertTrue(try XCTUnwrap(name).hasPrefix(".a\u{2215}b\u{FF0F}-"))
        XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: dir.path).sorted(), ["in.docx", "out.docx"])
    }

    func testOverlongPrefixIsRefused() throws {
        try assertPrefixRefused(String(repeating: "a", count: DocxPackage.maxStagingPrefixBytes + 1))
        // Counted in bytes, not characters: 22 CJK characters are 66 bytes.
        try assertPrefixRefused(String(repeating: "表", count: 22))
    }

    func testLongestAcceptedPrefixStillFitsOnePathComponent() throws {
        let prefix = String(repeating: "a", count: DocxPackage.maxStagingPrefixBytes)
        let name = try DocxPackage.stagingDirectoryName(prefix: prefix)
        XCTAssertLessThanOrEqual(name.utf8.count, 255)
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                        stagingPrefix: prefix) { d, _ in d }
        XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: dir.path).sorted(), ["in.docx", "out.docx"])
    }

    /// The prefix is checked before the output-exists check, so a caller's
    /// mistake is not hidden behind an unrelated refusal.
    func testPrefixIsCheckedBeforeAnythingElse() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("missing.docx")
        let output = dir.appendingPathComponent("out.docx")
        try Data("keep me".utf8).write(to: output)
        // A slash joined by a combining mark is one Character, and still a slash.
        for prefix in ["a/b", "a/\u{0301}"] {
            XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                                                 stagingPrefix: prefix) { d, _ in d }) { error in
                guard case .writeFailed = error as? DocxPackageError else {
                    return XCTFail("expected writeFailed, got \(error)")
                }
            }
        }
        XCTAssertEqual(try Data(contentsOf: output), Data("keep me".utf8))
    }
}
