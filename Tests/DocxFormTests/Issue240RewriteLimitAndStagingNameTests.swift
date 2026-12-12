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

    /// Callers that name no limit get what they got before.
    func testDefaultsAreTheReadDefaults() throws {
        let dir = try tempDir()
        let input = dir.appendingPathComponent("in.docx")
        let output = dir.appendingPathComponent("out.docx")
        try samplePackage(at: input)
        try DocxPackage.rewriteDocument(input: input, output: output, force: false) { d, _ in d }
        XCTAssertEqual(try DocxPackage.read(from: output).map(\.path), try DocxPackage.read(from: input).map(\.path))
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
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: input, output: output, force: false,
                                                             stagingPrefix: "a/b") { d, _ in d }) { error in
            guard case .writeFailed = error as? DocxPackageError else {
                return XCTFail("expected writeFailed, got \(error)")
            }
        }
        XCTAssertEqual(try Data(contentsOf: output), Data("keep me".utf8))
    }
}
