// MacdocIssue266EntryNameTests.swift — duplicate entry names, control
// characters and the spellings Windows trims to `..` (macdoc#266).

import XCTest
import ZIPFoundation
@testable import DocxForm

final class MacdocIssue266EntryNameTests: XCTestCase {
    private func package(_ names: [String]) throws -> URL {
        let dir = FileManager.default.temporaryDirectory.appendingPathComponent(UUID().uuidString)
        try FileManager.default.createDirectory(at: dir, withIntermediateDirectories: true)
        addTeardownBlock { try? FileManager.default.removeItem(at: dir) }
        let url = dir.appendingPathComponent("in.docx")
        try DocxPackage.write(([DocxPackage.documentPart] + names).enumerated().map {
            DocxPackage.Entry(path: $0.element, data: Data("<a n=\"\($0.offset)\"/>".utf8))
        }, to: url)
        return url
    }

    private func assertRefused(_ names: [String], _ error: DocxPackageError, line: UInt = #line) throws {
        let url = try package(names)
        XCTAssertThrowsError(try DocxPackage.read(from: url), line: line) { XCTAssertEqual($0 as? DocxPackageError, error, line: line) }
        // Also when the command reads none of the entries concerned.
        XCTAssertThrowsError(try DocxPackage.readParts(from: url, paths: [DocxPackage.numberingPart]), line: line)
        let output = url.deletingLastPathComponent().appendingPathComponent("out.docx")
        XCTAssertThrowsError(try DocxPackage.rewriteDocument(input: url, output: output, force: false) { data, _ in data }, line: line)
        XCTAssertFalse(FileManager.default.fileExists(atPath: output.path), line: line)
    }

    func testDuplicateNamesAreRefused() throws {
        try assertRefused([DocxPackage.documentPart], .duplicateEntryName(DocxPackage.documentPart))
        try assertRefused(["word/a.xml", "Word/A.xml"], .duplicateEntryName("Word/A.xml"))
        // Spellings that some consumers take for the same part (#298).
        for name in ["./word/document.xml", "word//document.xml", "word\\document.xml", "word/./Document.xml"] {
            try assertRefused([name], .duplicateEntryName(name))
        }
    }

    func testControlCharactersAreRefused() throws {
        for name in ["a/\u{01}b", "a\u{7F}", "a\nb.xml", "a\u{85}b", "..\u{0}/x", "a/..\u{0}"] {
            try assertRefused([name], .suspiciousEntryName(name))
        }
    }

    func testSegmentsThatTurnIntoDotDotAreRefused() throws {
        for name in ["a/.. /x", "a/.../y", ". ./x", "a\\..  \\x", "a/ ..", "a/. ."] {
            try assertRefused([name], .suspiciousEntryName(name))
        }
    }

    func testOrdinaryNamesArePreserved() throws {
        let names = ["a/./b", "a/.b", "a/b.", "a..b/c", "my file.xml", "a/ /b", "a/b..", "word/Document2.xml",
                     // Canonically equivalent but different bytes: two names.
                     "\u{E9}.xml", "e\u{301}.xml"]
        XCTAssertEqual(try DocxPackage.read(from: try package(names)).dropFirst().map { Array($0.path.utf8) },
                       names.map { Array($0.utf8) })
    }

    func testMessagesShowControlCharactersAsText() {
        for error in [DocxPackageError.suspiciousEntryName("a\u{1B}[2Jb"), .duplicateEntryName("a\u{1B}[2Jb")] {
            XCTAssertFalse(error.description.unicodeScalars.contains("\u{1B}"))
            XCTAssertTrue(error.description.contains("a\\u{001B}[2Jb"), error.description)
        }
    }
}
