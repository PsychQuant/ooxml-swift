import XCTest
import Foundation
import ZIPFoundation
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#130 — bounds on what a package may expand to, and
/// PsychQuant/ooxml-swift#157 — the bound must apply WHILE extraction runs,
/// not only afterwards.
///
/// Two axes, and the original report's own numbers belong to different ones:
/// a ~3000:1 amplification is disk, a 1.7 GB RSS is memory (one expanded part
/// read into `Data` before parsing). Both are bounded here, and each is
/// refused on its own evidence — declared sizes before extraction, actual
/// sizes during and after it.
final class Issue130SizeLimitsTests: XCTestCase {

    /// Limits are passed to each call, never installed process-wide: a shared
    /// mutable policy would let one test's override leak into another's
    /// extraction.
    private func limits(entry: Int64 = 256 << 20, total: Int64 = 512 << 20,
                        ratio: Double = 500, part: Int64 = 256 << 20,
                        count: Int = 50_000) -> ZipHelper.Limits {
        ZipHelper.Limits(maximumEntryBytes: entry, maximumTotalBytes: total,
                         maximumCompressionRatio: ratio, maximumPartBytes: part,
                         maximumEntryCount: count)
    }

    /// A package whose entries are honestly declared and huge.
    private func bomb(entryBytes: Int, entries: Int = 1) throws -> Data {
        let archive = try Archive(accessMode: .create)
        let payload = Data(repeating: 0x41, count: entryBytes)          // compresses to almost nothing
        try archive.addEntry(with: "word/document.xml", type: .file, uncompressedSize: Int64(payload.count),
                             compressionMethod: .deflate,
                             provider: { pos, size in payload.subdata(in: Int(pos)..<Int(pos) + size) })
        for i in 1..<entries {
            try archive.addEntry(with: "word/media/blob\(i).bin", type: .file, uncompressedSize: Int64(payload.count),
                                 compressionMethod: .deflate,
                                 provider: { pos, size in payload.subdata(in: Int(pos)..<Int(pos) + size) })
        }
        return archive.data ?? Data()
    }

    private func cleanupNamespace(_ ns: String) {
        try? FileManager.default.removeItem(at: FileManager.default.temporaryDirectory.appendingPathComponent(ns))
    }

    func testAnEntryOverTheLimitIsRefusedBeforeAnythingIsWritten() throws {
        let l = limits(entry: 1 << 20, ratio: .infinity)                // the per-entry size is what is under test here
        let data = try bomb(entryBytes: 4 << 20)                        // 4 MB, honestly declared
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns, limits: l)) { error in
            let message = String(describing: error)
            XCTAssertTrue(message.contains("over the"), message)
            XCTAssertTrue(message.contains("limit"), message)
            XCTAssertTrue(message.contains("document.xml"), "the entry is named: \(message)")
        }
        // Refused from the declaration alone: nothing was extracted, so the
        // namespace holds nothing to clean up.
        let dir = FileManager.default.temporaryDirectory.appendingPathComponent(ns)
        let entries = (try? FileManager.default.contentsOfDirectory(atPath: dir.path))?.count ?? 0
        XCTAssertEqual(entries, 0, "no extraction directory is created for a refused package")
    }

    func testTheTotalIsBoundedEvenWhenEveryEntryFits() throws {
        let l = limits(entry: 4 << 20, total: 6 << 20, ratio: .infinity) // the total is what is under test here
        let data = try bomb(entryBytes: 2 << 20, entries: 6)            // 6 x 2 MB = 12 MB total, each entry legal
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns, limits: l)) { error in
            XCTAssertTrue(String(describing: error).contains("in total"), String(describing: error))
        }
    }

    func testAnExtremeCompressionRatioIsRefused() throws {
        let l = limits(entry: 64 << 20, total: 64 << 20, ratio: 50)     // real corpus p99.9 is well under 50x
        let data = try bomb(entryBytes: 8 << 20)                        // a run of one byte: ratio far over 50x
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns, limits: l)) { error in
            XCTAssertTrue(String(describing: error).contains("expands"), String(describing: error))
        }
    }

    func testALegitimateDocumentIsNotRefusedByTheDefaults() throws {
        // The defaults must sit comfortably above real corpus measurements:
        // largest observed entry 17.5 MB, largest package 26.4 MB, highest
        // ratio 117.8x — a package at that upper edge must still open.
        let d = ZipHelper.Limits()
        XCTAssertGreaterThan(d.maximumEntryBytes, Int64(18 << 20), "17.5 MB was a real entry")
        XCTAssertGreaterThan(d.maximumTotalBytes, Int64(27 << 20), "26.4 MB was a real package")
        XCTAssertGreaterThan(d.maximumCompressionRatio, 118, "117.8x was a real ratio")
        let archive = try Archive(accessMode: .create)
        let body = Data("<?xml version=\"1.0\"?><w:document xmlns:w=\"x\"><w:body/></w:document>".utf8)
        try archive.addEntry(with: "word/document.xml", type: .file, uncompressedSize: Int64(body.count),
                             provider: { pos, size in body.subdata(in: Int(pos)..<Int(pos) + size) })
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        let out = try ZipHelper.unzip(data: archive.data ?? Data(), namespace: ns)
        ZipHelper.cleanup(out)
    }

    /// R2 (PsychQuant/ooxml-swift#130 MEDIUM-1): a single large, but honest
    /// and legitimate, embedded image — e.g. one unoptimized 300-DPI A4
    /// bitmap scan (~26 MB) with headroom for something several times
    /// larger — must open under the DEFAULTS. Round-1's 256 MB per-entry
    /// default already covered this specific case; this pins the R2-raised
    /// 512 MB value so a future edit that lowers it again is a deliberate
    /// decision, not silent regression. Uses incompressible-enough content
    /// (a short repeating, non-trivial pattern) so DEFLATE cannot collapse
    /// it into a tiny stream and trip the ratio check instead of exercising
    /// the entry-size default.
    func testALargeSingleImageIsNotRefusedByTheDefaults() throws {
        let d = ZipHelper.Limits()
        XCTAssertGreaterThanOrEqual(d.maximumEntryBytes, Int64(300) << 20, "the R2-raised default must actually cover a single large scanned image")
        let archive = try Archive(accessMode: .create)
        // `.none` (STORED): compressed size == uncompressed size by
        // construction, so the ratio check (1.0x) is a non-issue regardless
        // of content — this is what actually keeps the test fast (no DEFLATE
        // over 300 MB) rather than needing genuinely incompressible content.
        let payload = Data(repeating: 0x41, count: 300 << 20)
        try archive.addEntry(with: "word/media/image1.png", type: .file, uncompressedSize: Int64(payload.count),
                             compressionMethod: .none,
                             provider: { pos, size in payload.subdata(in: Int(pos)..<Int(pos) + size) })
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        let out = try ZipHelper.unzip(data: try XCTUnwrap(archive.data), namespace: ns)
        ZipHelper.cleanup(out)
    }

    func testAPartTooLargeToHoldIsRefusedBeforeItIsRead() throws {
        // The memory axis. The file is written directly, so the extraction
        // limits are not what refuses it — `readPart` is.
        let small = limits(part: 1 << 20)
        let root = FileManager.default.temporaryDirectory.appendingPathComponent("i130-part-\(UUID().uuidString)")
        defer { ZipHelper.removeTreeForcibly(root) }
        try FileManager.default.createDirectory(at: root.appendingPathComponent("word"), withIntermediateDirectories: true)
        let part = root.appendingPathComponent("word/document.xml")
        try Data(repeating: 0x41, count: 4 << 20).write(to: part)
        XCTAssertThrowsError(try ZipHelper.readPart(at: part, describedAs: "word/document.xml", limits: small)) { error in
            let message = String(describing: error)
            XCTAssertTrue(message.contains("limit for a single part"), message)
            // The part NAME legitimately contains "/" — what must not appear is
            // the extraction path it happens to live at.
            XCTAssertTrue(message.contains("word/document.xml"), message)
            XCTAssertFalse(message.contains(root.lastPathComponent), "no temporary path in the message: \(message)")
            XCTAssertFalse(message.contains("/var/"), message)
        }
        // Under the limit it reads normally.
        XCTAssertEqual(try ZipHelper.readPart(at: part, describedAs: "word/document.xml",
                                              limits: limits(part: 64 << 20)).count, 4 << 20)
    }

    func testTooManyEntriesIsRefusedBeforeAnythingIsWritten() throws {
        let l = limits(count: 5)
        let data = try bomb(entryBytes: 16, entries: 8)                 // 8 tiny entries, over the count of 5
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns, limits: l)) { error in
            XCTAssertTrue(String(describing: error).contains("entries"), String(describing: error))
        }
    }

    // MARK: - A central directory that lies

    /// Build a package, then rewrite its central directory to declare
    /// `uncompressedSize` for the one entry. The archive's real bytes are
    /// untouched; only the declaration changes.
    private func packageDeclaring(_ declared: UInt64, actualBytes: Int, stored: Bool = false) throws -> Data {
        let archive = try Archive(accessMode: .create)
        let payload = Data(repeating: 0x41, count: actualBytes)
        try archive.addEntry(with: "word/document.xml", type: .file, uncompressedSize: Int64(payload.count),
                             compressionMethod: stored ? .none : .deflate,
                             provider: { pos, size in payload.subdata(in: Int(pos)..<Int(pos) + size) })
        var raw = [UInt8](archive.data ?? Data())

        // Central directory header: usize is 4 bytes at +24, name length at +28,
        // extra length at +30, the extra field itself after the name.
        guard let i = raw.firstRange(of: Array("PK\u{01}\u{02}".utf8)) else {
            XCTFail("no central directory"); return Data()
        }
        let base = i.lowerBound
        func u16(_ at: Int) -> Int { Int(raw[at]) | Int(raw[at + 1]) << 8 }
        let nameLen = u16(base + 28), extraLen = u16(base + 30)

        if declared <= UInt64(UInt32.max) {
            for k in 0..<4 { raw[base + 24 + k] = UInt8((declared >> (8 * UInt64(k))) & 0xFF) }
            return Data(raw)
        }
        // Over 32 bits: signal ZIP64 in the 32-bit field and carry the real
        // value in a ZIP64 extended-information extra field (header 0x0001).
        for k in 0..<4 { raw[base + 24 + k] = 0xFF }
        var extra: [UInt8] = [0x01, 0x00, 0x08, 0x00]
        for k in 0..<8 { extra.append(UInt8((declared >> (8 * UInt64(k))) & 0xFF)) }
        raw.insert(contentsOf: extra, at: base + 46 + nameLen + extraLen)
        let newExtra = extraLen + extra.count
        raw[base + 30] = UInt8(newExtra & 0xFF); raw[base + 31] = UInt8((newExtra >> 8) & 0xFF)
        if let e = raw.firstRange(of: Array("PK\u{05}\u{06}".utf8), in: base..<raw.count) {
            let at = e.lowerBound + 12
            let size = Int(raw[at]) | Int(raw[at+1]) << 8 | Int(raw[at+2]) << 16 | Int(raw[at+3]) << 24
            let grown = size + extra.count
            for k in 0..<4 { raw[at + k] = UInt8((grown >> (8 * k)) & 0xFF) }
        }
        return Data(raw)
    }

    /// A declaration above `Int64.max` must be REFUSED, not trap.
    ///
    /// `Int64(entry.uncompressedSize)` on the UInt64 the central directory
    /// declares would crash the process — "Not enough bits to represent the
    /// passed value" — on a package whose ZIP64 header declares
    /// `UInt64.max`; `Int64(clamping:)` lands it in the refusal instead.
    func testADeclarationAboveInt64MaxIsRefusedRatherThanTrapping() throws {
        let data = try packageDeclaring(UInt64.max, actualBytes: 32)
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns, limits: limits())) { error in
            XCTAssertTrue(String(describing: error).contains("over the"), String(describing: error))
        }
    }

    /// The same size fields when no limit catches them (PR #154). ZIPFoundation
    /// converts both to `Int64` without a check and traps, so a small forged
    /// package ended the process: a forged compressed size under the default
    /// limits, a forged uncompressed size when the caller asks for no limit.
    func testASizeThatDoesNotFitInInt64IsRefusedWhateverTheLimits() throws {
        func refusal(_ data: Data, _ limits: ZipHelper.Limits) {
            let ns = "i130-\(UUID().uuidString)"
            defer { cleanupNamespace(ns) }
            XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns, limits: limits)) { error in
                XCTAssertTrue(String(describing: error).contains("larger than this library can represent"),
                              String(describing: error))
            }
        }
        refusal(try packageDeclaringCompressedSize(.max, uncompressed: 64), ZipHelper.defaultLimits)
        let unlimited = limits(entry: .max, total: .max, ratio: .infinity)
        refusal(try packageDeclaring(.max, actualBytes: 32), unlimited)
        refusal(try packageDeclaring(.max, actualBytes: 32, stored: true), unlimited)
    }

    /// A package whose ZIP64 record declares an honest uncompressed size and a
    /// forged compressed one.
    private func packageDeclaringCompressedSize(_ compressed: UInt64, uncompressed: UInt64) throws -> Data {
        let archive = try Archive(accessMode: .create)
        let payload = Data(repeating: 0x41, count: 64)
        try archive.addEntry(with: "word/document.xml", type: .file, uncompressedSize: Int64(payload.count),
                             compressionMethod: .deflate,
                             provider: { pos, size in payload.subdata(in: Int(pos)..<Int(pos) + size) })
        var raw = [UInt8](archive.data ?? Data())
        guard let r = raw.firstRange(of: Array("PK\u{01}\u{02}".utf8)) else { XCTFail("no central directory"); return Data() }
        let base = r.lowerBound
        func u16(_ at: Int) -> Int { Int(raw[at]) | Int(raw[at + 1]) << 8 }
        let nameLen = u16(base + 28), extraLen = u16(base + 30)
        for k in 0..<4 { raw[base + 20 + k] = 0xFF }        // csize → ZIP64
        for k in 0..<4 { raw[base + 24 + k] = 0xFF }        // usize → ZIP64
        var extra: [UInt8] = [0x01, 0x00, 0x10, 0x00]       // header 0x0001, 16 bytes
        for k in 0..<8 { extra.append(UInt8((uncompressed >> (8 * UInt64(k))) & 0xFF)) }
        for k in 0..<8 { extra.append(UInt8((compressed   >> (8 * UInt64(k))) & 0xFF)) }
        raw.insert(contentsOf: extra, at: base + 46 + nameLen + extraLen)
        let ne = extraLen + extra.count
        raw[base + 30] = UInt8(ne & 0xFF); raw[base + 31] = UInt8((ne >> 8) & 0xFF)
        if let e = raw.firstRange(of: Array("PK\u{05}\u{06}".utf8), in: base..<raw.count) {
            let at = e.lowerBound + 12
            let size = Int(raw[at]) | Int(raw[at+1]) << 8 | Int(raw[at+2]) << 16 | Int(raw[at+3]) << 24
            let grown = size + extra.count
            for k in 0..<4 { raw[at + k] = UInt8((grown >> (8 * k)) & 0xFF) }
        }
        return Data(raw)
    }

    /// An archive that UNDERSTATES its entry is caught by measuring the tree,
    /// not by trusting the declaration.
    func testAnArchiveThatUnderstatesItsEntryIsStillRefused() throws {
        let data = try packageDeclaring(1024, actualBytes: 4 << 20)      // declares 1 KB, writes 4 MB
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        let l = limits(entry: 2 << 20, total: 2 << 20, ratio: .infinity) // the declaration passes these; the reality does not
        XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns, limits: l)) { error in
            let m = String(describing: error)
            XCTAssertTrue(m.contains("while being extracted") || m.contains("on disk") || m.contains("over the"),
                          "refused on what it actually wrote, not on its declaration: \(m)")
        }
    }

    // MARK: - The limits reach the callers, not just ZipHelper

    /// Driving a limit through `DocxReader.read`.
    func testDocxReaderRefusesAPackageOverItsLimits() throws {
        let data = try bomb(entryBytes: 4 << 20)
        let file = FileManager.default.temporaryDirectory.appendingPathComponent("i130-\(UUID().uuidString).docx")
        try data.write(to: file)
        defer { try? FileManager.default.removeItem(at: file) }
        XCTAssertThrowsError(try DocxReader.read(from: file, limits: limits(entry: 1 << 20, ratio: .infinity))) { error in
            XCTAssertTrue(String(describing: error).contains("over the"), String(describing: error))
        }
    }

    /// The same through `PackageInspector`, whose extraction is a second,
    /// independent call site.
    func testPackageInspectorRefusesAPackageOverItsLimits() throws {
        let data = try bomb(entryBytes: 4 << 20)
        XCTAssertThrowsError(try PackageInspector.imageConsistencyReport(of: data,
                                                                        limits: limits(entry: 1 << 20, ratio: .infinity))) { error in
            XCTAssertTrue(String(describing: error).contains("could not be extracted") || String(describing: error).contains("over the"),
                          String(describing: error))
        }
    }

    /// The DEFAULT values bind.
    ///
    /// R2 (PsychQuant/ooxml-swift#130 MEDIUM-1): `maximumEntryBytes` /
    /// `maximumTotalBytes` were raised (512 MB / 4096 MB) to give real
    /// headroom to a legitimate large document (a report with ~200 embedded
    /// 300-DPI scans) — see the corpus-and-estimate reasoning on `Limits`'
    /// doc comment. What actually still binds by default, regardless of
    /// those two, is the RATIO axis: a run of one repeated byte compresses
    /// far past 500x under DEFLATE no matter how large real documents get,
    /// because real documents don't look like that. This is a stronger test
    /// of "the defaults actually bind" than the previous version (which
    /// tripped the total-bytes axis with an honestly-declared bomb) —
    /// amplification, not raw size, is what #130's original 3000:1 PoC was.
    func testTheDefaultsThemselvesRefuseAnAmplifiedPackage() throws {
        let d = ZipHelper.defaultLimits
        XCTAssertLessThan(d.maximumEntryBytes, Int64(1) << 40, "a default must actually bind")
        XCTAssertLessThan(d.maximumCompressionRatio, 100_000)
        // 8 MB of one repeated byte: honestly declared, but DEFLATE collapses
        // it to a small fraction of that — well past the default 500x ratio.
        let data = try bomb(entryBytes: 8 << 20)
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns)) { error in
            XCTAssertTrue(String(describing: error).contains("expands"), String(describing: error))
        }
    }

    /// The size axis (not just the ratio axis) still binds by default too.
    ///
    /// Declares 10 entries at ~420 MB each (under the 512 MB per-entry
    /// default, summing to ~4102 MB — over the 4096 MB total default) by
    /// patching each entry's OWN central-directory record, the same
    /// technique `packageDeclaring`/`testATotalThatOverflowsIsRefusedRatherThanTrapping`
    /// use — real content per entry is a few bytes, so this is cheap to
    /// build and run despite describing a multi-GB package.
    func testTheDefaultTotalStillBindsForAnHonestlyDeclaredMultiGigabytePackage() throws {
        let entryCount = 10
        let perEntryDeclaredUncompressed: UInt64 = 420 * 1024 * 1024   // under the 512 MB per-entry default
        let perEntryDeclaredCompressed: UInt64 = perEntryDeclaredUncompressed / 450   // keeps the ratio under the 500x default, so the RATIO check (checked after the total check, per entry) does not fire first
        let archive = try Archive(accessMode: .create)
        let tiny = Data([0x41])
        for i in 0..<entryCount {
            try archive.addEntry(with: "word/media/blob\(i).bin", type: .file, uncompressedSize: Int64(tiny.count),
                                 compressionMethod: .deflate,
                                 provider: { pos, size in tiny.subdata(in: Int(pos)..<Int(pos) + size) })
        }
        // Patch every entry's OWN central-directory record: compressed size at
        // +20, uncompressed size at +24 (never reached — the pre-scan throws
        // before any extraction attempts to read the real, tiny local data).
        var raw = [UInt8](archive.data ?? Data())
        var idx = 0, patched = 0
        while let r = raw[idx...].firstRange(of: Array("PK\u{01}\u{02}".utf8)) {
            let base = r.lowerBound
            let nameLen = Int(raw[base+28]) | Int(raw[base+29]) << 8
            let extraLen = Int(raw[base+30]) | Int(raw[base+31]) << 8
            for k in 0..<4 { raw[base + 20 + k] = UInt8((perEntryDeclaredCompressed >> (8 * UInt64(k))) & 0xFF) }
            for k in 0..<4 { raw[base + 24 + k] = UInt8((perEntryDeclaredUncompressed >> (8 * UInt64(k))) & 0xFF) }
            idx = base + 46 + nameLen + extraLen
            patched += 1
        }
        XCTAssertEqual(patched, entryCount, "every entry must carry the forged declaration")
        let ns = "i130-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        XCTAssertThrowsError(try ZipHelper.unzip(data: Data(raw), namespace: ns)) { error in
            let m = String(describing: error)
            XCTAssertTrue(m.contains("in total"), "must be refused on the TOTAL, not the ratio (which stays under 500x by construction) or the per-entry size (420 MB < 512 MB): \(m)")
        }
    }

    /// Two declarations of `Int64.max - 1` under limits expressed as `.max`.
    ///
    /// `declaredTotal += declared` would TRAP here — Swift traps on integer
    /// overflow, and `.max` is the only way `Limits` offers to say "no
    /// limit". An overflow is "over the limit", so it must be refused, not
    /// crashed on.
    func testATotalThatOverflowsIsRefusedRatherThanTrapping() throws {
        let arch = try Archive(accessMode: .create)
        let payload = Data(repeating: 0x41, count: 64)
        for n in ["word/document.xml", "word/media/a.bin"] {
            try arch.addEntry(with: n, type: .file, uncompressedSize: Int64(payload.count),
                              compressionMethod: .deflate,
                              provider: { pos, size in payload.subdata(in: Int(pos)..<Int(pos)+size) })
        }
        var raw = [UInt8](arch.data ?? Data())
        // patch both central-directory records to declare Int64.max - 1
        var idx = 0, patched = 0
        while let r = raw[idx...].firstRange(of: Array("PK\u{01}\u{02}".utf8)) {
            let base = r.lowerBound
            let v = UInt64(bitPattern: Int64.max - 1)
            let nameLen = Int(raw[base+28]) | Int(raw[base+29]) << 8
            let extraLen = Int(raw[base+30]) | Int(raw[base+31]) << 8
            for k in 0..<4 { raw[base + 24 + k] = 0xFF }
            var extra: [UInt8] = [0x01, 0x00, 0x08, 0x00]
            for k in 0..<8 { extra.append(UInt8((v >> (8 * UInt64(k))) & 0xFF)) }
            raw.insert(contentsOf: extra, at: base + 46 + nameLen + extraLen)
            let ne = extraLen + extra.count
            raw[base+30] = UInt8(ne & 0xFF); raw[base+31] = UInt8((ne >> 8) & 0xFF)
            idx = base + 46 + nameLen + ne
            patched += 1
            if patched >= 2 { break }
        }
        let unlimited = ZipHelper.Limits(maximumEntryBytes: .max, maximumTotalBytes: .max,
                                         maximumCompressionRatio: .infinity, maximumPartBytes: .max)
        let ns = "f5-\(UUID().uuidString)"
        defer { cleanupNamespace(ns) }
        XCTAssertEqual(patched, 2, "both entries must carry the forged declaration")
        XCTAssertThrowsError(try ZipHelper.unzip(data: Data(raw), namespace: ns, limits: unlimited)) { error in
            XCTAssertTrue(String(describing: error).contains("in total"), String(describing: error))
        }
    }

    // MARK: - Bounded while extracting, not only afterwards (#157)

    /// An archive that UNDERSTATES its entry is stopped DURING extraction, and
    /// what reaches disk is bounded by the limit plus one chunk — not by the
    /// entry's real size. The post-extraction walk alone could only refuse
    /// this after the whole 8 MB had already landed.
    func testAnUnderstatingArchiveIsStoppedWhileItIsBeingWritten() throws {
        let data = try packageDeclaring(1024, actualBytes: 8 << 20)   // declares 1 KB, writes 8 MB
        let ns = "i130-\(UUID().uuidString)"
        let dir = FileManager.default.temporaryDirectory.appendingPathComponent(ns)
        defer { ZipHelper.removeTreeForcibly(dir) }

        let l = limits(entry: 64 << 20, total: 1 << 20, ratio: .infinity)   // 1 MB total
        XCTAssertThrowsError(try ZipHelper.unzip(data: data, namespace: ns, limits: l)) { error in
            let m = String(describing: error)
            XCTAssertTrue(m.contains("while being extracted"), "the refusal names the real cause: \(m)")
        }
    }

    /// The interception rides on ZIPFoundation calling
    /// `addChild(_:withPendingUnitCount:)` to attach its per-entry progress.
    /// Foundation has another way to attach a child that does NOT call it; if
    /// a future version switches, nothing is captured, the total stays zero,
    /// and the bound vanishes with no error. This makes that an obvious test
    /// failure rather than a silent loss of the limit.
    func testTheExtractionBudgetActuallySeesTheEntries() throws {
        let archive = try Archive(accessMode: .create)
        let body = Data("<?xml version=\"1.0\"?><w:document xmlns:w=\"x\"><w:body/></w:document>".utf8)
        let names = ["word/document.xml", "word/styles.xml", "word/settings.xml"]
        for n in names {
            try archive.addEntry(with: n, type: .file, uncompressedSize: Int64(body.count),
                                 provider: { pos, size in body.subdata(in: Int(pos)..<Int(pos) + size) })
        }
        let budget = ExtractionBudget(limit: .max)
        let src = FileManager.default.temporaryDirectory.appendingPathComponent("i130-\(UUID().uuidString).zip")
        let dst = FileManager.default.temporaryDirectory.appendingPathComponent("i130-\(UUID().uuidString)")
        try (archive.data ?? Data()).write(to: src)
        try FileManager.default.createDirectory(at: dst, withIntermediateDirectories: true)
        defer { try? FileManager.default.removeItem(at: src); ZipHelper.removeTreeForcibly(dst) }

        try FileManager.default.unzipItem(at: src, to: dst, progress: budget)
        XCTAssertEqual(budget.capturedChildren, names.count,
                       "every file entry must be observed, or the byte budget is not actually counting")
    }
}
