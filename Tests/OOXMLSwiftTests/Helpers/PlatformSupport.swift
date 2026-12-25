// PlatformSupport.swift
// What the tests need from the system, for macOS and Linux
// (PsychQuant/ooxml-swift#289).

import Foundation
import XCTest
import ZIPFoundation

#if canImport(Darwin)
import Darwin

/// Resident memory of this process in bytes, or nil when the system refuses.
func residentMemory() -> Int? {
    var info = mach_task_basic_info()
    var count = mach_msg_type_number_t(
        MemoryLayout<mach_task_basic_info>.size / MemoryLayout<natural_t>.size)
    let result = withUnsafeMutablePointer(to: &info) {
        $0.withMemoryRebound(to: integer_t.self, capacity: Int(count)) {
            task_info(mach_task_self_, task_flavor_t(MACH_TASK_BASIC_INFO), $0, &count)
        }
    }
    return result == KERN_SUCCESS ? Int(info.resident_size) : nil
}
#else
import Glibc

/// Resident memory of this process in bytes, or nil when the system refuses.
func residentMemory() -> Int? {
    guard let statm = try? String(contentsOfFile: "/proc/self/statm", encoding: .utf8),
          let pages = statm.split(separator: " ").dropFirst().first.flatMap({ Int($0) }) else { return nil }
    return pages * Int(sysconf(Int32(_SC_PAGESIZE)))
}

let CLOCK_UPTIME_RAW = CLOCK_MONOTONIC

func clock_gettime_nsec_np(_ clock: clockid_t) -> UInt64 {
    var time = timespec()
    clock_gettime(clock, &time)
    return UInt64(time.tv_sec) * 1_000_000_000 + UInt64(time.tv_nsec)
}

/// XCTest on Linux has no expected failures. The assertions in `failingBlock`
/// are known to fail, so they are not run there; macOS still checks that they
/// do fail.
func XCTExpectFailure(_ reason: String, strict: Bool = true, failingBlock: () -> Void) {}

enum XCTContext {
    static func runActivity<Result>(named name: String, block: (Any?) throws -> Result) rethrows -> Result {
        try block(nil)
    }
}
#endif

/// Replaces one part of the package at `url`.
func replacePart(_ path: String, with content: String, in url: URL) throws {
    let archive = try Archive(url: url, accessMode: .update)
    if let old = archive[path] { try archive.remove(old) }
    let data = Data(content.utf8)
    try archive.addEntry(with: path, type: .file, uncompressedSize: Int64(data.count),
                         compressionMethod: .deflate) { position, size in
        data.subdata(in: Int(position)..<Int(position) + size)
    }
}
