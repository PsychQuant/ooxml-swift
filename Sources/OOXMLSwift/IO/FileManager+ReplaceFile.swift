// FileManager+ReplaceFile.swift

import Foundation
#if canImport(Glibc)
import Glibc
#endif

extension FileManager {
    /// Puts the file `item` at `url` in one step, whether or not a file is
    /// there already; an observer sees the old bytes or the new ones.
    ///
    /// On Linux `replaceItemAt` fails when nothing exists at `url`, and when a
    /// file does, it removes that file without putting the new one there
    /// (#289). `rename(2)` does what is meant, for two paths on one volume;
    /// every caller stages its file next to the destination. Like
    /// `replaceItemAt`, it keeps the permissions of the file that was there.
    func replaceFile(at url: URL, with item: URL) throws {
        #if canImport(Glibc)
        func check(_ result: Int32) throws {
            guard result == 0 else { throw POSIXError(POSIXErrorCode(rawValue: errno) ?? .EIO) }
        }
        var existing = stat()
        if stat(url.path, &existing) == 0 { try check(chmod(item.path, existing.st_mode & 0o7777)) }
        try check(rename(item.path, url.path))
        #else
        _ = try replaceItemAt(url, withItemAt: item, backupItemName: nil, options: [])
        #endif
    }
}
