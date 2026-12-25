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
    /// every caller stages its file next to the destination.
    func replaceFile(at url: URL, with item: URL) throws {
        #if canImport(Glibc)
        guard rename(item.path, url.path) == 0 else {
            throw POSIXError(POSIXErrorCode(rawValue: errno) ?? .EIO)
        }
        #else
        _ = try replaceItemAt(url, withItemAt: item, backupItemName: nil, options: [])
        #endif
    }
}
