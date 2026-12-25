// LinuxFoundation.swift
// PsychQuant/ooxml-swift#289 — what DocxForm needs on Linux: the XML parser,
// which is a module of its own there, and `renamex_np` with `RENAME_EXCL`.

#if canImport(FoundationXML)
@_exported import FoundationXML
import Glibc

let RENAME_EXCL: UInt32 = 1

/// A rename of a regular file that fails with EEXIST when the destination
/// exists. `renameat2(RENAME_NOREPLACE)` is not visible from Swift, so the
/// file gets its new name first (`link` never replaces one) and loses the old
/// one after. `flags` is always `RENAME_EXCL` here.
func renamex_np(_ from: String, _ to: String, _ flags: UInt32) -> Int32 {
    guard link(from, to) == 0 else { return -1 }
    return unlink(from)
}
#endif
