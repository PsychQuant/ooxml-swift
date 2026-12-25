// XMLParser+WholeDocument.swift
// PsychQuant/ooxml-swift#289 — `XMLParser.parse()` that means the same on
// macOS and Linux.

import Foundation

extension XMLParser {
    /// True when the input was one complete, well-formed document.
    ///
    /// `parse()` says that on macOS. On Linux it also returns true in two other
    /// cases: input that ends too early, where the last error is "document end"
    /// (code 5), and input shorter than four bytes, which is not parsed at all
    /// and leaves the line number at 0. Other codes come from warnings and
    /// namespace errors, which `parse()` ignores on macOS too.
    func parseWholeDocument() -> Bool {
        let accepted = parse()
#if canImport(FoundationXML)
        return accepted && lineNumber > 0 && (parserError as NSError?)?.code != 5
#else
        return accepted
#endif
    }
}

extension XMLDocument {
    /// False when `xml` is not well-formed and this initializer would not say
    /// so. On Linux `XMLDocument` repairs the input without a word: the `& ` of
    /// `a & b` is gone from the result. On macOS it throws, so this is true.
    static func reads(_ xml: String) -> Bool {
#if canImport(FoundationXML)
        return XMLParser(data: Data(xml.utf8)).parseWholeDocument()
#else
        return true
#endif
    }
}
