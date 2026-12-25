import Foundation

extension Character {
    /// Whether this character is XML 1.0 whitespace (the `S` production:
    /// U+0020, U+0009, U+000A, U+000D).
    ///
    /// Checked per Unicode scalar. Swift reads CR LF as a single `Character`,
    /// and that `Character` equals none of `" "`, `"\t"`, `"\n"`, `"\r"`, so a
    /// comparison against those four misses a CRLF line ending (#163, #256,
    /// #257). `Character.isWhitespace` is not a substitute: it also accepts
    /// U+00A0, U+3000 and the other Unicode spaces, which XML treats as
    /// ordinary text.
    var isXMLWhitespace: Bool {
        unicodeScalars.allSatisfy(\.isXMLWhitespace)
    }
}

extension Unicode.Scalar {
    /// Whether this scalar is XML 1.0 whitespace (U+0020, U+0009, U+000A,
    /// U+000D).
    var isXMLWhitespace: Bool {
        switch value {
        case 0x20, 0x09, 0x0A, 0x0D: return true
        default: return false
        }
    }
}
