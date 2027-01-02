import XCTest
@testable import OOXMLSwift

/// PsychQuant/ooxml-swift#207: canonicalization no longer normalizes text
/// that it cannot change. These tests compare it with the conversion as it was
/// before, so a range that is listed wrongly fails.
final class Issue207CanonicalizationFastPathTests: XCTestCase {

    /// The conversion before #207, except that the variant table, which did
    /// not change, is read through the function itself one character at a time.
    private func reference(_ text: String) -> String {
        var result = ""
        for scalar in text.decomposedStringWithCanonicalMapping.unicodeScalars
        where scalar.properties.generalCategory != .nonspacingMark {
            result += AnchorLookupOptions.canonicalizeMathScriptVariants(String(Character(scalar)))
        }
        return result
    }

    private func scalars(_ text: String) -> [UInt32] {
        // `==` on strings ignores decomposition; compare scalars.
        text.unicodeScalars.map(\.value)
    }

    func testEveryScalarIsConvertedAsBefore() {
        var wrong: [String] = []
        // Every range that holds marks or decomposable characters.
        let values = [UInt32(0)...0x1FFFF, 0x2F800...0x2FA1F, 0xE0000...0xE01FF].joined()
        for value in values {
            guard let scalar = UnicodeScalar(value) else { continue }
            let text = String(Character(scalar))
            if scalars(AnchorLookupOptions.canonicalizeMathScriptVariants(text)) != scalars(reference(text)) {
                wrong.append(String(value, radix: 16))
            }
        }
        XCTAssertEqual(wrong, [])
    }

    func testMixedTextIsConvertedAsBefore() {
        let texts = [
            "", "plain", "拒絕 H₀，x² 與 α̇ 都在", "ế o\u{302}\u{301} ŷ X\u{304}\u{323}", "が ｶﾞ 한글", "café\u{2009}–ᴴᵦ",
            "\u{304}leading mark", "ΆΩ ϊ", "😀₁👨‍👩‍👧²", "line\nbreak\t³",
        ]
        for text in texts {
            XCTAssertEqual(
                scalars(AnchorLookupOptions.canonicalizeMathScriptVariants(text)), scalars(reference(text)), text)
            let once = AnchorLookupOptions.canonicalizeMathScriptVariants(text)
            XCTAssertEqual(scalars(AnchorLookupOptions.canonicalizeMathScriptVariants(once)), scalars(once), text)
        }
    }

    func testMathVariantsAreStillConverted() {
        let pairs = [
            ("H₀", "H0"), ("x²", "x2"), ("x¹y³", "x1y3"), ("X\u{304}", "X"), ("ŷ", "y"),
            ("xᵦ", "xβ"), ("α\u{307}", "α"), ("假設 H₀ 成立", "假設 H0 成立"), ("café", "cafe"),
        ]
        for (source, expected) in pairs {
            XCTAssertEqual(AnchorLookupOptions.canonicalizeMathScriptVariants(source), expected)
        }
    }

    func testLookupIsTheSameInBothDirections() {
        let options = AnchorLookupOptions(mathScriptInsensitive: true)
        XCTAssertTrue(options.contains("H0", in: "拒絕 H₀"))
        XCTAssertTrue(options.contains("H₀", in: "拒絕 H0"))
        XCTAssertTrue(options.contains("一般文字", in: "這是一般文字。"))
        XCTAssertFalse(options.contains("H₁", in: "拒絕 H0"))
        XCTAssertFalse(options.contains("不在", in: "這是一般文字。"))
    }
}
