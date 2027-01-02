import Foundation

// MARK: - OMMLParser (v0.10.0)
//
// Read-side inverse of `MathComponent.toOMML()`. Given an `<m:oMath>` XML
// string (optionally wrapped in `<m:oMathPara>`), returns a tree of
// `MathComponent` values matching the concrete structs.
//
// Implementation: balanced-brace tag splitter over the top-level children,
// dispatching each `<m:tag>` by name. Nested content inside each recognized
// tag is re-parsed recursively. Unrecognized tags preserved via `UnknownMath`.

//
// Every search is `.literal`: a combining mark right after a quote or `>`, as in
// the `m:val` of an accent, is one character with it to any other
// search, which then finds nothing (#299).

public enum OMMLParser {

    /// Parse an OOXML math XML string into a tree of `MathComponent` values.
    /// Strips `<m:oMath>` and `<m:oMathPara>` wrappers if present.
    public static func parse(xml: String) -> [MathComponent] {
        var input = xml.trimmingCharacters(in: .whitespacesAndNewlines)
        input = stripWrapper(input, tag: "m:oMathPara") ?? input
        input = stripWrapper(input, tag: "m:oMath") ?? input
        return parseChildren(input)
    }

    private static func stripWrapper(_ xml: String, tag: String) -> String? {
        let openPattern = "<\(tag)"
        let closePattern = "</\(tag)>"
        guard let openRange = xml.range(of: openPattern, options: .literal),
              openRange.lowerBound == xml.startIndex,
              let openTagEnd = xml.range(of: ">", options: .literal, range: openRange.upperBound..<xml.endIndex),
              let closeRange = xml.range(of: closePattern, options: [.literal, .backwards]) else {
            return nil
        }
        let inner = xml[openTagEnd.upperBound..<closeRange.lowerBound]
        return String(inner)
    }

    private static func parseChildren(_ xml: String) -> [MathComponent] {
        var results: [MathComponent] = []
        var remaining = xml[...]
        while let open = remaining.range(of: "<m:", options: .literal) {
            remaining = remaining[open.lowerBound...]
            guard let (block, rest) = extractBlock(remaining) else { break }
            if let component = parseBlock(String(block)) {
                results.append(component)
            }
            remaining = rest
        }
        return results
    }

    private static func extractBlock(_ xml: Substring) -> (Substring, Substring)? {
        let afterOpenBracket = xml.index(xml.startIndex, offsetBy: 1)
        let afterPrefix = xml.index(afterOpenBracket, offsetBy: 2)
        var cursor = afterPrefix
        while cursor < xml.endIndex {
            let c = xml[cursor]
            if c == " " || c == ">" || c == "/" { break }
            cursor = xml.index(after: cursor)
        }
        let tagName = String(xml[afterPrefix..<cursor])

        guard let tagCloseIdx = xml.range(of: ">", options: .literal, range: cursor..<xml.endIndex) else {
            return nil
        }
        let beforeCloseIdx = xml.index(before: tagCloseIdx.lowerBound)
        if beforeCloseIdx >= cursor && xml[beforeCloseIdx] == "/" {
            let afterClose = xml.index(after: tagCloseIdx.lowerBound)
            return (xml[xml.startIndex..<afterClose], xml[afterClose...])
        }

        let closePattern = "</m:\(tagName)>"
        var depth = 1
        var searchStart = tagCloseIdx.upperBound
        while searchStart < xml.endIndex {
            guard let nextClose = xml.range(of: closePattern, options: .literal, range: searchStart..<xml.endIndex) else {
                return nil
            }
            // Count exact-tag opens between searchStart and nextClose. Avoid
            // prefix false matches (e.g., "<m:r" matching "<m:rPr") by requiring
            // a word boundary character after the tag name.
            let depthAdd = countExactOpens(in: xml, tagName: tagName, range: searchStart..<nextClose.lowerBound)
            depth += depthAdd
            depth -= 1
            if depth == 0 {
                let blockEnd = nextClose.upperBound
                return (xml[xml.startIndex..<blockEnd], xml[blockEnd...])
            }
            searchStart = nextClose.upperBound
        }
        return nil
    }

    /// Count opens of `<m:tagName>` or `<m:tagName ` in range. Rejects prefix
    /// matches like `<m:rPr` when looking for `<m:r`, and self-closing
    /// `<m:tagName/>`, which has no close tag to pair with (#220).
    private static func countExactOpens(in xml: Substring, tagName: String, range: Range<Substring.Index>) -> Int {
        let openPattern = "<m:\(tagName)"
        var count = 0
        var cursor = range.lowerBound
        while cursor < range.upperBound,
              let found = xml.range(of: openPattern, options: .literal, range: cursor..<range.upperBound) {
            let afterIdx = found.upperBound
            if afterIdx < xml.endIndex {
                let c = xml[afterIdx]
                if c == " " || c == ">" || c == "/",
                   let tagEnd = xml.range(of: ">", range: afterIdx..<xml.endIndex),
                   xml[xml.index(before: tagEnd.lowerBound)] != "/" {
                    count += 1
                }
            }
            cursor = afterIdx
        }
        return count
    }

    private static func parseBlock(_ block: String) -> MathComponent? {
        guard block.hasPrefix("<m:") else { return nil }
        let afterPrefix = block.index(block.startIndex, offsetBy: 3)
        var cursor = afterPrefix
        while cursor < block.endIndex {
            let c = block[cursor]
            if c == " " || c == ">" || c == "/" { break }
            cursor = block.index(after: cursor)
        }
        let tagName = String(block[afterPrefix..<cursor])

        switch tagName {
        case "r":
            return parseMathRun(block)
        case "f":
            return parseMathFraction(block)
        case "sSub", "sSup", "sSubSup":
            return parseMathSubSuperScript(block, kind: tagName)
        case "rad":
            return parseMathRadical(block)
        case "nary":
            return parseMathNary(block)
        case "acc":
            return parseMathAccent(block)
        default:
            return UnknownMath(rawXML: block)
        }
    }

    private static func parseMathRun(_ block: String) -> MathRun {
        let text = Self.text(in: block)

        var style: MathStyle?
        if let styRange = block.range(of: #"<m:sty m:val=""#, options: .literal) {
            let afterVal = block[styRange.upperBound...]
            if let quoteEnd = afterVal.firstIndex(of: "\"") {
                let styVal = String(afterVal[..<quoteEnd])
                style = MathStyle(rawValue: styVal)
            }
        }

        return MathRun(text: text, style: style)
    }

    private static func parseMathFraction(_ block: String) -> MathFraction {
        let numXML = extractInner(block, childTag: "m:num") ?? ""
        let denXML = extractInner(block, childTag: "m:den") ?? ""
        return MathFraction(
            numerator: parseChildren(numXML),
            denominator: parseChildren(denXML)
        )
    }

    private static func parseMathSubSuperScript(_ block: String, kind: String) -> MathSubSuperScript {
        let baseXML = extractInner(block, childTag: "m:e") ?? ""
        let subXML = (kind == "sSub" || kind == "sSubSup") ? extractInner(block, childTag: "m:sub") : nil
        let supXML = (kind == "sSup" || kind == "sSubSup") ? extractInner(block, childTag: "m:sup") : nil
        return MathSubSuperScript(
            base: parseChildren(baseXML),
            sub: subXML.map { parseChildren($0) },
            sup: supXML.map { parseChildren($0) }
        )
    }

    private static func parseMathRadical(_ block: String) -> MathRadical {
        let radicandXML = extractInner(block, childTag: "m:e") ?? ""
        let degreeXML = extractInner(block, childTag: "m:deg") ?? ""
        // Only this radical's own properties: a nested one may hide its degree.
        let propertiesXML = extractInner(block, childTag: "m:radPr") ?? ""
        let hasDegree = !degreeXML.isEmpty && !propertiesXML.contains("<m:degHide m:val=\"1\"")
        return MathRadical(
            radicand: parseChildren(radicandXML),
            degree: hasDegree ? parseChildren(degreeXML) : nil
        )
    }

    private static func parseMathAccent(_ block: String) -> MathAccent {
        // Only this accent's own properties: the base may hold another one.
        // Without `m:chr` Word shows a circumflex.
        let propertiesXML = extractInner(block, childTag: "m:accPr") ?? ""
        var accentChar = "\u{0302}"
        if let chrRange = propertiesXML.range(of: #"<m:chr m:val=""#, options: .literal) {
            let afterVal = propertiesXML[chrRange.upperBound...]
            if let quoteEnd = afterVal.firstIndex(of: "\"") {
                accentChar = decodeXMLEntities(String(afterVal[..<quoteEnd]))
            }
        }
        let baseXML = extractInner(block, childTag: "m:e") ?? ""
        return MathAccent(
            base: parseChildren(baseXML),
            accentChar: accentChar
        )
    }

    private static func parseMathNary(_ block: String) -> MathComponent {
        // As for an accent; without `m:chr` Word shows an integral.
        let propertiesXML = extractInner(block, childTag: "m:naryPr") ?? ""
        var op: MathNary.NaryOperator = .integral
        if let chrRange = propertiesXML.range(of: #"<m:chr m:val=""#, options: .literal) {
            let afterVal = propertiesXML[chrRange.upperBound...]
            if let quoteEnd = afterVal.firstIndex(of: "\"") {
                let chrVal = decodeXMLEntities(String(afterVal[..<quoteEnd]))
                // Another operator is not a sum: the formula stays as it is
                // written (#298).
                guard let known = MathNary.NaryOperator(rawValue: chrVal) else {
                    return UnknownMath(rawXML: block)
                }
                op = known
            }
        }
        let subXML = extractInner(block, childTag: "m:sub") ?? ""
        let supXML = extractInner(block, childTag: "m:sup") ?? ""
        let baseXML = extractInner(block, childTag: "m:e") ?? ""
        return MathNary(
            op: op,
            sub: subXML.isEmpty ? nil : parseChildren(subXML),
            sup: supXML.isEmpty ? nil : parseChildren(supXML),
            base: parseChildren(baseXML)
        )
    }

    /// Inner XML of the first direct child `<childTag>` of `block`: `""` when
    /// the child is empty, in either form (`<m:sub/>` or `<m:sub></m:sub>`),
    /// `nil` when there is no such child. An element of the same name deeper
    /// inside belongs to a nested formula and is never returned (#220).
    private static func extractInner(_ block: String, childTag: String) -> String? {
        guard var remaining = innerXML(of: block[...]) else { return nil }
        let openPattern = "<\(childTag)"
        while let open = remaining.range(of: "<m:", options: .literal) {
            guard let (child, rest) = extractBlock(remaining[open.lowerBound...]) else { return nil }
            if child.hasPrefix(openPattern),
               let next = child.dropFirst(openPattern.count).first,
               next == " " || next == ">" || next == "/" {
                return innerXML(of: child).map(String.init) ?? ""
            }
            remaining = rest
        }
        return nil
    }

    /// The text of all `<m:t>` in `xml`, in order.
    static func text(in xml: String) -> String {
        var result = ""
        var rest = xml[...]
        while let open = rest.range(of: "<m:t", options: .literal) {
            rest = rest[open.upperBound...]
            // Not `<m:type`.
            guard let next = rest.unicodeScalars.first, next == ">" || next == "/" || next.isXMLWhitespace,
                  let tagEnd = rest.unicodeScalars.firstIndex(of: ">") else { continue }
            let isEmpty = rest.unicodeScalars[..<tagEnd].last == "/"
            rest = rest[rest.unicodeScalars.index(after: tagEnd)...]
            guard !isEmpty, let close = rest.range(of: "</m:t>", options: .literal) else { continue }
            result += decodeXMLEntities(String(rest[..<close.lowerBound]))
            rest = rest[close.upperBound...]
        }
        return result
    }

    /// What stands between the open and close tag of `block`, `nil` when the
    /// element is self-closing.
    private static func innerXML(of block: Substring) -> Substring? {
        guard let openTagEnd = block.range(of: ">", options: .literal),
              block[block.index(before: openTagEnd.lowerBound)] != "/",
              let closeTag = block.range(of: "</", options: [.backwards, .literal]) else { return nil }
        return block[openTagEnd.upperBound..<closeTag.lowerBound]
    }

    private static func decodeXMLEntities(_ s: String) -> String {
        return (try? decodeXmlEntities(s, position: 0)) ?? s
    }
}
