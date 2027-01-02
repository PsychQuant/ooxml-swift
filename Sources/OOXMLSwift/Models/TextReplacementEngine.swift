import Foundation

// MARK: - ReplaceScope

/// Which text containers a replace operation traverses.
public enum ReplaceScope: Equatable {
    /// Body paragraphs + table-cell paragraphs.
    case bodyAndTables
    /// `bodyAndTables` plus headers, footers, footnotes, endnotes.
    case all
}

// MARK: - ReplaceOptions

public struct ReplaceOptions: Equatable {
    public var scope: ReplaceScope
    public var regex: Bool
    public var matchCase: Bool
    /// Compare with math-script variants and accents folded on both sides, as
    /// `AnchorLookupOptions.mathScriptInsensitive` does for lookups: `H₀` and
    /// `H0` find each other (PsychQuant/ooxml-swift#208). A character that
    /// matches is replaced as a whole, with its accent; the replacement is
    /// written as given. Has no effect when `regex` is `true`: folding would
    /// change what a pattern means.
    public var mathScriptInsensitive: Bool

    public init(
        scope: ReplaceScope = .bodyAndTables,
        regex: Bool = false,
        matchCase: Bool = true,
        mathScriptInsensitive: Bool = false
    ) {
        self.scope = scope
        self.regex = regex
        self.matchCase = matchCase
        self.mathScriptInsensitive = mathScriptInsensitive
    }
}

// MARK: - ReplaceError

public enum ReplaceError: Error, Equatable {
    case invalidRegex(String)
}

// MARK: - TextReplacementEngine

/// Cross-run-safe text replacement for a `Paragraph.runs` array.
///
/// Core algorithm: flatten runs into a single string + offset map, find matches
/// on the flat string, splice replacements back preserving run boundaries.
///
/// Formatting of the replacement (PsychQuant/ooxml-swift#193), counted in
/// characters as Swift's `String` counts them:
/// - A match inside one run: the replacement keeps that run's formatting.
/// - A match across runs, replacement of the **same length**: the replacement
///   is cut at the old run boundaries, so every character keeps the formatting
///   of the character in its place.
/// - A match across runs, replacement of **another length**: there is no
///   position to keep, so the whole replacement takes the formatting of the
///   run the match *starts* in.
///
/// The same holds for a regular expression (the expanded replacement is what
/// is measured) and for `<w:t>` elements in `replaceInContentXML`.
///
/// Runs whose `rawXML` or `drawing` is non-nil (field runs, images) are
/// excluded from flattening — matches will not span across them.
public enum TextReplacementEngine {

    // MARK: Flatten

    /// Flatten text runs into a single string plus an offset map.
    /// `map[i]` is the `(runIdx, charOffsetInRun)` pair for the i-th character
    /// of `flat` (where "character" means grapheme cluster, matching Swift's
    /// String default element).
    public static func flattenRuns(_ runs: [Run]) -> (flat: String, map: [(runIdx: Int, offset: Int)]) {
        var flat = ""
        var map: [(runIdx: Int, offset: Int)] = []
        for (runIdx, run) in runs.enumerated() {
            guard isTextRun(run) else { continue }
            for (charIdx, char) in run.text.enumerated() {
                map.append((runIdx, charIdx))
                flat.append(char)
            }
        }
        return (flat, map)
    }

    // MARK: Replace

    /// Replace occurrences of `find` with `replacement` in `runs`. Returns the
    /// number of replacements made. Replacement text inherits the start run's
    /// formatting. When `options.regex == true`, `replacement` may contain
    /// `$1`, `$2`, etc. capture-group backreferences.
    @discardableResult
    public static func replace(
        runs: inout [Run],
        find: String,
        with replacement: String,
        options: ReplaceOptions = ReplaceOptions()
    ) throws -> Int {
        let (flat, map) = flattenRuns(runs)
        guard !flat.isEmpty, !find.isEmpty else { return 0 }

        if options.regex {
            let regexOptions: NSRegularExpression.Options = options.matchCase ? [] : [.caseInsensitive]
            let re: NSRegularExpression
            do {
                re = try NSRegularExpression(pattern: find, options: regexOptions)
            } catch {
                throw ReplaceError.invalidRegex(find)
            }
            let fullNSRange = NSRange(flat.startIndex..., in: flat)
            let matches = re.matches(in: flat, options: [], range: fullNSRange)
            let offsets = CharacterOffsets(runs.filter(isTextRun).flatMap { Array($0.text) })
            var replaced = 0
            for match in matches.reversed() {
                // nil when the match splits a character: that one stays.
                guard let swiftRange = Range(match.range, in: flat) else { continue }
                // NSRegularExpression.replacementString expands $1..$N using the match's groups.
                let expanded = re.replacementString(for: match, in: flat, offset: 0, template: replacement)
                applyOneReplacement(
                    runs: &runs, map: map, matchRange: offsets.range(swiftRange, in: flat), replacement: expanded)
                replaced += 1
            }
            return replaced
        } else {
            let textRuns = runs.filter(isTextRun)
            let ranges = literalMatches(
                of: find, in: flat, characters: textRuns.flatMap { Array($0.text) }, options: options)
            for range in ranges.reversed() {
                applyOneReplacement(runs: &runs, map: map, matchRange: range, replacement: replacement)
            }
            return ranges.count
        }
    }

    // MARK: Replace inside ContentControl.content (inline <w:sdt>)

    /// Result of `replaceInContentXML`: the rewritten XML fragment and the
    /// number of replacements applied.
    public struct ContentXMLReplaceResult: Equatable {
        public var xml: String
        public var replacements: Int
    }

    /// Replace `find` with `replacement` in an inline-XML fragment that holds
    /// `<w:r><w:t>...</w:t></w:r>` (possibly mixed with `<w:hyperlink>`,
    /// `<w:fldSimple>`, etc) — i.e. the verbatim `content` blob of an inline
    /// `<w:sdt>` content control parsed by `SDTParser.parseSDT`.
    ///
    /// Algorithm mirrors `replace(runs:find:with:options:)`:
    /// 1. Wrap `contentXML` in a synthetic root with `xmlns:w` so Foundation
    ///    `XMLDocument` can parse mixed `<w:r>`/`<w:hyperlink>` etc fragments.
    /// 2. Walk all `<w:t>` text-element descendants in document order, building
    ///    a flat string + offset map (`(elementIdx, charOffset)`).
    ///    Skip `<w:delText>` (TC deletion text — not displayed),
    ///    `<w:instrText>` (field instruction code — not display),
    ///    and any `<w:t>` nested inside a child `<w:sdt>` subtree (those are
    ///    represented as typed `ContentControl.children` by the caller and
    ///    handled via outer recursion — visiting them here would duplicate).
    /// 3. Find matches on flat string with the same regex/literal/case rules
    ///    as the run-level engine.
    /// 4. For each match (reversed to keep earlier offsets valid), splice the
    ///    replacement into the affected `<w:t>` element strings.
    /// 5. Re-serialize the wrapper's children, omitting the wrapper tag.
    ///
    /// Round-trip discipline: only `<w:t>` element string content is mutated.
    /// Existing attributes survive verbatim; `xml:space="preserve"` is added
    /// only to a changed element whose new text starts or ends with a space.
    public static func replaceInContentXML(
        _ contentXML: String,
        find: String,
        with replacement: String,
        options: ReplaceOptions = ReplaceOptions()
    ) throws -> ContentXMLReplaceResult {
        guard !find.isEmpty, !contentXML.isEmpty else {
            return ContentXMLReplaceResult(xml: contentXML, replacements: 0)
        }

        // Wrap the fragment so XMLDocument has a single root + namespace decl.
        let wrapped = "<__sdtcontent xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
            + contentXML + "</__sdtcontent>"
        guard XMLDocument.reads(wrapped) else {
            return ContentXMLReplaceResult(xml: contentXML, replacements: 0)
        }
        let xmlDoc: XMLDocument
        do {
            xmlDoc = try XMLDocument(xmlString: wrapped, options: [.nodePreserveAll])
        } catch {
            // Malformed inner XML — bail out without modification rather than
            // throw, so a broken SDT doesn't break the whole replaceText call.
            return ContentXMLReplaceResult(xml: contentXML, replacements: 0)
        }
        guard let root = xmlDoc.rootElement() else {
            return ContentXMLReplaceResult(xml: contentXML, replacements: 0)
        }

        // Collect flattenable <w:t> elements in document order.
        var textElements: [XMLElement] = []
        collectFlattenableTextElements(in: root, into: &textElements)
        guard !textElements.isEmpty else {
            return ContentXMLReplaceResult(xml: contentXML, replacements: 0)
        }

        // Build flat string + offset map.
        var flat = ""
        var map: [(elemIdx: Int, offset: Int)] = []
        for (idx, el) in textElements.enumerated() {
            let text = el.stringValue ?? ""
            for (charIdx, char) in text.enumerated() {
                map.append((idx, charIdx))
                flat.append(char)
            }
        }
        guard !flat.isEmpty else {
            return ContentXMLReplaceResult(xml: contentXML, replacements: 0)
        }

        // Find matches using same rules as the run-level engine.
        var replacements = 0
        if options.regex {
            let regexOptions: NSRegularExpression.Options = options.matchCase ? [] : [.caseInsensitive]
            let re: NSRegularExpression
            do {
                re = try NSRegularExpression(pattern: find, options: regexOptions)
            } catch {
                throw ReplaceError.invalidRegex(find)
            }
            let fullNSRange = NSRange(flat.startIndex..., in: flat)
            let matches = re.matches(in: flat, options: [], range: fullNSRange)
            // Note: regex with $1..$N expansion needs the match's groups.
            // We splice using the engine's `replacementString(for:in:offset:template:)`.
            let offsets = CharacterOffsets(textElements.flatMap { Array($0.stringValue ?? "") })
            for match in matches.reversed() {
                guard let swiftRange = Range(match.range, in: flat) else { continue }
                let expanded = re.replacementString(
                    for: match, in: flat, offset: 0, template: replacement
                )
                applyOneXMLReplacement(
                    textElements: textElements, map: map,
                    matchRange: offsets.range(swiftRange, in: flat), replacement: expanded
                )
                replacements += 1
            }
        } else {
            let ranges = literalMatches(
                of: find, in: flat, characters: textElements.flatMap { Array($0.stringValue ?? "") }, options: options)
            replacements = ranges.count
            for range in ranges.reversed() {
                applyOneXMLReplacement(
                    textElements: textElements, map: map,
                    matchRange: range, replacement: replacement
                )
            }
        }

        guard replacements > 0 else {
            return ContentXMLReplaceResult(xml: contentXML, replacements: 0)
        }

        // Re-serialize the wrapper's children, dropping the wrapper element.
        var rebuilt = ""
        for child in root.children ?? [] {
            rebuilt += child.xmlString
        }
        return ContentXMLReplaceResult(xml: rebuilt, replacements: replacements)
    }

    /// Read-only flat text of an inline `<w:sdt>` content blob — `<w:t>`
    /// descendants joined in document order, mirroring the same flattening
    /// rules as `replaceInContentXML` (skips `<w:delText>` / `<w:instrText>` /
    /// nested `<w:sdt>` subtrees). Used by `findBodyChildContainingText` so
    /// the LOOKUP path matches the REPLACE path's surface coverage.
    /// PsychQuant/che-word-mcp#63 follow-up (verify F1).
    public static func flatTextOfContentXML(_ contentXML: String) -> String {
        guard !contentXML.isEmpty, contentXML.contains("<w:t") else { return "" }
        let wrapped = "<__sdtcontent xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
            + contentXML + "</__sdtcontent>"
        guard XMLDocument.reads(wrapped),
              let xmlDoc = try? XMLDocument(xmlString: wrapped, options: [.nodePreserveAll]),
              let root = xmlDoc.rootElement() else { return "" }
        var elements: [XMLElement] = []
        collectFlattenableTextElements(in: root, into: &elements)
        return elements.compactMap { $0.stringValue }.joined()
    }

    /// Recursively gather `<w:t>` descendants that count as flattenable text,
    /// preserving document order. Skips `<w:delText>` / `<w:instrText>` and
    /// any subtree rooted at a nested `<w:sdt>` (handled by outer recursion).
    private static func collectFlattenableTextElements(
        in element: XMLElement,
        into out: inout [XMLElement]
    ) {
        for child in element.children ?? [] {
            guard let el = child as? XMLElement else { continue }
            let local = el.localName ?? ""
            if local == "sdt" {
                // Nested SDT — its `<w:t>` descendants are owned by the inner
                // ContentControl and visited by outer `replaceInContentControl`
                // recursion. Skipping prevents double-replacement.
                continue
            }
            if local == "t" {
                out.append(el)
                continue
            }
            // delText / instrText carry non-displayed text — never touch them.
            if local == "delText" || local == "instrText" {
                continue
            }
            collectFlattenableTextElements(in: el, into: &out)
        }
    }

    /// Splice one match into the underlying `<w:t>` element string contents.
    /// Mirrors the multi-element path of `applyOneReplacement` but operates on
    /// XML elements: the start element receives `prefix + replacement`, the
    /// end element gets trimmed to its suffix, and any wholly-consumed text
    /// elements between them are emptied (not removed — removing the element
    /// would bring `<w:r>` parents out of sync). Single-element matches collapse
    /// before+replacement+after into the start element.
    private static func applyOneXMLReplacement(
        textElements: [XMLElement],
        map: [(elemIdx: Int, offset: Int)],
        matchRange: Range<Int>,
        replacement: String
    ) {
        let startCharIdx = matchRange.lowerBound
        let endCharIdx = matchRange.upperBound

        guard startCharIdx < map.count else { return }
        let (sIdx, sOffset) = map[startCharIdx]

        let eIdx: Int
        let eOffsetExclusive: Int
        if endCharIdx < map.count {
            let (i, o) = map[endCharIdx]
            eIdx = i
            eOffsetExclusive = o
        } else {
            eIdx = textElements.count - 1
            eOffsetExclusive = (textElements[eIdx].stringValue ?? "").count
        }

        if sIdx == eIdx {
            let text = textElements[sIdx].stringValue ?? ""
            let before = String(text.prefix(sOffset))
            let after = String(text.suffix(text.count - eOffsetExclusive))
            setText(before + replacement + after, of: textElements[sIdx])
        } else if replacement.count == endCharIdx - startCharIdx {
            // Same length: cut at the element boundaries (see the type's doc).
            for piece in pieces(of: replacement, over: map[startCharIdx..<endCharIdx].map { ($0.elemIdx, $0.offset) }) {
                let element = textElements[piece.holder]
                setText(splice(piece.text, into: element.stringValue ?? "", at: piece.offset), of: element)
            }
        } else {
            let startText = textElements[sIdx].stringValue ?? ""
            let beforePrefix = String(startText.prefix(sOffset))
            setText(beforePrefix + replacement, of: textElements[sIdx])
            let endText = textElements[eIdx].stringValue ?? ""
            let afterSuffix = String(endText.suffix(endText.count - eOffsetExclusive))
            setText(afterSuffix, of: textElements[eIdx])
            // Empty out wholly-consumed `<w:t>` elements between start and end.
            // We don't remove the element — its `<w:r>` parent (and any
            // intervening structural wrappers) survives so source-order is
            // preserved.
            if eIdx - sIdx > 1 {
                for midIdx in (sIdx + 1)..<eIdx {
                    textElements[midIdx].stringValue = ""
                }
            }
        }
    }

    // MARK: Match

    /// Where each character of the offset maps starts in the flat text, in
    /// UTF-16 units. Counting the characters of the flat text instead gives
    /// other numbers when a run starts with a combining mark: the flat text
    /// joins it to the character before, and every later match would be off.
    private struct CharacterOffsets {
        private var starts = [0]

        init(_ characters: [Character]) {
            starts.reserveCapacity(characters.count + 1)
            for character in characters { starts.append(starts[starts.count - 1] + character.utf16.count) }
        }

        /// The whole characters that `range` of `text` touches.
        func range(_ range: Range<String.Index>, in text: String) -> Range<Int> {
            let lower = text.utf16.distance(from: text.startIndex, to: range.lowerBound)
            let upper = text.utf16.distance(from: text.startIndex, to: range.upperBound)
            let start = firstIndex { $0 > lower } - 1
            return start..<(lower == upper ? start : firstIndex { $0 >= upper })
        }

        /// Binary search: the first character whose start satisfies `isAfter`.
        private func firstIndex(where isAfter: (Int) -> Bool) -> Int {
            var (low, high) = (0, starts.count)
            while low < high {
                let middle = (low + high) / 2
                if isAfter(starts[middle]) { high = middle } else { low = middle + 1 }
            }
            return low
        }
    }

    /// Every place, left to right and without overlaps, where `find` stands in
    /// `text`. Ranges count characters, like the offset maps above.
    /// `characters` is the same text as the maps see it: one entry per
    /// character of each run, also where a run starts with a combining mark
    /// that `text` joins to the character before it.
    internal static func literalMatches(
        of find: String,
        in text: String,
        characters: @autoclosure () -> [Character],
        options: ReplaceOptions
    ) -> [Range<Int>] {
        let comparison: String.CompareOptions = options.matchCase ? [] : [.caseInsensitive]
        guard options.mathScriptInsensitive else {
            let matches = ranges(of: find, in: text, options: comparison)
            guard !matches.isEmpty else { return [] }
            let offsets = CharacterOffsets(characters())
            return matches.map { offsets.range($0, in: text) }
        }

        // Fold both sides, remembering which character each folded UTF-16 unit
        // came from, and turn a match back into whole characters.
        let needle = AnchorLookupOptions.canonicalizeMathScriptVariants(find)
        guard !needle.isEmpty else { return [] }
        let characters = characters()
        var folded = ""
        var origin: [Int] = []
        var vanishes = [Bool](repeating: false, count: characters.count)
        for (index, character) in characters.enumerated() {
            let part = AnchorLookupOptions.canonicalizeMathScriptVariants(String(character))
            folded += part
            origin += [Int](repeating: index, count: part.utf16.count)
            vanishes[index] = part.isEmpty
        }

        var result: [Range<Int>] = []
        for match in ranges(of: needle, in: folded, options: comparison) {
            let lower = folded.utf16.distance(from: folded.startIndex, to: match.lowerBound)
            let upper = folded.utf16.distance(from: folded.startIndex, to: match.upperBound)
            guard lower < upper, upper <= origin.count else { continue }
            let start = origin[lower]
            var end = origin[upper - 1] + 1
            // An accent in a run of its own belongs to the letter before it.
            while end < characters.count, vanishes[end] { end += 1 }
            guard start >= result.last?.upperBound ?? 0 else { continue }
            result.append(start..<end)
        }
        return result
    }

    private static func ranges(
        of find: String,
        in text: String,
        options: String.CompareOptions
    ) -> [Range<String.Index>] {
        var result: [Range<String.Index>] = []
        var searchStart = text.startIndex
        while searchStart < text.endIndex,
              let range = text.range(of: find, options: options, range: searchStart..<text.endIndex) {
            result.append(range)
            searchStart = range.upperBound
        }
        return result
    }

    // MARK: Private

    /// The part of a same-length replacement that goes into one run or `<w:t>`.
    private struct Piece {
        var holder: Int
        var offset: Int
        var text: String
    }

    /// Cut `replacement` at the run (or element) boundaries of the characters
    /// it replaces. `places` has one (holder, offset) per character.
    private static func pieces(of replacement: String, over places: [(Int, Int)]) -> [Piece] {
        var result: [Piece] = []
        for (character, place) in zip(replacement, places) {
            if let last = result.indices.last, result[last].holder == place.0 {
                result[last].text.append(character)
            } else {
                result.append(Piece(holder: place.0, offset: place.1, text: String(character)))
            }
        }
        return result
    }

    /// `text` with the characters from `offset` on overwritten by `piece`.
    private static func splice(_ piece: String, into text: String, at offset: Int) -> String {
        String(text.prefix(offset)) + piece + String(text.dropFirst(offset + piece.count))
    }

    /// Set a `<w:t>`'s text. Word drops a leading or trailing space from a
    /// `<w:t>` without `xml:space="preserve"`, and a cut can leave one there.
    private static func setText(_ text: String, of element: XMLElement) {
        element.stringValue = text
        guard text.first?.isWhitespace == true || text.last?.isWhitespace == true,
              element.attribute(forName: "xml:space") == nil,
              let preserve = XMLNode.attribute(withName: "xml:space", stringValue: "preserve") as? XMLNode
        else { return }
        element.addAttribute(preserve)
    }

    private static func isTextRun(_ run: Run) -> Bool {
        return run.rawXML == nil && run.drawing == nil
    }

    private static func applyOneReplacement(
        runs: inout [Run],
        map: [(runIdx: Int, offset: Int)],
        matchRange: Range<Int>,
        replacement: String
    ) {
        let startCharIdx = matchRange.lowerBound
        let endCharIdx = matchRange.upperBound

        guard startCharIdx < map.count else { return }
        let (sRunIdx, sOffset) = map[startCharIdx]

        let eRunIdx: Int
        let eOffsetExclusive: Int
        if endCharIdx < map.count {
            let (r, o) = map[endCharIdx]
            eRunIdx = r
            eOffsetExclusive = o
        } else {
            // Match extends to the last character of flat — end run is the last
            // text run, end offset is its full length.
            let lastTextRunIdx = runs.lastIndex(where: isTextRun) ?? sRunIdx
            eRunIdx = lastTextRunIdx
            eOffsetExclusive = runs[lastTextRunIdx].text.count
        }

        if sRunIdx == eRunIdx {
            // Match entirely within a single run.
            let text = runs[sRunIdx].text
            let before = String(text.prefix(sOffset))
            let after = String(text.suffix(text.count - eOffsetExclusive))
            runs[sRunIdx].text = before + replacement + after
        } else if replacement.count == endCharIdx - startCharIdx {
            // Multi-run match, same length: character by character, each in
            // the run it replaces. Runs between keep their text length, so
            // none of them has to go.
            for piece in pieces(of: replacement, over: map[startCharIdx..<endCharIdx].map { ($0.runIdx, $0.offset) }) {
                runs[piece.holder].text = splice(piece.text, into: runs[piece.holder].text, at: piece.offset)
            }
        } else {
            // Multi-run match.
            // 1. Trim start run down to prefix + replacement (inheriting its props).
            let startText = runs[sRunIdx].text
            let beforePrefix = String(startText.prefix(sOffset))
            runs[sRunIdx].text = beforePrefix + replacement
            // 2. Trim end run down to just its suffix.
            let endText = runs[eRunIdx].text
            let afterSuffix = String(endText.suffix(endText.count - eOffsetExclusive))
            runs[eRunIdx].text = afterSuffix
            // 3. Remove TEXT runs strictly between start and end. Preserve
            //    non-text runs (field runs with rawXML, drawing runs) that
            //    may sit between — they contributed zero characters to the
            //    flat string, so removing them would silently drop structure.
            //
            //    v0.27.0 (PsychQuant/ooxml-swift#217,
            //    <private-repo>#20): also preserve
            //    runs whose `rawElements` is non-empty. A Run shaped like
            //    `<w:r><w:rPr>…</w:rPr><w:commentReference w:id="23"/></w:r>`
            //    parses with `text == ""`, `rawXML == nil`, `drawing == nil`
            //    but `rawElements == [commentReference(...)]`. The pre-fix
            //    `isTextRun` predicate returned true for it, so the loop
            //    deleted the Run wholesale — dropping the commentReference
            //    payload and breaking the comment marker triplet
            //    (`commentRangeStart` + `commentRangeEnd` + `commentReference`).
            //    Word strict validator rejects the resulting docx.
            if eRunIdx - sRunIdx > 1 {
                var idx = eRunIdx - 1
                while idx > sRunIdx {
                    let r = runs[idx]
                    let hasStructuralPayload = !(r.rawElements?.isEmpty ?? true)
                    if isTextRun(r) && !hasStructuralPayload {
                        runs.remove(at: idx)
                    }
                    idx -= 1
                }
            }
        }
    }
}
