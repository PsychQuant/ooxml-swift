import Foundation

/// A parsed raw XML fragment, for `InlineFragmentReader`.
///
/// Raw carriers of the typed model hold verbatim fragments whose prefixes are
/// declared on the part's root element. `parse` supplies the declarations.
/// It also restores whitespace-only `<w:t xml:space="preserve">` text, which
/// Foundation drops (see `WhitespaceOverlay`).
final class InlineSourceNode {
    enum Namespace {
        case word, math, compatibility, other
    }

    let element: XMLElement
    let namespace: Namespace
    let name: String
    let children: [InlineSourceNode]
    /// Text of a `w:t` or `w:delText` element.
    let text: String

    var xml: String { element.xmlString(options: .nodeCompactEmptyElement) }

    func child(_ name: String) -> InlineSourceNode? {
        children.first { $0.namespace == .word && $0.name == name }
    }

    /// An attribute by local name, whatever its prefix.
    func attribute(_ name: String) -> String? {
        (element.attributes ?? []).first { $0.localName == name }?.stringValue
    }

    /// The top-level elements of `xml`; nil when it is not well-formed.
    static func parse(_ xml: String) -> [InlineSourceNode]? {
        let declarations = prefixes(in: xml).sorted()
            .map { " xmlns:\($0)=\"\(namespaces[$0] ?? "urn:undeclared:\($0)")\"" }
            .joined()
        let data = Data("<fragment\(declarations)>\(xml)</fragment>".utf8)
        guard let root = try? XMLDocument(data: data).rootElement() else { return nil }
        var whitespace = WhitespaceCursor(overlay: WhitespaceOverlay(scanning: data))
        return elements(in: root).map { InlineSourceNode($0, whitespace: &whitespace) }
    }

    /// Bindings that OOXML producers use by convention. A fragment that
    /// declares a prefix itself overrides these.
    private static let namespaces = [
        "w": wordprocessingMLNamespace,
        "m": mathNamespace,
        "mc": compatibilityNamespace,
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
        "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    ]
    private static let mathNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    private static let compatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006"

    private static let prefixPattern = try! NSRegularExpression(pattern: #"[<\s/]([A-Za-z_][\w.\-]*):[A-Za-z_]"#)

    /// Every prefix `xml` might use. Text that merely looks like a prefix
    /// only adds an unused declaration.
    private static func prefixes(in xml: String) -> Set<String> {
        let source = xml as NSString
        let matches = prefixPattern.matches(in: xml, range: NSRange(location: 0, length: source.length))
        return Set(matches.map { source.substring(with: $0.range(at: 1)) }).subtracting(["xml", "xmlns"])
    }

    private struct WhitespaceCursor {
        let overlay: WhitespaceOverlay
        var textIndex = 0
        var deletedTextIndex = 0
    }

    private init(_ element: XMLElement, whitespace: inout WhitespaceCursor) {
        self.element = element
        name = element.localName ?? ""
        switch element.uri {
        case wordprocessingMLNamespace: namespace = .word
        case Self.mathNamespace: namespace = .math
        case Self.compatibilityNamespace: namespace = .compatibility
        default: namespace = .other
        }

        // The overlay numbers elements by qualified name, in document order.
        var recovered: String?
        if element.name == "w:t" {
            recovered = whitespace.overlay.text(forElementSequenceIndex: whitespace.textIndex)
            whitespace.textIndex += 1
        } else if element.name == "w:delText" {
            recovered = whitespace.overlay.delText(forElementSequenceIndex: whitespace.deletedTextIndex)
            whitespace.deletedTextIndex += 1
        }
        if namespace == .word, ["t", "delText", "instrText", "delInstrText"].contains(name) {
            let observed = element.stringValue ?? ""
            text = observed.isEmpty ? recovered ?? "" : observed
        } else {
            text = ""
        }
        children = Self.elements(in: element).map { InlineSourceNode($0, whitespace: &whitespace) }
    }

    private static func elements(in element: XMLElement) -> [XMLElement] {
        (element.children ?? []).compactMap { $0 as? XMLElement }
    }
}

extension XmlNode {
    /// Current markup of the subtree, unlike `XmlTreeWriter`, which needs the
    /// source bytes of the whole part for unchanged nodes.
    var inlineSourceXML: String {
        switch kind {
        case .text:
            return escapeXMLAttribute(textContent)
        case .comment, .processingInstruction:
            return ""
        case .element:
            func qualified(_ prefix: String?, _ name: String) -> String {
                guard let prefix, !prefix.isEmpty else { return name }
                return "\(prefix):\(name)"
            }
            let tag = qualified(prefix, localName)
            let attributes = attributes
                .map { " \(qualified($0.prefix, $0.localName))=\"\(escapeXMLAttribute($0.value))\"" }
                .joined()
            return "<\(tag)\(attributes)>\(children.map(\.inlineSourceXML).joined())</\(tag)>"
        }
    }
}
