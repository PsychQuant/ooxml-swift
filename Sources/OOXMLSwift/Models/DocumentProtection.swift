import Foundation

/// Document-level editing restrictions: `<w:documentProtection>` in
/// `word/settings.xml` (ECMA-376 Part 1 §17.15.1.29, `CT_DocProtect`).
///
/// `WordDocument.documentProtection` holds the element as read; `nil` means
/// the document has no such element. Assigning a value writes the element,
/// assigning `nil` removes it (PsychQuant/ooxml-swift#113).
///
/// The password is modelled, not computed. The hash attributes of a
/// password-protected document (`w:hashValue`, `w:saltValue`, `w:spinCount`,
/// `w:algorithmName`, and the legacy `w:hash`, `w:salt`, `w:cryptProviderType`,
/// `w:cryptAlgorithmClass`, `w:cryptAlgorithmType`, `w:cryptAlgorithmSid`,
/// `w:cryptSpinCount`) are kept in `preservedAttributes` exactly as read and
/// written back unchanged, so such a document keeps its password through a
/// save. This type neither hashes a password nor verifies one: protection
/// created through `init(edit:formatting:enforcement:)` has no password.
public struct DocumentProtection: Equatable, Hashable, Sendable {

    /// `w:edit` (`ST_DocProtect`): which kind of editing stays allowed.
    public enum EditMode: Equatable, Hashable, Sendable {
        /// `none`: no editing restriction. Also what an absent `w:edit` means.
        case none
        /// `readOnly`: no changes allowed.
        case readOnly
        /// `comments`: only comments may be added.
        case comments
        /// `trackedChanges`: edits allowed, always recorded as revisions.
        case trackedChanges
        /// `forms`: only form fields may be filled in.
        case forms
        /// A value this model does not know, kept as written so it survives
        /// a save. Modes compare by `rawValue`, so `.unknown("forms")` equals
        /// `.forms`.
        case unknown(String)

        public init(rawValue: String) {
            switch rawValue {
            case "none": self = .none
            case "readOnly": self = .readOnly
            case "comments": self = .comments
            case "trackedChanges": self = .trackedChanges
            case "forms": self = .forms
            default: self = .unknown(rawValue)
            }
        }

        /// The `w:edit` attribute value.
        public var rawValue: String {
            switch self {
            case .none: return "none"
            case .readOnly: return "readOnly"
            case .comments: return "comments"
            case .trackedChanges: return "trackedChanges"
            case .forms: return "forms"
            case .unknown(let value): return value
            }
        }

        public static func == (lhs: EditMode, rhs: EditMode) -> Bool {
            lhs.rawValue == rhs.rawValue
        }

        public func hash(into hasher: inout Hasher) {
            hasher.combine(rawValue)
        }
    }

    /// `w:edit`. `.none` when the attribute is absent.
    public var edit: EditMode

    /// `w:formatting`: formatting is restricted to the styles the document
    /// allows. `false` when the attribute is absent.
    public var formatting: Bool

    /// `w:enforcement`: whether the restrictions are in force. `false` when
    /// the attribute is absent, and then `edit` and `formatting` only record
    /// what would be restricted.
    public var enforcement: Bool

    /// Every other attribute of the element, in source order and exactly as
    /// read: the password hash attributes and anything this model does not
    /// interpret. Written back unchanged. Empty for a value made with
    /// `init(edit:formatting:enforcement:)`.
    public internal(set) var preservedAttributes: [XmlAttribute]

    /// Protection without a password.
    public init(edit: EditMode = .none, formatting: Bool = false, enforcement: Bool = true) {
        self.edit = edit
        self.formatting = formatting
        self.enforcement = enforcement
        self.preservedAttributes = []
    }

    /// Whether the element carries a password hash (`w:hashValue`, or the
    /// legacy `w:hash`). Lifting such protection in Word asks for the
    /// password; removing the element here does not.
    public var hasPasswordHash: Bool {
        preservedAttributes.contains {
            ($0.localName == "hashValue" || $0.localName == "hash") && !$0.value.isEmpty
        }
    }
}

// MARK: - settings.xml element mapping

extension DocumentProtection {

    static let settingsElementName = "documentProtection"

    /// The three attributes with a typed field. Matched by local name, like
    /// the other settings flags, so a Strict-namespace part reads the same.
    private static let typedAttributeNames = ["edit", "formatting", "enforcement"]

    /// `ST_OnOff` as the other settings flags read it
    /// (`XmlNode.settingsOnOffValue`): `false`, `0` and `off` are off.
    private static func isOn(_ value: String) -> Bool {
        !(value == "false" || value == "0" || value == "off")
    }

    /// Index of the attribute that backs a typed field: the first one with
    /// that local name. A later attribute of the same local name (another
    /// namespace) is not interpreted and stays with the preserved ones.
    private static func typedAttributeIndex(_ name: String, in attributes: [XmlAttribute]) -> Int? {
        attributes.firstIndex { $0.localName == name && !$0.isNamespaceDeclaration }
    }

    /// Reads a `<w:documentProtection>` element.
    init(settingsElement node: XmlNode) {
        let attributes = node.attributes
        let typed = Self.typedAttributeNames.map { Self.typedAttributeIndex($0, in: attributes) }
        self.edit = typed[0].map { EditMode(rawValue: attributes[$0].value) } ?? .none
        self.formatting = typed[1].map { Self.isOn(attributes[$0].value) } ?? false
        self.enforcement = typed[2].map { Self.isOn(attributes[$0].value) } ?? false
        self.preservedAttributes = attributes.enumerated()
            .filter { !typed.contains($0.offset) }
            .map { $0.element }
    }

    /// A new element for this value. `attributePrefix` is the prefix the
    /// part binds to the WordprocessingML namespace.
    func makeSettingsElement(prefix: String?, namespaceURI: String?, attributePrefix: String?) -> XmlNode {
        var attributes: [XmlAttribute] = []
        if edit != .none {
            attributes.append(XmlAttribute(prefix: attributePrefix, localName: "edit", value: edit.rawValue))
        }
        if formatting {
            attributes.append(XmlAttribute(prefix: attributePrefix, localName: "formatting", value: "1"))
        }
        attributes.append(XmlAttribute(
            prefix: attributePrefix, localName: "enforcement", value: enforcement ? "1" : "0"))
        attributes.append(contentsOf: preservedAttributes)
        return XmlNode.element(
            prefix: prefix, localName: Self.settingsElementName,
            namespaceURI: namespaceURI, attributes: attributes)
    }

    /// Brings an existing element in line with this value. Only attributes
    /// whose meaning differs are rewritten: an attribute that already says
    /// the same thing keeps its spelling (`w:enforcement="true"` stays
    /// `"true"`) and its place.
    func update(settingsElement node: XmlNode, attributePrefix: String?) {
        let current = DocumentProtection(settingsElement: node)
        guard current != self else { return }
        var attributes = node.attributes

        if current.preservedAttributes != preservedAttributes {
            let typed = Self.typedAttributeNames.map { Self.typedAttributeIndex($0, in: attributes) }
            attributes = attributes.enumerated()
                .filter { typed.contains($0.offset) }
                .map { $0.element }
            attributes.append(contentsOf: preservedAttributes)
        }

        // `position`: index in `typedAttributeNames`. A new attribute goes
        // right after the typed attributes that precede it in that order.
        func set(_ position: Int, to value: String?) {
            let name = Self.typedAttributeNames[position]
            if let index = Self.typedAttributeIndex(name, in: attributes) {
                if let value {
                    attributes[index].value = value
                } else {
                    attributes.remove(at: index)
                }
            } else if let value {
                let preceding = Self.typedAttributeNames[..<position]
                    .compactMap { Self.typedAttributeIndex($0, in: attributes) }
                attributes.insert(
                    XmlAttribute(prefix: attributePrefix, localName: name, value: value),
                    at: (preceding.max() ?? -1) + 1)
            }
        }
        if current.edit != edit {
            set(0, to: edit == .none ? nil : edit.rawValue)
        }
        if current.formatting != formatting {
            set(1, to: formatting ? "1" : nil)
        }
        if current.enforcement != enforcement {
            set(2, to: enforcement ? "1" : "0")
        }
        node.attributes = attributes
    }
}
