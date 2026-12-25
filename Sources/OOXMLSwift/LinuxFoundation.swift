// LinuxFoundation.swift
// PsychQuant/ooxml-swift#289 — where Foundation on Linux behaves differently
// from macOS in something this library relies on. None of it exists on macOS.

#if canImport(FoundationXML)
@_exported import FoundationXML
import Foundation

extension XMLNode {
    /// `prefix` and `localName` of Foundation read a null pointer when the node
    /// has no prefix, which crashes now and then (always on some processors).
    /// `name` is safe and holds the same information.
    var prefix: String? {
        guard let name else { return nil }
        return name.firstIndex(of: ":").map { String(name[..<$0]) } ?? ""
    }

    var localName: String? {
        guard let name else { return nil }
        return name.firstIndex(of: ":").map { String(name[name.index(after: $0)...]) } ?? name
    }

    /// Foundation's `uri` reads past the end of an attribute that is in no
    /// namespace, and then follows whatever it finds there: a crash that comes
    /// and goes. For an element in no namespace it answers with the first
    /// namespace that the element declares. This one looks the prefix up.
    var uri: String? {
        let isElement = kind == .element
        guard isElement || kind == .attribute, let prefix else { return nil }
        if prefix == "xml" { return "http://www.w3.org/XML/1998/namespace" }
        if prefix.isEmpty && !isElement { return nil }
        var scope = (isElement ? self : parent) as? XMLElement
        while let element = scope {
            if let found = element.namespaces?.first(where: { ($0.name ?? "") == prefix }) {
                let uri = found.stringValue ?? ""
                return uri.isEmpty ? nil : uri
            }
            scope = element.parent as? XMLElement
        }
        return nil
    }
}

extension XMLElement {
    /// Foundation's own method does not find an attribute of an element that is
    /// in a default namespace (`<Relationship Id="…">` inside
    /// `<Relationships xmlns="…">`): every relationship looked incomplete.
    /// Inside this module the compiler picks this method over that one.
    func attribute(forName name: String) -> XMLNode? {
        attributes?.first { $0.name == name }
    }
}
#endif
