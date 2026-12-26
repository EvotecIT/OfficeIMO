using AngleSharp.Dom;
using OfficeIMO.Html;

namespace OfficeIMO.Epub;

internal static partial class EpubManuscript {
    private static readonly HashSet<string> OmittedElements = new HashSet<string>(new[] {
        "script", "iframe", "object", "embed", "form", "input", "button", "select", "textarea", "base", "link", "meta", "style"
    }, StringComparer.OrdinalIgnoreCase);

    private static XElement? ConvertElement(IElement source, List<OfficeDiagnostic> diagnostics,
        HtmlConversionDocument manuscript, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        string name = source.LocalName;
        if (name == "input" && string.Equals(source.GetAttribute("type"), "checkbox", StringComparison.OrdinalIgnoreCase) && source.HasAttribute("disabled"))
            return new XElement(Xhtml + "span", new XAttribute("class", "task-state"), source.HasAttribute("checked") ? "[x] " : "[ ] ");
        if (OmittedElements.Contains(name)) {
            if (name != "style" && name != "base" && name != "link" && name != "meta")
                AddDiagnostic(diagnostics, "EPUB_IMPORT_ACTIVE_CONTENT_OMITTED", "Interactive or executable content was omitted from the reflowable manuscript.", name);
            return null;
        }
        XNamespace ns = source.NamespaceUri ?? Xhtml.NamespaceName;
        XElement element;
        try {
            element = new XElement(ns + XmlConvert.VerifyNCName(name));
        } catch (XmlException) {
            AddDiagnostic(diagnostics, "EPUB_IMPORT_ELEMENT_RENAMED", "An element name could not be represented in XML, so its content is in a span.", name);
            element = new XElement(Xhtml + "span");
        }
        foreach (var attribute in source.Attributes) {
            string localName = attribute.LocalName;
            if (localName.StartsWith("on", StringComparison.OrdinalIgnoreCase) || localName == "srcdoc") {
                AddDiagnostic(diagnostics, "EPUB_IMPORT_ACTIVE_ATTRIBUTE_OMITTED", "An executable attribute was omitted.", name + "@" + attribute.Name);
                continue;
            }
            if (attribute.Name == "xmlns" || attribute.Prefix == "xmlns") continue;
            XName attributeName;
            try {
                XmlConvert.VerifyNCName(localName.Substring(localName.IndexOf(':') + 1));
            } catch (Exception exception) when (exception is XmlException or ArgumentException) {
                AddDiagnostic(diagnostics, "EPUB_IMPORT_ATTRIBUTE_OMITTED", "An attribute could not be represented in XML.", name + "@" + attribute.Name);
                continue;
            }
            if ((attribute.NamespaceUri == null || attribute.NamespaceUri.Length == 0) && localName.IndexOf(':') >= 0) {
                string[] parts = localName.Split(':');
                string? attributeNamespace = parts.Length != 2 ? null : parts[0] switch {
                    "epub" => "http://www.idpf.org/2007/ops", "xml" => XNamespace.Xml.NamespaceName,
                    "xlink" => "http://www.w3.org/1999/xlink", _ => null
                };
                if (attributeNamespace == null) {
                    AddDiagnostic(diagnostics, "EPUB_IMPORT_ATTRIBUTE_OMITTED", "An undeclared prefixed attribute could not be represented in XHTML.", name + "@" + attribute.Name);
                    continue;
                }
                attributeName = XName.Get(parts[1], attributeNamespace);
            } else attributeName = attribute.NamespaceUri == null || attribute.NamespaceUri.Length == 0
                ? XName.Get(localName) : XName.Get(localName, attribute.NamespaceUri);
            try {
                XmlConvert.VerifyXmlChars(attribute.Value);
                element.SetAttributeValue(attributeName, attribute.Value);
            } catch (XmlException) {
                AddDiagnostic(diagnostics, "EPUB_IMPORT_ATTRIBUTE_OMITTED", "An attribute could not be represented in XML.", name + "@" + attribute.Name);
            }
        }
        foreach (INode node in source.ChildNodes) {
            token.ThrowIfCancellationRequested();
            if (node is IElement child) {
                XElement? converted = ConvertElement(child, diagnostics, manuscript, token);
                if (converted != null) element.Add(converted);
            } else if (node is IText text) {
                XmlConvert.VerifyXmlChars(text.Data);
                element.Add(new XText(text.Data));
            }
        }
        NormalizeLegacyHtml(element, diagnostics);
        if (name == "img" && element.Attribute("alt") == null) {
            string role = source.GetAttribute("role")?.Trim() ?? string.Empty;
            string accessibleName = HtmlAccessibilitySemantics.GetImageAccessibleName(source);
            if (accessibleName.Length > 0) element.SetAttributeValue("alt", accessibleName);
            else if (role.Equals("presentation", StringComparison.OrdinalIgnoreCase) || role.Equals("none", StringComparison.OrdinalIgnoreCase))
                element.SetAttributeValue("alt", string.Empty);
            else AddDiagnostic(diagnostics, "EPUB_IMPORT_IMAGE_ALT_MISSING", "The source image needs alternative text or an explicit decorative role. Repair the source and import it again.", source.GetAttribute("src"), OfficeConversionLossKind.Failure);
        }
        return element;
    }

    private static void PreserveLegacyNamedAnchors(XElement body, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        // Reserve only destinations retained in the converted body, including
        // IDs after named anchors. Omitted controls and head elements cannot collide.
        var anchorIds = EpubContentIdentifiers.Collect(body, "HTML manuscript", rejectDuplicates: false, token);
        foreach (XElement element in body.Descendants(Xhtml + "a")) {
            token.ThrowIfCancellationRequested();
            if (element.Attribute("name") is not XAttribute namedAnchor) continue;
            string anchor = namedAnchor.Value;
            namedAnchor.Remove();
            if (anchor.Length == 0 || EpubContentIdentifiers.GetIdentifiers(element).Contains(anchor, StringComparer.Ordinal)) continue;
            if (!anchorIds.Add(anchor))
                AddDiagnostic(diagnostics, "EPUB_IMPORT_ID_REFERENCE_INVALID", "A legacy named anchor collides with an existing destination; its alias was omitted.", anchor, OfficeConversionLossKind.Failure);
            else if (!EpubContentIdentifiers.GetIdentifiers(element).Any()) element.SetAttributeValue("id", anchor);
            else element.AddFirst(new XElement(Xhtml + "span", new XAttribute("id", anchor)));
        }
    }
}
