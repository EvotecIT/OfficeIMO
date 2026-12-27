namespace OfficeIMO.OpenDocument;

/// <summary>
/// The first programs that wrote OpenDocument named the manifest the way OpenOffice.org 1 did, and took lengths, fonts and
/// margins from the original SVG and XSL namespaces instead of the OpenDocument ones.
/// </summary>
internal static class OdfEarlierNamespaces {
    private static readonly Dictionary<XNamespace, XNamespace> Current = new() {
        ["http://openoffice.org/2001/manifest"] = OdfNamespaces.Manifest,
        ["http://www.w3.org/2000/svg"] = OdfNamespaces.Svg,
        ["http://www.w3.org/1999/XSL/Format"] = OdfNamespaces.Fo
    };

    internal static bool AppliesTo(string part) =>
        part is "content.xml" or "styles.xml" or "META-INF/manifest.xml" ||
        part.EndsWith("/content.xml", StringComparison.Ordinal) || part.EndsWith("/styles.xml", StringComparison.Ordinal);

    /// <summary>Gives elements and attributes their current names. Returns whether there were any earlier ones.</summary>
    internal static bool Replace(XElement root) {
        bool replaced = false;
        foreach (XElement element in root.DescendantsAndSelf()) {
            if (Current.TryGetValue(element.Name.Namespace, out XNamespace? name)) {
                element.Name = name + element.Name.LocalName;
                replaced = true;
            }
            if (!element.Attributes().Any(IsEarlier)) continue;
            element.ReplaceAttributes(element.Attributes().Select(attribute => !IsEarlier(attribute) ? attribute
                : attribute.IsNamespaceDeclaration ? new XAttribute(attribute.Name, Current[attribute.Value].NamespaceName)
                : new XAttribute(Current[attribute.Name.Namespace] + attribute.Name.LocalName, attribute.Value)).ToArray());
            replaced = true;
        }
        return replaced;

        static bool IsEarlier(XAttribute attribute) => attribute.IsNamespaceDeclaration
            ? attribute.Value.Length > 0 && Current.ContainsKey(attribute.Value) : Current.ContainsKey(attribute.Name.Namespace);
    }
}
