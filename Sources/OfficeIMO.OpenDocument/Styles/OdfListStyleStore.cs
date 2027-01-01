namespace OfficeIMO.OpenDocument;

internal static class OdfListStyleStore {
    internal static string Create(OdfDocument document, bool ordered, string partPath = "content.xml", int listLevel = 1) {
        if (listLevel < 1 || listLevel > 10) throw new ArgumentOutOfRangeException(nameof(listLevel));
        XElement level = ordered
            ? new XElement(OdfNamespaces.Text + "list-level-style-number",
                new XAttribute(OdfNamespaces.Text + "level", listLevel), new XAttribute(OdfNamespaces.Style + "num-format", "1"), new XAttribute(OdfNamespaces.Style + "num-suffix", "."))
            : new XElement(OdfNamespaces.Text + "list-level-style-bullet",
                new XAttribute(OdfNamespaces.Text + "level", listLevel), new XAttribute(OdfNamespaces.Text + "bullet-char", "•"));
        level.Add(new XElement(OdfNamespaces.Style + "list-level-properties",
            new XAttribute(OdfNamespaces.Text + "space-before", (listLevel - 1) * 18 + "pt"),
            new XAttribute(OdfNamespaces.Text + "min-label-width", "18pt"),
            new XAttribute(OdfNamespaces.Text + "min-label-distance", "3pt")));
        return Add(document, partPath, level);
    }

    /// <summary>Adds an automatic list style with these levels and returns its name.</summary>
    internal static string Add(OdfDocument document, string partPath, params XElement[] levels) {
        XDocument xml = document.GetXml(partPath);
        XElement root = xml.Root ?? throw new InvalidDataException($"OpenDocument part '{partPath}' has no root element.");
        XElement styles = OdfXmlContainers.Ensure(root, OdfNamespaces.Office + "automatic-styles");
        // A new automatic definition must not shadow a referenced common list style.
        // Reserve both parts as flat serialization combines their automatic definitions.
        var existingNames = new HashSet<string>(new[] { "content.xml", "styles.xml" }
            .Where(document.Package.ContainsEntry).SelectMany(part => document.GetXml(part).Root!.Elements()
                .Where(container => container.Name == OdfNamespaces.Office + "automatic-styles" || container.Name == OdfNamespaces.Office + "styles")
                .SelectMany(container => container.Elements(OdfNamespaces.Text + "list-style")))
            .Select(element => (string?)element.Attribute(OdfNamespaces.Style + "name"))
            .Where(value => !string.IsNullOrEmpty(value))!, StringComparer.Ordinal);
        int index = 1; string name;
        do { name = "ofList" + index++.ToString("D4", CultureInfo.InvariantCulture); } while (existingNames.Contains(name));
        styles.Add(new XElement(OdfNamespaces.Text + "list-style", new XAttribute(OdfNamespaces.Style + "name", name), levels));
        document.MarkPartDirty(partPath);
        return name;
    }

    internal static bool IsOrdered(OdfDocument document, string? styleName, string partPath = "content.xml", int level = 1) {
        XElement? style = Resolve(document, styleName, partPath);
        XElement? levelStyle = FindLevel(style, level);
        return levelStyle != null ? levelStyle.Name == OdfNamespaces.Text + "list-level-style-number" :
            style?.Elements().Any(element => element.Name == OdfNamespaces.Text + "list-level-style-number") == true;
    }

    internal static XElement? Resolve(OdfDocument document, string? styleName, string partPath) {
        if (string.IsNullOrWhiteSpace(styleName)) return null;
        XElement? style = Find(document, partPath, OdfNamespaces.Office + "automatic-styles", styleName!);
        if (style == null && !string.Equals(partPath, "styles.xml", StringComparison.Ordinal) && document.Package.ContainsEntry("styles.xml")) {
            style = Find(document, "styles.xml", OdfNamespaces.Office + "automatic-styles", styleName!) ??
                Find(document, "styles.xml", OdfNamespaces.Office + "styles", styleName!);
        } else if (style == null && string.Equals(partPath, "styles.xml", StringComparison.Ordinal)) {
            style = Find(document, "styles.xml", OdfNamespaces.Office + "styles", styleName!);
        }
        return style;
    }

    internal static XElement? FindLevel(XElement? style, int level, bool exact = false) {
        if (style == null) return null;
        XElement? fallback = null;
        int closest = 0;
        foreach (var element in style.Elements()) {
            if (!int.TryParse((string?)element.Attribute(OdfNamespaces.Text + "level"), NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out int definedLevel)) continue;
            if (definedLevel == level) return element;
            if (!exact && definedLevel > closest && definedLevel < level) {
                closest = definedLevel;
                fallback = element;
            }
        }
        return fallback;
    }

    private static XElement? Find(OdfDocument document, string partPath, XName containerName, string styleName) {
        XElement? container = document.GetXml(partPath).Root?.Element(containerName);
        return container?.Elements(OdfNamespaces.Text + "list-style")
            .FirstOrDefault(element => string.Equals((string?)element.Attribute(OdfNamespaces.Style + "name"), styleName, StringComparison.Ordinal));
    }
}
