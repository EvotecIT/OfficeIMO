namespace OfficeIMO.OpenDocument;

/// <summary>Indexes and creates named and automatic ODF styles without detaching them from package XML.</summary>
public sealed partial class OdfStyleRepository {
    private readonly OdfDocument _document;
    private readonly object _indexLock = new object();
    private LookupIndex? _lookupIndex;
    private readonly Dictionary<XElement, Dictionary<string, XElement>> _dataStyles = new();
    private int _dataStylesVersion = -1;
    private readonly Dictionary<XElement, (Dictionary<XElement, long> Starts, long Count)> _tablePositions = new();
    private int _tablePositionsVersion = -1;
    private HashSet<string>? _allocatedNames;
    private int _allocatedNamesVersion = -1;
    private readonly Dictionary<string, int> _nextAutomaticIndex = new Dictionary<string, int>(StringComparer.Ordinal);

    internal OdfStyleRepository(OdfDocument document) {
        _document = document;
    }

    /// <summary>Enumerates common styles from <c>styles.xml</c>.</summary>
    public IReadOnlyList<OdfStyle> Named => EnumerateContainer("styles.xml", OdfNamespaces.Office + "styles", false);

    /// <summary>Enumerates automatic styles from both <c>content.xml</c> and <c>styles.xml</c>.</summary>
    public IReadOnlyList<OdfStyle> Automatic {
        get {
            var styles = new List<OdfStyle>();
            styles.AddRange(EnumerateContainer("content.xml", OdfNamespaces.Office + "automatic-styles", true));
            styles.AddRange(EnumerateContainer("styles.xml", OdfNamespaces.Office + "automatic-styles", true));
            return styles;
        }
    }

    /// <summary>Finds a style by family and name, preferring content automatic styles.</summary>
    public OdfStyle? Find(OdfStyleFamily family, string name) {
        if (string.IsNullOrWhiteSpace(name)) return null;
        return GetLookupIndex().All.TryGetValue((family, name), out OdfStyle? style) ? style : null;
    }

    internal OdfStyle? FindDefault(OdfStyleFamily family) {
        return GetLookupIndex().Defaults.TryGetValue(family, out XElement? element)
            ? new OdfStyle(_document, element, "styles.xml", false) : null;
    }

    /// <summary>Gets or creates the native default style for an owning format adapter.</summary>
    internal OdfStyle GetOrCreateDefault(OdfStyleFamily family) {
        OdfStyle? existing = FindDefault(family);
        if (existing != null) return existing;
        var element = new XElement(OdfNamespaces.Style + "default-style",
            new XAttribute(OdfNamespaces.Style + "family", FamilyToken(family)));
        GetContainer("styles.xml", OdfNamespaces.Office + "styles").Add(element);
        _document.MarkPartDirty("styles.xml");
        return new OdfStyle(_document, element, "styles.xml", false);
    }

    /// <summary>Finds an automatic style within its owning package part before falling back to common styles.</summary>
    internal OdfStyle? FindInPart(OdfStyleFamily family, string name, string partPath) {
        if (string.IsNullOrWhiteSpace(name)) return null;
        return FindAutomaticInPart(family, name, partPath) ?? FindNamed(family, name);
    }

    internal XElement? FindDefaultProperties(OdfStyleFamily family, XName propertiesName) =>
        GetLookupIndex().Defaults.TryGetValue(family, out XElement? style)
            ? style.Element(propertiesName) : null;

    /// <summary>Creates a common named style in <c>styles.xml</c>.</summary>
    public OdfStyle CreateNamed(string name, OdfStyleFamily family, string? parentStyleName = null) {
        ValidateStyleName(name);
        if (!string.IsNullOrWhiteSpace(parentStyleName)) ValidateStyleName(parentStyleName!);
        if (Find(family, name) != null) throw new InvalidOperationException($"A {family} style named '{name}' already exists.");
        XElement container = GetContainer("styles.xml", OdfNamespaces.Office + "styles");
        XElement element = CreateStyleElement(name, family, parentStyleName);
        container.Add(element);
        _allocatedNames?.Add(name);
        _document.MarkPartDirty("styles.xml");
        return new OdfStyle(_document, element, "styles.xml", false);
    }

    /// <summary>Creates a collision-free automatic style in <c>content.xml</c>.</summary>
    public OdfStyle CreateAutomatic(OdfStyleFamily family, string prefix = "of", string? parentStyleName = null) {
        return CreateAutomaticIn("content.xml", family, prefix, parentStyleName);
    }

    internal OdfStyle CreateAutomaticIn(string partPath, OdfStyleFamily family, string prefix, string? parentStyleName) {
        if (!string.IsNullOrWhiteSpace(parentStyleName)) ValidateStyleName(parentStyleName!);
        if (string.IsNullOrWhiteSpace(prefix)) prefix = "of";
        string normalized = new string(prefix.Where(character => char.IsLetterOrDigit(character) || character == '_' || character == '-').ToArray());
        if (normalized.Length == 0 || !char.IsLetter(normalized[0])) normalized = "of" + normalized;
        if (_allocatedNames == null || _allocatedNamesVersion != _document.Package.ExternalXmlEditVersion) {
            _allocatedNames = new HashSet<string>(Named.Concat(Automatic).Select(style => style.Name), StringComparer.Ordinal);
            _allocatedNamesVersion = _document.Package.ExternalXmlEditVersion;
            _nextAutomaticIndex.Clear();
        }
        int index = _nextAutomaticIndex.TryGetValue(normalized, out int nextIndex) ? nextIndex : 1;
        string name;
        do {
            name = normalized + index.ToString("D4", CultureInfo.InvariantCulture);
            index++;
        } while (!_allocatedNames.Add(name));
        _nextAutomaticIndex[normalized] = index;

        XElement container = GetContainer(partPath, OdfNamespaces.Office + "automatic-styles");
        XElement element = CreateStyleElement(name, family, parentStyleName);
        container.Add(element);
        _document.MarkPartDirty(partPath);
        return new OdfStyle(_document, element, partPath, true);
    }

    /// <summary>Resolves a style and its parent chain from most specific to least specific.</summary>
    public IReadOnlyList<OdfStyle> Resolve(OdfStyle style) {
        ArgumentNullException.ThrowIfNull(style);
        var result = new List<OdfStyle>();
        var visited = new HashSet<XElement>();
        OdfStyle? current = style;
        while (current != null) {
            if (!visited.Add(current.Element)) {
                _document.AddDiagnostic(new OdfDiagnostic("ODF203", OfficeDiagnosticSeverity.Warning,
                    $"Style parent cycle detected at '{current.Name}'.", current.PartPath));
                break;
            }
            result.Add(current);
            // ODF parents are common styles even when an automatic style has the same name.
            current = string.IsNullOrEmpty(current.ParentStyleName) ? null : FindNamed(current.Family, current.ParentStyleName!);
        }
        return result;
    }

    /// <summary>Whether a table style, or the nearest parent that says so, hides its table.</summary>
    internal bool HidesTable(OdfStyle? style) =>
        style != null && Resolve(style).Select(static candidate => candidate.HidesTable).FirstOrDefault(static hides => hides != null) == true;

    internal IEnumerable<OdfStyle> ResolveWithDefault(OdfStyle? style, OdfStyleFamily family) {
        if (style != null) foreach (OdfStyle candidate in Resolve(style)) yield return candidate;
        OdfStyle? fallback = FindDefault(family);
        if (fallback != null) yield return fallback;
    }

    internal OdfColor? ResolveTextBackgroundColor(OdfStyle? style) =>
        ResolveColorOverride(style, static candidate => candidate.TryGetTextBackgroundColor(out OdfColor? color)
            ? (true, color)
            : (false, null));

    internal OdfColor? ResolveBackgroundColor(OdfStyle? style) =>
        ResolveColorOverride(style, static candidate => candidate.TryGetBackgroundColor(out OdfColor? color)
            ? (true, color)
            : (false, null));

    internal OdfColor? ResolveCellBackgroundColor(OdfStyle? style) {
        if (style != null) {
            foreach (OdfStyle candidate in Resolve(style)) {
                if (candidate.TryGetBackgroundColor(out OdfColor? color)) return color;
            }
        }
        OdfStyle? defaultStyle = FindDefault(OdfStyleFamily.TableCell);
        return defaultStyle != null && defaultStyle.TryGetBackgroundColor(out OdfColor? inherited)
            ? inherited : null;
    }

    internal string? ResolveFontFaceFamily(string? fontName, string preferredPartPath) {
        if (string.IsNullOrWhiteSpace(fontName)) return null;
        foreach (string partPath in new[] { preferredPartPath, "styles.xml", "content.xml" }.Distinct(StringComparer.Ordinal)) {
            if (!_document.Package.ContainsEntry(partPath)) continue;
            XElement? declarations = _document.GetXml(partPath).Root?
                .Element(OdfNamespaces.Office + "font-face-decls");
            XElement? face = declarations?.Elements(OdfNamespaces.Style + "font-face")
                .FirstOrDefault(element => string.Equals(
                    (string?)element.Attribute(OdfNamespaces.Style + "name"),
                    fontName,
                    StringComparison.Ordinal));
            string? family = OdfStyle.NormalizeFontFamily(
                (string?)face?.Attribute(OdfNamespaces.Svg + "font-family"));
            if (family != null) return family;
        }
        return null;
    }

    private OdfColor? ResolveColorOverride(OdfStyle? style,
        Func<OdfStyle, (bool HasValue, OdfColor? Color)> read) {
        if (style == null) return null;
        foreach (OdfStyle candidate in ResolveWithDefault(style, style.Family)) {
            (bool hasValue, OdfColor? color) = read(candidate);
            if (hasValue) return color;
        }
        return null;
    }

    internal OdfStyle EnsureAutomaticStyle(XElement owner, XName styleAttribute, OdfStyleFamily family, string prefix, string partPath = "content.xml") {
        string? existingName = (string?)owner.Attribute(styleAttribute);
        OdfStyle? existing = existingName == null ? null : FindInPart(family, existingName, partPath);
        if (existing != null && existing.IsAutomatic && existing.PartPath == partPath &&
            IsUniquelyReferenced(owner, styleAttribute, existingName!, partPath, family)) return existing;

        OdfStyle created = existing != null && existing.IsAutomatic
            ? CloneAutomaticIn(partPath, family, prefix, existing)
            : CreateAutomaticIn(partPath, family, prefix, existingName);
        owner.SetAttributeValue(styleAttribute, created.Name);
        _document.MarkPartDirty(partPath);
        return created;
    }

    private OdfStyle CloneAutomaticIn(string partPath, OdfStyleFamily family, string prefix, OdfStyle source) {
        OdfStyle clone = CreateAutomaticIn(partPath, family, prefix, null);
        foreach (XAttribute attribute in source.Element.Attributes()) {
            if (attribute.Name == OdfNamespaces.Style + "name" || attribute.Name == OdfNamespaces.Style + "family") continue;
            clone.Element.SetAttributeValue(attribute.Name, attribute.Value);
        }
        clone.Element.Add(source.Element.Nodes().Select(node => CloneNode(node)));
        return clone;
    }

    private bool IsUniquelyReferenced(XElement owner, XName styleAttribute, string styleName,
        string partPath, OdfStyleFamily family) {
        XDocument document = _document.GetXml(partPath);
        if (!ReferenceEquals(owner.Document, document)) return false;
        int references = document.Descendants()
            .Count(element => string.Equals((string?)element.Attribute(styleAttribute), styleName, StringComparison.Ordinal));
        if (family == OdfStyleFamily.Paragraph && styleAttribute != OdfNamespaces.Draw + "text-style-name") {
            references += document.Descendants().Count(element => string.Equals(
                (string?)element.Attribute(OdfNamespaces.Draw + "text-style-name"), styleName, StringComparison.Ordinal));
        }
        if (family == OdfStyleFamily.Paragraph && styleAttribute != OdfNamespaces.Text + "style-name") {
            references += document.Descendants().Count(element => string.Equals(
                (string?)element.Attribute(OdfNamespaces.Text + "style-name"), styleName, StringComparison.Ordinal));
        }
        if (family == OdfStyleFamily.TableCell) {
            references += document.Descendants()
                .Count(element => (element.Name == OdfNamespaces.Table + "table-row" ||
                                   element.Name == OdfNamespaces.Table + "table-column") &&
                    string.Equals((string?)element.Attribute(OdfNamespaces.Table + "default-cell-style-name"),
                        styleName, StringComparison.Ordinal));
        }
        return references == 1;
    }

    private OdfStyle? FindAutomaticInPart(OdfStyleFamily family, string name, string partPath) =>
        GetLookupIndex().Automatic.TryGetValue((partPath, family, name), out OdfStyle? style) ? style : null;

    /// <summary>Finds a common style without admitting an automatic style with the same name.</summary>
    internal OdfStyle? FindNamed(OdfStyleFamily family, string name) =>
        GetLookupIndex().Named.TryGetValue((family, name), out OdfStyle? style) ? style : null;

    /// <summary>Finds a table template, which belongs to the common styles, by name.</summary>
    internal XElement? FindTableTemplate(string name) => GetLookupIndex().TableTemplates.TryGetValue(name, out XElement? template) ? template : null;

    /// <summary>
    /// Finds which row of a table, or cell of a row, an element is, and how many there are. The positions of a container are
    /// counted once, until the content changes.
    /// </summary>
    internal (long Index, long Count) FindTablePosition(XElement container, XElement element, Func<XElement, IEnumerable<XElement>> read, string repeat) {
        lock (_indexLock) {
            // Tables of master pages are in styles.xml. This version counts the changes of both parts.
            int version = _document.Package.StyleLookupVersion;
            if (_tablePositionsVersion != version) {
                _tablePositions.Clear();
                _tablePositionsVersion = version;
            }
            if (!_tablePositions.TryGetValue(container, out (Dictionary<XElement, long> Starts, long Count) positions)) {
                var starts = new Dictionary<XElement, long>();
                long count = 0;
                foreach (XElement item in read(container)) {
                    starts[item] = count;
                    count += OdsRepeatModel.Read(item, OdfNamespaces.Table + repeat);
                }
                _tablePositions.Add(container, positions = (starts, count));
            }
            return (positions.Starts.TryGetValue(element, out long index) ? index : 0L, positions.Count);
        }
    }

    /// <summary>Finds a number, date or text format by name among the styles of <paramref name="container"/>.</summary>
    internal XElement? FindDataStyle(XElement container, string name) {
        lock (_indexLock) {
            int version = _document.Package.StyleLookupVersion;
            if (_dataStylesVersion != version) {
                _dataStyles.Clear();
                _dataStylesVersion = version;
            }
            if (!_dataStyles.TryGetValue(container, out Dictionary<string, XElement>? byName)) {
                byName = new Dictionary<string, XElement>(StringComparer.Ordinal);
                foreach (XElement style in container.Elements().Where(static element => element.Name.Namespace == OdfNamespaces.Number)) {
                    string? key = (string?)style.Attribute(OdfNamespaces.Style + "name");
                    if (key != null && !byName.ContainsKey(key)) byName.Add(key, style);
                }
                _dataStyles.Add(container, byName);
            }
            return byName.TryGetValue(name, out XElement? found) ? found : null;
        }
    }

    private LookupIndex GetLookupIndex() {
        lock (_indexLock) {
            int version = _document.Package.StyleLookupVersion;
            if (_lookupIndex != null && _lookupIndex.Version == version) return _lookupIndex;
            var automatic = new Dictionary<(string Part, OdfStyleFamily Family, string Name), OdfStyle>();
            var named = new Dictionary<(OdfStyleFamily Family, string Name), OdfStyle>();
            var all = new Dictionary<(OdfStyleFamily Family, string Name), OdfStyle>();
            foreach (string part in new[] { "content.xml", "styles.xml" }) {
                foreach (OdfStyle style in EnumerateContainer(part, OdfNamespaces.Office + "automatic-styles", true)) {
                    var key = (style.Family, style.Name);
                    if (!automatic.ContainsKey((part, style.Family, style.Name)))
                        automatic.Add((part, style.Family, style.Name), style);
                    if (!all.ContainsKey(key)) all.Add(key, style);
                }
            }
            foreach (OdfStyle style in EnumerateContainer("styles.xml", OdfNamespaces.Office + "styles", false)) {
                var key = (style.Family, style.Name);
                if (!named.ContainsKey(key)) named.Add(key, style);
                if (!all.ContainsKey(key)) all.Add(key, style);
            }
            var defaults = new Dictionary<OdfStyleFamily, XElement>();
            if (_document.Package.ContainsEntry("styles.xml")) {
                XElement? container = _document.GetXml("styles.xml").Root?
                    .Element(OdfNamespaces.Office + "styles");
                if (container != null) {
                    foreach (XElement style in container.Elements(OdfNamespaces.Style + "default-style")) {
                        if (TryParseFamily((string?)style.Attribute(OdfNamespaces.Style + "family"), out OdfStyleFamily family)
                            && !defaults.ContainsKey(family)) defaults.Add(family, style);
                    }
                }
            }
            var templates = new Dictionary<string, XElement>(StringComparer.Ordinal);
            if (_document.GetExistingXml("styles.xml")?.Root?.Element(OdfNamespaces.Office + "styles") is { } common)
                foreach (XElement template in common.Elements(OdfNamespaces.Table + "table-template"))
                    if (((string?)template.Attribute(OdfNamespaces.Table + "name") ?? (string?)template.Attribute(OdfNamespaces.Text + "style-name")) is { } name && !templates.ContainsKey(name))
                        templates.Add(name, template);
            _lookupIndex = new LookupIndex(version, automatic, named, all, defaults, templates);
            return _lookupIndex;
        }
    }

    private sealed class LookupIndex {
        internal LookupIndex(int version,
            Dictionary<(string Part, OdfStyleFamily Family, string Name), OdfStyle> automatic,
            Dictionary<(OdfStyleFamily Family, string Name), OdfStyle> named,
            Dictionary<(OdfStyleFamily Family, string Name), OdfStyle> all,
            Dictionary<OdfStyleFamily, XElement> defaults, Dictionary<string, XElement> tableTemplates) {
            Version = version; Automatic = automatic; Named = named; All = all; Defaults = defaults; TableTemplates = tableTemplates;
        }
        internal int Version { get; }
        internal Dictionary<(string Part, OdfStyleFamily Family, string Name), OdfStyle> Automatic { get; }
        internal Dictionary<(OdfStyleFamily Family, string Name), OdfStyle> Named { get; }
        internal Dictionary<(OdfStyleFamily Family, string Name), OdfStyle> All { get; }
        internal Dictionary<OdfStyleFamily, XElement> Defaults { get; }
        internal Dictionary<string, XElement> TableTemplates { get; }
    }

    private static XNode CloneNode(XNode node) {
        if (node is XElement element) return new XElement(element);
        if (node is XCData cdata) return new XCData(cdata.Value);
        if (node is XText text) return new XText(text.Value);
        if (node is XComment comment) return new XComment(comment.Value);
        if (node is XProcessingInstruction instruction) return new XProcessingInstruction(instruction.Target, instruction.Data);
        throw new InvalidDataException($"Unsupported style XML node type '{node.NodeType}'.");
    }

    internal static string FamilyToken(OdfStyleFamily family) {
        switch (family) {
            case OdfStyleFamily.Text: return "text";
            case OdfStyleFamily.Paragraph: return "paragraph";
            case OdfStyleFamily.Table: return "table";
            case OdfStyleFamily.TableRow: return "table-row";
            case OdfStyleFamily.TableColumn: return "table-column";
            case OdfStyleFamily.TableCell: return "table-cell";
            case OdfStyleFamily.Graphic: return "graphic";
            case OdfStyleFamily.Presentation: return "presentation";
            case OdfStyleFamily.DrawingPage: return "drawing-page";
            case OdfStyleFamily.Chart: return "chart";
            default: throw new ArgumentOutOfRangeException(nameof(family));
        }
    }

    internal static bool TryParseFamily(string? value, out OdfStyleFamily family) {
        foreach (OdfStyleFamily candidate in global::OfficeIMO.Internal.EnumCompat.GetValues<OdfStyleFamily>()) {
            if (string.Equals(FamilyToken(candidate), value, StringComparison.Ordinal)) {
                family = candidate;
                return true;
            }
        }
        family = default;
        return false;
    }

    private IReadOnlyList<OdfStyle> EnumerateContainer(string partPath, XName containerName, bool automatic) {
        if (!_document.Package.ContainsEntry(partPath)) return Array.Empty<OdfStyle>();
        XDocument xml = _document.GetXml(partPath);
        XElement? root = xml.Root;
        XElement? container = root?.Element(containerName);
        if (container == null) return Array.Empty<OdfStyle>();
        return container.Elements(OdfNamespaces.Style + "style")
            .Where(element => TryParseFamily((string?)element.Attribute(OdfNamespaces.Style + "family"), out _))
            .Select(element => new OdfStyle(_document, element, partPath, automatic))
            .ToList();
    }

    private XElement GetContainer(string partPath, XName name) {
        XDocument xml = _document.GetXml(partPath);
        XElement root = xml.Root ?? throw new InvalidDataException($"OpenDocument part '{partPath}' has no root element.");
        XElement? container = root.Element(name);
        if (container == null) {
            container = OdfXmlContainers.Ensure(root, name);
            _document.MarkPartDirty(partPath);
        }
        return container;
    }

    private static XElement CreateStyleElement(string name, OdfStyleFamily family, string? parentStyleName) {
        var element = new XElement(OdfNamespaces.Style + "style",
            new XAttribute(OdfNamespaces.Style + "name", name),
            new XAttribute(OdfNamespaces.Style + "family", FamilyToken(family)));
        if (!string.IsNullOrWhiteSpace(parentStyleName)) {
            element.SetAttributeValue(OdfNamespaces.Style + "parent-style-name", parentStyleName);
        }
        return element;
    }

    internal static void ValidateStyleName(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        try { XmlConvert.VerifyNCName(name); }
        catch (XmlException exception) { throw new ArgumentException("Style names must be XML NCNames.", nameof(name), exception); }
    }
}
