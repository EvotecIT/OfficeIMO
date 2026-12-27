namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed ODT page layout and its standard master page.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdtPageLayout {
    private readonly OdtDocument _document;
    private readonly XElement _layout;
    private readonly XElement _properties;
    private readonly XElement _master;
    private OdtPageMargins? _margins;

    internal OdtPageLayout(OdtDocument document, XElement layout, XElement properties, XElement master) {
        _document = document;
        _layout = layout;
        _properties = properties;
        _master = master;
    }

    /// <summary>Page width.</summary>
    public OfficeLength Width {
        get => ReadLength(OdfNamespaces.Fo + "page-width", "21cm", useCommonMargin: false);
        set => Set(OdfNamespaces.Fo + "page-width", OdfLength.From(value).ToString());
    }
    /// <summary>Page height.</summary>
    public OfficeLength Height {
        get => ReadLength(OdfNamespaces.Fo + "page-height", "29.7cm", useCommonMargin: false);
        set => Set(OdfNamespaces.Fo + "page-height", OdfLength.From(value).ToString());
    }
    /// <summary>Page margins. Values not stored in the file read as the 2 cm default.</summary>
    public OdtPageMargins Margins => _margins ??= new OdtPageMargins(this);
    internal OfficeLength MarginTop {
        get => ReadLength(OdfNamespaces.Fo + "margin-top", "2cm");
        set => Set(OdfNamespaces.Fo + "margin-top", OdfLength.From(value).ToString());
    }
    internal OfficeLength MarginBottom {
        get => ReadLength(OdfNamespaces.Fo + "margin-bottom", "2cm");
        set => Set(OdfNamespaces.Fo + "margin-bottom", OdfLength.From(value).ToString());
    }
    internal OfficeLength MarginLeft {
        get => ReadLength(OdfNamespaces.Fo + "margin-left", "2cm");
        set => Set(OdfNamespaces.Fo + "margin-left", OdfLength.From(value).ToString());
    }
    internal OfficeLength MarginRight {
        get => ReadLength(OdfNamespaces.Fo + "margin-right", "2cm");
        set => Set(OdfNamespaces.Fo + "margin-right", OdfLength.From(value).ToString());
    }
    /// <summary>Master-page header content.</summary>
    public OdtHeaderFooter Header => GetHeaderFooter(OdfNamespaces.Style + "header");
    /// <summary>Master-page footer content.</summary>
    public OdtHeaderFooter Footer => GetHeaderFooter(OdfNamespaces.Style + "footer");
    /// <summary>Whether the master already defines a default header.</summary>
    public bool HasHeader => _master.Element(OdfNamespaces.Style + "header") != null;
    /// <summary>Whether the master already defines a default footer.</summary>
    public bool HasFooter => _master.Element(OdfNamespaces.Style + "footer") != null;
    /// <summary>First-page header content, when the master defines a distinct first page.</summary>
    public OdtHeaderFooter? FirstHeader => FindHeaderFooter(OdfNamespaces.Style + "header-first");
    /// <summary>First-page footer content, when the master defines a distinct first page.</summary>
    public OdtHeaderFooter? FirstFooter => FindHeaderFooter(OdfNamespaces.Style + "footer-first");
    /// <summary>Left-page header content, used for even pages in a standard left-to-right document.</summary>
    public OdtHeaderFooter? LeftHeader => FindHeaderFooter(OdfNamespaces.Style + "header-left");
    /// <summary>Left-page footer content, used for even pages in a standard left-to-right document.</summary>
    public OdtHeaderFooter? LeftFooter => FindHeaderFooter(OdfNamespaces.Style + "footer-left");

    /// <summary>Creates or returns the distinct first-page header.</summary>
    public OdtHeaderFooter EnsureFirstHeader() => GetHeaderFooter(OdfNamespaces.Style + "header-first");
    /// <summary>Creates or returns the distinct first-page footer.</summary>
    public OdtHeaderFooter EnsureFirstFooter() => GetHeaderFooter(OdfNamespaces.Style + "footer-first");
    /// <summary>Creates or returns the left-page header.</summary>
    public OdtHeaderFooter EnsureLeftHeader() => GetHeaderFooter(OdfNamespaces.Style + "header-left");
    /// <summary>Creates or returns the left-page footer.</summary>
    public OdtHeaderFooter EnsureLeftFooter() => GetHeaderFooter(OdfNamespaces.Style + "footer-left");

    internal string? MasterPageName => (string?)_master.Attribute(OdfNamespaces.Style + "name");

    /// <summary>The page style of the page after one with this page style, when it is another one.</summary>
    internal string? FollowingMasterPageName => (string?)_master.Attribute(OdfNamespaces.Style + "next-style-name");

    /// <summary>Finds the page style with a name, without changing the document.</summary>
    internal static IReadOnlyDictionary<string, OdtPageLayout> Index(OdtDocument document) {
        XElement? root = document.GetExistingXml("styles.xml")?.Root;
        var layouts = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (XElement layout in root?.Element(OdfNamespaces.Office + "automatic-styles")?.Elements(OdfNamespaces.Style + "page-layout") ?? Enumerable.Empty<XElement>())
            if ((string?)layout.Attribute(OdfNamespaces.Style + "name") is string name && !layouts.ContainsKey(name))
                layouts.Add(name, layout);
        var result = new Dictionary<string, OdtPageLayout>(StringComparer.Ordinal);
        var seen = new HashSet<string>(StringComparer.Ordinal);
        foreach (XElement master in root?.Element(OdfNamespaces.Office + "master-styles")?.Elements(OdfNamespaces.Style + "master-page") ?? Enumerable.Empty<XElement>())
            if ((string?)master.Attribute(OdfNamespaces.Style + "name") is string name && seen.Add(name) &&
                (string?)master.Attribute(OdfNamespaces.Style + "page-layout-name") is string key && layouts.TryGetValue(key, out XElement? layout) &&
                layout.Element(OdfNamespaces.Style + "page-layout-properties") is { } properties)
                result.Add(name, new OdtPageLayout(document, layout, properties, master));
        return result;
    }

    internal static OdtPageLayout GetOrCreate(OdtDocument document) {
        bool changed = false;
        XDocument stylesXml = document.Package.EnsureXml("styles.xml",
            OdfPackageTemplates.CreateStyles(document.Version), "text/xml");
        XElement root = stylesXml.Root ?? throw new InvalidDataException("OpenDocument styles have no root element.");
        XElement automatic = root.Element(OdfNamespaces.Office + "automatic-styles") ?? new XElement(OdfNamespaces.Office + "automatic-styles");
        if (automatic.Parent == null) { root.Add(automatic); changed = true; }
        XElement masters = root.Element(OdfNamespaces.Office + "master-styles") ?? new XElement(OdfNamespaces.Office + "master-styles");
        if (masters.Parent == null) { root.Add(masters); changed = true; }

        XElement? master = masters.Elements(OdfNamespaces.Style + "master-page").FirstOrDefault();
        string? layoutName = (string?)master?.Attribute(OdfNamespaces.Style + "page-layout-name");
        XElement? layout = layoutName == null ? null : automatic.Elements(OdfNamespaces.Style + "page-layout")
            .FirstOrDefault(item => (string?)item.Attribute(OdfNamespaces.Style + "name") == layoutName);
        if (layout == null) {
            layoutName = "ofPage1";
            layout = new XElement(OdfNamespaces.Style + "page-layout",
                new XAttribute(OdfNamespaces.Style + "name", layoutName),
                new XElement(OdfNamespaces.Style + "page-layout-properties",
                    new XAttribute(OdfNamespaces.Fo + "page-width", "21cm"),
                    new XAttribute(OdfNamespaces.Fo + "page-height", "29.7cm"),
                    new XAttribute(OdfNamespaces.Style + "print-orientation", "portrait"),
                    new XAttribute(OdfNamespaces.Fo + "margin", "2cm")));
            automatic.Add(layout);
            changed = true;
        }
        if (master == null) {
            master = new XElement(OdfNamespaces.Style + "master-page",
                new XAttribute(OdfNamespaces.Style + "name", "Standard"),
                new XAttribute(OdfNamespaces.Style + "page-layout-name", layoutName!));
            masters.Add(master);
            changed = true;
        }
        XElement properties = layout.Element(OdfNamespaces.Style + "page-layout-properties")
            ?? new XElement(OdfNamespaces.Style + "page-layout-properties");
        if (properties.Parent == null) { layout.Add(properties); changed = true; }
        if (changed) document.MarkPartDirty("styles.xml");
        return new OdtPageLayout(document, layout, properties, master);
    }

    private OdtHeaderFooter GetHeaderFooter(XName name) {
        XElement? element = _master.Element(name);
        if (element == null) {
            if (name == OdfNamespaces.Style + "header-left" || name == OdfNamespaces.Style + "header-first")
                GetHeaderFooter(OdfNamespaces.Style + "header");
            if (name == OdfNamespaces.Style + "footer-left" || name == OdfNamespaces.Style + "footer-first")
                GetHeaderFooter(OdfNamespaces.Style + "footer");
            element = new XElement(name);
            int order = HeaderFooterOrder(name);
            XElement? following = _master.Elements().FirstOrDefault(child => HeaderFooterOrder(child.Name) > order);
            if (following == null) _master.Add(element);
            else following.AddBeforeSelf(element);
            Dirty();
        }
        return new OdtHeaderFooter(_document, element);
    }

    private static int HeaderFooterOrder(XName name) {
        if (name == OdfNamespaces.Style + "header") return 0;
        if (name == OdfNamespaces.Style + "header-left") return 1;
        if (name == OdfNamespaces.Style + "header-first") return 2;
        if (name == OdfNamespaces.Style + "footer") return 3;
        if (name == OdfNamespaces.Style + "footer-left") return 4;
        if (name == OdfNamespaces.Style + "footer-first") return 5;
        return 6;
    }

    private OdtHeaderFooter? FindHeaderFooter(XName name) {
        XElement? element = _master.Element(name);
        return element == null ? null : new OdtHeaderFooter(_document, element);
    }

    /// <summary>How many page sizes and margins hold a value that is no absolute length, and so read as their default.</summary>
    internal int CountUnreadableLengths() {
        int count = 0;
        foreach (string name in new[] { "page-width", "page-height", "margin-top", "margin-bottom", "margin-left", "margin-right" }) {
            string? value = GetLengthText(OdfNamespaces.Fo + name, useCommonMargin: name.StartsWith("margin", StringComparison.Ordinal));
            if (value != null && OdfLength.ParseOfficeLength(value) == null) count++;
        }
        return count;
    }

    private string? GetLengthText(XName name, bool useCommonMargin) =>
        (string?)_properties.Attribute(name) ?? (useCommonMargin ? (string?)_properties.Attribute(OdfNamespaces.Fo + "margin") : null);

    private OfficeLength ReadLength(XName name, string fallback, bool useCommonMargin = true) {
        string? value = GetLengthText(name, useCommonMargin);
        return OdfLength.ParseOfficeLength(value) ?? OdfLength.Parse(fallback).ToOfficeLength();
    }

    internal void MatchOrientation() => Set(OdfNamespaces.Style + "print-orientation", Width > Height ? "landscape" : "portrait");

    /// <summary>
    /// Keeps the text where the page margin puts it and starts the header or footer at a distance from the page's edge.
    /// </summary>
    internal void SetStoryArea(bool header, OfficeLength distance) {
        double margin = (header ? MarginTop : MarginBottom).ToPoints(), edge = Math.Max(0D, distance.ToPoints());
        if (edge >= margin) return;
        if (header) MarginTop = OfficeLength.Points(edge); else MarginBottom = OfficeLength.Points(edge);
        XElement area = StoryArea(header, create: true)!;
        area.SetAttributeValue(OdfNamespaces.Fo + "min-height", OdfLength.Format(OfficeLength.Points(margin - edge)));
        area.SetAttributeValue(OdfNamespaces.Fo + (header ? "margin-bottom" : "margin-top"), "0pt");
        Dirty();
    }

    /// <summary>
    /// The height that a header or footer keeps free between the page margin and the text, in points; 0 without one.
    /// A story that needs more moves the text further, on the pages that show it.
    /// </summary>
    internal double StoryHeight(bool header) {
        // The stories of the first and of left pages use the same area.
        OdtHeaderFooter? story = new[] { header ? HasHeader ? Header : null : HasFooter ? Footer : null, header ? FirstHeader : FirstFooter, header ? LeftHeader : LeftFooter }
            .FirstOrDefault(static candidate => candidate?.IsDisplayed == true);
        if (story == null) return 0D;
        XElement? area = StoryArea(header, create: false);
        double stated = Read("min-height", OdfNamespaces.Fo), exact = Read("height", OdfNamespaces.Svg);
        if (exact > 0D) return exact;
        double gap = Read(header ? "margin-bottom" : "margin-top", OdfNamespaces.Fo);
        // The stated height covers the gap to the text, and the story may use up a dynamic gap.
        if (gap <= 0D || (string?)area!.Attribute(OdfNamespaces.Style + "dynamic-spacing") == "true") return Math.Max(stated, 1D);
        return Math.Max(stated, gap + story.Paragraphs.Sum(paragraph =>
            1.15D * (paragraph.FontSizeValue is { } size && size.TryToPoints(out double points) ? points : 12D)));

        double Read(string name, XNamespace space) => Math.Max(0D, OdfLength.ReadPoints((string?)area?.Attribute(space + name)) ?? 0D);
    }

    /// <summary>The space that the line around the text of a page and its padding take on one side, in points.</summary>
    internal (OfficeBorderSide? Line, double Padding) ReadBorder(string side) {
        return (OdfBorder.Parse(Read("border")) is { } border && border.Width.ToPoints() > 0D ? border : null,
            Math.Max(0D, OdfLength.ReadPoints(Read("padding")) ?? 0D));

        string? Read(string name) => (string?)_properties.Attribute(OdfNamespaces.Fo + (name + "-" + side)) ?? (string?)_properties.Attribute(OdfNamespaces.Fo + name);
    }

    /// <summary>The one color that fills the page, or null for none, a picture or a gradient.</summary>
    internal OdfColor? ReadFill() {
        string? kind = (string?)_properties.Attribute(OdfNamespaces.Draw + "fill"), opacity = (string?)_properties.Attribute(OdfNamespaces.Draw + "opacity");
        XName name = kind == "solid" ? OdfNamespaces.Draw + "fill-color" : OdfNamespaces.Fo + "background-color";
        return kind is null or "solid" && opacity != "0%" && OdfColor.TryParse((string?)_properties.Attribute(name), out OdfColor color) ? color : null;
    }

    /// <summary>The line above or below the header or footer area, and its distance from the text in points.</summary>
    internal (OfficeBorderSide Line, double Padding)? ReadStoryBorder(bool header, string side) {
        XElement? area = StoryArea(header, create: false);
        return OdfBorder.Parse(Read("border")) is { } line && line.Width.ToPoints() > 0D
            ? (line, Math.Max(0D, OdfLength.ReadPoints(Read("padding")) ?? 0D)) : null;

        string? Read(string name) => (string?)area?.Attribute(OdfNamespaces.Fo + (name + "-" + side)) ?? (string?)area?.Attribute(OdfNamespaces.Fo + name);
    }

    private XElement? StoryArea(bool header, bool create) {
        XName name = OdfNamespaces.Style + (header ? "header-style" : "footer-style"), propertiesName = OdfNamespaces.Style + "header-footer-properties";
        XElement? style = _layout.Element(name);
        if (style == null && create) {
            style = new XElement(name);
            if (header) _properties.AddAfterSelf(style);
            else (_layout.Element(OdfNamespaces.Style + "header-style") ?? _properties).AddAfterSelf(style);
        }
        XElement? properties = style?.Element(propertiesName);
        if (properties == null && create) style!.Add(properties = new XElement(propertiesName));
        return properties;
    }

    private void Set(XName name, string value) {
        _properties.SetAttributeValue(name, value);
        Dirty();
    }

    private void Dirty() => _document.MarkPartDirty("styles.xml");
}

/// <summary>XML-backed header or footer content on an ODT master page.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdtHeaderFooter {
    private readonly OdtDocument _document;
    private readonly XElement _element;

    internal OdtHeaderFooter(OdtDocument document, XElement element) {
        _document = document;
        _element = element;
    }

    internal XElement Element => _element;

    /// <summary>Native story kind, including distinct first and left variants.</summary>
    public string Kind => _element.Name.LocalName;
    /// <summary>Owning authored master page name when present.</summary>
    public string? MasterPageName => (string?)_element.Parent?.Attribute(OdfNamespaces.Style + "name");
    /// <summary>Supported ordered paragraph and table blocks in the existing story.</summary>
    public IReadOnlyList<OdtContentBlock> ContentBlocks => _document.EnumerateContentBlocks(_element).ToArray();

    /// <summary>Whether this header or footer is displayed by the master page.</summary>
    public bool IsDisplayed {
        get => OdfBoolean.ReadCompatible((string?)_element.Attribute(OdfNamespaces.Style + "display"), true);
        set {
            _element.SetAttributeValue(OdfNamespaces.Style + "display", value ? null : "false");
            _document.MarkPartDirty("styles.xml");
        }
    }

    /// <summary>Paragraphs in this header or footer.</summary>
    public IReadOnlyList<OdtParagraph> Paragraphs => _element.Elements()
        .Where(element => element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h")
        .Select(element => new OdtParagraph(_document, element, "styles.xml")).ToList();

    /// <summary>Direct content blocks outside the paragraph and heading surface.</summary>
    public int NonParagraphBlockCount => _element.Elements()
        .Count(element => element.Name != OdfNamespaces.Text + "p" && element.Name != OdfNamespaces.Text + "h");

    /// <summary>Adds a paragraph.</summary>
    public OdtParagraph AddParagraph(string? text = null) {
        var paragraph = new XElement(OdfNamespaces.Text + "p");
        OdfTextCodec.Append(paragraph, text);
        _element.Add(paragraph);
        _document.MarkPartDirty("styles.xml");
        return new OdtParagraph(_document, paragraph, "styles.xml");
    }

    /// <summary>Adds a heading with an outline level from 1 through 10.</summary>
    public OdtParagraph AddHeading(string text, int level = 1) {
        if (level < 1 || level > 10) throw new ArgumentOutOfRangeException(nameof(level), "Heading level must be between 1 and 10.");
        var heading = new XElement(OdfNamespaces.Text + "h",
            new XAttribute(OdfNamespaces.Text + "outline-level", level));
        OdfTextCodec.Append(heading, text);
        _element.Add(heading);
        _document.MarkPartDirty("styles.xml");
        return new OdtParagraph(_document, heading, "styles.xml");
    }
}
