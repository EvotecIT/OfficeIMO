namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed ODP master page.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdpMasterPage {
    private readonly OdpDocument _presentation;
    private readonly XElement _element;
    internal XElement Element => _element;
    internal OdpMasterPage(OdpDocument presentation, XElement element) { _presentation = presentation; _element = element; }
    /// <summary>Master page name.</summary>
    public string Name => (string?)_element.Attribute(OdfNamespaces.Style + "name") ?? string.Empty;
    /// <summary>Page layout name.</summary>
    public string? PageLayoutName => (string?)_element.Attribute(OdfNamespaces.Style + "page-layout-name");
    /// <summary>Supported native shapes authored on this master, in XML order. Reading does not create or apply master content.</summary>
    public IReadOnlyList<OdpShape> Shapes => _element.Elements()
        .Select(element => OdpShape.Wrap(_presentation, element)).Where(shape => shape != null).Select(shape => shape!).ToList();
    /// <summary>Background fill color.</summary>
    public OfficeColor? BackgroundColor {
        get {
            string? styleName = (string?)_element.Attribute(OdfNamespaces.Draw + "style-name");
            OdfStyle? style = styleName == null ? null : _presentation.Styles.FindInPart(OdfStyleFamily.DrawingPage, styleName, "styles.xml");
            IReadOnlyList<OdfStyle> chain = style == null ? Array.Empty<OdfStyle>() : _presentation.Styles.Resolve(style);
            string? mode = chain.Select(candidate => (string?)candidate.Element
                .Element(OdfNamespaces.Style + "drawing-page-properties")?.Attribute(OdfNamespaces.Draw + "fill"))
                .FirstOrDefault(value => value != null);
            if (mode != null && !string.Equals(mode, "solid", StringComparison.OrdinalIgnoreCase)) return null;
            string? value = chain.Select(candidate => (string?)candidate.Element
                .Element(OdfNamespaces.Style + "drawing-page-properties")?.Attribute(OdfNamespaces.Draw + "fill-color"))
                .FirstOrDefault(color => color != null);
            return OdfColor.TryParse(value, out OdfColor parsed) ? parsed : (OdfColor?)null;
        }
        set {
            OdfStyle style = _presentation.Styles.EnsureAutomaticStyle(_element, OdfNamespaces.Draw + "style-name", OdfStyleFamily.DrawingPage, "ofMaster", "styles.xml");
            style.SetProperty(OdfNamespaces.Style + "drawing-page-properties", OdfNamespaces.Draw + "fill", value.HasValue ? "solid" : null);
            style.SetProperty(OdfNamespaces.Style + "drawing-page-properties", OdfNamespaces.Draw + "fill-color", OdfColor.Format(value));
        }
    }
}

/// <summary>An XML-backed ODP presentation page layout.</summary>
public sealed class OdpPresentationLayout {
    private readonly OdpDocument _presentation;
    private readonly XElement _element;
    internal OdpPresentationLayout(OdpDocument presentation, XElement element) { _presentation = presentation; _element = element; }
    /// <summary>Layout name.</summary>
    public string Name => (string?)_element.Attribute(OdfNamespaces.Style + "name") ?? string.Empty;
    /// <summary>Adds a presentation placeholder using an ODF object token such as <c>title</c> or <c>outline</c>.</summary>
    public void AddPlaceholder(string objectType, OfficeRect bounds) {
        ArgumentException.ThrowIfNullOrWhiteSpace(objectType);
        _element.Add(new XElement(OdfNamespaces.Presentation + "placeholder",
            new XAttribute(OdfNamespaces.Presentation + "object", objectType),
            new XAttribute(OdfNamespaces.Svg + "x", OdfLength.From(bounds.Left).ToString()),
            new XAttribute(OdfNamespaces.Svg + "y", OdfLength.From(bounds.Top).ToString()),
            new XAttribute(OdfNamespaces.Svg + "width", OdfLength.From(bounds.Width).ToString()),
            new XAttribute(OdfNamespaces.Svg + "height", OdfLength.From(bounds.Height).ToString())));
        _presentation.MarkPartDirty("styles.xml");
    }
}

internal sealed class OdpPageLayout {
    internal OdpPageLayout(OdpDocument presentation, XElement element) {
        Element = element; Properties = new OdpPageLayoutProperties(presentation, element);
    }
    internal XElement Element { get; }
    internal string Name => (string?)Element.Attribute(OdfNamespaces.Style + "name") ?? string.Empty;
    internal OdpPageLayoutProperties Properties { get; }
}

internal sealed class OdpPageLayoutProperties {
    private readonly OdpDocument _presentation;
    private readonly XElement _element;
    internal OdpPageLayoutProperties(OdpDocument presentation, XElement pageLayout) {
        _presentation = presentation;
        _element = pageLayout.Element(OdfNamespaces.Style + "page-layout-properties") ?? new XElement(OdfNamespaces.Style + "page-layout-properties");
        if (_element.Parent == null) { pageLayout.Add(_element); presentation.MarkPartDirty("styles.xml"); }
    }
    internal OdfLength ReadLength(XName name, string fallback) => OdfLength.Parse((string?)_element.Attribute(name) ?? fallback);
    internal void SetLength(XName name, OdfLength value) { _element.SetAttributeValue(name, value.ToString()); _presentation.MarkPartDirty("styles.xml"); }
}
