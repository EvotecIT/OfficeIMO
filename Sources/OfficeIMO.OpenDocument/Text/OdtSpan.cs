namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed ODT inline span.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdtSpan {
    private readonly OdtDocument _document;
    private XElement _element;
    private Func<XElement>? _materializeForEdit;
    private readonly string _partPath;

    internal OdtSpan(OdtDocument document, XElement element, string partPath = "content.xml", Func<XElement>? materializeForEdit = null) {
        _document = document;
        _element = element;
        _partPath = partPath;
        _materializeForEdit = materializeForEdit;
    }

    /// <summary>Decoded span text.</summary>
    public string Text {
        get => OdfTextCodec.Read(_element);
        set {
            EnsureMaterialized();
            bool hadNotes = _element.Descendants(OdfNamespaces.Text + "note").Any();
            if (hadNotes) _document.PrepareNoteIndexForMutation();
            OdfTextCodec.Replace(_element, value);
            if (hadNotes) _document.RefreshNoteIndexAfterMutation();
            Dirty();
        }
    }
    /// <summary>Ordered text, spans, and hyperlinks inside this span.</summary>
    public IReadOnlyList<OdtInlineNode> InlineNodes => OdtInlineNode.Read(_document, _element, _partPath, _materializeForEdit == null ? null : EnsureMaterialized);
    /// <summary>Referenced text style name.</summary>
    public string? StyleName {
        get => (string?)_element.Attribute(OdfNamespaces.Text + "style-name");
        set { EnsureMaterialized().SetAttributeValue(OdfNamespaces.Text + "style-name", value); Dirty(); }
    }
    /// <summary>Explicit or inherited bold state.</summary>
    public bool? Bold { get => Resolve(style => style.Bold); set => EnsureStyle().Bold = value; }
    /// <summary>Explicit or inherited italic state.</summary>
    public bool? Italic { get => Resolve(style => style.Italic); set => EnsureStyle().Italic = value; }
    /// <summary>Explicit or inherited underline state.</summary>
    public bool? Underline { get => Resolve(style => style.Underline); set { if (value != true || Underline != true) EnsureStyle().Underline = value; } }
    /// <summary>Explicit or inherited underline line style; null when no style sets one.</summary>
    public OfficeTextDecorationStyle? UnderlineStyle { get => Resolve(style => style.UnderlineStyle); set => EnsureStyle().UnderlineStyle = value; }
    /// <summary>Explicit or inherited native underline style.</summary>
    internal OdfTextDecorationStyle? NativeUnderlineStyle { get => Resolve(style => style.NativeUnderlineStyle); set => EnsureStyle().NativeUnderlineStyle = value; }
    /// <summary>Explicit or inherited native underline line count.</summary>
    internal OdfTextDecorationType? NativeUnderlineType { get => Resolve(style => style.NativeUnderlineType); set => EnsureStyle().NativeUnderlineType = value; }
    /// <summary>Whether the effective underline uses a non-solid ODF decoration style.</summary>
    internal bool UsesNonSolidUnderlineStyle => Resolve(style => style.UsesNonSolidUnderlineStyle) == true;
    /// <summary>Explicit or inherited strike-through state.</summary>
    public bool? Strikethrough { get => Resolve(style => style.Strikethrough); set { if (value != true || Strikethrough != true) EnsureStyle().Strikethrough = value; } }
    /// <summary>Explicit or inherited strike-through line style; null when no style sets one.</summary>
    public OfficeTextDecorationStyle? StrikethroughStyle { get => Resolve(style => style.StrikethroughStyle); set => EnsureStyle().StrikethroughStyle = value; }
    /// <summary>Explicit or inherited native line-through style.</summary>
    internal OdfTextDecorationStyle? NativeLineThroughStyle { get => Resolve(style => style.NativeLineThroughStyle); set => EnsureStyle().NativeLineThroughStyle = value; }
    /// <summary>Explicit or inherited native line-through count.</summary>
    internal OdfTextDecorationType? NativeLineThroughType { get => Resolve(style => style.NativeLineThroughType); set => EnsureStyle().NativeLineThroughType = value; }
    /// <summary>Whether the effective line-through uses a non-solid ODF decoration style.</summary>
    internal bool UsesNonSolidLineThroughStyle => Resolve(style => style.UsesNonSolidLineThroughStyle) == true;
    internal bool HidesText => Resolve(style => style.HidesText) == true;
    internal OdfLength? FontSizeValue => Resolve(style => style.FontSizeValue);
    /// <summary>Explicit or inherited font size.</summary>
    public OfficeLength? FontSize { get => OdfLength.ToOfficeLength(Resolve(style => style.FontSizeValue)); set => EnsureStyle().FontSize = value; }
    /// <summary>Explicit or inherited baseline placement.</summary>
    public OfficeTextBaseline? Baseline { get => Resolve(style => style.Baseline); set => EnsureStyle().Baseline = value; }
    /// <summary>Explicit or inherited display-time case transformation.</summary>
    public OfficeTextCase? TextCase { get => Resolve(style => style.TextCase); set => EnsureStyle().TextCase = value; }
    /// <summary>Explicit or inherited small-cap display formatting.</summary>
    public bool? SmallCaps { get => Resolve(style => style.SmallCaps); set => EnsureStyle().SmallCaps = value; }
    /// <summary>Explicit or inherited font family.</summary>
    public string? FontFamily { get => ResolveReference(style => style.FontFamily); set => EnsureStyle().FontFamily = value; }
    /// <summary>Explicit or inherited text color.</summary>
    public OfficeColor? Color { get => Resolve(style => style.Color); set => EnsureStyle().Color = value; }
    /// <summary>Explicit or inherited text background color.</summary>
    public OfficeColor? BackgroundColor {
        get => OdfInlineStyleResolver.ResolveTextBackgroundColor(_document.Styles, _element, _partPath);
        set => EnsureStyle().TextBackgroundColor = value;
    }
    /// <summary>Whether an inline style sets a text background, including transparent.</summary>
    public bool HasTextBackgroundOverride => OdfInlineStyleResolver.TryResolveTextBackgroundColor(
        _document.Styles, _element, _partPath, out _);

    /// <summary>Appends decoded plain text.</summary>
    public OdtSpan AddText(string text) { OdfTextCodec.Append(EnsureMaterialized(), text); Dirty(); return this; }

    /// <summary>Appends a nested styled span.</summary>
    public OdtSpan AddRun(string? text = null) {
        var element = new XElement(OdfNamespaces.Text + "span");
        OdfTextCodec.Append(element, text);
        EnsureMaterialized().Add(element);
        Dirty();
        return new OdtSpan(_document, element, _partPath);
    }

    /// <summary>Appends a hyperlink inside this span without fetching its target.</summary>
    public OdtHyperlink AddHyperlink(string text, string href) {
        ArgumentException.ThrowIfNullOrWhiteSpace(href);
        var element = new XElement(OdfNamespaces.Text + "a",
            new XAttribute(OdfNamespaces.XLink + "type", "simple"),
            new XAttribute(OdfNamespaces.XLink + "href", href));
        OdfTextCodec.Append(element, text);
        EnsureMaterialized().Add(element);
        Dirty();
        return new OdtHyperlink(_document, element, _partPath);
    }

    /// <summary>Changes the stored span text casing while preserving its text style.</summary>
    public OdtSpan TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
        OdfTextCodec.TransformTextCase(EnsureMaterialized(), textCase, culture);
        Dirty();
        return this;
    }

    /// <summary>Materializes this span and resolves its copy-on-write style for one formatting batch.</summary>
    internal OdfStyle EnsureStyle() => _document.Styles.EnsureAutomaticStyle(
        EnsureMaterialized(), OdfNamespaces.Text + "style-name", OdfStyleFamily.Text, "ofT", _partPath);

    private T? Resolve<T>(Func<OdfStyle, T?> selector) where T : struct =>
        OdfInlineStyleResolver.Resolve(_document.Styles, _element, _partPath, selector);

    private string? ResolveReference(Func<OdfStyle, string?> selector) =>
        OdfInlineStyleResolver.ResolveReference(_document.Styles, _element, _partPath, selector);

    internal XElement Element => _element;
    private void Dirty() => _document.MarkPartDirty(_partPath);
    private XElement EnsureMaterialized() {
        if (_materializeForEdit != null) {
            _element = _materializeForEdit();
            _materializeForEdit = null;
        }
        return _element;
    }

}
