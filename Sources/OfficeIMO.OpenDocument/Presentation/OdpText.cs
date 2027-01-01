namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed ODP text box frame.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdpTextBox : OdpShape {
    internal OdpTextBox(OdpDocument presentation, XElement element) : base(presentation, element) { }
    private XElement TextBox => Element.Element(OdfNamespaces.Draw + "text-box") ?? throw new InvalidDataException("ODP text frame has no draw:text-box.");
    /// <summary>Presentation role such as <c>title</c>, <c>outline</c>, or <c>subtitle</c>.</summary>
    public string? PresentationClass {
        get => (string?)Element.Attribute(OdfNamespaces.Presentation + "class");
        set {
            if (value != null && string.IsNullOrWhiteSpace(value)) throw new ArgumentException("Presentation class cannot be empty.", nameof(value));
            Element.SetAttributeValue(OdfNamespaces.Presentation + "class", value);
            Dirty();
        }
    }
    /// <summary>Paragraphs in reading order, including list item paragraphs.</summary>
    public IReadOnlyList<OdpParagraph> Paragraphs => TextBox.Descendants()
        .Where(element => element.Name == OdfNamespaces.Text + "p" || element.Name == OdfNamespaces.Text + "h")
        .Select(element => new OdpParagraph(Presentation, element)).ToList();
    /// <summary>Lists directly contained in the text box.</summary>
    public IReadOnlyList<OdpList> Lists => TextBox.Elements(OdfNamespaces.Text + "list").Select(element => new OdpList(Presentation, element)).ToList();
    /// <summary>Adds a paragraph.</summary>
    public OdpParagraph AddParagraph(string? text = null) {
        var paragraph = new XElement(OdfNamespaces.Text + "p"); OdfTextCodec.Append(paragraph, text); TextBox.Add(paragraph); Dirty(); return new OdpParagraph(Presentation, paragraph);
    }
    /// <summary>Adds an ordered or unordered list.</summary>
    public OdpList AddList(bool ordered = false) {
        string styleName = OdfListStyleStore.Create(Presentation, ordered, PartPath);
        var list = new XElement(OdfNamespaces.Text + "list", new XAttribute(OdfNamespaces.Text + "style-name", styleName)); TextBox.Add(list); Dirty(); return new OdpList(Presentation, list);
    }
    internal static OdpTextBox Create(OdpDocument presentation, OfficeRect bounds, string? text, string name) {
        var frame = new XElement(OdfNamespaces.Draw + "frame", new XAttribute(OdfNamespaces.Draw + "name", name), new XElement(OdfNamespaces.Draw + "text-box"));
        ApplyBounds(frame, bounds); var result = new OdpTextBox(presentation, frame); if (text != null) result.AddParagraph(text); return result;
    }
}

/// <summary>An XML-backed presentation paragraph.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdpParagraph {
    private readonly OdpDocument _presentation;
    private XElement _element; private Func<XElement>? _materializeForEdit;
    internal OdpParagraph(OdpDocument presentation, XElement element, Func<XElement>? materializeForEdit = null) { _presentation = presentation; _element = element; _materializeForEdit = materializeForEdit; }
    internal XElement Element => _element;
    /// <summary>Decoded paragraph text.</summary>
    public string Text { get => OdfTextCodec.Read(_element); set { OdfTextCodec.Replace(EnsureMaterialized(), value); Dirty(); } }
    /// <summary>Referenced paragraph style name.</summary>
    public string? StyleName { get => (string?)_element.Attribute(OdfNamespaces.Text + "style-name"); set { EnsureMaterialized().SetAttributeValue(OdfNamespaces.Text + "style-name", value); Dirty(); } }
    /// <summary>Inline text runs.</summary>
    public IReadOnlyList<OdpRun> Runs => _element.Descendants(OdfNamespaces.Text + "span").Select(element => new OdpRun(_presentation, element, OdfElementMutation.ForDescendant(_element, element, _materializeForEdit == null ? null : EnsureMaterialized))).ToList();
    /// <summary>Direct inline nodes in document order.</summary>
    public IReadOnlyList<OdpInlineNode> InlineNodes => OdpInlineNode.Read(_presentation, _element, _materializeForEdit == null ? null : EnsureMaterialized);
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
    /// <summary>Explicit or inherited color of the underline; transparent when it has the color of the text.</summary>
    internal OfficeColor? UnderlineColor => Resolve(style => style.UnderlineColor);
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
    /// <summary>Explicit or inherited native line-through line count.</summary>
    internal OdfTextDecorationType? NativeLineThroughType { get => Resolve(style => style.NativeLineThroughType); set => EnsureStyle().NativeLineThroughType = value; }
    /// <summary>Whether the effective line-through uses a non-solid ODF decoration style.</summary>
    internal bool UsesNonSolidLineThroughStyle => Resolve(style => style.UsesNonSolidLineThroughStyle) == true;
    internal OdfLength? FontSizeValue => ReadFontSize();
    /// <summary>Explicit or inherited font size.</summary>
    public OfficeLength? FontSize { get => OdfLength.ToOfficeLength(ReadFontSize()); set => EnsureStyle().FontSize = value; }
    /// <summary>Explicit or inherited baseline placement.</summary>
    public OfficeTextBaseline? Baseline { get => Resolve(style => style.Baseline); set => EnsureStyle().Baseline = value; }
    /// <summary>Explicit or inherited display-time case transformation.</summary>
    public OfficeTextCase? TextCase { get => Resolve(style => style.TextCase); set => EnsureStyle().TextCase = value; }
    /// <summary>Explicit or inherited small-cap display formatting.</summary>
    public bool? SmallCaps { get => Resolve(style => style.SmallCaps); set => EnsureStyle().SmallCaps = value; }
    /// <summary>Explicit or inherited font family.</summary>
    public string? FontFamily { get => ResolveReference(style => style.FontFamily); set => EnsureStyle().FontFamily = value; }
    /// <summary>Effective ODF writing-mode token, such as <c>lr-tb</c> or <c>rl-tb</c>.</summary>
    public string? WritingMode { get => ResolveReference(style => style.WritingMode); set => EnsureStyle().WritingMode = value; }
    /// <summary>
    /// Whether the effective horizontal paragraph writing mode is right-to-left. Setting it writes <c>rl-tb</c> or <c>lr-tb</c>
    /// to <see cref="WritingMode"/>.
    /// </summary>
    public bool RightToLeft {
        get => string.Equals(WritingMode, "rl", StringComparison.OrdinalIgnoreCase)
            || string.Equals(WritingMode, "rl-tb", StringComparison.OrdinalIgnoreCase);
        set => WritingMode = value ? "rl-tb" : "lr-tb";
    }
    /// <summary>Effective paragraph line spacing.</summary>
    public OfficeLineSpacing? LineSpacing { get => Resolve(style => style.LineSpacing); set => EnsureStyle().LineSpacing = value; }
    /// <summary>Explicit or inherited horizontal paragraph alignment.</summary>
    public OfficeAlignment? Alignment {
        get => OdfAlignment.ParseAlignment(ResolveReference(style => style.TextAlign));
        set {
            string? token = OdfAlignment.FormatAlignment(value);
            EnsureStyle().TextAlign = token;
        }
    }
    /// <summary>Explicit or inherited text color.</summary>
    public OfficeColor? Color { get => Resolve(style => style.Color); set => EnsureStyle().Color = value; }
    /// <summary>Explicit or inherited text background color.</summary>
    public OfficeColor? BackgroundColor {
        get {
            OdfStyle? style = StyleName == null ? null : _presentation.Styles.FindInPart(
                OdfStyleFamily.Paragraph, StyleName, _presentation.GetPartPath(_element));
            return _presentation.Styles.ResolveTextBackgroundColor(style ?? _presentation.Styles.FindDefault(OdfStyleFamily.Paragraph));
        }
        set => EnsureStyle().TextBackgroundColor = value;
    }
    /// <summary>Appends plain text while encoding ODF whitespace semantics.</summary>
    public OdpParagraph AddText(string text) { OdfTextCodec.Append(EnsureMaterialized(), text); Dirty(); return this; }
    /// <summary>Adds an inline text run.</summary>
    public OdpRun AddRun(string? text = null) { var span = new XElement(OdfNamespaces.Text + "span"); OdfTextCodec.Append(span, text); EnsureMaterialized().Add(span); Dirty(); return new OdpRun(_presentation, span); }
    /// <summary>Changes the stored paragraph text casing while preserving the paragraph style.</summary>
    public OdpParagraph TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
        OdfTextCodec.TransformTextCase(EnsureMaterialized(), textCase, culture);
        Dirty();
        return this;
    }
    /// <summary>Adds a hyperlink without resolving or fetching its target.</summary>
    public OdpHyperlink AddHyperlink(string text, string href) {
        ArgumentException.ThrowIfNullOrWhiteSpace(href);
        var element = new XElement(OdfNamespaces.Text + "a",
            new XAttribute(OdfNamespaces.XLink + "type", "simple"),
            new XAttribute(OdfNamespaces.XLink + "href", href));
        OdfTextCodec.Append(element, text); EnsureMaterialized().Add(element); Dirty(); return new OdpHyperlink(_presentation, element);
    }
    /// <summary>Materializes this paragraph and resolves its copy-on-write style for one formatting batch.</summary>
    internal OdfStyle EnsureStyle() => _presentation.Styles.EnsureAutomaticStyle(EnsureMaterialized(), OdfNamespaces.Text + "style-name", OdfStyleFamily.Paragraph, "ofPr", _presentation.GetPartPath(_element));
    private T? Resolve<T>(Func<OdfStyle, T?> selector) where T : struct {
        foreach (OdfStyle candidate in Cascade()) { T? value = selector(candidate); if (value.HasValue) return value; } return null;
    }
    private string? ResolveReference(Func<OdfStyle, string?> selector) {
        foreach (OdfStyle candidate in Cascade()) { string? value = selector(candidate); if (value != null) return value; } return null;
    }
    /// <summary>The styles behind this paragraph, nearest first: its own, then those of its shape or table cell, then the defaults.</summary>
    internal IEnumerable<OdfStyle> Cascade() {
        string part = _presentation.GetPartPath(_element);
        OdfStyle? style = StyleName == null ? null : _presentation.Styles.FindInPart(OdfStyleFamily.Paragraph, StyleName, part);
        if (style != null) foreach (OdfStyle candidate in _presentation.Styles.Resolve(style)) yield return candidate;
        XElement? owner = _element.Ancestors().FirstOrDefault(static element => element.Name == OdfNamespaces.Table + "table-cell" ||
            element.Name.Namespace == OdfNamespaces.Draw && element.Name != OdfNamespaces.Draw + "text-box");
        if (owner != null && owner.Name != OdfNamespaces.Draw + "page")
            foreach (OdfStyle candidate in OdfTextStyleResolver.ResolveShape(_presentation.Styles, _element, owner, part)) yield return candidate;
        if (_presentation.Styles.FindDefault(OdfStyleFamily.Paragraph) is { } paragraph) yield return paragraph;
        if (_presentation.Styles.FindDefault(OdfStyleFamily.Graphic) is { } graphic) yield return graphic;
    }
    private OdfLength? ReadFontSize() {
        OdfLength? size = Resolve(style => style.FontSizeValue);
        if (size is not { } own || own.TryToPoints(out _)) return size;
        // A percentage counts from the size of the next style that has one.
        try { return OdfTextStyleResolver.ResolveFontSizeBasis(Cascade()) is { Points: { } points } basis ? OdfLength.Points(points * basis.Factor) : size; }
        catch (Exception exception) when (exception is NotSupportedException or FormatException) { return size; }
    }
    private XElement EnsureMaterialized() {
        if (_materializeForEdit != null) { _element = _materializeForEdit(); _materializeForEdit = null; }
        return _element;
    }
    private void Dirty() => _presentation.MarkPartDirty(_presentation.GetPartPath(_element));
}

/// <summary>An XML-backed presentation inline text run.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdpRun {
    private readonly OdpDocument _presentation; private XElement _element; private Func<XElement>? _materializeForEdit;
    internal OdpRun(OdpDocument presentation, XElement element, Func<XElement>? materializeForEdit = null) { _presentation = presentation; _element = element; _materializeForEdit = materializeForEdit; }
    internal XElement Element => _element;
    /// <summary>Decoded run text.</summary>
    public string Text { get => OdfTextCodec.Read(_element); set { OdfTextCodec.Replace(EnsureMaterialized(), value); Dirty(); } }
    /// <summary>Ordered text, runs, and hyperlinks inside this run.</summary>
    public IReadOnlyList<OdpInlineNode> InlineNodes => OdpInlineNode.Read(_presentation, _element, _materializeForEdit == null ? null : EnsureMaterialized);

    /// <summary>Appends text after existing child nodes.</summary>
    public OdpRun AddText(string text) {
        OdfTextCodec.Append(EnsureMaterialized(), text);
        Dirty();
        return this;
    }

    /// <summary>Appends a nested styled run.</summary>
    public OdpRun AddRun(string? text = null) {
        var element = new XElement(OdfNamespaces.Text + "span");
        OdfTextCodec.Append(element, text);
        EnsureMaterialized().Add(element);
        Dirty();
        return new OdpRun(_presentation, element);
    }

    /// <summary>Appends a hyperlink inside this run without fetching its target.</summary>
    public OdpHyperlink AddHyperlink(string text, string href) {
        ArgumentException.ThrowIfNullOrWhiteSpace(href);
        var element = new XElement(OdfNamespaces.Text + "a",
            new XAttribute(OdfNamespaces.XLink + "type", "simple"),
            new XAttribute(OdfNamespaces.XLink + "href", href));
        OdfTextCodec.Append(element, text);
        EnsureMaterialized().Add(element);
        Dirty();
        return new OdpHyperlink(_presentation, element);
    }
    /// <summary>Referenced text style name.</summary>
    public string? StyleName { get => (string?)_element.Attribute(OdfNamespaces.Text + "style-name"); set { EnsureMaterialized().SetAttributeValue(OdfNamespaces.Text + "style-name", value); Dirty(); } }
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
    /// <summary>Explicit or inherited color of the underline; transparent when it has the color of the text.</summary>
    internal OfficeColor? UnderlineColor => Resolve(style => style.UnderlineColor);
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
    /// <summary>Explicit or inherited native line-through line count.</summary>
    internal OdfTextDecorationType? NativeLineThroughType { get => Resolve(style => style.NativeLineThroughType); set => EnsureStyle().NativeLineThroughType = value; }
    /// <summary>Whether the effective line-through uses a non-solid ODF decoration style.</summary>
    internal bool UsesNonSolidLineThroughStyle => Resolve(style => style.UsesNonSolidLineThroughStyle) == true;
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
        get => OdfInlineStyleResolver.ResolveTextBackgroundColor(_presentation.Styles, _element, _presentation.GetPartPath(_element));
        set => EnsureStyle().TextBackgroundColor = value;
    }
    /// <summary>Whether an inline style sets a text background, including transparent.</summary>
    public bool HasTextBackgroundOverride => OdfInlineStyleResolver.TryResolveTextBackgroundColor(
        _presentation.Styles, _element, _presentation.GetPartPath(_element), out _);
    /// <summary>Changes the stored run text casing while preserving its text style.</summary>
    public OdpRun TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
        OdfTextCodec.TransformTextCase(EnsureMaterialized(), textCase, culture);
        Dirty();
        return this;
    }
    /// <summary>Materializes this run and resolves its copy-on-write style for one formatting batch.</summary>
    internal OdfStyle EnsureStyle() => _presentation.Styles.EnsureAutomaticStyle(EnsureMaterialized(), OdfNamespaces.Text + "style-name", OdfStyleFamily.Text, "ofRun", _presentation.GetPartPath(_element));
    private T? Resolve<T>(Func<OdfStyle, T?> selector) where T : struct =>
        OdfInlineStyleResolver.Resolve(_presentation.Styles, _element, _presentation.GetPartPath(_element), selector);
    private string? ResolveReference(Func<OdfStyle, string?> selector) =>
        OdfInlineStyleResolver.ResolveReference(_presentation.Styles, _element, _presentation.GetPartPath(_element), selector);
    private XElement EnsureMaterialized() {
        if (_materializeForEdit != null) { _element = _materializeForEdit(); _materializeForEdit = null; }
        return _element;
    }
    private void Dirty() => _presentation.MarkPartDirty(_presentation.GetPartPath(_element));
}

/// <summary>An XML-backed presentation list.</summary>
public sealed class OdpList {
    private readonly OdpDocument _presentation; private readonly XElement _element;
    internal OdpList(OdpDocument presentation, XElement element) { _presentation = presentation; _element = element; }
    /// <summary>List item paragraphs.</summary>
    public IReadOnlyList<OdpParagraph> Items => _element.Elements(OdfNamespaces.Text + "list-item")
        .SelectMany(item => item.Elements(OdfNamespaces.Text + "p")).Select(element => new OdpParagraph(_presentation, element)).ToList();
    /// <summary>Adds a one-paragraph list item.</summary>
    public OdpParagraph AddItem(string? text = null) {
        var paragraph = new XElement(OdfNamespaces.Text + "p"); OdfTextCodec.Append(paragraph, text);
        _element.Add(new XElement(OdfNamespaces.Text + "list-item", paragraph)); _presentation.MarkPartDirty(_presentation.GetPartPath(_element)); return new OdpParagraph(_presentation, paragraph);
    }
}
