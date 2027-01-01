namespace OfficeIMO.OpenDocument;

/// <summary>Kind of node in an ODP paragraph's ordered inline syntax.</summary>
public enum OdpInlineNodeKind {
    /// <summary>Plain text, including ODF space, tab, and line-break elements.</summary>
    Text,
    /// <summary>A styled text run.</summary>
    Run,
    /// <summary>A hyperlink.</summary>
    Hyperlink,
    /// <summary>An inline element not represented by the current typed surface.</summary>
    Other
}

/// <summary>
/// An ordered typed view of ODP inline syntax. Runs and hyperlinks retain their
/// child nodes in document order so nested formatting can be resolved by consumers.
/// </summary>
public sealed class OdpInlineNode {
    private string? _text;

    private OdpInlineNode(OdpInlineNodeKind kind, string? text, OdpRun? run = null,
        OdpHyperlink? hyperlink = null, string? qualifiedName = null,
        IReadOnlyList<OdpInlineNode>? children = null) {
        Kind = kind;
        _text = text;
        Run = run;
        Hyperlink = hyperlink;
        QualifiedName = qualifiedName;
        Children = children ?? Array.Empty<OdpInlineNode>();
    }

    /// <summary>Node kind.</summary>
    public OdpInlineNodeKind Kind { get; }
    /// <summary>Decoded text contributed by this node.</summary>
    public string Text {
        get {
            if (_text != null) return _text;
            var builder = new StringBuilder();
            AppendSnapshotText(Children, builder);
            return _text = builder.ToString();
        }
    }
    /// <summary>Styled run for <see cref="OdpInlineNodeKind.Run"/>.</summary>
    public OdpRun? Run { get; }
    /// <summary>Hyperlink for <see cref="OdpInlineNodeKind.Hyperlink"/>.</summary>
    public OdpHyperlink? Hyperlink { get; }
    /// <summary>Expanded XML name for an unrepresented element.</summary>
    public string? QualifiedName { get; }
    /// <summary>The unrepresented element itself.</summary>
    internal XElement? Element { get; private set; }
    /// <summary>Ordered content inside a run or hyperlink; empty for leaf nodes.</summary>
    public IReadOnlyList<OdpInlineNode> Children { get; }

    internal static IReadOnlyList<OdpInlineNode> Read(OdpDocument presentation, XElement paragraph, Func<XElement>? materializeForEdit = null) {
        int remainingCharacters = OdfTextCodec.MaximumDecodedCharacters;
        return ReadChildren(presentation, paragraph, materializeForEdit, OdfTextCodec.Snapshot(paragraph), ref remainingCharacters);
    }

    private static IReadOnlyList<OdpInlineNode> ReadChildren(OdpDocument presentation, XElement parent,
        Func<XElement>? materializeForEdit, OdfTextCodec.TextSnapshot decoded, ref int remainingCharacters) {
        var result = new List<OdpInlineNode>();
        var plainNodes = new List<XNode>();

        void FlushPlain(ref int remaining) {
            if (plainNodes.Count == 0) return;
            string text = decoded.ReadNodes(plainNodes, ref remaining);
            if (text.Length > 0) result.Add(new OdpInlineNode(OdpInlineNodeKind.Text, text));
            plainNodes.Clear();
        }

        foreach (XNode node in parent.Nodes()) {
            if (node is XText) { plainNodes.Add(node); continue; }
            if (!(node is XElement element)) continue;
            if (element.Name == OdfNamespaces.Text + "s"
                || element.Name == OdfNamespaces.Text + "tab"
                || element.Name == OdfNamespaces.Text + "line-break") {
                plainNodes.Add(element);
                continue;
            }
            FlushPlain(ref remainingCharacters);
            Func<XElement>? childEdit = OdfElementMutation.ForDescendant(parent, element, materializeForEdit);
            if (element.Name == OdfNamespaces.Text + "span") {
                var run = new OdpRun(presentation, element, childEdit);
                result.Add(new OdpInlineNode(OdpInlineNodeKind.Run, null, run: run,
                    children: ReadChildren(presentation, element, childEdit, decoded, ref remainingCharacters)));
            } else if (element.Name == OdfNamespaces.Text + "a") {
                var hyperlink = new OdpHyperlink(presentation, element, childEdit);
                result.Add(new OdpInlineNode(OdpInlineNodeKind.Hyperlink, null, hyperlink: hyperlink,
                    children: ReadChildren(presentation, element, childEdit, decoded, ref remainingCharacters)));
            } else {
                result.Add(new OdpInlineNode(OdpInlineNodeKind.Other, decoded.Read(element, ref remainingCharacters),
                    qualifiedName: element.Name.ToString()) { Element = element });
            }
        }
        FlushPlain(ref remainingCharacters);
        return result;
    }

    private static void AppendSnapshotText(IReadOnlyList<OdpInlineNode> children, StringBuilder builder) {
        foreach (OdpInlineNode child in children) {
            if (child.Kind == OdpInlineNodeKind.Run || child.Kind == OdpInlineNodeKind.Hyperlink) {
                AppendSnapshotText(child.Children, builder);
            } else {
                builder.Append(child._text);
            }
        }
    }

}

/// <summary>An XML-backed ODP hyperlink. Targets are preserved and never fetched.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdpHyperlink {
    private readonly OdpDocument _presentation;
    private XElement _element;
    private Func<XElement>? _materializeForEdit;

    internal OdpHyperlink(OdpDocument presentation, XElement element, Func<XElement>? materializeForEdit = null) {
        _presentation = presentation;
        _element = element;
        _materializeForEdit = materializeForEdit;
    }

    internal XElement Element => _element;

    /// <summary>Decoded display text.</summary>
    public string Text { get => OdfTextCodec.Read(_element); set { OdfTextCodec.Replace(EnsureMaterialized(), value); Dirty(); } }
    /// <summary>Ordered text and runs inside this hyperlink.</summary>
    public IReadOnlyList<OdpInlineNode> InlineNodes => OdpInlineNode.Read(_presentation, _element, _materializeForEdit == null ? null : EnsureMaterialized);

    /// <summary>Appends display text after existing child nodes.</summary>
    public OdpHyperlink AddText(string text) {
        OdfTextCodec.Append(EnsureMaterialized(), text);
        Dirty();
        return this;
    }

    /// <summary>Appends a styled run inside this hyperlink.</summary>
    public OdpRun AddRun(string? text = null) {
        var element = new XElement(OdfNamespaces.Text + "span");
        OdfTextCodec.Append(element, text);
        EnsureMaterialized().Add(element);
        Dirty();
        return new OdpRun(_presentation, element);
    }
    /// <summary>Changes the hyperlink display text casing while preserving its target and text style.</summary>
    public OdpHyperlink TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
        OdfTextCodec.TransformTextCase(EnsureMaterialized(), textCase, culture);
        Dirty();
        return this;
    }
    /// <summary>Link target.</summary>
    public string Href {
        get => (string?)_element.Attribute(OdfNamespaces.XLink + "href") ?? string.Empty;
        set {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            EnsureMaterialized().SetAttributeValue(OdfNamespaces.XLink + "href", value);
            Dirty();
        }
    }
    /// <summary>ODF target frame behavior, if authored.</summary>
    public string? TargetFrameName {
        get => (string?)_element.Attribute(OdfNamespaces.Office + "target-frame-name");
        set { EnsureMaterialized().SetAttributeValue(OdfNamespaces.Office + "target-frame-name", NormalizeOptional(value)); Dirty(); }
    }
    /// <summary>Raw XLink show behavior, if authored.</summary>
    public string? ShowBehavior {
        get => (string?)_element.Attribute(OdfNamespaces.XLink + "show");
        set { EnsureMaterialized().SetAttributeValue(OdfNamespaces.XLink + "show", NormalizeOptional(value)); Dirty(); }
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

    /// <summary>Materializes this hyperlink and resolves its copy-on-write style for one formatting batch.</summary>
    internal OdfStyle EnsureStyle() => _presentation.Styles.EnsureAutomaticStyle(
        EnsureMaterialized(), OdfNamespaces.Text + "style-name", OdfStyleFamily.Text, "ofLink", _presentation.GetPartPath(_element));
    private T? Resolve<T>(Func<OdfStyle, T?> selector) where T : struct =>
        OdfInlineStyleResolver.Resolve(_presentation.Styles, _element, _presentation.GetPartPath(_element), selector);
    private string? ResolveReference(Func<OdfStyle, string?> selector) =>
        OdfInlineStyleResolver.ResolveReference(_presentation.Styles, _element, _presentation.GetPartPath(_element), selector);
    private static string? NormalizeOptional(string? value) => string.IsNullOrWhiteSpace(value) ? null : value;
    private XElement EnsureMaterialized() {
        if (_materializeForEdit != null) { _element = _materializeForEdit(); _materializeForEdit = null; }
        return _element;
    }
    private void Dirty() => _presentation.MarkPartDirty(_presentation.GetPartPath(_element));
}
