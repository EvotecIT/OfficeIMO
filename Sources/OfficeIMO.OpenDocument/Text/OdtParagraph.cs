namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed ODT paragraph or heading.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdtParagraph {
    private readonly OdtDocument _document;
    private XElement _element;
    private readonly string _partPath;
    private Func<XElement>? _materializeForEdit;

    internal OdtParagraph(OdtDocument document, XElement element, string partPath = "content.xml",
        Func<XElement>? materializeForEdit = null) {
        _document = document;
        _element = element;
        _partPath = partPath;
        _materializeForEdit = materializeForEdit;
    }

    /// <summary>Plain text with ODF spaces, tabs, and line breaks decoded.</summary>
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

    /// <summary>Referenced paragraph style name.</summary>
    public string? StyleName {
        get => (string?)_element.Attribute(OdfNamespaces.Text + "style-name");
        set {
            EnsureMaterialized();
            _element.SetAttributeValue(OdfNamespaces.Text + "style-name", value);
            Dirty();
        }
    }

    /// <summary>True when this block is a heading.</summary>
    public bool IsHeading => _element.Name == OdfNamespaces.Text + "h";

    /// <summary>Heading outline level. Set null to turn the heading into a normal paragraph without replacing its content.</summary>
    public int? HeadingLevel {
        get {
            if (!IsHeading) return null;
            return int.TryParse((string?)_element.Attribute(OdfNamespaces.Text + "outline-level"), NumberStyles.Integer,
                CultureInfo.InvariantCulture, out int level) ? level : 1;
        }
        set {
            if (value < 1 || value > 10) throw new ArgumentOutOfRangeException(nameof(value));
            EnsureMaterialized();
            _element.Name = OdfNamespaces.Text + (value.HasValue ? "h" : "p");
            _element.SetAttributeValue(OdfNamespaces.Text + "outline-level", value);
            Dirty();
        }
    }

    /// <summary>Inline text spans in this paragraph.</summary>
    public IReadOnlyList<OdtSpan> Spans => _element.Descendants(OdfNamespaces.Text + "span")
        .Where(IsInParagraphStory)
        .Select(element => new OdtSpan(_document, element, _partPath, ChildEdit(element))).ToList();

    /// <summary>Hyperlinks in this paragraph.</summary>
    public IReadOnlyList<OdtHyperlink> Hyperlinks => _element.Descendants(OdfNamespaces.Text + "a")
        .Where(IsInParagraphStory)
        .Select(element => new OdtHyperlink(_document, element, _partPath, ChildEdit(element))).ToList();

    /// <summary>Native page, count, date, and time fields in paragraph order.</summary>
    public IReadOnlyList<OdtField> Fields => _element.Descendants()
        .Where(element => OdtField.TryGetKind(element.Name, out _) &&
            !element.Ancestors(OdfNamespaces.Text + "note").Any())
        .Select(element => new OdtField(_document, element, _partPath, ChildEdit(element))).ToList();

    /// <summary>
    /// Direct inline nodes in document order. Use this syntax view when mixed plain text,
    /// spans, links, images, or bookmark markers must be processed without flattening.
    /// </summary>
    public IReadOnlyList<OdtInlineNode> InlineNodes => OdtInlineNode.Read(_document, _element, _partPath, NeedsMaterialization ? EnsureMaterialized : null);

    /// <summary>Footnotes and endnotes referenced from this paragraph, in source order.</summary>
    public IReadOnlyList<OdtNote> Notes => _element.Descendants(OdfNamespaces.Text + "note")
        .Where(element => !element.Ancestors()
            .TakeWhile(ancestor => ancestor != _element)
            .Any(ancestor => ancestor.Name == OdfNamespaces.Text + "note"))
        .Select(element => new OdtNote(_document, element, _partPath)).ToList();

    /// <summary>Embedded image frames in this paragraph.</summary>
    public IReadOnlyList<OdtImage> Images => _element.Descendants(OdfNamespaces.Draw + "frame")
        .Where(element => IsInParagraphStory(element) && element.Element(OdfNamespaces.Draw + "image") != null)
        .Select(element => new OdtImage(_document, element, _partPath, ChildEdit(element))).ToList();

    private bool IsInParagraphStory(XElement element) => !element.Ancestors()
        .TakeWhile(ancestor => ancestor != _element)
        .Any(ancestor => ancestor.Name == OdfNamespaces.Text + "note");

    /// <summary>Controls whether this paragraph starts on a new page.</summary>
    public bool PageBreakBefore {
        get => ResolveStyleValue(style => style.BreakBefore) == "page";
        set {
            OdfStyle style = EnsureStyle();
            style.BreakBefore = value ? "page" : null;
        }
    }

    /// <summary>Explicit or inherited bold state.</summary>
    public bool? Bold {
        get => ResolveStyleValue(style => style.Bold);
        set => EnsureStyle().Bold = value;
    }

    /// <summary>Explicit or inherited italic state.</summary>
    public bool? Italic {
        get => ResolveStyleValue(style => style.Italic);
        set => EnsureStyle().Italic = value;
    }

    /// <summary>Explicit or inherited underline state.</summary>
    public bool? Underline {
        get => ResolveStyleValue(style => style.Underline);
        set { if (value != true || Underline != true) EnsureStyle().Underline = value; }
    }
    /// <summary>Explicit or inherited underline line style; null when no style sets one.</summary>
    public OfficeTextDecorationStyle? UnderlineStyle {
        get => ResolveStyleValue(style => style.UnderlineStyle);
        set => EnsureStyle().UnderlineStyle = value;
    }

    /// <summary>Explicit or inherited strike-through line style; null when no style sets one.</summary>
    public OfficeTextDecorationStyle? StrikethroughStyle {
        get => ResolveStyleValue(style => style.StrikethroughStyle);
        set => EnsureStyle().StrikethroughStyle = value;
    }

    /// <summary>Explicit or inherited native underline style.</summary>
    internal OdfTextDecorationStyle? NativeUnderlineStyle {
        get => ResolveStyleValue(style => style.NativeUnderlineStyle);
        set => EnsureStyle().NativeUnderlineStyle = value;
    }
    /// <summary>Explicit or inherited native underline line count.</summary>
    internal OdfTextDecorationType? NativeUnderlineType {
        get => ResolveStyleValue(style => style.NativeUnderlineType);
        set => EnsureStyle().NativeUnderlineType = value;
    }
    /// <summary>Whether the effective underline uses a non-solid ODF decoration style.</summary>
    internal bool UsesNonSolidUnderlineStyle =>
        ResolveStyleValue(style => style.UsesNonSolidUnderlineStyle) == true;

    /// <summary>Explicit or inherited strike-through state.</summary>
    public bool? Strikethrough {
        get => ResolveStyleValue(style => style.Strikethrough);
        set { if (value != true || Strikethrough != true) EnsureStyle().Strikethrough = value; }
    }
    /// <summary>Explicit or inherited native line-through style.</summary>
    internal OdfTextDecorationStyle? NativeLineThroughStyle {
        get => ResolveStyleValue(style => style.NativeLineThroughStyle);
        set => EnsureStyle().NativeLineThroughStyle = value;
    }
    /// <summary>Explicit or inherited native line-through line count.</summary>
    internal OdfTextDecorationType? NativeLineThroughType {
        get => ResolveStyleValue(style => style.NativeLineThroughType);
        set => EnsureStyle().NativeLineThroughType = value;
    }
    /// <summary>Whether the effective line-through uses a non-solid ODF decoration style.</summary>
    internal bool UsesNonSolidLineThroughStyle =>
        ResolveStyleValue(style => style.UsesNonSolidLineThroughStyle) == true;

    internal bool HidesText => ResolveStyleValue(style => style.HidesText) == true;
    internal OdfLength? FontSizeValue => ResolveStyleValue(style => style.FontSizeValue) is not { } size ? null
        : size.TryToPoints(out _) ? size : ResolveRelativeFontSize(new XElement[0]) ?? size;

    /// <summary>
    /// The size of text whose nearest style states a share of the size it is based on, or null when that cannot be read.
    /// Text outside of links and spans takes the styles of the paragraph alone.
    /// </summary>
    internal OdfLength? ResolveRelativeFontSize(params XElement[] inline) {
        OdfStyle? style = StyleName == null ? null : _document.Styles.FindInPart(OdfStyleFamily.Paragraph, StyleName, _partPath);
        try {
            double size = OdfTextStyleResolver.ResolveFontSize(inline.SelectMany(element => OdfInlineStyleResolver.InlineStyles(_document.Styles, element, _partPath))
                .Concat(_document.Styles.ResolveWithDefault(style, OdfStyleFamily.Paragraph)));
            return OdfLength.Points(size);
        } catch (Exception exception) when (exception is FormatException or ArgumentException or NotSupportedException or OverflowException) {
            return null;
        }
    }
    /// <summary>Explicit or inherited font size.</summary>
    public OfficeLength? FontSize {
        get => OdfLength.ToOfficeLength(ResolveStyleValue(style => style.FontSizeValue));
        set => EnsureStyle().FontSize = value;
    }
    /// <summary>Explicit or inherited baseline placement.</summary>
    public OfficeTextBaseline? Baseline {
        get => ResolveStyleValue(style => style.Baseline);
        set => EnsureStyle().Baseline = value;
    }
    /// <summary>Explicit or inherited display-time case transformation.</summary>
    public OfficeTextCase? TextCase {
        get => ResolveStyleValue(style => style.TextCase);
        set => EnsureStyle().TextCase = value;
    }

    /// <summary>Explicit or inherited small-cap display formatting.</summary>
    public bool? SmallCaps {
        get => ResolveStyleValue(style => style.SmallCaps);
        set => EnsureStyle().SmallCaps = value;
    }

    /// <summary>Explicit or inherited text color.</summary>
    public OfficeColor? Color {
        get => ResolveStyleValue(style => style.Color);
        set => EnsureStyle().Color = value;
    }

    /// <summary>Explicit or inherited text background color.</summary>
    public OfficeColor? TextBackgroundColor {
        get {
            OdfStyle? style = StyleName == null ? null : _document.Styles.FindInPart(
                OdfStyleFamily.Paragraph, StyleName, _partPath);
            return _document.Styles.ResolveTextBackgroundColor(style ?? _document.Styles.FindDefault(OdfStyleFamily.Paragraph));
        }
        set => EnsureStyle().TextBackgroundColor = value;
    }

    /// <summary>Explicit or inherited font family.</summary>
    public string? FontFamily {
        get => ResolveStyleValue(style => style.FontFamily);
        set => EnsureStyle().FontFamily = value;
    }

    /// <summary>Explicit or inherited paragraph background color.</summary>
    public OfficeColor? BackgroundColor {
        get {
            OdfStyle? style = StyleName == null ? null : _document.Styles.FindInPart(
                OdfStyleFamily.Paragraph, StyleName, _partPath);
            return _document.Styles.ResolveBackgroundColor(style ?? _document.Styles.FindDefault(OdfStyleFamily.Paragraph));
        }
        set => EnsureStyle().BackgroundColor = value;
    }

    /// <summary>Explicit or inherited horizontal paragraph alignment.</summary>
    public OfficeAlignment? Alignment {
        get => OdfAlignment.ParseAlignment(ResolveStyleValue(style => style.TextAlign));
        set {
            string? token = OdfAlignment.FormatAlignment(value);
            EnsureStyle().TextAlign = token;
        }
    }

    /// <summary>Effective ODF writing-mode token, such as <c>lr-tb</c> or <c>rl-tb</c>.</summary>
    public string? WritingMode {
        get => ResolveStyleValue(style => style.WritingMode);
        set => EnsureStyle().WritingMode = value;
    }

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
    public OfficeLineSpacing? LineSpacing {
        get => ResolveStyleValue(style => style.LineSpacing);
        set => EnsureStyle().LineSpacing = value;
    }

    internal OdfLength? IndentStartValue => ResolveStyleValue(style => style.MarginLeftValue);
    /// <summary>Explicit or inherited paragraph start indentation.</summary>
    public OfficeLength? IndentStart {
        get => OdfLength.ToOfficeLength(ResolveStyleValue(style => style.MarginLeftValue));
        set => EnsureStyle().IndentStart = value;
    }

    internal OdfLength? IndentEndValue => ResolveStyleValue(style => style.MarginRightValue);
    /// <summary>Explicit or inherited paragraph end indentation.</summary>
    public OfficeLength? IndentEnd {
        get => OdfLength.ToOfficeLength(ResolveStyleValue(style => style.MarginRightValue));
        set => EnsureStyle().IndentEnd = value;
    }

    internal OdfLength? FirstLineIndentValue => ResolveStyleValue(style => style.TextIndentValue);
    /// <summary>Explicit or inherited first-line indentation.</summary>
    public OfficeLength? FirstLineIndent {
        get => OdfLength.ToOfficeLength(ResolveStyleValue(style => style.TextIndentValue));
        set => EnsureStyle().FirstLineIndent = value;
    }

    internal OdfLength? SpacingBeforeValue => ResolveStyleValue(style => style.MarginTopValue);
    /// <summary>Explicit or inherited spacing before the paragraph.</summary>
    public OfficeLength? SpacingBefore {
        get => OdfLength.ToOfficeLength(ResolveStyleValue(style => style.MarginTopValue));
        set => EnsureStyle().SpacingBefore = value;
    }

    internal OdfLength? SpacingAfterValue => ResolveStyleValue(style => style.MarginBottomValue);
    /// <summary>Explicit or inherited spacing after the paragraph.</summary>
    public OfficeLength? SpacingAfter {
        get => OdfLength.ToOfficeLength(ResolveStyleValue(style => style.MarginBottomValue));
        set => EnsureStyle().SpacingAfter = value;
    }

    /// <summary>Appends plain text while encoding ODF whitespace semantics.</summary>
    public OdtParagraph AddText(string text) {
        EnsureMaterialized();
        OdfTextCodec.Append(_element, text);
        Dirty();
        return this;
    }

    /// <summary>Changes stored paragraph text casing while preserving spans, hyperlinks, bookmarks, and images.</summary>
    public OdtParagraph TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) {
        EnsureMaterialized();
        OdfTextCodec.TransformTextCase(_element, textCase, culture);
        Dirty();
        return this;
    }

    /// <summary>Appends a styled text span.</summary>
    public OdtSpan AddRun(string? text = null) {
        EnsureMaterialized();
        var element = new XElement(OdfNamespaces.Text + "span");
        OdfTextCodec.Append(element, text);
        _element.Add(element);
        Dirty();
        return new OdtSpan(_document, element, _partPath);
    }

    /// <summary>Appends a hyperlink without resolving or fetching its target.</summary>
    public OdtHyperlink AddHyperlink(string text, string href) {
        ArgumentException.ThrowIfNullOrWhiteSpace(href);
        EnsureMaterialized();
        var element = new XElement(OdfNamespaces.Text + "a",
            new XAttribute(OdfNamespaces.XLink + "type", "simple"),
            new XAttribute(OdfNamespaces.XLink + "href", href));
        OdfTextCodec.Append(element, text);
        _element.Add(element);
        Dirty();
        return new OdtHyperlink(_document, element, _partPath);
    }

    /// <summary>Appends a native ODT field with cached display text.</summary>
    public OdtField AddField(OdtFieldKind kind, string? displayText) {
        EnsureMaterialized();
        XElement element = OdtField.CreateElement(kind, displayText);
        _element.Add(element);
        Dirty();
        return new OdtField(_document, element, _partPath);
    }

    /// <summary>Appends a collapsed bookmark.</summary>
    public OdtParagraph AddBookmark(string name) {
        ValidateBookmarkName(name);
        EnsureMaterialized();
        _element.Add(new XElement(OdfNamespaces.Text + "bookmark", new XAttribute(OdfNamespaces.Text + "name", name)));
        Dirty();
        return this;
    }

    /// <summary>Appends a bookmark range start marker.</summary>
    public OdtParagraph AddBookmarkStart(string name) {
        ValidateBookmarkName(name);
        EnsureMaterialized();
        _element.Add(new XElement(OdfNamespaces.Text + "bookmark-start", new XAttribute(OdfNamespaces.Text + "name", name)));
        Dirty();
        return this;
    }

    /// <summary>Appends a bookmark range end marker.</summary>
    public OdtParagraph AddBookmarkEnd(string name) {
        ValidateBookmarkName(name);
        EnsureMaterialized();
        _element.Add(new XElement(OdfNamespaces.Text + "bookmark-end", new XAttribute(OdfNamespaces.Text + "name", name)));
        Dirty();
        return this;
    }

    /// <summary>Appends a native footnote at the current inline position.</summary>
    public OdtNote AddFootnote(string text) => AddNote(OdtNoteKind.Footnote, text);

    /// <summary>Appends a native endnote at the current inline position.</summary>
    public OdtNote AddEndnote(string text) => AddNote(OdtNoteKind.Endnote, text);

    private OdtNote AddNote(OdtNoteKind kind, string text) {
        if (_materializeForEdit != null) {
            _document.ValidateNoteInsertion(kind, text);
            EnsureMaterialized();
        } else if (_element.Ancestors().Any(ancestor =>
            ancestor.Name == OdfNamespaces.Table + "table-row" &&
            OdsRepeatModel.Read(ancestor, OdfNamespaces.Table + "number-rows-repeated") > 1 ||
            ancestor.Name == OdfNamespaces.Table + "table-cell" &&
            OdsRepeatModel.Read(ancestor, OdfNamespaces.Table + "number-columns-repeated") > 1)) {
            throw new NotSupportedException("Insert notes through the logical table cell when its row or cell is repeated.");
        }
        return _document.AddNote(_element, _partPath, kind, text);
    }

    /// <summary>Adds an embedded image from a file. The format is detected from the content.</summary>
    public OdtImage AddImage(string path, OfficeLength width, OfficeLength height, OdtImageOptions? options = null) {
        string? fileName = options?.FileName;
        byte[] data = OdfImageStore.ReadFile(path, ref fileName);
        return AddImageCore(data, fileName, width, height, options);
    }

    /// <summary>Adds an embedded image from a stream. The format is detected from the content; the stream stays open.</summary>
    public OdtImage AddImage(Stream stream, OfficeLength width, OfficeLength height, OdtImageOptions? options = null) =>
        AddImageCore(OdfImageStore.ReadStream(stream), options?.FileName, width, height, options);

    /// <summary>Adds an embedded image from bytes. The format is detected from the content; the bytes are copied.</summary>
    public OdtImage AddImage(byte[] bytes, OfficeLength width, OfficeLength height, OdtImageOptions? options = null) =>
        AddImageCore(bytes, options?.FileName, width, height, options);

    private OdtImage AddImageCore(byte[] data, string? fileName, OfficeLength width, OfficeLength height, OdtImageOptions? options) {
        OdtImageAnchor anchor = options?.Anchor ?? OdtImageAnchor.Inline;
        if (!Enum.IsDefined(typeof(OdtImageAnchor), anchor)) throw new ArgumentOutOfRangeException(nameof(options), anchor, "Unknown image anchor.");
        EnsureMaterialized();
        OdtImage image = OdtImage.Create(_document, data, fileName, width, height, anchor, options?.Name);
        _element.Add(image.Element);
        Dirty();
        return image;
    }

    internal OdtParagraph InsertParagraphAfter() {
        EnsureMaterialized();
        var sibling = new XElement(_element.Name,
            _element.Attributes().Where(attribute => attribute.Name == OdfNamespaces.Text + "style-name"
                || attribute.Name == OdfNamespaces.Text + "outline-level"));
        _element.AddAfterSelf(sibling);
        Dirty();
        return new OdtParagraph(_document, sibling, _partPath);
    }

    internal OdtDocument Document => _document;
    internal XElement Element => _element;

    /// <summary>Turns the paragraph into a heading of a level, 1 to 10.</summary>
    internal void MakeHeading(int level) {
        _element.Name = OdfNamespaces.Text + "h";
        _element.SetAttributeValue(OdfNamespaces.Text + "outline-level", level);
        Dirty();
    }

    private XElement EnsureMaterialized() {
        if (_materializeForEdit != null) {
            _element = _materializeForEdit();
            _materializeForEdit = null;
        }
        else if (HasRepeatedAncestor()) {
            throw new NotSupportedException("Edit repeated table paragraphs through the logical table cell.");
        }
        return _element;
    }

    private bool NeedsMaterialization => _materializeForEdit != null || HasRepeatedAncestor();
    private bool HasRepeatedAncestor() => _element.Ancestors().Any(ancestor =>
        ancestor.Name == OdfNamespaces.Table + "table-row" && OdsRepeatModel.Read(ancestor, OdfNamespaces.Table + "number-rows-repeated") > 1 ||
        ancestor.Name == OdfNamespaces.Table + "table-cell" && OdsRepeatModel.Read(ancestor, OdfNamespaces.Table + "number-columns-repeated") > 1);

    private Func<XElement>? ChildEdit(XElement child) => OdfElementMutation.ForDescendant(
        _element, child, NeedsMaterialization ? EnsureMaterialized : null);

    /// <summary>Materializes this paragraph and resolves its copy-on-write style for one formatting batch.</summary>
    internal OdfStyle EnsureStyle() => _document.Styles.EnsureAutomaticStyle(
        EnsureMaterialized(), OdfNamespaces.Text + "style-name", OdfStyleFamily.Paragraph, "ofP", _partPath);

    private T? ResolveStyleValue<T>(Func<OdfStyle, T?> selector) where T : struct {
        OdfStyle? style = StyleName == null ? null : _document.Styles.FindInPart(OdfStyleFamily.Paragraph, StyleName, _partPath);
        foreach (OdfStyle candidate in _document.Styles.ResolveWithDefault(style, OdfStyleFamily.Paragraph)) {
            T? value = selector(candidate);
            if (value.HasValue) return value;
        }
        return null;
    }

    private string? ResolveStyleValue(Func<OdfStyle, string?> selector) {
        OdfStyle? style = StyleName == null ? null : _document.Styles.FindInPart(OdfStyleFamily.Paragraph, StyleName, _partPath);
        foreach (OdfStyle candidate in _document.Styles.ResolveWithDefault(style, OdfStyleFamily.Paragraph)) {
            string? value = selector(candidate);
            if (value != null) return value;
        }
        return null;
    }

    private static void ValidateBookmarkName(string name) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
    }


    private void Dirty() => _document.MarkPartDirty(_partPath);
}
