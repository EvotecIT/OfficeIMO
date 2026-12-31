using OfficeIMO.Spreadsheet;

namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed ODS cell produced without expanding surrounding repeat runs.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdsCell {
    private readonly OdsDocument _document;
    private readonly string? _inheritedStyleName;
    private readonly Func<string?>? _inheritedStyleResolver;
    private XElement _element;

    internal OdsCell(OdsDocument document, XElement element, string? inheritedStyleName = null,
        Func<string?>? inheritedStyleResolver = null) {
        _document = document; _element = element; _inheritedStyleName = inheritedStyleName;
        _inheritedStyleResolver = inheritedStyleResolver;
    }
    internal XElement Element => _element;
    private string? InheritedStyleName => _inheritedStyleResolver == null
        ? _inheritedStyleName : _inheritedStyleResolver();

    /// <summary>True when this position is covered by a merged cell.</summary>
    public bool IsCovered => _element.Name == OdfNamespaces.Table + "covered-table-cell";
    /// <summary>Typed cached value.</summary>
    public OdsCellValue Value => ReadValue(_element);
    /// <summary>Decoded display text.</summary>
    public string Text => ReadDisplayText(_element);
    /// <summary>Raw OpenFormula expression, including any namespace prefix.</summary>
    public string? Formula {
        get => (string?)_element.Attribute(OdfNamespaces.Table + "formula");
        set {
            EnsureEditable();
            string? current = (string?)_element.Attribute(OdfNamespaces.Table + "formula");
            if (string.Equals(current, value, StringComparison.Ordinal)) return;
            _element.SetAttributeValue(OdfNamespaces.Table + "formula", value);
            ClearValueAttributes();
            foreach (XElement paragraph in _element.Elements(OdfNamespaces.Text + "p").ToList()) paragraph.Remove();
            Dirty();
        }
    }
    /// <summary>The annotation attached to this cell, when present.</summary>
    public OdsAnnotation? Annotation => ReadAnnotations(_document, _element).FirstOrDefault();
    /// <summary>Annotation elements present on this cell. Conforming ODF permits at most one.</summary>
    public IReadOnlyList<OdsAnnotation> Annotations => ReadAnnotations(_document, _element);
    /// <summary>Referenced cell style name.</summary>
    public string? StyleName {
        get => (string?)_element.Attribute(OdfNamespaces.Table + "style-name");
        set { EnsureEditable(); _element.SetAttributeValue(OdfNamespaces.Table + "style-name", value); Dirty(); }
    }
    /// <summary>Referenced number/date/time data style through the cell style.</summary>
    public string? NumberFormatName {
        get => ResolveReference(style => style.DataStyleName);
        set { EnsureStyle().DataStyleName = value; }
    }
    /// <summary>Language tag of the cell text through the cell style.</summary>
    internal string? LanguageTag => ResolveReference(static style => style.Element.Element(OdfNamespaces.Style + "text-properties") is { } text
        ? OdsDataStyle.ReadLanguage(text, OdfNamespaces.Fo, OdfNamespaces.Style) : null);
    /// <summary>Referenced content validation rule.</summary>
    public string? ValidationName {
        get => (string?)_element.Attribute(OdfNamespaces.Table + "content-validation-name");
        set { EnsureEditable(); _element.SetAttributeValue(OdfNamespaces.Table + "content-validation-name", value); Dirty(); }
    }
    /// <summary>Explicit or inherited bold state.</summary>
    public bool? Bold {
        get => Resolve(style => style.Bold);
        set => EnsureStyle().Bold = value;
    }
    /// <summary>Explicit or inherited italic state.</summary>
    public bool? Italic {
        get => Resolve(style => style.Italic);
        set => EnsureStyle().Italic = value;
    }
    /// <summary>Explicit or inherited underline state.</summary>
    public bool? Underline { get => Resolve(style => style.Underline); set { if (value != true || Underline != true) EnsureStyle().Underline = value; } }
    /// <summary>Explicit or inherited underline line style; null when no style sets one.</summary>
    public OfficeTextDecorationStyle? UnderlineStyle { get => Resolve(style => style.UnderlineStyle); set => EnsureStyle().UnderlineStyle = value; }
    /// <summary>Explicit or inherited native underline pattern.</summary>
    internal OdfTextDecorationStyle? NativeUnderlineStyle { get => Resolve(style => style.NativeUnderlineStyle); set => EnsureStyle().NativeUnderlineStyle = value; }
    /// <summary>Explicit or inherited underline line count.</summary>
    internal OdfTextDecorationType? NativeUnderlineType { get => Resolve(style => style.NativeUnderlineType); set => EnsureStyle().NativeUnderlineType = value; }
    /// <summary>Explicit or inherited strikethrough state.</summary>
    public bool? Strikethrough { get => Resolve(style => style.Strikethrough); set { if (value != true || Strikethrough != true) EnsureStyle().Strikethrough = value; } }
    /// <summary>Explicit or inherited strike-through line style; null when no style sets one.</summary>
    public OfficeTextDecorationStyle? StrikethroughStyle { get => Resolve(style => style.StrikethroughStyle); set => EnsureStyle().StrikethroughStyle = value; }
    /// <summary>Explicit or inherited native strikethrough pattern.</summary>
    internal OdfTextDecorationStyle? NativeLineThroughStyle { get => Resolve(style => style.NativeLineThroughStyle); set => EnsureStyle().NativeLineThroughStyle = value; }
    /// <summary>Explicit or inherited strikethrough line count.</summary>
    internal OdfTextDecorationType? NativeLineThroughType { get => Resolve(style => style.NativeLineThroughType); set => EnsureStyle().NativeLineThroughType = value; }
    /// <summary>Explicit or inherited baseline placement.</summary>
    public OfficeTextBaseline? Baseline { get => Resolve(style => style.Baseline); set => EnsureStyle().Baseline = value; }
    /// <summary>Explicit or inherited display-time case transformation.</summary>
    public OfficeTextCase? TextCase { get => Resolve(style => style.TextCase); set => EnsureStyle().TextCase = value; }
    /// <summary>Explicit or inherited small-cap display formatting.</summary>
    public bool? SmallCaps { get => Resolve(style => style.SmallCaps); set => EnsureStyle().SmallCaps = value; }
    internal OdfLength? FontSizeValue => Resolve(style => style.FontSizeValue);
    /// <summary>Explicit or inherited font size.</summary>
    public OfficeLength? FontSize {
        get => OdfLength.ToOfficeLength(Resolve(style => style.FontSizeValue));
        set => EnsureStyle().FontSize = value;
    }
    /// <summary>Explicit or inherited font family.</summary>
    public string? FontFamily {
        get => ResolveReference(style => style.FontFamily);
        set => EnsureStyle().FontFamily = value;
    }
    /// <summary>Explicit or inherited text color.</summary>
    public OfficeColor? Color {
        get => Resolve(style => style.Color);
        set => EnsureStyle().Color = value;
    }
    /// <summary>Explicit or inherited cell background color.</summary>
    public OfficeColor? BackgroundColor {
        get {
            OdfStyle? style = ReferencedStyle;
            return _document.Styles.ResolveCellBackgroundColor(style);
        }
        set => EnsureStyle().BackgroundColor = value;
    }
    /// <summary>Explicit or inherited horizontal text alignment, or null for unspecified or unmapped native tokens.</summary>
    public OfficeAlignment? Alignment {
        get => OdfAlignment.ParseAlignment(AlignmentToken);
        set {
            string? token = OdfAlignment.FormatAlignment(value);
            EnsureStyle().TextAlign = token;
        }
    }
    internal string? AlignmentToken => ResolveReference(style => style.TextAlign);
    /// <summary>Explicit or inherited table-cell horizontal alignment source token.</summary>
    public string? TextAlignSource {
        get => ResolveReference(style => style.CellTextAlignSource);
        set => EnsureStyle().CellTextAlignSource = value;
    }
    /// <summary>Explicit or inherited table-cell vertical alignment, or null for unspecified or unmapped native tokens.</summary>
    public OfficeTextVerticalAlignment? VerticalAlignment {
        get => OdfAlignment.ParseVertical(VerticalAlignmentToken);
        set {
            string? token = OdfAlignment.FormatVertical(value);
            EnsureStyle().CellVerticalAlign = token;
        }
    }
    internal string? VerticalAlignmentToken => ResolveReference(style => style.CellVerticalAlign);
    /// <summary>Explicit or inherited table-cell wrapping token.</summary>
    public string? WrapOption {
        get => ResolveReference(style => style.CellWrapOption);
        set => EnsureStyle().CellWrapOption = value;
    }

    /// <summary>Clears value content while retaining style, formula, validation, and annotations.</summary>
    public void ClearValue() {
        EnsureEditable();
        ClearValueAttributes();
        foreach (XElement paragraph in _element.Elements(OdfNamespaces.Text + "p").ToList()) paragraph.Remove();
        Dirty();
    }

    /// <summary>Sets a string value and display text.</summary>
    [PowerForge.Fluent.FluentMutator("Text")]
    internal void SetString(string? value) {
        EnsureEditable();
        string text = value ?? string.Empty;
        ClearValueAttributes();
        _element.SetAttributeValue(OdfNamespaces.Office + "value-type", "string");
        if (_element.Attribute(OdfNamespaces.Table + "formula") != null) {
            _element.SetAttributeValue(OdfNamespaces.Office + "string-value", text);
        }
        ReplaceDisplayText(text);
        Dirty();
    }

    /// <summary>Shows other text than the stored string, as a text format with words of its own does.</summary>
    internal void ShowStringAs(string displayText) {
        EnsureEditable();
        _element.SetAttributeValue(OdfNamespaces.Office + "string-value", Value.LexicalValue);
        XElement? link = _element.Elements(OdfNamespaces.Text + "p").FirstOrDefault()?.Element(OdfNamespaces.Text + "a");
        if (link == null) {
            ReplaceDisplayText(displayText);
        } else {
            link.RemoveNodes();
            OdfTextCodec.Append(link, displayText);
        }
        Dirty();
    }

    /// <summary>Transforms stored string text while retaining the cell style.</summary>
    /// <returns><see langword="true"/> when a string value was transformed; otherwise <see langword="false"/>.</returns>
    public bool TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, CultureInfo? culture = null) {
        if (Formula != null || Value.Kind != OdsCellValueKind.String) return false;
        EnsureEditable();
        List<XElement> paragraphs = _element.Elements(OdfNamespaces.Text + "p").ToList();
        XAttribute? storedValue = _element.Attribute(OdfNamespaces.Office + "string-value");
        if (paragraphs.Count == 0 && storedValue != null) {
            storedValue.Value = OfficeIMO.Drawing.OfficeTextCaseTransformer.Apply(storedValue.Value, textCase, culture);
            Dirty();
            return true;
        }

        // A text format can show other text than the stored string; its words must not become part of the value.
        bool showsOtherText = storedValue != null && storedValue.Value != Text;
        OdfTextCodec.TransformTextCase(paragraphs, textCase, culture);
        if (storedValue != null) storedValue.Value = showsOtherText
            ? OfficeIMO.Drawing.OfficeTextCaseTransformer.Apply(storedValue.Value, textCase, culture) : Text;
        Dirty();
        return true;
    }

    /// <summary>Sets a double value.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetNumber(double value) => SetNumeric("float", OfficeIMO.Core.Internal.OfficeRoundTripText.Format(value, CultureInfo.InvariantCulture), value.ToString(CultureInfo.InvariantCulture));
    /// <summary>Sets a decimal without a binary floating-point round trip.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetDecimal(decimal value) => SetNumeric("float", value.ToString(CultureInfo.InvariantCulture), value.ToString(CultureInfo.InvariantCulture));

    /// <summary>Sets a boolean value.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetBoolean(bool value) {
        EnsureEditable(); ClearValueAttributes();
        string lexical = value ? "true" : "false";
        _element.SetAttributeValue(OdfNamespaces.Office + "value-type", "boolean");
        _element.SetAttributeValue(OdfNamespaces.Office + "boolean-value", lexical);
        ReplaceDisplayText(lexical.ToUpperInvariant()); Dirty();
    }

    /// <summary>Sets a local date or date-time value.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetDate(DateTime value) {
        string lexical = value.TimeOfDay == TimeSpan.Zero
            ? value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
            : value.ToString("yyyy-MM-ddTHH:mm:ss.fffffff", CultureInfo.InvariantCulture).TrimEnd('0').TrimEnd('.');
        SetDateLexical(lexical, value.ToString("d", CultureInfo.InvariantCulture));
    }

    /// <summary>Sets an offset-aware date-time value.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetDateTime(DateTimeOffset value) => SetDateLexical(value.ToString("o", CultureInfo.InvariantCulture), value.ToString("g", CultureInfo.InvariantCulture));

    /// <summary>Sets a time-of-day using the ODF duration representation.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetTime(TimeSpan value) {
        if (value < TimeSpan.Zero || value >= TimeSpan.FromDays(1)) throw new ArgumentOutOfRangeException(nameof(value), "Time of day must be within one day.");
        SetDurationCore(value);
    }

    /// <summary>Sets a duration. ODF stores both time-of-day and duration values as ISO durations.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetDuration(TimeSpan value) => SetDurationCore(value);

    /// <summary>Sets a percentage from a fractional value, where 0.25 represents 25%.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetPercentage(decimal value) => SetNumeric("percentage", value.ToString(CultureInfo.InvariantCulture),
        (value * 100m).ToString(CultureInfo.InvariantCulture) + "%");

    /// <summary>Sets a currency amount and ISO currency code.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetCurrency(decimal value, string currencyCode) {
        ArgumentException.ThrowIfNullOrWhiteSpace(currencyCode);
        EnsureEditable(); ClearValueAttributes();
        string lexical = value.ToString(CultureInfo.InvariantCulture);
        _element.SetAttributeValue(OdfNamespaces.Office + "value-type", "currency");
        _element.SetAttributeValue(OdfNamespaces.Office + "value", lexical);
        _element.SetAttributeValue(OdfNamespaces.Office + "currency", currencyCode.ToUpperInvariant());
        ReplaceDisplayText(lexical + " " + currencyCode.ToUpperInvariant()); Dirty();
    }

    /// <summary>Sets a hyperlink display value without fetching its target.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetHyperlink(string text, string href) {
        ArgumentException.ThrowIfNullOrWhiteSpace(href);
        EnsureEditable();
        if (_element.Attribute(OdfNamespaces.Office + "value-type") == null &&
            _element.Attribute(OdfNamespaces.Table + "formula") == null) {
            _element.SetAttributeValue(OdfNamespaces.Office + "value-type", "string");
            _element.SetAttributeValue(OdfNamespaces.Office + "string-value", text);
        }
        ReplaceDisplayText(text);
        XElement paragraph = _element.Elements(OdfNamespaces.Text + "p").First();
        paragraph.RemoveNodes();
        var link = new XElement(OdfNamespaces.Text + "a",
            new XAttribute(OdfNamespaces.XLink + "type", "simple"),
            new XAttribute(OdfNamespaces.XLink + "href", href));
        OdfTextCodec.Append(link, text);
        paragraph.Add(link); Dirty();
    }

    /// <summary>Adds an annotation to this cell.</summary>
    public OdsAnnotation AddAnnotation(
        string text,
        string? creator = null,
        DateTimeOffset? date = null,
        string? name = null) {
        ArgumentNullException.ThrowIfNull(text);
        EnsureEditable();
        if (_element.Elements(OdfNamespaces.Office + "annotation").Any()) {
            throw new InvalidOperationException("An ODF spreadsheet cell can contain only one annotation.");
        }
        var annotationElement = new XElement(OdfNamespaces.Office + "annotation");
        XElement? rangeSource = _element.Element(OdfNamespaces.Table + "cell-range-source");
        if (rangeSource == null) _element.AddFirst(annotationElement); else rangeSource.AddAfterSelf(annotationElement);
        var annotation = new OdsAnnotation(_document, annotationElement) {
            Name = name,
            Creator = creator,
            Date = date,
            Text = text
        };
        Dirty();
        return annotation;
    }

    internal static OdsCellValue ReadValue(XElement element) {
        string display = ReadDisplayText(element);
        string? type = (string?)element.Attribute(OdfNamespaces.Office + "value-type");
        switch (type) {
            case "string": return new OdsCellValue(OdsCellValueKind.String,
                (string?)element.Attribute(OdfNamespaces.Office + "string-value") ?? display, display);
            case "float": return new OdsCellValue(OdsCellValueKind.Number,
                (string?)element.Attribute(OdfNamespaces.Office + "value") ?? string.Empty, display);
            case "boolean": return new OdsCellValue(OdsCellValueKind.Boolean,
                (string?)element.Attribute(OdfNamespaces.Office + "boolean-value") ?? "false", display);
            case "date": return new OdsCellValue(OdsCellValueKind.Date,
                (string?)element.Attribute(OdfNamespaces.Office + "date-value") ?? string.Empty, display);
            case "time": return new OdsCellValue(OdsCellValueKind.Time,
                (string?)element.Attribute(OdfNamespaces.Office + "time-value") ?? string.Empty, display);
            case "percentage": return new OdsCellValue(OdsCellValueKind.Percentage,
                (string?)element.Attribute(OdfNamespaces.Office + "value") ?? string.Empty, display);
            case "currency": return new OdsCellValue(OdsCellValueKind.Currency,
                (string?)element.Attribute(OdfNamespaces.Office + "value") ?? string.Empty, display,
                (string?)element.Attribute(OdfNamespaces.Office + "currency"));
            default: return display.Length > 0 ? new OdsCellValue(OdsCellValueKind.String, display, display) : OdsCellValue.Empty;
        }
    }

    internal static string ReadText(XElement element, out bool formulaWithoutResult) {
        string text = ReadValue(element).ToString();
        // An empty text is a result. An empty value of any other type is none.
        formulaWithoutResult = text.Length == 0 && element.Attribute(OdfNamespaces.Table + "formula") != null
            && (string?)element.Attribute(OdfNamespaces.Office + "value-type") != "string";
        return text;
    }

    internal static string ReadFormulaText(XElement element) {
        string formula = (string?)element.Attribute(OdfNamespaces.Table + "formula") ?? string.Empty;
        SpreadsheetFormulaSyntaxTree syntax = SpreadsheetFormulaSyntaxTree.Parse(formula, SpreadsheetFormulaDialect.OpenFormula);
        if (!syntax.IsValid) return formula;
        SpreadsheetFormulaTranslationResult translated = syntax.TranslateTo(SpreadsheetFormulaDialect.ExcelA1);
        return translated.IsSuccessful ? translated.Formula : formula;
    }

    internal static bool IsEmpty(XElement element) => element.Name == OdfNamespaces.Table + "covered-table-cell" ||
        ((string?)element.Attribute(OdfNamespaces.Office + "value-type") == null &&
         (string?)element.Attribute(OdfNamespaces.Table + "formula") == null &&
         !element.Elements(OdfNamespaces.Office + "annotation").Any() &&
         ReadDisplayText(element).Length == 0);

    internal static IReadOnlyList<OdsAnnotation> ReadAnnotations(OdsDocument document, XElement element) =>
        element.Elements(OdfNamespaces.Office + "annotation")
            .Select(annotation => new OdsAnnotation(document, annotation))
            .ToArray();

    internal void SetSpans(long rows, long columns) {
        // Excel ignores a merge that gives only one of the two counts.
        bool spans = rows > 1 || columns > 1;
        _element.SetAttributeValue(OdfNamespaces.Table + "number-rows-spanned", spans ? rows : (long?)null);
        _element.SetAttributeValue(OdfNamespaces.Table + "number-columns-spanned", spans ? columns : (long?)null);
        Dirty();
    }

    internal void ReplaceWithCoveredCell() {
        var covered = new XElement(OdfNamespaces.Table + "covered-table-cell");
        _element.ReplaceWith(covered); _element = covered; Dirty();
    }

    private static string ReadDisplayText(XElement element) {
        return OdfTextCodec.ReadJoined(element.Elements(OdfNamespaces.Text + "p"));
    }

    private void SetNumeric(string valueType, string lexical, string display) {
        EnsureEditable(); ClearValueAttributes();
        _element.SetAttributeValue(OdfNamespaces.Office + "value-type", valueType);
        _element.SetAttributeValue(OdfNamespaces.Office + "value", lexical);
        ReplaceDisplayText(display); Dirty();
    }

    private void SetDateLexical(string lexical, string display) {
        EnsureEditable(); ClearValueAttributes();
        _element.SetAttributeValue(OdfNamespaces.Office + "value-type", "date");
        _element.SetAttributeValue(OdfNamespaces.Office + "date-value", lexical);
        ReplaceDisplayText(display); Dirty();
    }

    private void SetDurationCore(TimeSpan value) {
        EnsureEditable(); ClearValueAttributes();
        string lexical = XmlConvert.ToString(value);
        _element.SetAttributeValue(OdfNamespaces.Office + "value-type", "time");
        _element.SetAttributeValue(OdfNamespaces.Office + "time-value", lexical);
        ReplaceDisplayText(value.ToString()); Dirty();
    }

    private void ReplaceDisplayText(string text) {
        foreach (XElement paragraph in _element.Elements(OdfNamespaces.Text + "p").ToList()) paragraph.Remove();
        var replacement = new XElement(OdfNamespaces.Text + "p");
        OdfTextCodec.Append(replacement, text);
        _element.Add(replacement);
    }

    private void ClearValueAttributes() {
        foreach (XName name in new[] {
            OdfNamespaces.Office + "value-type", OdfNamespaces.Office + "value", OdfNamespaces.Office + "string-value",
            OdfNamespaces.Office + "boolean-value", OdfNamespaces.Office + "date-value", OdfNamespaces.Office + "time-value",
            OdfNamespaces.Office + "currency"
        }) _element.Attribute(name)?.Remove();
    }

    /// <summary>Materializes this cell, imports its inherited binding, and resolves its copy-on-write style for one formatting batch.</summary>
    internal OdfStyle EnsureStyle() {
        EnsureEditable();
        string? inheritedStyle = InheritedStyleName;
        if (StyleName == null && inheritedStyle != null) {
            _element.SetAttributeValue(OdfNamespaces.Table + "style-name", inheritedStyle);
            Dirty();
        }
        return _document.Styles.EnsureAutomaticStyle(_element, OdfNamespaces.Table + "style-name", OdfStyleFamily.TableCell, "ofCell");
    }

    private OdfStyle? ReferencedStyle {
        get {
            string? name = StyleName ?? InheritedStyleName;
            return name != null
                ? _document.Styles.Find(OdfStyleFamily.TableCell, name)
                : _document.Styles.FindDefault(OdfStyleFamily.TableCell);
        }
    }

    private T? Resolve<T>(Func<OdfStyle, T?> selector) where T : struct {
        OdfStyle? style = ReferencedStyle;
        if (style != null) {
            foreach (OdfStyle candidate in _document.Styles.Resolve(style)) {
                T? value = selector(candidate); if (value.HasValue) return value;
            }
        }
        OdfStyle? defaultStyle = _document.Styles.FindDefault(OdfStyleFamily.TableCell);
        return defaultStyle == null ? null : selector(defaultStyle);
    }

    private string? ResolveReference(Func<OdfStyle, string?> selector) {
        OdfStyle? style = ReferencedStyle;
        if (style != null) {
            foreach (OdfStyle candidate in _document.Styles.Resolve(style)) {
                string? value = selector(candidate); if (value != null) return value;
            }
        }
        OdfStyle? defaultStyle = _document.Styles.FindDefault(OdfStyleFamily.TableCell);
        return defaultStyle == null ? null : selector(defaultStyle);
    }

    private void EnsureEditable() {
        if (IsCovered) throw new InvalidOperationException("Covered cells cannot be edited directly. Edit the merged range anchor instead.");
    }
    private void Dirty() => _document.MarkPartDirty("content.xml");
}

/// <summary>A sparse repeated cell run.</summary>
public sealed class OdsCellRun {
    private readonly OdsDocument _document;
    private readonly XElement _element;
    private readonly string? _inheritedStyleName;
    private readonly Func<string?>? _inheritedStyleResolver;
    internal OdsCellRun(OdsDocument document, XElement element, long startColumn, long repeatCount,
        string? inheritedStyleName = null, Func<string?>? inheritedStyleResolver = null) {
        _document = document; _element = element; StartColumn = startColumn; RepeatCount = repeatCount;
        _inheritedStyleName = inheritedStyleName;
        _inheritedStyleResolver = inheritedStyleResolver;
    }
    internal OdsCellRun WithInheritedStyle(string? styleName) =>
        new OdsCellRun(_document, _element, StartColumn, RepeatCount, styleName);
    /// <summary>True when both runs are segments of one serialized cell, split where the column default style changes.</summary>
    /// <summary>Whether LibreOffice marked the value as the error a formula ended with.</summary>
    internal bool IsMarkedAsError => (string?)_element.Attribute(OdfNamespaces.CalcExt + "value-type") == "error";

    internal XElement Element => _element;
    internal bool SharesSourceCell(OdsCellRun other) => ReferenceEquals(_element, other._element);
    /// <summary>Zero-based first logical column.</summary>
    public long StartColumn { get; }
    /// <summary>Number of logical cells represented by the run.</summary>
    public long RepeatCount { get; }
    /// <summary>True when this is a covered merged-cell run.</summary>
    public bool IsCovered => _element.Name == OdfNamespaces.Table + "covered-table-cell";
    /// <summary>Prototype value shared by the run.</summary>
    public OdsCellValue Value => OdsCell.ReadValue(_element);
    /// <summary>Prototype display text shared by the run.</summary>
    public string Text => Value.DisplayText;
    /// <summary>Prototype formula shared by the run.</summary>
    public string? Formula => (string?)_element.Attribute(OdfNamespaces.Table + "formula");
    /// <summary>Referenced prototype cell style.</summary>
    public string? StyleName => Cell.StyleName;
    /// <summary>Effective prototype cell style, including a row or column default.</summary>
    public string? EffectiveStyleName => StyleName ?? (_inheritedStyleResolver == null
        ? _inheritedStyleName : _inheritedStyleResolver());
    /// <summary>Referenced prototype number or date style.</summary>
    public string? NumberFormatName => Cell.NumberFormatName;
    internal string? LanguageTag => Cell.LanguageTag;
    /// <summary>Referenced prototype validation rule.</summary>
    public string? ValidationName => Cell.ValidationName;
    /// <summary>The annotation attached to the prototype cell, when present.</summary>
    public OdsAnnotation? Annotation => OdsCell.ReadAnnotations(_document, _element).FirstOrDefault();
    /// <summary>Annotation elements present on the prototype cell. Conforming ODF permits at most one.</summary>
    public IReadOnlyList<OdsAnnotation> Annotations => OdsCell.ReadAnnotations(_document, _element);
    /// <summary>Explicit or inherited prototype bold state.</summary>
    public bool? Bold => Cell.Bold;
    /// <summary>Explicit or inherited prototype italic state.</summary>
    public bool? Italic => Cell.Italic;
    /// <summary>Explicit or inherited prototype underline state.</summary>
    public bool? Underline => Cell.Underline;
    /// <summary>Explicit or inherited underline line style; null when no style sets one.</summary>
    public OfficeTextDecorationStyle? UnderlineStyle => Cell.UnderlineStyle;
    /// <summary>Explicit or inherited prototype underline pattern.</summary>
    internal OdfTextDecorationStyle? NativeUnderlineStyle => Cell.NativeUnderlineStyle;
    /// <summary>Explicit or inherited prototype underline line count.</summary>
    internal OdfTextDecorationType? NativeUnderlineType => Cell.NativeUnderlineType;
    /// <summary>Explicit or inherited prototype strikethrough state.</summary>
    public bool? Strikethrough => Cell.Strikethrough;
    /// <summary>Explicit or inherited strike-through line style; null when no style sets one.</summary>
    public OfficeTextDecorationStyle? StrikethroughStyle => Cell.StrikethroughStyle;
    /// <summary>Explicit or inherited prototype strikethrough pattern.</summary>
    internal OdfTextDecorationStyle? NativeLineThroughStyle => Cell.NativeLineThroughStyle;
    /// <summary>Explicit or inherited prototype strikethrough line count.</summary>
    internal OdfTextDecorationType? NativeLineThroughType => Cell.NativeLineThroughType;
    /// <summary>Explicit or inherited prototype baseline placement.</summary>
    public OfficeTextBaseline? Baseline => Cell.Baseline;
    /// <summary>Explicit or inherited prototype display-time case transformation.</summary>
    public OfficeTextCase? TextCase => Cell.TextCase;
    /// <summary>Explicit or inherited prototype small-cap formatting.</summary>
    public bool? SmallCaps => Cell.SmallCaps;
    /// <summary>Explicit or inherited prototype font size.</summary>
    public OfficeLength? FontSize => Cell.FontSize;
    internal OdfLength? FontSizeValue => Cell.FontSizeValue;
    /// <summary>Explicit or inherited prototype font family.</summary>
    public string? FontFamily => Cell.FontFamily;
    /// <summary>Explicit or inherited prototype text color.</summary>
    public OfficeColor? Color => Cell.Color;
    /// <summary>Explicit or inherited prototype cell background color.</summary>
    public OfficeColor? BackgroundColor => Cell.BackgroundColor;
    /// <summary>Explicit or inherited prototype horizontal text alignment, or null for unspecified or unmapped native tokens.</summary>
    public OfficeAlignment? Alignment => Cell.Alignment;
    internal string? AlignmentToken => Cell.AlignmentToken;
    /// <summary>Explicit or inherited prototype horizontal alignment source token.</summary>
    public string? TextAlignSource => Cell.TextAlignSource;
    /// <summary>Explicit or inherited prototype vertical alignment, or null for unspecified or unmapped native tokens.</summary>
    public OfficeTextVerticalAlignment? VerticalAlignment => Cell.VerticalAlignment;
    internal string? VerticalAlignmentToken => Cell.VerticalAlignmentToken;
    /// <summary>Explicit or inherited prototype wrapping token.</summary>
    public string? WrapOption => Cell.WrapOption;
    /// <summary>Simple hyperlink target stored in the prototype cell, when present.</summary>
    public string? HyperlinkHref => (string?)_element
        .Descendants(OdfNamespaces.Text + "a")
        .FirstOrDefault()?
        .Attribute(OdfNamespaces.XLink + "href");
    /// <summary>Number of rows spanned by the prototype merged-cell anchor.</summary>
    public long RowSpan => ReadSpan(OdfNamespaces.Table + "number-rows-spanned");
    /// <summary>Number of columns spanned by the prototype merged-cell anchor.</summary>
    public long ColumnSpan => ReadSpan(OdfNamespaces.Table + "number-columns-spanned");

    private OdsCell Cell => new OdsCell(_document, _element, _inheritedStyleName, _inheritedStyleResolver);
    private long ReadSpan(XName name) {
        string? lexical = (string?)_element.Attribute(name);
        return long.TryParse(lexical, NumberStyles.None, CultureInfo.InvariantCulture, out long value) && value > 0 ? value : 1;
    }
}
