namespace OfficeIMO.OpenDocument;

/// <summary>An XML-backed common or automatic ODF style.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OdfStyle {
    private readonly OdfDocument _document;
    private readonly XElement _element;

    internal OdfStyle(OdfDocument document, XElement element, string partPath, bool isAutomatic) {
        _document = document;
        _element = element;
        PartPath = partPath;
        IsAutomatic = isAutomatic;
    }

    /// <summary>Style name.</summary>
    public string Name => (string?)_element.Attribute(OdfNamespaces.Style + "name") ?? string.Empty;
    /// <summary>Style family.</summary>
    public OdfStyleFamily Family {
        get {
            if (!OdfStyleRepository.TryParseFamily((string?)_element.Attribute(OdfNamespaces.Style + "family"), out OdfStyleFamily family)) {
                throw new InvalidDataException($"Style '{Name}' has an unsupported family.");
            }
            return family;
        }
    }
    /// <summary>Optional parent style name.</summary>
    public string? ParentStyleName {
        get => (string?)_element.Attribute(OdfNamespaces.Style + "parent-style-name");
        set {
            if (value != null) OdfStyleRepository.ValidateStyleName(value);
            SetAttribute(_element, OdfNamespaces.Style + "parent-style-name", value);
        }
    }
    /// <summary>True for an automatic style.</summary>
    public bool IsAutomatic { get; }
    /// <summary>Conditional style mappings in their authored evaluation order.</summary>
    public IReadOnlyList<OdfStyleMap> ConditionalMaps => _element.Elements(OdfNamespaces.Style + "map")
        .Select(element => new OdfStyleMap(_document, element, PartPath)).ToList();

    /// <summary>Adds a native ODF conditional style mapping.</summary>
    public OdfStyleMap AddConditionalMap(string condition, string applyStyleName, string? baseCellAddress = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(condition);
        ArgumentException.ThrowIfNullOrWhiteSpace(applyStyleName);
        OdfStyleMap.ValidateBaseCellAddress(baseCellAddress);
        var element = new XElement(OdfNamespaces.Style + "map",
            new XAttribute(OdfNamespaces.Style + "condition", condition),
            new XAttribute(OdfNamespaces.Style + "apply-style-name", applyStyleName));
        if (baseCellAddress != null) element.SetAttributeValue(OdfNamespaces.Style + "base-cell-address", baseCellAddress);
        _element.Add(element);
        _document.MarkPartDirty(PartPath);
        return new OdfStyleMap(_document, element, PartPath);
    }
    /// <summary>Referenced number, currency, percentage, date, or time data style.</summary>
    public string? DataStyleName {
        get => (string?)_element.Attribute(OdfNamespaces.Style + "data-style-name");
        set => SetAttribute(_element, OdfNamespaces.Style + "data-style-name", value);
    }
    /// <summary>True when bold text is explicitly enabled by this style.</summary>
    public bool? Bold {
        get => ReadToggle(TextProperties, OdfNamespaces.Fo + "font-weight", "bold", "normal");
        set => WriteToggle(GetProperties(OdfNamespaces.Style + "text-properties"), OdfNamespaces.Fo + "font-weight", value, "bold", "normal");
    }
    /// <summary>True when italic text is explicitly enabled by this style.</summary>
    public bool? Italic {
        get => ReadToggle(TextProperties, OdfNamespaces.Fo + "font-style", "italic", "normal");
        set => WriteToggle(GetProperties(OdfNamespaces.Style + "text-properties"), OdfNamespaces.Fo + "font-style", value, "italic", "normal");
    }
    /// <summary>True when text underline is explicitly enabled by this style.</summary>
    public bool? Underline {
        get => UnderlineStyle is { } style ? style != OfficeTextDecorationStyle.None : null;
        set {
            if (value != true || Underline != true)
                WriteDecoration("underline", value switch { true => EnabledDecoration("underline"), false => OfficeTextDecorationStyle.None, null => null });
        }
    }
    /// <summary>Explicit native ODF underline line style.</summary>
    internal OdfTextDecorationStyle? NativeUnderlineStyle {
        get => ReadDecorationStyle(TextProperties, OdfNamespaces.Style + "text-underline-style");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"),
            OdfNamespaces.Style + "text-underline-style", value.HasValue ? DecorationStyleToken(value.Value) : null);
    }
    /// <summary>Color of the underline; transparent when the style says that it has the color of the text, null when it says nothing.</summary>
    internal OfficeColor? UnderlineColor =>
        (string?)TextProperties?.Attribute(OdfNamespaces.Style + "text-underline-color") == "font-color" ? OfficeColor.Transparent : OdfColor.TryParse((string?)TextProperties?.Attribute(OdfNamespaces.Style + "text-underline-color"), out OdfColor color) ? OfficeColor.Parse(color.ToString()) : null;
    /// <summary>Explicit native ODF underline line count.</summary>
    internal OdfTextDecorationType? NativeUnderlineType {
        get => ReadDecorationType(TextProperties, OdfNamespaces.Style + "text-underline-type");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"),
            OdfNamespaces.Style + "text-underline-type", value.HasValue ? DecorationTypeToken(value.Value) : null);
    }
    /// <summary>
    /// Underline line style, read from and written to the native style, line count, width and word-mode attributes.
    /// <see cref="OfficeTextDecorationStyle.SingleAccounting"/> and <see cref="OfficeTextDecorationStyle.DoubleAccounting"/> have no
    /// ODF form; setting them throws <see cref="ArgumentOutOfRangeException"/>. Null removes the underline settings from this style.
    /// </summary>
    public OfficeTextDecorationStyle? UnderlineStyle {
        get => ResolveDecoration("underline");
        set => WriteDecoration("underline", value);
    }
    /// <summary>Whether this style explicitly uses an underline variant other than <c>solid</c> or <c>none</c>.</summary>
    internal bool? UsesNonSolidUnderlineStyle => ReadNonSolidDecoration(
        TextProperties, OdfNamespaces.Style + "text-underline-style");
    /// <summary>True when text strike-through is explicitly enabled by this style.</summary>
    public bool? Strikethrough {
        get => StrikethroughStyle is { } style ? style != OfficeTextDecorationStyle.None : null;
        set {
            if (value != true || Strikethrough != true)
                WriteDecoration("line-through", value switch { true => EnabledDecoration("line-through"), false => OfficeTextDecorationStyle.None, null => null });
        }
    }
    /// <summary>Explicit native ODF line-through style.</summary>
    internal OdfTextDecorationStyle? NativeLineThroughStyle {
        get => ReadDecorationStyle(TextProperties, OdfNamespaces.Style + "text-line-through-style");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"),
            OdfNamespaces.Style + "text-line-through-style", value.HasValue ? DecorationStyleToken(value.Value) : null);
    }
    /// <summary>Explicit native ODF line-through count.</summary>
    internal OdfTextDecorationType? NativeLineThroughType {
        get => ReadDecorationType(TextProperties, OdfNamespaces.Style + "text-line-through-type");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"),
            OdfNamespaces.Style + "text-line-through-type", value.HasValue ? DecorationTypeToken(value.Value) : null);
    }
    /// <summary>
    /// Strike-through line style, read from and written to the native line-through style, line count, width and word-mode attributes.
    /// The accounting styles have no ODF form; setting them throws <see cref="ArgumentOutOfRangeException"/>. Null removes the
    /// strike-through settings from this style.
    /// </summary>
    public OfficeTextDecorationStyle? StrikethroughStyle {
        get => ResolveDecoration("line-through");
        set => WriteDecoration("line-through", value);
    }
    /// <summary>Whether this style explicitly uses a line-through variant other than <c>solid</c> or <c>none</c>.</summary>
    internal bool? UsesNonSolidLineThroughStyle => ReadNonSolidDecoration(
        TextProperties, OdfNamespaces.Style + "text-line-through-style");
    /// <summary>Explicit font size.</summary>
    /// <remarks>Relative sizes such as percentages read as null.</remarks>
    public OfficeLength? FontSize {
        get => OdfLength.ToOfficeLength(FontSizeValue);
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"), OdfNamespaces.Fo + "font-size", OdfLength.Format(value));
    }
    internal OdfLength? MarginLeftValue => ReadLength(ParagraphProperties, OdfNamespaces.Fo + "margin-left");
    internal OdfLength? MarginRightValue => ReadLength(ParagraphProperties, OdfNamespaces.Fo + "margin-right");
    internal OdfLength? MarginTopValue => ReadLength(ParagraphProperties, OdfNamespaces.Fo + "margin-top");
    internal OdfLength? MarginBottomValue => ReadLength(ParagraphProperties, OdfNamespaces.Fo + "margin-bottom");
    internal OdfLength? TextIndentValue => ReadLength(ParagraphProperties, OdfNamespaces.Fo + "text-indent");
    internal OdfLength? FontSizeValue {
        get => ReadLength(TextProperties, OdfNamespaces.Fo + "font-size");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"), OdfNamespaces.Fo + "font-size", value?.ToString());
    }
    /// <summary>Exact ODF <c>style:text-position</c> value, including authored percentages.</summary>
    public string? TextPositionValue {
        get => (string?)TextProperties?.Attribute(OdfNamespaces.Style + "text-position");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"),
            OdfNamespaces.Style + "text-position", string.IsNullOrWhiteSpace(value) ? null : value!.Trim());
    }
    /// <summary>Common native ODF baseline placement.</summary>
    public OfficeTextBaseline? Baseline {
        get => ParseTextPosition(TextPositionValue);
        set => TextPositionValue = value switch {
            null => null,
            OfficeTextBaseline.Normal => "0% 100%",
            OfficeTextBaseline.Superscript => "super 58%",
            OfficeTextBaseline.Subscript => "sub 58%",
            _ => throw new ArgumentOutOfRangeException(nameof(value))
        };
    }
    /// <summary>
    /// Display-time case transformation, stored as <c>fo:text-transform</c>. <see cref="OfficeTextCase.None"/>,
    /// <see cref="OfficeTextCase.Uppercase"/>, <see cref="OfficeTextCase.Lowercase"/> and <see cref="OfficeTextCase.Capitalize"/>
    /// have an ODF form; setting another value throws <see cref="ArgumentOutOfRangeException"/>.
    /// </summary>
    public OfficeTextCase? TextCase {
        get => ParseTextCase((string?)TextProperties?.Attribute(OdfNamespaces.Fo + "text-transform"));
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"),
            OdfNamespaces.Fo + "text-transform", value.HasValue ? TextCaseToken(value.Value) : null);
    }
    /// <summary>Native ODF small-cap display formatting.</summary>
    public bool? SmallCaps {
        get => ParseSmallCaps((string?)TextProperties?.Attribute(OdfNamespaces.Fo + "font-variant"));
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"),
            OdfNamespaces.Fo + "font-variant", value.HasValue ? value.Value ? "small-caps" : "normal" : null);
    }
    /// <summary>Explicit font family.</summary>
    public string? FontFamily {
        get {
            string? family = NormalizeFontFamily(
                (string?)TextProperties?.Attribute(OdfNamespaces.Fo + "font-family"));
            if (family != null) return family;
            string? fontName = (string?)TextProperties?.Attribute(OdfNamespaces.Style + "font-name");
            return _document.Styles.ResolveFontFaceFamily(fontName, PartPath);
        }
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"), OdfNamespaces.Fo + "font-family", value);
    }
    /// <summary>Explicit text color.</summary>
    public OfficeColor? Color {
        get {
            string? value = (string?)TextProperties?.Attribute(OdfNamespaces.Fo + "color");
            return OdfColor.TryParse(value, out OdfColor parsed) ? parsed : (OdfColor?)null;
        }
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"), OdfNamespaces.Fo + "color", OdfColor.Format(value));
    }
    /// <summary>Explicit text opacity from zero to one. Null means no declaration in this style.</summary>
    /// <remarks>Reads LibreOffice's opacity extension and the legacy Draw alias. Assignment writes the extension and removes the alias; null removes both. Other text properties remain unchanged.</remarks>
    /// <exception cref="InvalidDataException">An imported declaration is invalid or its aliases conflict.</exception>
    /// <exception cref="ArgumentOutOfRangeException">The assigned value is not finite or is outside zero to one.</exception>
    public double? TextOpacity {
        get => OdfOpacity.ReadText(TextProperties);
        set {
            string? lexical = OdfOpacity.Format(value);
            XElement properties = GetProperties(OdfNamespaces.Style + "text-properties");
            SetAttribute(properties, OdfNamespaces.LoExt + "opacity", lexical);
            SetAttribute(properties, OdfNamespaces.Draw + "opacity", null);
        }
    }
    /// <summary>Explicit text background color, commonly used for highlighting.</summary>
    public OfficeColor? TextBackgroundColor {
        get {
            TryGetTextBackgroundColor(out OdfColor? color);
            return color;
        }
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "text-properties"), OdfNamespaces.Fo + "background-color", OdfColor.Format(value));
    }
    /// <summary>Explicit cell or paragraph background color.</summary>
    public OfficeColor? BackgroundColor {
        get {
            TryGetBackgroundColor(out OdfColor? color);
            return color;
        }
        set {
            XName properties = Family == OdfStyleFamily.TableCell
                ? OdfNamespaces.Style + "table-cell-properties"
                : OdfNamespaces.Style + "paragraph-properties";
            SetAttribute(GetProperties(properties), OdfNamespaces.Fo + "background-color", OdfColor.Format(value));
        }
    }
    /// <summary>Explicit paragraph break-before value.</summary>
    public string? BreakBefore {
        get => (string?)ParagraphProperties?.Attribute(OdfNamespaces.Fo + "break-before");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "paragraph-properties"), OdfNamespaces.Fo + "break-before", value);
    }
    /// <summary>Explicit horizontal paragraph alignment.</summary>
    public string? TextAlign {
        get => (string?)ParagraphProperties?.Attribute(OdfNamespaces.Fo + "text-align");
        set {
            string? alignmentSource = Family == OdfStyleFamily.TableCell ? CellTextAlignSource : null;
            SetAttribute(GetProperties(OdfNamespaces.Style + "paragraph-properties"), OdfNamespaces.Fo + "text-align", value);
            if (Family == OdfStyleFamily.TableCell && (alignmentSource is null or "fix"))
                CellTextAlignSource = value == null ? null : "fix";
        }
    }
    /// <summary>Whether table-cell horizontal alignment is fixed or follows the value type.</summary>
    public string? CellTextAlignSource {
        get => (string?)_element.Element(OdfNamespaces.Style + "table-cell-properties")?
            .Attribute(OdfNamespaces.Style + "text-align-source");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "table-cell-properties"),
            OdfNamespaces.Style + "text-align-source", value);
    }
    /// <summary>Explicit table-cell vertical alignment token.</summary>
    public string? CellVerticalAlign {
        get => (string?)_element.Element(OdfNamespaces.Style + "table-cell-properties")?
            .Attribute(OdfNamespaces.Style + "vertical-align");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "table-cell-properties"),
            OdfNamespaces.Style + "vertical-align", value);
    }
    /// <summary>Explicit table-cell text wrapping token.</summary>
    public string? CellWrapOption {
        get => (string?)_element.Element(OdfNamespaces.Style + "table-cell-properties")?
            .Attribute(OdfNamespaces.Fo + "wrap-option");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "table-cell-properties"),
            OdfNamespaces.Fo + "wrap-option", value);
    }
    /// <summary>Explicit ODF paragraph writing-mode token.</summary>
    public string? WritingMode {
        get => (string?)ParagraphProperties?.Attribute(OdfNamespaces.Style + "writing-mode");
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "paragraph-properties"), OdfNamespaces.Style + "writing-mode", value);
    }
    /// <summary>Explicit paragraph line spacing.</summary>
    /// <remarks>A percentage line height is a multiple, an absolute line height is exact, and a minimum line height is at-least spacing. Null removes both declarations.</remarks>
    public OfficeLineSpacing? LineSpacing {
        get {
            string? lineHeight = (string?)ParagraphProperties?.Attribute(OdfNamespaces.Fo + "line-height");
            if (lineHeight != null) return ParseLineHeight(lineHeight);
            OfficeLength? minimum = OdfLength.ParseOfficeLength((string?)ParagraphProperties?.Attribute(OdfNamespaces.Style + "line-height-at-least"));
            return minimum.HasValue ? OfficeLineSpacing.AtLeast(minimum.Value) : null;
        }
        set {
            string? lineHeight = null, atLeast = null;
            if (value is OfficeLineSpacing spacing) {
                switch (spacing.Rule) {
                    case OfficeLineSpacingRule.Multiple:
                        lineHeight = (spacing.MultipleValue!.Value * 100D).ToString("0.###", CultureInfo.InvariantCulture) + "%";
                        break;
                    case OfficeLineSpacingRule.Exact:
                        lineHeight = OdfLength.Format(spacing.Height);
                        break;
                    default:
                        atLeast = OdfLength.Format(spacing.Height);
                        break;
                }
            }
            XElement properties = GetProperties(OdfNamespaces.Style + "paragraph-properties");
            SetAttribute(properties, OdfNamespaces.Fo + "line-height", lineHeight);
            SetAttribute(properties, OdfNamespaces.Style + "line-height-at-least", atLeast);
        }
    }
    /// <summary>Maps an ODF <c>fo:line-height</c> value: percentages are multiples, lengths are exact, and <c>normal</c> is no explicit spacing.</summary>
    internal static OfficeLineSpacing? ParseLineHeight(string? value) {
        if (value == null) return null;
        string text = value.Trim();
        if (string.Equals(text, "normal", StringComparison.OrdinalIgnoreCase)) return null;
        if (text.EndsWith("%", StringComparison.Ordinal)) {
            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text.Substring(0, text.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent)
                && percent >= 0D && !double.IsInfinity(percent) ? OfficeLineSpacing.Multiple(percent / 100D) : null;
        }
        OfficeLength? height = OdfLength.ParseOfficeLength(text);
        return height.HasValue && height.Value >= OfficeLength.Zero ? OfficeLineSpacing.Exact(height.Value) : null;
    }
    /// <summary>Explicit paragraph start (left) indentation.</summary>
    public OfficeLength? IndentStart {
        get => OdfLength.ToOfficeLength(MarginLeftValue);
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "paragraph-properties"), OdfNamespaces.Fo + "margin-left", OdfLength.Format(value));
    }
    /// <summary>Explicit paragraph end (right) indentation.</summary>
    public OfficeLength? IndentEnd {
        get => OdfLength.ToOfficeLength(MarginRightValue);
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "paragraph-properties"), OdfNamespaces.Fo + "margin-right", OdfLength.Format(value));
    }
    /// <summary>Explicit spacing before the paragraph.</summary>
    public OfficeLength? SpacingBefore {
        get => OdfLength.ToOfficeLength(MarginTopValue);
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "paragraph-properties"), OdfNamespaces.Fo + "margin-top", OdfLength.Format(value));
    }
    /// <summary>Explicit spacing after the paragraph.</summary>
    public OfficeLength? SpacingAfter {
        get => OdfLength.ToOfficeLength(MarginBottomValue);
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "paragraph-properties"), OdfNamespaces.Fo + "margin-bottom", OdfLength.Format(value));
    }
    /// <summary>Explicit first-line paragraph indentation.</summary>
    public OfficeLength? FirstLineIndent {
        get => OdfLength.ToOfficeLength(TextIndentValue);
        set => SetAttribute(GetProperties(OdfNamespaces.Style + "paragraph-properties"), OdfNamespaces.Fo + "text-indent", OdfLength.Format(value));
    }

    internal string PartPath { get; }
    internal XElement Element => _element;
    /// <summary>Whether a table style hides the tables, or in a spreadsheet the sheets, that use it.</summary>
    internal bool? HidesTable => Family == OdfStyleFamily.Table &&
        (string?)Element.Element(OdfNamespaces.Style + "table-properties")?.Attribute(OdfNamespaces.Table + "display") is { } display
            ? !OdfBoolean.ReadCompatible(display, true) : null;
    /// <summary>Whether the text is hidden, or null when the style does not say.</summary>
    internal bool? HidesText => (string?)TextProperties?.Attribute(OdfNamespaces.Text + "display") switch {
        null => null, "none" => true, _ => false
    };
    internal XElement? TextProperties => _element.Element(OdfNamespaces.Style + "text-properties");
    internal XElement? ParagraphProperties => _element.Element(OdfNamespaces.Style + "paragraph-properties");

    internal bool TryGetTextBackgroundColor(out OdfColor? color) => TryReadColorOverride(
        TextProperties, OdfNamespaces.Fo + "background-color", out color);

    internal bool TryGetBackgroundColor(out OdfColor? color) => TryReadColorOverride(
        _element.Element(OdfNamespaces.Style + "table-cell-properties") ?? ParagraphProperties,
        OdfNamespaces.Fo + "background-color", out color);

    internal XElement GetProperties(XName name) {
        XElement? properties = _element.Element(name);
        if (properties == null) {
            properties = new XElement(name);
            int order = PropertyOrder(name);
            XElement? next = _element.Elements().FirstOrDefault(child =>
                child.Name == OdfNamespaces.Style + "map" || PropertyOrder(child.Name) > order);
            if (next == null) _element.Add(properties);
            else next.AddBeforeSelf(properties);
            _document.MarkPartDirty(PartPath);
        }
        return properties;
    }

    private static int PropertyOrder(XName name) {
        if (name == OdfNamespaces.Style + "text-properties") return 3;
        if (name == OdfNamespaces.Style + "paragraph-properties") return 2;
        return 1;
    }

    internal void SetProperty(XName propertyElement, XName attribute, string? value) {
        SetAttribute(GetProperties(propertyElement), attribute, value);
    }

    private void SetAttribute(XElement owner, XName name, object? value) {
        owner.SetAttributeValue(name, value);
        _document.MarkPartDirty(PartPath);
    }

    private static bool? ReadToggle(XElement? element, XName attribute, string trueValue, string falseValue) {
        string? value = (string?)element?.Attribute(attribute);
        if (string.Equals(value, trueValue, StringComparison.OrdinalIgnoreCase)) return true;
        if (string.Equals(value, falseValue, StringComparison.OrdinalIgnoreCase)) return false;
        return null;
    }

    private void WriteToggle(XElement element, XName attribute, bool? value, string trueValue, string falseValue) {
        SetAttribute(element, attribute, value.HasValue ? (value.Value ? trueValue : falseValue) : null);
    }

    /// <summary>A style that names only the width or mode changes the line of its nearest parent that has one.</summary>
    private OfficeTextDecorationStyle? ResolveDecoration(string kind) {
        if (ReadDecoration(TextProperties, kind) is { } own) return own;
        if (TextProperties is not { } properties || string.IsNullOrEmpty(ParentStyleName) || !Declares("width") && !Declares("mode")) return null;
        foreach (OdfStyle parent in _document.Styles.Resolve(this).Skip(1))
            if (ReadDecoration(parent.TextProperties, kind) != null) return ReadDecoration(properties, kind, inherited: parent.TextProperties);
        return null;

        bool Declares(string suffix) => properties.Attribute(OdfNamespaces.Style + ("text-" + kind + "-" + suffix)) != null;
    }

    private static OfficeTextDecorationStyle? ReadDecoration(XElement? properties, string kind, bool enabling = false, XElement? inherited = null) {
        string? Attribute(string suffix) => (Declared(properties, suffix) ?? Declared(inherited, suffix))?.Trim().ToLowerInvariant();
        string? Declared(XElement? owner, string suffix) => (string?)owner?.Attribute(OdfNamespaces.Style + ("text-" + kind + "-" + suffix));
        string? style = Attribute("style"), type = Attribute("type"), width = Attribute("width"), mode = Attribute("mode");
        // A width or mode without a line describes a line that is not there.
        if (style == null && type == null && !enabling) return null;
        if (style == "none" || type == "none") return OfficeTextDecorationStyle.None;
        bool twoLines = type == "double", bold = width == "bold";
        return (style ?? "solid") switch {
            "dotted" => bold ? OfficeTextDecorationStyle.DottedHeavy : OfficeTextDecorationStyle.Dotted,
            "dash" => bold ? OfficeTextDecorationStyle.DashedHeavy : OfficeTextDecorationStyle.Dashed,
            "long-dash" => bold ? OfficeTextDecorationStyle.DashedLongHeavy : OfficeTextDecorationStyle.DashedLong,
            "dot-dash" => bold ? OfficeTextDecorationStyle.DotDashHeavy : OfficeTextDecorationStyle.DotDash,
            "dot-dot-dash" => bold ? OfficeTextDecorationStyle.DotDotDashHeavy : OfficeTextDecorationStyle.DotDotDash,
            "wave" => twoLines ? OfficeTextDecorationStyle.WavyDouble : bold ? OfficeTextDecorationStyle.WavyHeavy : OfficeTextDecorationStyle.Wavy,
            _ => twoLines ? OfficeTextDecorationStyle.Double
                : bold ? OfficeTextDecorationStyle.Thick
                : mode == "skip-white-space" ? OfficeTextDecorationStyle.Words
                : OfficeTextDecorationStyle.Single
        };
    }

    /// <summary>The line to turn on: the width and mode a style keeps without a line apply again.</summary>
    private OfficeTextDecorationStyle EnabledDecoration(string kind) =>
        ReadDecoration(TextProperties, kind, enabling: true) is { } kept && kept != OfficeTextDecorationStyle.None ? kept : OfficeTextDecorationStyle.Single;

    private void WriteDecoration(string kind, OfficeTextDecorationStyle? value) {
        (string Style, string Type, string? Width, string? Mode)? tokens = value switch {
            null => null,
            OfficeTextDecorationStyle.None => ("none", "none", null, null),
            OfficeTextDecorationStyle.Single => ("solid", "single", null, null),
            OfficeTextDecorationStyle.Double => ("solid", "double", null, null),
            OfficeTextDecorationStyle.Words => ("solid", "single", null, "skip-white-space"),
            OfficeTextDecorationStyle.Thick => ("solid", "single", "bold", null),
            OfficeTextDecorationStyle.Dotted => ("dotted", "single", null, null),
            OfficeTextDecorationStyle.DottedHeavy => ("dotted", "single", "bold", null),
            OfficeTextDecorationStyle.Dashed => ("dash", "single", null, null),
            OfficeTextDecorationStyle.DashedHeavy => ("dash", "single", "bold", null),
            OfficeTextDecorationStyle.DashedLong => ("long-dash", "single", null, null),
            OfficeTextDecorationStyle.DashedLongHeavy => ("long-dash", "single", "bold", null),
            OfficeTextDecorationStyle.DotDash => ("dot-dash", "single", null, null),
            OfficeTextDecorationStyle.DotDashHeavy => ("dot-dash", "single", "bold", null),
            OfficeTextDecorationStyle.DotDotDash => ("dot-dot-dash", "single", null, null),
            OfficeTextDecorationStyle.DotDotDashHeavy => ("dot-dot-dash", "single", "bold", null),
            OfficeTextDecorationStyle.Wavy => ("wave", "single", null, null),
            OfficeTextDecorationStyle.WavyHeavy => ("wave", "single", "bold", null),
            OfficeTextDecorationStyle.WavyDouble => ("wave", "double", null, null),
            _ => throw new ArgumentOutOfRangeException(nameof(value), value, "This decoration style has no OpenDocument form.")
        };
        XElement properties = GetProperties(OdfNamespaces.Style + "text-properties");
        SetAttribute(properties, OdfNamespaces.Style + ("text-" + kind + "-style"), tokens?.Style);
        SetAttribute(properties, OdfNamespaces.Style + ("text-" + kind + "-type"), tokens?.Type);
        SetAttribute(properties, OdfNamespaces.Style + ("text-" + kind + "-width"), tokens?.Width);
        SetAttribute(properties, OdfNamespaces.Style + ("text-" + kind + "-mode"), tokens?.Mode);
    }

    private static bool? ReadNonSolidDecoration(XElement? element, XName attribute) {
        string? value = (string?)element?.Attribute(attribute);
        if (value == null) return null;
        return !string.Equals(value, "none", StringComparison.OrdinalIgnoreCase)
            && !string.Equals(value, "solid", StringComparison.OrdinalIgnoreCase);
    }

    private static OdfTextDecorationStyle? ReadDecorationStyle(XElement? element, XName attribute) {
        string? value = (string?)element?.Attribute(attribute);
        return value?.ToLowerInvariant() switch {
            null => null,
            "none" => OdfTextDecorationStyle.None,
            "solid" => OdfTextDecorationStyle.Solid,
            "dotted" => OdfTextDecorationStyle.Dotted,
            "dash" => OdfTextDecorationStyle.Dash,
            "long-dash" => OdfTextDecorationStyle.LongDash,
            "dot-dash" => OdfTextDecorationStyle.DotDash,
            "dot-dot-dash" => OdfTextDecorationStyle.DotDotDash,
            "wave" => OdfTextDecorationStyle.Wave,
            _ => null
        };
    }

    private static OdfTextDecorationType? ReadDecorationType(XElement? element, XName attribute) {
        string? value = (string?)element?.Attribute(attribute);
        return value?.ToLowerInvariant() switch {
            null => null,
            "none" => OdfTextDecorationType.None,
            "single" => OdfTextDecorationType.Single,
            "double" => OdfTextDecorationType.Double,
            _ => null
        };
    }

    private static string DecorationStyleToken(OdfTextDecorationStyle value) => value switch {
        OdfTextDecorationStyle.None => "none",
        OdfTextDecorationStyle.Solid => "solid",
        OdfTextDecorationStyle.Dotted => "dotted",
        OdfTextDecorationStyle.Dash => "dash",
        OdfTextDecorationStyle.LongDash => "long-dash",
        OdfTextDecorationStyle.DotDash => "dot-dash",
        OdfTextDecorationStyle.DotDotDash => "dot-dot-dash",
        OdfTextDecorationStyle.Wave => "wave",
        _ => throw new ArgumentOutOfRangeException(nameof(value))
    };

    private static string DecorationTypeToken(OdfTextDecorationType value) => value switch {
        OdfTextDecorationType.None => "none",
        OdfTextDecorationType.Single => "single",
        OdfTextDecorationType.Double => "double",
        _ => throw new ArgumentOutOfRangeException(nameof(value))
    };

    private static OfficeTextBaseline? ParseTextPosition(string? value) {
        string? normalized = value?.Trim();
        if (normalized == null) return null;
        if (normalized.StartsWith("super", StringComparison.OrdinalIgnoreCase)) return OfficeTextBaseline.Superscript;
        if (normalized.StartsWith("sub", StringComparison.OrdinalIgnoreCase)) return OfficeTextBaseline.Subscript;
        string offset = normalized.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? string.Empty;
        if (offset.EndsWith("%", StringComparison.Ordinal)
            && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(offset.Substring(0, offset.Length - 1), NumberStyles.Float, CultureInfo.InvariantCulture, out double percentage)) {
            if (percentage > 0D) return OfficeTextBaseline.Superscript;
            if (percentage < 0D) return OfficeTextBaseline.Subscript;
            return OfficeTextBaseline.Normal;
        }
        return null;
    }

    private static OfficeTextCase? ParseTextCase(string? value) => value?.ToLowerInvariant() switch {
        null => null,
        "none" => OfficeTextCase.None,
        "uppercase" => OfficeTextCase.Uppercase,
        "lowercase" => OfficeTextCase.Lowercase,
        "capitalize" => OfficeTextCase.Capitalize,
        _ => null
    };

    private static bool? ParseSmallCaps(string? value) => value?.ToLowerInvariant() switch {
        "small-caps" => true,
        "normal" => false,
        _ => null
    };

    private static string TextCaseToken(OfficeTextCase value) => value switch {
        OfficeTextCase.None => "none",
        OfficeTextCase.Uppercase => "uppercase",
        OfficeTextCase.Lowercase => "lowercase",
        OfficeTextCase.Capitalize => "capitalize",
        _ => throw new ArgumentOutOfRangeException(nameof(value))
    };

    private static OdfLength? ReadLength(XElement? element, XName attribute) {
        string? value = (string?)element?.Attribute(attribute);
        return string.IsNullOrWhiteSpace(value) ? (OdfLength?)null : OdfLength.Parse(value!);
    }

    private static bool TryReadColorOverride(XElement? element, XName attribute, out OdfColor? color) {
        string? value = (string?)element?.Attribute(attribute);
        if (value == null) {
            color = null;
            return false;
        }
        // "transparent" and values that are no color both leave the element without one.
        color = OdfColor.TryParse(value, out OdfColor parsed) ? parsed : (OdfColor?)null;
        return true;
    }

    internal static string? NormalizeFontFamily(string? value) {
        if (value?.Length > 4096) return value;
        string? normalized = value?.Trim();
        if (normalized == null || normalized.Length == 0) return null;
        return OdfFontFamilySyntax.TryParse(normalized, out OdfFontFamilySyntax? syntax)
            ? syntax!.ToString()
            : normalized;
    }
}
