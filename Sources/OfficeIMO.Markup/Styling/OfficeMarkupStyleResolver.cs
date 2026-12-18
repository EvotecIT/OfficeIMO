using OfficeIMO.Drawing;

namespace OfficeIMO.Markup;

/// <summary>Resolves theme defaults, named styles, and per-block visual overrides.</summary>
public sealed class OfficeMarkupStyleResolver {
    private readonly Dictionary<string, OfficeMarkupResolvedStyle> _styles;

    private OfficeMarkupStyleResolver(Dictionary<string, OfficeMarkupResolvedStyle> styles) {
        _styles = styles;
    }

    /// <summary>Creates a resolver using the document's current <c>theme</c> front matter value.</summary>
    /// <remarks>The palette is selected at creation; later front matter changes do not update this resolver.</remarks>
    public static OfficeMarkupStyleResolver Create(OfficeMarkupDocument document) {
        return Create(document, null);
    }

    /// <summary>Creates a resolver with shared theme defaults; explicit block attributes still override them.</summary>
    public static OfficeMarkupStyleResolver Create(OfficeMarkupDocument document, OfficeTheme? theme) {
        ArgumentNullException.ThrowIfNull(document);

        string? themeName = null;
        document.FrontMatter?.TryGetValue("theme", out themeName);
        var styles = CreateBaseStyles(themeName);
        if (theme != null) {
            foreach (var pair in styles) {
                var style = pair.Value;
                bool heading = pair.Key.StartsWith("heading", StringComparison.Ordinal) || pair.Key.EndsWith("title", StringComparison.Ordinal);
                style.FontFamily = heading ? theme.Fonts.Heading.Family : theme.Fonts.Body.Family;
                style.TextColor = (pair.Key is "caption" or "muted" or "lead" ? theme.Palette.TextMuted :
                    pair.Key == "accent" ? theme.Palette.Accent1 : theme.Palette.Text).ToRgbHex();
                if (style.FillColor != null) style.FillColor = theme.Surfaces.Surface.ToRgbHex();
                if (style.BorderColor != null) style.BorderColor = theme.Surfaces.Rule.ToRgbHex();
            }
        }
        return new OfficeMarkupStyleResolver(styles);
    }

    /// <summary>Resolves a block's built-in style or explicit style attribute, then applies its attributes.</summary>
    /// <returns>A separate mutable style value, or null when no name or visual value was resolved.</returns>
    public OfficeMarkupResolvedStyle? Resolve(OfficeMarkupBlock block) {
        if (block == null) {
            return null;
        }

        switch (block) {
            case OfficeMarkupHeadingBlock heading:
                return Resolve("heading-" + Math.Min(Math.Max(heading.Level, 1), 3), block.Attributes);
            case OfficeMarkupParagraphBlock:
                return Resolve("body", block.Attributes);
            case OfficeMarkupTextBoxBlock textBox:
                return Resolve(textBox.Style, block.Attributes);
            case OfficeMarkupCardBlock card:
                return Resolve(string.IsNullOrWhiteSpace(card.Style) ? "card" : card.Style, block.Attributes);
            case OfficeMarkupExtensionBlock extension:
                return Resolve(GetAttribute(extension.Attributes, "style"), block.Attributes);
            default:
                return Resolve(GetAttribute(block.Attributes, "style"), block.Attributes);
        }
    }

    /// <summary>Resolves a named style and applies optional visual-attribute overrides.</summary>
    /// <returns>A separate mutable style value, or null when no name or visual value was resolved.</returns>
    /// <remarks>An unknown nonblank name is retained rather than rejected.</remarks>
    public OfficeMarkupResolvedStyle? Resolve(string? styleName, IReadOnlyDictionary<string, string>? attributes = null) {
        OfficeMarkupResolvedStyle? style = null;
        if (!string.IsNullOrWhiteSpace(styleName)) {
            style = _styles.TryGetValue(Normalize(styleName!), out var knownStyle)
                ? knownStyle.Clone()
                : new OfficeMarkupResolvedStyle {
                    Name = styleName!.Trim()
                };
        }

        if (attributes != null) {
            style = ApplyAttributeOverrides(style, attributes);
        }

        return style != null && (style.HasVisualValues || !string.IsNullOrWhiteSpace(style.Name)) ? style : null;
    }

    private static Dictionary<string, OfficeMarkupResolvedStyle> CreateBaseStyles(string? themeName) {
        var palette = CreatePalette(themeName);
        var font = palette.FontFamily;
        var styles = new Dictionary<string, OfficeMarkupResolvedStyle>(StringComparer.OrdinalIgnoreCase);

        Add(styles, "heading-1", font, 28, true, palette.Text, null, null, null);
        Add(styles, "heading-2", font, 22, true, palette.Text, null, null, null);
        Add(styles, "heading-3", font, 17, true, palette.Text, null, null, null);
        Add(styles, "slide-title", font, 30, true, palette.Text, null, null, null);
        Add(styles, "hero-title", font, 32, true, palette.Text, null, null, null);
        Add(styles, "lead", font, 18, false, palette.MutedText, null, null, null);
        Add(styles, "body", font, 14, null, palette.Text, null, null, null);
        Add(styles, "caption", font, 11, false, palette.MutedText, null, null, null);
        Add(styles, "muted", font, 13, false, palette.MutedText, null, null, null);
        Add(styles, "accent", font, 16, true, palette.Primary, null, null, null);
        Add(styles, "card", font, 13, null, palette.Text, palette.Surface, palette.Border, null);
        Add(styles, "callout", font, 15, true, palette.Text, palette.Callout, palette.Primary, null);

        return styles;
    }

    private static void Add(
        IDictionary<string, OfficeMarkupResolvedStyle> styles,
        string name,
        string fontName,
        int fontSize,
        bool? bold,
        string textColor,
        string? fillColor,
        string? borderColor,
        string? textAlign) {
        styles[Normalize(name)] = new OfficeMarkupResolvedStyle {
            Name = name,
            FontFamily = fontName,
            FontSize = fontSize,
            Bold = bold,
            TextColor = textColor,
            FillColor = fillColor,
            BorderColor = borderColor,
            TextAlign = textAlign
        };
    }

    private static OfficeMarkupResolvedStyle ApplyAttributeOverrides(OfficeMarkupResolvedStyle? style, IReadOnlyDictionary<string, string> attributes) {
        style ??= new OfficeMarkupResolvedStyle();

        if (TryGetAttribute(attributes, "font", out var value) || TryGetAttribute(attributes, "font-name", out value) || TryGetAttribute(attributes, "font-family", out value)) {
            style.FontFamily = value;
        }

        if ((TryGetAttribute(attributes, "font-size", out value) || TryGetAttribute(attributes, "fontsize", out value) || TryGetAttribute(attributes, "size", out value))
            && int.TryParse(TrimUnit(value), out var fontSize)) {
            style.FontSize = fontSize;
        }

        if (TryGetAttribute(attributes, "bold", out value) && TryParseBool(value, out var bold)) {
            style.Bold = bold;
        }

        if (TryGetAttribute(attributes, "italic", out value) && TryParseBool(value, out var italic)) {
            style.Italic = italic;
        }

        if (TryGetAttribute(attributes, "underline", out value) || TryGetAttribute(attributes, "underline-style", out value)) {
            style.UnderlineStyle = ParseDecoration(value, OfficeTextDecorationStyle.Single);
        }

        if (TryGetAttribute(attributes, "strike", out value)
            || TryGetAttribute(attributes, "strikethrough", out value)
            || TryGetAttribute(attributes, "strike-style", out value)) {
            style.StrikethroughStyle = ParseDecoration(value, OfficeTextDecorationStyle.Single);
        }

        if ((TryGetAttribute(attributes, "baseline", out value) || TryGetAttribute(attributes, "script", out value))
            && TryParseBaseline(value, out var baseline)) {
            style.Baseline = baseline;
        } else if (TryGetAttribute(attributes, "superscript", out value) && TryParseBool(value, out var superscript) && superscript) {
            style.Baseline = OfficeTextBaseline.Superscript;
        } else if (TryGetAttribute(attributes, "subscript", out value) && TryParseBool(value, out var subscript) && subscript) {
            style.Baseline = OfficeTextBaseline.Subscript;
        }

        if ((TryGetAttribute(attributes, "text-case", out value) || TryGetAttribute(attributes, "case", out value))
            && TryParseTextCase(value, out var textCase)) {
            style.TextCase = textCase;
        }

        if ((TryGetAttribute(attributes, "small-caps", out value) || TryGetAttribute(attributes, "smallcaps", out value))
            && TryParseBool(value, out var smallCaps)) {
            style.SmallCaps = smallCaps;
        }

        if (TryGetAttribute(attributes, "color", out value) || TryGetAttribute(attributes, "text-color", out value) || TryGetAttribute(attributes, "textcolor", out value)) {
            style.TextColor = NormalizeColor(value);
        }

        if (TryGetAttribute(attributes, "highlight", out value) || TryGetAttribute(attributes, "highlight-color", out value)) {
            style.HighlightColor = NormalizeColor(value);
        }

        if (TryGetAttribute(attributes, "fill", out value) || TryGetAttribute(attributes, "fill-color", out value)) {
            style.FillColor = NormalizeColor(value);
        }

        if (TryGetAttribute(attributes, "border", out value) || TryGetAttribute(attributes, "border-color", out value)) {
            style.BorderColor = NormalizeColor(value);
        }

        if (TryGetAttribute(attributes, "align", out value) || TryGetAttribute(attributes, "text-align", out value)) {
            style.TextAlign = value;
        }

        return style;
    }

    private static OfficeTextDecorationStyle? ParseDecoration(string value, OfficeTextDecorationStyle enabledDefault) {
        if (TryParseBool(value, out bool enabled)) return enabled ? enabledDefault : OfficeTextDecorationStyle.None;
        return Normalize(value) switch {
            "none" or "off" => OfficeTextDecorationStyle.None,
            "single" or "solid" => OfficeTextDecorationStyle.Single,
            "double" => OfficeTextDecorationStyle.Double,
            "dot" or "dotted" => OfficeTextDecorationStyle.Dotted,
            "dash" or "dashed" => OfficeTextDecorationStyle.Dashed,
            "wave" or "wavy" => OfficeTextDecorationStyle.Wavy,
            _ => null
        };
    }

    private static bool TryParseBaseline(string value, out OfficeTextBaseline baseline) {
        switch (Normalize(value)) {
            case "normal":
            case "baseline":
            case "none":
                baseline = OfficeTextBaseline.Normal;
                return true;
            case "sup":
            case "super":
            case "superscript":
                baseline = OfficeTextBaseline.Superscript;
                return true;
            case "sub":
            case "subscript":
                baseline = OfficeTextBaseline.Subscript;
                return true;
            default:
                baseline = OfficeTextBaseline.Normal;
                return false;
        }
    }

    private static bool TryParseTextCase(string value, out OfficeTextCase textCase) {
        switch (Normalize(value)) {
            case "none":
            case "preserve":
                textCase = OfficeTextCase.None;
                return true;
            case "upper":
            case "uppercase":
                textCase = OfficeTextCase.Uppercase;
                return true;
            case "lower":
            case "lowercase":
                textCase = OfficeTextCase.Lowercase;
                return true;
            case "title":
            case "titlecase":
                textCase = OfficeTextCase.TitleCase;
                return true;
            case "sentence":
            case "sentencecase":
                textCase = OfficeTextCase.SentenceCase;
                return true;
            case "toggle":
            case "togglecase":
                textCase = OfficeTextCase.ToggleCase;
                return true;
            case "capitalize":
            case "capitalise":
                textCase = OfficeTextCase.Capitalize;
                return true;
            default:
                textCase = OfficeTextCase.None;
                return false;
        }
    }

    private static Palette CreatePalette(string? themeName) {
        switch (Normalize(themeName)) {
            case "evotecmodern":
            case "modernblue":
                return new Palette("Aptos", "#172033", "#4B5563", "#2563EB", "#F4F7FB", "#CAD5E3", "#E8F2FF");
            default:
                return new Palette("Aptos", "#111827", "#4B5563", "#2563EB", "#F3F4F6", "#D1D5DB", "#E0F2FE");
        }
    }

    private static bool TryGetAttribute(IReadOnlyDictionary<string, string> attributes, string name, out string value) =>
        attributes.TryGetValue(name, out value!) && !string.IsNullOrWhiteSpace(value);

    private static string? GetAttribute(IReadOnlyDictionary<string, string> attributes, string name) =>
        attributes.TryGetValue(name, out var value) ? value : null;

    private static bool TryParseBool(string value, out bool result) {
        if (bool.TryParse(value, out result)) {
            return true;
        }

        switch (Normalize(value)) {
            case "yes":
            case "y":
            case "1":
            case "on":
                result = true;
                return true;
            case "no":
            case "n":
            case "0":
            case "off":
                result = false;
                return true;
            default:
                result = false;
                return false;
        }
    }

    private static string TrimUnit(string value) {
        value = value.Trim();
        return value.EndsWith("pt", StringComparison.OrdinalIgnoreCase)
            ? value.Substring(0, value.Length - 2).Trim()
            : value;
    }

    private static string NormalizeColor(string value) {
        value = value.Trim();
        if (value.Length == 6 && value.All(IsHexDigit)) {
            return "#" + value.ToUpperInvariant();
        }

        if (value.StartsWith("#", StringComparison.Ordinal) && value.Length == 7 && value.Substring(1).All(IsHexDigit)) {
            return "#" + value.Substring(1).ToUpperInvariant();
        }

        return value;
    }

    private static bool IsHexDigit(char value) =>
        (value >= '0' && value <= '9')
        || (value >= 'a' && value <= 'f')
        || (value >= 'A' && value <= 'F');

    private static string Normalize(string? value) =>
        (value ?? string.Empty).Replace("-", string.Empty).Replace("_", string.Empty).Replace(" ", string.Empty).ToLowerInvariant();

    private sealed class Palette {
        public Palette(string fontName, string text, string mutedText, string primary, string surface, string border, string callout) {
            FontFamily = fontName;
            Text = text;
            MutedText = mutedText;
            Primary = primary;
            Surface = surface;
            Border = border;
            Callout = callout;
        }

        public string FontFamily { get; }
        public string Text { get; }
        public string MutedText { get; }
        public string Primary { get; }
        public string Surface { get; }
        public string Border { get; }
        public string Callout { get; }
    }
}
