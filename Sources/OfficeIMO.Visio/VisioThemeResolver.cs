using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>The look a theme gives a shape. Unset values are not defined by the theme.</summary>
internal sealed class VisioThemeLook {
    internal OfficeColor LineColor { get; set; } = OfficeColor.Black;
    internal double LineWeight { get; set; } = 0.75D / 72D;
    internal int LinePattern { get; set; } = 1;
    internal int BeginArrow { get; set; }
    internal int EndArrow { get; set; }
    internal int BeginArrowSize { get; set; } = 2;
    internal int EndArrowSize { get; set; } = 2;
    internal OfficeColor FillColor { get; set; } = OfficeColor.White;
    internal int FillPattern { get; set; } = 1;
    internal OfficeColor TextColor { get; set; } = OfficeColor.Black;
    internal int TextStyle { get; set; }
    internal string? Font { get; set; }
    internal VisioShadow? Shadow { get; set; }
}

/// <summary>Works out the values of cells Visio stores as "Themed" from the page's theme and the shape's quick style.</summary>
internal sealed class VisioThemeResolver {
    internal const string Themed = "Themed";
    private const string FromPage = "65534";
    private readonly IReadOnlyList<XElement> _themes;
    private readonly IReadOnlyDictionary<string, string> _page;
    private readonly Dictionary<(IReadOnlyDictionary<string, string> Cells, bool Connector), VisioThemeLook?> _looks = new();

    internal VisioThemeResolver(IReadOnlyList<XDocument> themes, XElement? pageSheet) {
        _themes = themes.Select(theme => theme.Root).OfType<XElement>().ToArray();
        var page = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (XElement cell in pageSheet?.Elements(pageSheet.Name.Namespace + "Cell") ?? Enumerable.Empty<XElement>()) {
            string? name = (string?)cell.Attribute("N"), value = (string?)cell.Attribute("V");
            if (name != null && value != null && (IsThemeCell(name) || name.StartsWith("Shdw", StringComparison.Ordinal))) page[name] = value;
        }
        _page = page;
    }

    /// <summary>Whether a cell takes part in theming: it can be themed, or it selects the theme or quick style.</summary>
    internal static bool IsThemeCell(string name) => IsLineCell(name) || IsFillCell(name) || IsTextCell(name);

    /// <summary>Whether a style sheet gives the cell through the named style reference.</summary>
    internal static bool IsStyledBy(string binding, string name) =>
        binding == "LineStyle" ? IsLineCell(name) : binding == "TextStyle" ? IsTextCell(name) : IsFillCell(name);

    private static bool IsLineCell(string name) => name is "LineColor" or "LineColorTrans" or "LineWeight" or "LinePattern" or "BeginArrow" or "EndArrow"
        or "BeginArrowSize" or "EndArrowSize" or "Rounding" or "QuickStyleLineColor" or "QuickStyleLineMatrix";

    private static bool IsFillCell(string name) => name is "FillForegnd" or "FillForegndTrans" or "FillBkgnd" or "FillBkgndTrans" or "FillPattern" or "QuickStyleFillColor" or "QuickStyleFillMatrix"
        or "QuickStyleType" or "QuickStyleVariation" or "ColorSchemeIndex" or "EffectSchemeIndex" or "ConnectorSchemeIndex"
        or "FontSchemeIndex" or "VariationColorIndex" or "VariationStyleIndex" or "QuickStyleShadowColor" or "QuickStyleEffectsMatrix"
        or "ShdwPattern" or "ShdwForegnd" or "ShdwForegndTrans" or "ShapeShdwShow" or "ShapeShdwType" or "ShapeShdwOffsetX" or "ShapeShdwOffsetY"
        or "ShapeShdwScaleFactor" or "ShapeShdwBlur";

    private static bool IsTextCell(string name) => name is "QuickStyleFontColor" or "QuickStyleFontMatrix"
        or "LeftMargin" or "RightMargin" or "TopMargin" or "BottomMargin" or "VerticalAlign";

    internal void Apply(IEnumerable<VisioShape> shapes, CancellationToken cancellationToken) {
        foreach (VisioShape shape in shapes) {
            cancellationToken.ThrowIfCancellationRequested();
            if (shape.Parent?.ThemeCells is { } group && shape.ThemeCells is { } member) shape.ThemeCells = WithGroupTheme(shape, member, group);
            if (shape.ThemeCells is { } cells) {
                VisioThemeLook? look = Resolve(cells, connector: false);
                if (look != null) shape.ApplyTheme(cells, look);
                shape.Shadow = VisioShadow.Create(cells, look?.Shadow, _page, isMember: shape.Parent != null);
            }
            Apply(shape.Children, cancellationToken);
        }
    }

    private static readonly string[] SchemeCells = { "ColorSchemeIndex", "EffectSchemeIndex", "ConnectorSchemeIndex", "FontSchemeIndex" };
    private readonly Dictionary<(IReadOnlyDictionary<string, string> Member, IReadOnlyDictionary<string, string> Group, int Own), IReadOnlyDictionary<string, string>> _members = new();

    // A member that doesn't select a theme itself, or through its master, has the one of its group.
    private IReadOnlyDictionary<string, string> WithGroupTheme(VisioShape shape, IReadOnlyDictionary<string, string> member, IReadOnlyDictionary<string, string> group) {
        int own = 0;
        for (int i = 0; i < SchemeCells.Length; i++) if (VisioFillGradient.Cell(shape, SchemeCells[i]) != null) own |= 1 << i;
        if (own == (1 << SchemeCells.Length) - 1) return member;
        if (_members.TryGetValue((member, group, own), out IReadOnlyDictionary<string, string>? cached)) return cached;
        Dictionary<string, string>? merged = null;
        for (int i = 0; i < SchemeCells.Length; i++) {
            string name = SchemeCells[i];
            if ((own & 1 << i) != 0 || !group.TryGetValue(name, out string? index) || member.TryGetValue(name, out string? current) && current == index) continue;
            merged ??= member.ToDictionary(cell => cell.Key, cell => cell.Value, StringComparer.Ordinal);
            merged[name] = index;
        }
        return _members[(member, group, own)] = merged ?? member;
    }

    internal void Apply(VisioConnector connector) {
        if (connector.ThemeCells is not { } cells) return;
        VisioThemeLook? look = Resolve(cells, connector: true);
        if (look != null) connector.ApplyTheme(cells, look);
        connector.Shadow = VisioShadow.Create(cells, look?.Shadow, _page, isMember: false);
    }

    private VisioThemeLook? Resolve(IReadOnlyDictionary<string, string> cells, bool connector) {
        if (!_looks.TryGetValue((cells, connector), out VisioThemeLook? look)) {
            look = CreateLook(cells, connector);
            _looks.Add((cells, connector), look);
        }
        return look;
    }

    private VisioThemeLook? CreateLook(IReadOnlyDictionary<string, string> cells, bool connector) {
        // Without a theme index the file doesn't say which theme applies; index 0 is no theme.
        if (Index(cells, "ColorSchemeIndex") is not { } colorIndex) return null;
        var look = new VisioThemeLook();
        if (colorIndex == 0) return look;
        if (FindScheme("clrScheme", "clrScheme", colorIndex) is not { } colors) return null;

        connector = cells.TryGetValue("QuickStyleType", out string? type) && type is "1" or "2" ? false : connector || type == "3";
        XElement? format = FindScheme("fmtScheme", "fmtSchemeEx", Index(cells, "EffectSchemeIndex") ?? colorIndex);
        XElement? connectorFormat = FindScheme("fmtConnectorScheme", "fmtConnectorSchemeEx", Index(cells, "ConnectorSchemeIndex") ?? colorIndex);
        int styleVariant = Index(cells, "VariationStyleIndex") ?? 0, colorVariant = Index(cells, "VariationColorIndex") ?? 0;

        OfficeColor line = SchemeColor(colors, Number(cells, "QuickStyleLineColor", 100), colorVariant);
        OfficeColor fill = SchemeColor(colors, Number(cells, "QuickStyleFillColor", 100), colorVariant);
        OfficeColor text = SchemeColor(colors, Number(cells, "QuickStyleFontColor", 100), colorVariant);
        look.LineColor = line; look.FillColor = fill; look.TextColor = text;

        (XElement? lineFormat, int lineStyle, bool lineOfConnector) = Pick(Number(cells, "QuickStyleLineMatrix", 100), "lineIdx");
        if (Entry(lineFormat, "lnStyleLst", lineStyle) is { } stroke) {
            if (Child(stroke, "noFill") != null) look.LinePattern = 0;
            if (Paint(stroke, line, colors) is { } color) look.LineColor = color;
            if (int.TryParse((string?)stroke.Attribute("w"), NumberStyles.None, CultureInfo.InvariantCulture, out int emus)) look.LineWeight = emus / 914400D;
        }
        // The list of arrows and patterns also has an entry for style 0.
        XElement? extra = Theme(lineFormat)?.Descendants().FirstOrDefault(element =>
                element.Name.LocalName == (lineOfConnector ? "fmtConnectorSchemeLineStyles" : "fmtSchemeLineStyles"))
            ?.Elements().Where(element => element.Name.LocalName == "lineStyle").ElementAtOrDefault(lineStyle)?.Elements().FirstOrDefault();
        if (extra != null) {
            if (look.LinePattern != 0) look.LinePattern = Attribute(extra, "pattern", look.LinePattern);
            look.BeginArrow = Attribute(extra, "start", 0);
            look.EndArrow = Attribute(extra, "end", 0);
            look.BeginArrowSize = Attribute(extra, "startSize", 2);
            look.EndArrowSize = Attribute(extra, "endSize", 2);
        }

        (XElement? fillFormat, int fillStyle, _) = Pick(Number(cells, "QuickStyleFillMatrix", 100), "fillIdx");
        if (Entry(fillFormat, "fillStyleLst", fillStyle) is { } area) {
            if (area.Name.LocalName == "noFill") look.FillPattern = 0;
            if (Paint(area, fill, colors) is { } color) look.FillColor = color;
        }

        (XElement? effectFormat, int effectStyle, _) = Pick(Number(cells, "QuickStyleEffectsMatrix", 100), "effectIdx");
        if (Entry(effectFormat, "effectStyleLst", effectStyle)?.Descendants().FirstOrDefault(element => element.Name.LocalName == "outerShdw") is { } shadow &&
            shadow.Elements().FirstOrDefault() is { } shadowPaint &&
            ReadColor(shadowPaint, SchemeColor(colors, Number(cells, "QuickStyleShadowColor", 100), colorVariant), colors) is { } shadowColor)
            look.Shadow = VisioShadow.FromTheme(shadowColor, Attribute(shadow, "dist", 0) / 914400D, Attribute(shadow, "dir", 0) / 60000D, Attribute(shadow, "blurRad", 0) / 914400D);

        (XElement? fontFormat, int fontStyle, bool fontOfConnector) = Pick(Number(cells, "QuickStyleFontMatrix", 100), "fontIdx");
        XElement? font = Theme(fontFormat)?.Descendants().FirstOrDefault(element =>
                element.Name.LocalName == (fontOfConnector ? "connectorFontStyles" : "fontStyles"))
            ?.Elements().Where(element => element.Name.LocalName == "fontProps").ElementAtOrDefault(fontStyle - 1);
        if (font != null) {
            look.TextStyle = Attribute(font, "style", 0);
            if (Child(font, "color")?.Elements().FirstOrDefault() is { } color) look.TextColor = ReadColor(color, text, colors) ?? text;
        }
        look.Font = (string?)FindScheme("fontScheme", "fontScheme", Index(cells, "FontSchemeIndex") ?? colorIndex)?.Descendants()
            .FirstOrDefault(element => element.Name.LocalName == "minorFont")?.Elements().FirstOrDefault(element => element.Name.LocalName == "latin")
            ?.Attribute("typeface");

        // Bits 2, 4 and 8 keep text, line and fill visible on the page: one too close to the background takes the
        // color of the other two that stands out most.
        int keepVisible = Number(cells, "QuickStyleVariation", 0);
        double background = Luminance(SchemeColor(colors, 8, 0));
        (OfficeColor plainLine, OfficeColor plainFill, OfficeColor plainText) = (look.LineColor, look.FillColor, look.TextColor);
        if ((keepVisible & 2) != 0) look.TextColor = Visible(plainText, plainLine, plainFill);
        if ((keepVisible & 4) != 0) look.LineColor = Visible(plainLine, plainFill, plainText);
        if ((keepVisible & 8) != 0) look.FillColor = Visible(plainFill, plainLine, plainText);
        return look;

        double Contrast(OfficeColor color) => Math.Abs(Luminance(color) - background);

        OfficeColor Visible(OfficeColor color, OfficeColor first, OfficeColor second) =>
            Contrast(color) >= 1D / 6D ? color : Contrast(first) >= Contrast(second) ? first : second;

        // 1-6 select a style of the theme; 100-103 one that depends on the variant.
        (XElement? Format, int Style, bool OfConnector) Pick(int matrix, string attribute) {
            if (matrix < 100) return (connector ? connectorFormat : format, matrix, connector);
            XElement[] variants = Theme(format)?.Descendants().Where(element => element.Name.LocalName == "variationStyleScheme").ToArray() ?? Array.Empty<XElement>();
            XElement? style = variants.Length == 0 ? null : variants[Math.Min(styleVariant, variants.Length - 1)].Elements()
                .Where(element => element.Name.LocalName == "varStyle").ElementAtOrDefault(matrix - 100);
            return (format, style == null ? 0 : Attribute(style, attribute, 0), false);
        }
    }

    private int? Index(IReadOnlyDictionary<string, string> cells, string name) {
        if (!cells.TryGetValue(name, out string? value)) return null;
        if (value == FromPage && !_page.TryGetValue(name, out value)) return 0;
        return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int index) && index != 65534 ? index : 0;
    }

    /// <summary>Finds a part of the theme by the number that identifies it. A single theme needs no number.</summary>
    private XElement? FindScheme(string name, string identifiedBy, int index) {
        string number = index.ToString(CultureInfo.InvariantCulture);
        XElement? theme = _themes.FirstOrDefault(candidate => candidate.Descendants().Any(element => element.Name.LocalName == identifiedBy &&
            element.Descendants().Any(id => id.Name.LocalName == "schemeID" && (string?)id.Attribute("schemeEnum") == number)));
        theme ??= _themes.Count == 1 ? _themes[0] : null;
        return theme?.Descendants().FirstOrDefault(element => element.Name.LocalName == name);
    }

    private static XElement? Theme(XElement? part) => part?.AncestorsAndSelf().Last();

    private static XElement? Child(XElement parent, string name) => parent.Elements().FirstOrDefault(element => element.Name.LocalName == name);

    private static XElement? Entry(XElement? format, string list, int style) =>
        format == null || style < 1 ? null : Child(format, list)?.Elements().ElementAtOrDefault(style - 1);

    private static int Attribute(XElement element, string name, int fallback) =>
        int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : fallback;

    private static int Number(IReadOnlyDictionary<string, string> cells, string name, int fallback) =>
        cells.TryGetValue(name, out string? raw) && int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : fallback;

    // 0-7 are the theme's dark, light and accent colors, 8 its background; 100-106 and 200-206 are the variant's own colors.
    private static OfficeColor SchemeColor(XElement scheme, int index, int variant) {
        if (index >= 100) {
            XElement[] variants = scheme.Descendants().Where(element => element.Name.LocalName == "variationClrScheme").ToArray();
            XElement? color = variants.Length == 0 ? null : variants[Math.Min(variant, variants.Length - 1)].Elements().ElementAtOrDefault(index % 100);
            if (color?.Elements().FirstOrDefault() is { } value && ReadColor(value, default, null) is { } found) return found;
            index = 2 + Math.Min(index % 100, 5);
        }
        if (index == 8) {
            XElement? background = scheme.Descendants().FirstOrDefault(element => element.Name.LocalName == "bkgnd")?.Elements().FirstOrDefault();
            return background != null && ReadColor(background, default, null) is { } found ? found : OfficeColor.White;
        }
        return NamedColor(scheme, index switch { 0 => "dk1", 1 => "lt1", _ => "accent" + Math.Min(index - 1, 6).ToString(CultureInfo.InvariantCulture) })
            ?? (index == 1 ? OfficeColor.White : OfficeColor.Black);
    }

    private static OfficeColor? NamedColor(XElement scheme, string name) {
        name = name switch { "tx1" => "dk1", "bg1" => "lt1", "tx2" => "dk2", "bg2" => "lt2", _ => name };
        return Child(scheme, name)?.Elements().FirstOrDefault() is { } value ? ReadColor(value, default, null) : null;
    }

    /// <summary>The color of a solid fill, or the first color of a gradient.</summary>
    private static OfficeColor? Paint(XElement style, OfficeColor placeholder, XElement colors) {
        XElement? color = style.DescendantsAndSelf().FirstOrDefault(element => element.Name.LocalName is "solidFill" or "gs")?.Elements().FirstOrDefault();
        return color == null ? null : ReadColor(color, placeholder, colors);
    }

    private static OfficeColor? ReadColor(XElement element, OfficeColor placeholder, XElement? colors) {
        string? value = (string?)element.Attribute("val");
        OfficeColor color;
        switch (element.Name.LocalName) {
            case "srgbClr" when OfficeColor.TryParse("#" + value, out color):
                break;
            case "sysClr" when OfficeColor.TryParse("#" + (string?)element.Attribute("lastClr"), out color):
                break;
            case "schemeClr" when value == "phClr":
                color = placeholder;
                break;
            case "schemeClr" when colors != null && value != null && NamedColor(colors, value) is { } named:
                color = named;
                break;
            default:
                return null;
        }
        foreach (XElement change in element.Elements()) {
            if (!int.TryParse((string?)change.Attribute("val"), NumberStyles.None, CultureInfo.InvariantCulture, out int raw)) continue;
            double amount = raw / 100000D;
            color = change.Name.LocalName switch {
                "shade" => Mix(color, 0D, amount),
                "tint" => Mix(color, 1D, amount),
                "lumMod" => OfficeColorTransforms.ModulateLuminance(color, amount),
                "lumOff" => OfficeColorTransforms.OffsetLuminance(color, amount),
                "satMod" => OfficeColorTransforms.ModulateSaturation(color, amount),
                "alpha" when amount <= 1D => OfficeColorTransforms.WithAlpha(color, amount),
                _ => color
            };
        }
        return color;
    }

    // Visio shades and tints theme colors in linear light.
    private static OfficeColor Mix(OfficeColor color, double other, double ratio) {
        ratio = Math.Min(1D, ratio);
        return OfficeColor.FromRgba(Channel(color.R), Channel(color.G), Channel(color.B), color.A);
        byte Channel(byte channel) {
            double value = channel / 255D;
            value = value <= 0.04045D ? value / 12.92D : Math.Pow((value + 0.055D) / 1.055D, 2.4D);
            value = value * ratio + other * (1D - ratio);
            value = value <= 0.0031308D ? value * 12.92D : 1.055D * Math.Pow(value, 1D / 2.4D) - 0.055D;
            return (byte)Math.Round(255D * Math.Max(0D, Math.Min(1D, value)));
        }
    }

    private static double Luminance(OfficeColor color) {
        OfficeColorTransforms.ToHsl(color, out _, out _, out double luminance);
        return luminance;
    }

    /// <summary>A themed color with the theme's transparency, unless a cell of the shape, its styles or its master has a value of its own.</summary>
    internal static OfficeColor WithTransparency(IReadOnlyDictionary<string, string> cells, string name, OfficeColor themed, OfficeColor loaded) =>
        cells.TryGetValue(name, out string? value) && !string.Equals(value, Themed, StringComparison.OrdinalIgnoreCase)
            ? VisioNativePaintStyleResolver.InheritTransparency(themed, loaded) : themed;

    /// <summary>Puts the shape's own cells over the ones it inherits, sharing the inherited set when it has none.</summary>
    internal static IReadOnlyDictionary<string, string>? Inherit(IReadOnlyDictionary<string, string>? inherited, IReadOnlyDictionary<string, string>? own) {
        if (own == null || inherited == null) return own ?? inherited;
        var merged = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var cell in inherited) merged[cell.Key] = cell.Value;
        foreach (var cell in own) merged[cell.Key] = cell.Value;
        return merged;
    }

    /// <summary>Writes the theme's values into text cells stored as "Themed".</summary>
    internal static void ApplyText(XElement section, VisioThemeLook look, string? font) {
        foreach (XElement cell in section.Descendants().ToList()) {
            if (cell.Name.LocalName != "Cell" || !string.Equals((string?)cell.Attribute("V"), Themed, StringComparison.OrdinalIgnoreCase)) continue;
            string? value = (string?)cell.Attribute("N") switch {
                "Color" => look.TextColor.ToVisioHex(),
                "ColorTrans" => (1D - look.TextColor.A / 255D).ToString(CultureInfo.InvariantCulture),
                "Style" => look.TextStyle.ToString(CultureInfo.InvariantCulture),
                "Font" => font,
                _ => null
            };
            if (!string.IsNullOrEmpty(value)) cell.SetAttributeValue("V", value);
            if ((string?)cell.Attribute("N") == "Color" && look.TextColor.A != 255
                && !cell.Parent!.Elements(cell.Name).Any(other => (string?)other.Attribute("N") == "ColorTrans"))
                cell.AddAfterSelf(new XElement(cell.Name, new XAttribute("N", "ColorTrans"),
                    new XAttribute("V", (1D - look.TextColor.A / 255D).ToString(CultureInfo.InvariantCulture))));
        }
    }
}

public partial class VisioShape {
    /// <summary>The cells that select this shape's theme and quick style, with the ones inherited from its styles and master.</summary>
    /// <summary>Whether a weight of zero comes from a file, where Visio draws the thinnest line. A width of zero set through the API means no line.</summary>
    internal bool IsHairline { get; set; }
    internal bool HasLineWeight => LineWeight > 0D || IsHairline;
    /// <summary>The pattern that makes Visio leave out a line whose width was set to zero.</summary>
    internal int SavedLinePattern => LineWeight == 0D && !IsHairline ? 0 : LinePattern;
    internal void LoadLineWeight(double weight, bool hairline = true) { LineWeight = weight; IsHairline = hairline && weight == 0D; }

    internal IReadOnlyDictionary<string, string>? ThemeCells { get; set; }
    /// <summary>The shadow the shape was loaded with. It is only drawn; its cells stay as they are.</summary>
    internal VisioShadow? Shadow { get; set; }
    /// <summary>The look the page's theme gives this shape, or null when the file names no theme.</summary>
    internal VisioThemeLook? ThemeLook { get; set; }

    /// <summary>Shows themed values. The cells stay inherited, so saving doesn't turn them into the shape's own.</summary>
    internal void ApplyTheme(IReadOnlyDictionary<string, string> cells, VisioThemeLook look) {
        ThemeLook = look;
        if (Themed("LineColor")) _lineColor = VisioThemeResolver.WithTransparency(cells, "LineColorTrans", look.LineColor, _lineColor);
        if (Themed("LineWeight")) { _lineWeight = look.LineWeight; IsHairline = _lineWeight == 0D; }
        if (Themed("LinePattern")) _linePattern = look.LinePattern;
        if (Themed("FillForegnd")) _fillColor = VisioThemeResolver.WithTransparency(cells, "FillForegndTrans", look.FillColor, _fillColor);
        if (Themed("FillPattern")) _fillPattern = look.FillPattern;
        bool Themed(string name) => cells.TryGetValue(name, out string? value) && value == VisioThemeResolver.Themed;
    }
}

public partial class VisioConnector {
    /// <summary>Whether a weight of zero comes from a file, where Visio draws the thinnest line. A width of zero set through the API means no line.</summary>
    internal bool IsHairline { get; set; }
    internal bool HasLineWeight => LineWeight > 0D || IsHairline;
    /// <summary>The pattern that makes Visio leave out a line whose width was set to zero.</summary>
    internal int SavedLinePattern => LineWeight == 0D && !IsHairline ? 0 : LinePattern;
    internal void LoadLineWeight(double weight, bool hairline = true) { LineWeight = weight; IsHairline = hairline && weight == 0D; }

    internal IReadOnlyDictionary<string, string>? ThemeCells { get; set; }
    internal VisioThemeLook? ThemeLook { get; set; }
    internal VisioShadow? Shadow { get; set; }
    // Arrows from the master, style or theme. A connector's own arrow cells win, and only those are saved.
    internal int? InheritedBeginArrowCode { get; set; }
    internal int? InheritedEndArrowCode { get; set; }
    internal int? InheritedBeginArrowSize { get; set; }
    internal int? InheritedEndArrowSize { get; set; }
    // The fill of outlines such as block arrows. It is only drawn; the API has no connector fill.
    internal OfficeColor LoadedFillColor { get; set; } = OfficeColor.Transparent;
    internal int LoadedFillPattern { get; set; } = 1;
    /// <summary>The connector's own fill cells, written back as they were loaded.</summary>
    internal IReadOnlyList<XElement> NativeFillCells { get; set; } = Array.Empty<XElement>();
    internal XElement? NativeFillCell(string name) => NativeFillCells.FirstOrDefault(cell => (string?)cell.Attribute("N") == name);

    internal void ApplyTheme(IReadOnlyDictionary<string, string> cells, VisioThemeLook look) {
        ThemeLook = look;
        if (Themed("LineColor")) _lineColor = VisioThemeResolver.WithTransparency(cells, "LineColorTrans", look.LineColor, _lineColor);
        if (Themed("LineWeight")) { _lineWeight = look.LineWeight; IsHairline = _lineWeight == 0D; }
        if (Themed("LinePattern")) _linePattern = look.LinePattern;
        if (Themed("FillForegnd")) LoadedFillColor = VisioThemeResolver.WithTransparency(cells, "FillForegndTrans", look.FillColor, LoadedFillColor);
        if (Themed("FillPattern")) LoadedFillPattern = look.FillPattern;
        if (Themed("BeginArrow")) InheritedBeginArrowCode = look.BeginArrow;
        if (Themed("EndArrow")) InheritedEndArrowCode = look.EndArrow;
        if (Themed("BeginArrowSize")) InheritedBeginArrowSize = look.BeginArrowSize;
        if (Themed("EndArrowSize")) InheritedEndArrowSize = look.EndArrowSize;
        bool Themed(string name) => cells.TryGetValue(name, out string? value) && value == VisioThemeResolver.Themed;
    }

    /// <summary>Takes the arrows the connector's styles and master give as plain values.</summary>
    internal void InheritArrows() {
        InheritedBeginArrowCode = Value("BeginArrow"); InheritedEndArrowCode = Value("EndArrow");
        InheritedBeginArrowSize = Value("BeginArrowSize"); InheritedEndArrowSize = Value("EndArrowSize");
        int? Value(string name) => ThemeCells != null && ThemeCells.TryGetValue(name, out string? raw) &&
            int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : null;
    }
}
