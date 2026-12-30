using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>
/// Resolves the colours Office gives chart series and data points that store no fill or line colour.
/// </summary>
/// <remarks>
/// Word, Excel and PowerPoint 16 derive these colours from the classic <c>c:style</c> number
/// (2 when absent) and the theme. The <c>cs:chartStyle</c> and <c>cs:colorStyle</c> parts only
/// drive later restyling in the Office UI; Office does not consult them when it renders a series
/// without <c>c:spPr</c>. Style column one (styles 1, 9, 17, ...) cycles six tints of text 1,
/// column two cycles accents 1 to 6, and columns three to eight shade a single accent. Each
/// pass through the pattern is darkened or lightened in linear light, spread between -70% and
/// +70%: a pattern of length L used by n items has n / L + 1 passes (n passes for one accent).
/// The fixtures in
/// <c>Sources/OfficeIMO.TestAssets/Documents/Charts/AutomaticColors</c> pin these rules to Office exports.
/// </remarks>
internal static class OfficeOpenXmlChartAutomaticColors {
    internal const string AutomaticSeriesColorExtensionUri = "urn:officeimo:chart:auto-series-color:1";

    internal static bool HasAutomaticSeriesColor(OfficeXmlNode element) {
        foreach (OfficeXmlNode list in element.Children()) {
            if (list.LocalName != "extLst") continue;
            foreach (OfficeXmlNode extension in list.Children())
                if (extension.Attribute("uri") == AutomaticSeriesColorExtensionUri) return true;
        }
        return false;
    }

    internal static void ClearAutomaticSeriesColor(OfficeXmlNode element) {
        var extensions = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode list in element.Children()) {
            if (list.LocalName != "extLst") continue;
            foreach (OfficeXmlNode extension in list.Children())
                if (extension.Attribute("uri") == AutomaticSeriesColorExtensionUri) extensions.Add(extension);
        }
        foreach (OfficeXmlNode extension in extensions) extension.Remove();
    }

    private const string Chart2010Namespace = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
    private static readonly double[] GreyscaleTints = { 0.88D, 0.55D, 0.78D, 0.92D, 0.70D, 0.30D };
    private static readonly OfficeChartMarkerShape[] AutomaticMarkers = {
        OfficeChartMarkerShape.Diamond, OfficeChartMarkerShape.Square, OfficeChartMarkerShape.Triangle,
        OfficeChartMarkerShape.X, OfficeChartMarkerShape.Star, OfficeChartMarkerShape.Dot,
        OfficeChartMarkerShape.Dash, OfficeChartMarkerShape.Circle, OfficeChartMarkerShape.Plus
    };

    /// <summary>Office's automatic marker size in points.</summary>
    internal const int AutomaticMarkerSize = 7;

    /// <summary>The style whose shapes are outlined in a dark shade of their own colour.</summary>
    internal const int OwnOutlineStyle = 34;

    /// <summary>The marker size in points that a chart style gives to series without a stored one.</summary>
    internal static int ResolveMarkerSize(int style) => style <= 8 ? AutomaticMarkerSize : style is > 24 and <= 32 ? 13 : 10;

    /// <summary>How much larger PowerPoint and Word draw these markers than Excel does. Markers with a stored size are the same in all.</summary>
    internal const double DocumentMarkerScale = 1.3D;

    /// <summary>The width in points that a chart style gives to series lines without stored formatting.</summary>
    internal static double ResolveLineWidth(int style) => style <= 8 ? 3D : style is > 24 and <= 32 ? 7D : 5D;

    /// <summary>The outline colour that a chart style gives to filled shapes in the colour <paramref name="own"/>, if any.</summary>
    internal static OfficeColor? ResolveOutline(int style, OfficeColor? own, OfficeXmlNode scheme) {
        if (style is > 8 and <= 16) return OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, "lt1") ?? OfficeColor.White;
        if (style is < 33 or > 40) return null;
        if (style == 33) return OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, "dk1") ?? OfficeColor.Black;
        OfficeColor? color = style == OwnOutlineStyle ? own : OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme,
            "accent" + (style - OwnOutlineStyle).ToString(System.Globalization.CultureInfo.InvariantCulture));
        return color.HasValue ? ChartShade(color.Value, 0.5D) : null;
    }

    /// <summary>Reads the classic chart style number, preferring the Office 2010 <c>c14:style</c> choice.</summary>
    internal static int ReadStyle(OfficeXmlNode chartSpace) {
        if (chartSpace.IsNone) return 2;
        foreach (OfficeXmlNode child in chartSpace.Children()) {
            if (child.LocalName == "AlternateContent") {
                OfficeXmlNode choice = FirstChildNamed(child, "Choice");
                OfficeXmlNode modern = OfficeXmlNode.None;
                if (choice.Exists) {
                    foreach (OfficeXmlNode element in choice.Children()) {
                        if (element.LocalName == "style" && element.NamespaceUri == Chart2010Namespace) {
                            modern = element;
                            break;
                        }
                    }
                }
                if (TryReadStyleValue(modern, out int modernStyle) && modernStyle > 100 && modernStyle <= 148)
                    return modernStyle - 100;
                OfficeXmlNode fallbackGroup = FirstChildNamed(child, "Fallback");
                OfficeXmlNode fallback = fallbackGroup.Exists ? FirstChildNamed(fallbackGroup, "style") : OfficeXmlNode.None;
                if (TryReadStyleValue(fallback, out int fallbackStyle) && fallbackStyle >= 1 && fallbackStyle <= 48)
                    return fallbackStyle;
            } else if (child.Is(NsC, "style") && child.ByteVal() is byte value && value >= 1 && value <= 48) {
                return value;
            }
        }
        return 2;
    }

    private static OfficeXmlNode FirstChildNamed(OfficeXmlNode parent, string localName) {
        foreach (OfficeXmlNode element in parent.Children())
            if (element.LocalName == localName) return element;
        return OfficeXmlNode.None;
    }

    /// <summary>Resolves the automatic colour of item <paramref name="index"/> of <paramref name="count"/>.</summary>
    /// <param name="style">The classic chart style number.</param>
    /// <param name="index">The series <c>c:idx</c>, or the data-point index when colours vary by point.</param>
    /// <param name="count">The number of colour slots in use: the highest series index plus one, or the point count.</param>
    /// <param name="scheme">The theme colour scheme.</param>
    /// <param name="colorMap">The owner's colour map, when one applies.</param>
    /// <param name="useSpreadsheetDefaultTheme">Whether to fall back to Excel's built-in theme colours.</param>
    internal static OfficeColor? Resolve(int style, int index, int count, OfficeXmlNode scheme,
        OfficeXmlNode colorMap, bool useSpreadsheetDefaultTheme = false) {
        if (index < 0) return null;
        // The slice after the last one, which stands for the second plot of a split pie, doesn't count.
        if (index > count) count = index + 1;
        int column = (Math.Max(1, Math.Min(48, style)) - 1) % 8;
        int patternLength = column == 0 ? GreyscaleTints.Length : column == 1 ? 6 : 1;
        int slot = index % patternLength;
        OfficeColor? color;
        if (column == 0) {
            color = ResolveTheme("tx1", scheme, colorMap, useSpreadsheetDefaultTheme);
            if (color.HasValue) color = ChartTint(color.Value,
                // The first series of the greyscale style on a dark plot is nearly white instead of nearly black.
                style == 41 && slot == 0 ? 0.05D : GreyscaleTints[slot]);
        } else {
            string accent = "accent" + (column == 1 ? slot + 1 : column - 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
            color = ResolveTheme(accent, scheme, colorMap, useSpreadsheetDefaultTheme);
        }
        if (!color.HasValue) return null;
        // Office spreads the passes of a multi-colour pattern by count / length, so six accent
        // series are already darkened, but spreads a single-accent ramp across all count items.
        int cycle = index / patternLength;
        int lastCycle = patternLength == 1 ? count - 1 : count / patternLength;
        // The shade or tint runs from -70% to +70% in whole percent, truncated as Office does.
        long percent = (cycle + 1L) * 140L / (lastCycle + 2L) - 70L;
        if (percent == 0L) return color;
        double variation = percent / 100D;
        return variation < 0D ? ChartShade(color.Value, 1D + variation) : ChartTint(color.Value, 1D - variation);
    }

    /// <summary>Resolves the automatic colour of one series element from its chart's style and theme.</summary>
    /// <remarks>The chart part's host colour map applies when the chart has no override of its own. A tree the host
    /// registered with <c>OfficeOpenXmlChartTextReader.AttachChartPart</c> finds its part itself; otherwise pass
    /// <c>chartPart</c>.</remarks>
    internal static OfficeColor? ResolveSeries(OfficeXmlNode series, OfficeXmlNode scheme,
        bool useSpreadsheetDefaultTheme = false, IOfficeChartPart? chartPart = null) =>
        ResolveSeries(series, scheme, new SeriesResolutionContext(chartPart), useSpreadsheetDefaultTheme);

    /// <summary>Reuses plot metadata for the series in one chart projection.</summary>
    internal sealed class SeriesResolutionContext {
        private readonly Dictionary<OfficeXmlNode, int> _counts = new();

        /// <param name="chartPart">The chart part of the series, whose host colour map applies. A registered tree finds
        /// its part itself; otherwise it needs passing.</param>
        internal SeriesResolutionContext(IOfficeChartPart? chartPart = null) => ChartPart = chartPart;

        internal IOfficeChartPart? ChartPart { get; }

        internal int Count(OfficeXmlNode plot, int minimum) {
            if (plot.IsNone) return minimum;
            if (!_counts.TryGetValue(plot, out int count)) {
                count = 0;
                foreach (OfficeXmlNode group in plot.Children()) {
                    foreach (OfficeXmlNode element in group.Children()) {
                        if (element.LocalName != "ser") continue;
                        if (element.Child(NsC, "idx").UIntVal() is uint value && value < int.MaxValue)
                            count = Math.Max(count, (int)value + 1);
                    }
                }
                _counts.Add(plot, count);
            }
            return Math.Max(count, minimum);
        }
    }

    internal static OfficeColor? ResolveSeries(OfficeXmlNode series, OfficeXmlNode scheme,
        SeriesResolutionContext context, bool useSpreadsheetDefaultTheme = false) {
        OfficeXmlNode chartSpace = series.Ancestor(NsC, "chartSpace");
        uint index = series.Child(NsC, "idx").UIntVal() ?? 0U;
        if (index > int.MaxValue - 1) return null;
        OfficeXmlNode plot = series.Ancestor(NsC, "plotArea");
        int count = context.Count(plot, (int)index + 1);
        return Resolve(ReadStyle(chartSpace), (int)index, count, scheme, ResolveColorMap(chartSpace, context.ChartPart),
            useSpreadsheetDefaultTheme);
    }

    /// <summary>Resolves the automatic colours of <paramref name="count"/> varied data points.</summary>
    /// <remarks>The chart part's host colour map applies; see <see cref="ResolveSeries(OfficeXmlNode, OfficeXmlNode, bool, IOfficeChartPart?)"/>.</remarks>
    internal static OfficeColor[]? ResolvePoints(OfficeXmlNode chartSpace, int count, OfficeXmlNode scheme,
        bool useSpreadsheetDefaultTheme = false, IOfficeChartPart? chartPart = null, bool includesRest = false) {
        if (count < 1) return null;
        int style = ReadStyle(chartSpace);
        OfficeXmlNode colorMap = ResolveColorMap(chartSpace.Is(NsC, "chartSpace") ? chartSpace : OfficeXmlNode.None, chartPart);
        var colors = new OfficeColor[count + (includesRest ? 1 : 0)];
        for (int index = 0; index < colors.Length; index++) {
            OfficeColor? color = Resolve(style, index, count, scheme, colorMap, useSpreadsheetDefaultTheme);
            // The colours of the points stand without the one of the slice after them.
            if (!color.HasValue) return index < count ? null : colors.Take(count).ToArray();
            colors[index] = color.Value;
        }
        return colors;
    }

    /// <summary>Returns Office's automatic marker symbol for a series index.</summary>
    internal static OfficeChartMarkerShape ResolveMarker(uint seriesIndex) =>
        AutomaticMarkers[(int)(seriesIndex % (uint)AutomaticMarkers.Length)];

    /// <summary>The fills and the outline that a chart style gives to up and down bars without stored formatting.</summary>
    internal static (OfficeColor Up, OfficeColor Down, OfficeColor? Outline) ResolveUpDownBars(int style, OfficeXmlNode scheme) {
        int column = (style - 1) % 8, row = (style - 1) / 8;
        OfficeColor dark = OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, "dk1") ?? OfficeColor.Black;
        OfficeColor light = OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, "lt1") ?? OfficeColor.White;
        if (style == 42) return (light, dark, null);
        OfficeColor accent = column < 2 ? dark : OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, "accent" + (column - 1)) ?? dark;
        OfficeColor up = row == 4 ? light : ChartTint(accent, column == 1 ? 0.05D : 0.25D);
        OfficeColor down = column == 0 ? ChartTint(dark, 0.85D) : column == 1 ? ChartTint(dark, 0.95D) : ChartShade(accent, 0.25D);
        OfficeColor? outline = row < 2 || row == 4 && column < 2 ? dark : row == 4 ? ChartShade(accent, 0.25D) : null;
        return (up, down, outline);
    }

    /// <summary>Darkens a colour in linear light, retaining <paramref name="ratio"/> of it.</summary>
    internal static OfficeColor ChartShade(OfficeColor color, double ratio) => MapLinear(color, value => value * ratio);

    /// <summary>Lightens a colour in linear light, retaining <paramref name="ratio"/> of it and mixing in white.</summary>
    internal static OfficeColor ChartTint(OfficeColor color, double ratio) =>
        MapLinear(color, value => value * ratio + (1D - ratio));

    internal static OfficeColor? ResolveTheme(string token, OfficeXmlNode scheme, OfficeXmlNode colorMap,
        bool useSpreadsheetDefaultTheme = false) {
        string mapped = OfficeOpenXmlThemeColorResolver.MapSchemeColor(token, colorMap);
        OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, mapped);
        if (color.HasValue || !useSpreadsheetDefaultTheme) return color;
        uint? themeIndex = mapped switch {
            "dk1" or "tx1" => 1U,
            "accent1" => 4U, "accent2" => 5U, "accent3" => 6U,
            "accent4" => 7U, "accent5" => 8U, "accent6" => 9U,
            _ => null
        };
        return themeIndex.HasValue ? OfficeOpenXmlThemeColorResolver.ResolveSpreadsheetThemeColor(OfficeXmlNode.None, themeIndex.Value) : null;
    }

    // The colour map applies to a chart space that is the root of a chart part: the part given, or the part the chart
    // space belongs to (a tree the host registered with OfficeOpenXmlChartTextReader.AttachChartPart).
    private static OfficeXmlNode ResolveColorMap(OfficeXmlNode chartSpace, IOfficeChartPart? chartPart) {
        if (chartSpace.IsNone) return OfficeXmlNode.None;
        if (chartPart != null && chartPart.ChartSpace == chartSpace)
            return OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(chartPart);
        IOfficeChartPart? owner = OfficeOpenXmlChartTextReader.ChartPartOfSpace(chartSpace);
        return owner != null ? OfficeOpenXmlThemeColorResolver.ResolveChartColorMap(owner) : OfficeXmlNode.None;
    }

    private static OfficeColor MapLinear(OfficeColor color, Func<double, double> map) =>
        OfficeColor.FromRgba(MapChannel(color.R, map), MapChannel(color.G, map), MapChannel(color.B, map), color.A);

    private static byte MapChannel(byte channel, Func<double, double> map) {
        double value = channel / 255D;
        double linear = value <= 0.04045D ? value / 12.92D : Math.Pow((value + 0.055D) / 1.055D, 2.4D);
        linear = Math.Max(0D, Math.Min(1D, map(linear)));
        double encoded = linear <= 0.0031308D ? linear * 12.92D : 1.055D * Math.Pow(linear, 1D / 2.4D) - 0.055D;
        return (byte)Math.Max(0D, Math.Min(255D, Math.Round(encoded * 255D, MidpointRounding.AwayFromZero)));
    }

    private static bool TryReadStyleValue(OfficeXmlNode element, out int value) {
        value = 0;
        if (element.IsNone) return false;
        string? raw = null;
        foreach (OfficeXmlAttribute attribute in element.Attributes()) {
            if (attribute.LocalName == "val") {
                raw = attribute.Value;
                break;
            }
        }
        return raw != null && int.TryParse(raw, System.Globalization.NumberStyles.Integer,
            System.Globalization.CultureInfo.InvariantCulture, out value);
    }
}
