using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

/// <summary>The words a chart or SmartArt diagram shows, read from its part for text outputs.</summary>
internal sealed class PowerPointGraphicText {
    private const int C = OfficeXmlNamespaces.Chart;
    private const int A = OfficeXmlNamespaces.DrawingML;
    private const string Cx = PowerPointChart.Cx;

    internal string? Title { get; private set; }
    internal IReadOnlyList<string> AxisTitles { get; private set; } = Array.Empty<string>();
    internal IReadOnlyList<string> Series { get; private set; } = Array.Empty<string>();
    internal IReadOnlyList<string> Categories { get; private set; } = Array.Empty<string>();
    /// <summary>The texts of a SmartArt diagram's nodes, in reading order.</summary>
    internal IReadOnlyList<string> Nodes { get; private set; } = Array.Empty<string>();

    /// <summary>Whether the graphic's part is missing or damaged, so its words are not known.</summary>
    internal bool IsUnreadable { get; private set; }

    /// <summary>Everything above on one line each; empty when the graphic shows no words.</summary>
    internal IEnumerable<string> Lines => (Title == null ? Array.Empty<string>() : new[] { Title })
        .Concat(AxisTitles).Concat(Series).Concat(Categories).Concat(Nodes);

    /// <summary>The words of a loaded chart or SmartArt shape, or null for another shape.</summary>
    internal static PowerPointGraphicText? Read(PowerPointShape shape) => Read(() => shape switch {
        PowerPointChart chart => FromChart(chart.ChartSpaceNode),
        PowerPointSmartArt smartArt => FromNodes(smartArt.GetNodeTexts()),
        _ => null
    });

    /// <summary>A missing or damaged part gives an unreadable graphic, so one bad chart does not fail the whole
    /// presentation; going over a limit does, like in the other parts.</summary>
    internal static PowerPointGraphicText? Read(Func<PowerPointGraphicText?> source) {
        try {
            return source();
        } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException or EndOfStreamException
                                                or FormatException or InvalidOperationException
                                            && exception is not OfficeLimitExceededException and not ObjectDisposedException
                                            && !PowerPointSlideReader.IsPartSizeLimit(exception)) {
            return new PowerPointGraphicText { IsUnreadable = true };
        }
    }

    internal static PowerPointGraphicText FromDiagram(XDocument data) => FromNodes(PowerPointSmartArt.ReadNodeTexts(data));

    private static PowerPointGraphicText FromNodes(IEnumerable<string> nodes) => new() { Nodes = Distinct(nodes, keepRepeated: true) };

    internal static PowerPointGraphicText FromChart(OfficeXmlNode chartSpace) {
        if (chartSpace.Is(Cx, "chartSpace")) return FromExtendedChart(chartSpace);
        OfficeXmlNode chart = chartSpace.Child(C, "chart");
        if (chart.IsNone) throw new InvalidDataException("The chart part has no chart.");
        OfficeXmlNode[] plots = chart.Child(C, "plotArea").Children().ToList().Where(child => child.NamespaceId == C).ToArray();
        OfficeXmlNode[] series = plots.Where(plot => plot.LocalName.EndsWith("Chart", StringComparison.Ordinal))
            .SelectMany(plot => plot.Children(C, "ser").ToList()).ToArray();
        return new PowerPointGraphicText {
            Title = TitleText(chart.Child(C, "title")),
            AxisTitles = Distinct(plots.Where(plot => plot.LocalName.EndsWith("Ax", StringComparison.Ordinal)
                    && plot.Child(C, "delete") is var deleted && (deleted.IsNone || deleted.BooleanAttribute("val") == false))
                .Select(axis => TitleText(axis.Child(C, "title"))), keepRepeated: true),
            Series = Distinct(series.SelectMany(item => SourceTexts(item.Child(C, "tx"))), keepRepeated: true),
            Categories = Distinct(series.SelectMany(item =>
                SourceTexts(item.Child(C, "cat") is { Exists: true } categories ? categories : TextValues(item.Child(C, "xVal")))))
        };
    }

    private static PowerPointGraphicText FromExtendedChart(OfficeXmlNode chartSpace) {
        OfficeXmlNode chart = chartSpace.Child(Cx, "chart");
        if (chart.IsNone) throw new InvalidDataException("The chart part has no chart.");
        OfficeXmlNode plotArea = chart.Child(Cx, "plotArea");
        return new PowerPointGraphicText {
            Title = TitleText(chart.Child(Cx, "title")),
            AxisTitles = Distinct(Named(plotArea, "axis").Where(axis => axis.BooleanAttribute("hidden") != true)
                .Select(axis => TitleText(axis.Child(Cx, "title"))), keepRepeated: true),
            Series = Distinct(Named(plotArea.Child(Cx, "plotAreaRegion"), "series").Select(TitleText), keepRepeated: true),
            Categories = Distinct(Named(chartSpace.Child(Cx, "chartData"), "data").SelectMany(data => Named(data, "strDim"))
                .Where(dimension => dimension.Attribute("type") == "cat")
                .SelectMany(dimension => Named(dimension, "lvl")).SelectMany(level => Named(level, "pt")).Select(point => point.InnerText))
        };
    }

    private static IEnumerable<OfficeXmlNode> Named(OfficeXmlNode parent, string localName) =>
        parent.Children().ToList().Where(child => child.Is(Cx, localName));

    // A title holds its own text, or the cached text of the cells it is linked to.
    private static string? TitleText(OfficeXmlNode title) {
        OfficeXmlNode source = title.Child(C, "tx");
        if (source.IsNone) source = title.Child(Cx, "tx");
        if (source.IsNone) return null;
        OfficeXmlNode rich = source.Child(C, "rich");
        if (rich.IsNone) rich = source.Child(Cx, "rich");
        if (rich.Exists) return string.Join(" ", rich.Children(A, "p").ToList().Select(PowerPointParagraph.ReadText));
        OfficeXmlNode data = source.Child(Cx, "txData");
        return data.Exists ? data.Child(Cx, "v").InnerText : string.Join(" ", SourceTexts(source));
    }

    private static OfficeXmlNode TextValues(OfficeXmlNode values) => values.Child(C, "strRef").Exists || values.Child(C, "strLit").Exists ? values : default;

    // The cached or literal values of a series name or of categories, the outermost level of nested categories first.
    private static IEnumerable<string?> SourceTexts(OfficeXmlNode source) {
        OfficeXmlNode value = source.Child(C, "v");
        if (value.Exists) return new[] { value.InnerText };
        foreach ((string reference, string cache) in new[] { ("strRef", "strCache"), ("numRef", "numCache") }) {
            OfficeXmlNode cached = source.Child(C, reference).Child(C, cache);
            if (cached.IsNone) cached = source.Child(C, reference == "strRef" ? "strLit" : "numLit");
            // A date or a formatted number is stored as its serial value, which is not what the axis shows.
            if (cached.Exists && (reference == "strRef" || cached.ChildText(C, "formatCode") is null or "" or "General"))
                return PointTexts(cached);
        }
        return source.Child(C, "multiLvlStrRef").Child(C, "multiLvlStrCache").Children(C, "lvl").ToList().AsEnumerable().Reverse().SelectMany(PointTexts);
    }

    private static IEnumerable<string?> PointTexts(OfficeXmlNode cache) => cache.Children(C, "pt").ToList().Select(point => point.ChildText(C, "v"));

    // Texts without empty entries, each on one line; series of one chart usually repeat the same categories.
    private static IReadOnlyList<string> Distinct(IEnumerable<string?> texts, bool keepRepeated = false) {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var result = new List<string>();
        foreach (string? text in texts) {
            if (string.IsNullOrWhiteSpace(text)) continue;
            string line = OneLine(text!);
            if (seen.Add(line) || keepRepeated) result.Add(line);
        }
        return result;
    }

    private static string OneLine(string text) => text.IndexOfAny(new[] { '\r', '\n' }) < 0
        ? text.Trim()
        : string.Join(" ", text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).Select(line => line.Trim()));
}
