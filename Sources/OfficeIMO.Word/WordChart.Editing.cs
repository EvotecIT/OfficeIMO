using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordChart {
    private const int DefaultAxisTitleFontSize = 1100;

    /// <summary>
    /// Replaces the chart's categories and series with <paramref name="data"/>, keeping its chart type, title, size,
    /// accessibility text and the formatting of series that remain. The embedded workbook is rewritten to match.
    /// </summary>
    /// <param name="data">The new categories and series. Series render kinds and axis groups describe combinations.</param>
    /// <returns>The current chart.</returns>
    /// <exception cref="NotSupportedException">The chart's family has no shared chart data contract.</exception>
    public WordChart UpdateData(OfficeChartData data) {
        ArgumentNullException.ThrowIfNull(data);
        OfficeChartType kind = ReadChartKind()
            ?? throw new NotSupportedException("The chart family cannot be updated through the shared chart data.");
        return SetData(kind, data);
    }

    /// <summary>
    /// The chart type of the chart group holding the first series (the lowest series index), or null when it has no
    /// shared chart type. In a combination chart the other groups are described by the series render kinds.
    /// </summary>
    private OfficeChartType? ReadChartKind() {
        if (IsChartEx) return ReadChartExKind();
        OfficeXmlNode plot = PlotAreaOf(CurrentChart);
        OfficeXmlNode group = ChartGroups(plot)
            .OrderBy(candidate => GroupSeries(candidate)
                .Select(series => series.Child(NsC, "idx").UIntVal() ?? uint.MaxValue)
                .DefaultIfEmpty(uint.MaxValue).Min())
            .FirstOrDefault();
        if (group.IsNone || group.NamespaceId != NsC) return null;
        switch (group.LocalName) {
            case "stockChart": return OfficeChartType.Stock;
            case "ofPieChart": return group.ChildVal(NsC, "ofPieType") == "bar" ? OfficeChartType.BarOfPie : OfficeChartType.PieOfPie;
            case "surfaceChart":
            case "surface3DChart":
                bool wireframe = group.Child(NsC, "wireframe").BoolVal() ?? false;
                return group.LocalName == "surfaceChart"
                    ? wireframe ? OfficeChartType.SurfaceContourWireframe : OfficeChartType.SurfaceContour
                    : wireframe ? OfficeChartType.SurfaceWireframe : OfficeChartType.Surface;
        }
        if (!OfficeOpenXmlChartSeriesReader.TryReadKind(group, out OfficeChartType kind)) return null;
        if (!group.LocalName.EndsWith("3DChart", StringComparison.Ordinal)) return kind;
        return kind switch {
            OfficeChartType.ColumnClustered => OfficeChartType.Column3DClustered,
            OfficeChartType.ColumnStacked => OfficeChartType.Column3DStacked,
            OfficeChartType.ColumnStacked100 => OfficeChartType.Column3DStacked100,
            OfficeChartType.BarClustered => OfficeChartType.Bar3DClustered,
            OfficeChartType.BarStacked => OfficeChartType.Bar3DStacked,
            OfficeChartType.BarStacked100 => OfficeChartType.Bar3DStacked100,
            OfficeChartType.Line or OfficeChartType.LineStacked or OfficeChartType.LineStacked100 => OfficeChartType.Line3D,
            OfficeChartType.Area => OfficeChartType.Area3D,
            OfficeChartType.AreaStacked => OfficeChartType.Area3DStacked,
            OfficeChartType.AreaStacked100 => OfficeChartType.Area3DStacked100,
            OfficeChartType.Pie => OfficeChartType.Pie3D,
            _ => kind
        };
    }

    /// <summary>The chart type of a ChartEx chart, from the layout of its first data series.</summary>
    private OfficeChartType? ReadChartExKind() {
        WordPartView? part = ChartExPart;
        if (part == null) return null;
        string ns = OfficeOpenXmlChartExWriter.Namespace;
        OfficeXmlNode plotArea = part.Root.Child(ns, "chart").Child(ns, "plotArea").Child(ns, "plotAreaRegion");
        var layouts = plotArea.Children().ToList().Where(series => series.LocalName == "series").Select(series => series.Attribute("layoutId")).ToList();
        return layouts.FirstOrDefault() switch {
            "funnel" => OfficeChartType.Funnel,
            "waterfall" => OfficeChartType.Waterfall,
            "boxWhisker" => OfficeChartType.BoxWhisker,
            "treemap" => OfficeChartType.Treemap,
            "sunburst" => OfficeChartType.Sunburst,
            "clusteredColumn" => layouts.Contains("paretoLine") ? OfficeChartType.Pareto : OfficeChartType.Histogram,
            _ => null
        };
    }

    /// <summary>The classic chart's <c>c:chart</c>; ChartEx charts and charts without a chart part are rejected.</summary>
    private OfficeXmlNode RequireClassicChart() {
        if (IsChartEx) throw new NotSupportedException("Office 2016 charts don't support this setting.");
        OfficeXmlNode chart = CurrentChart;
        if (chart.IsNone) throw new InvalidOperationException("The chart has no native chart.");
        return chart;
    }

    /// <summary>The plotted series at a zero-based position in plot order (by series index).</summary>
    private OfficeXmlNode SeriesAt(int seriesIndex) {
        ArgumentOutOfRangeException.ThrowIfNegative(seriesIndex);
        OfficeXmlNode chart = RequireClassicChart();
        // Only plotted series count; series in extension or vendor markup, such as filtered series, do not.
        List<OfficeXmlNode> series = PlottedSeries(PlotAreaOf(chart))
            .OrderBy(element => element.Child(NsC, "idx").IsNone ? uint.MaxValue : element.Child(NsC, "idx").UIntVal() ?? uint.MaxValue)
            .ToList();
        if (seriesIndex >= series.Count) throw new ArgumentOutOfRangeException(nameof(seriesIndex));
        return series[seriesIndex];
    }

    /// <summary>
    /// The category or value axis of the chart groups in <paramref name="axisGroup"/>, or none. Scatter and bubble charts
    /// have two value axes: the first is their category (X) axis.
    /// </summary>
    private OfficeXmlNode FindAxis(bool category, OfficeChartAxisGroup axisGroup) {
        if (axisGroup is not (OfficeChartAxisGroup.Primary or OfficeChartAxisGroup.Secondary))
            throw new ArgumentOutOfRangeException(nameof(axisGroup));
        OfficeXmlNode plot = PlotAreaOf(RequireClassicChart());
        if (plot.IsNone) return default;
        OfficeOpenXmlChartAxisGroups.Groups groups = OfficeOpenXmlChartAxisGroups.Create(plot);
        foreach (OfficeXmlNode group in ChartGroups(plot)) {
            if (groups.Read(group) != axisGroup) continue;
            List<OfficeXmlNode> axes = group.Children(NsC, "axId").ToList().Select(id => groups.Resolve(id.UIntVal()))
                .Where(axis => !axis.IsNone).ToList();
            if (axes.Count == 0) continue;
            bool xy = group.Is(NsC, "scatterChart") || group.Is(NsC, "bubbleChart");
            if (xy) {
                if (axes.Count < 2) continue;
                return category ? axes[0] : axes[1];
            }
            OfficeXmlNode found = category
                ? axes.FirstOrDefault(axis => axis.Is(NsC, "catAx") || axis.Is(NsC, "dateAx"))
                : axes.FirstOrDefault(axis => axis.Is(NsC, "valAx"));
            if (!found.IsNone) return found;
        }
        return default;
    }

    private WordChart SetAxisTitle(bool category, string title, OfficeChartAxisGroup axisGroup) {
        ArgumentNullException.ThrowIfNull(title);
        OfficeXmlNode axis = FindAxis(category, axisGroup);
        if (axis.IsNone) return this;
        OfficeXmlNode existing = axis.Child(NsC, "title");
        if (!existing.IsNone) existing.Remove();
        if (title.Length > 0) {
            // The title goes in schema order, after any major and minor gridlines.
            OfficeChartXml.SetOrdered(axis, AddAxisTitle(axis, title), axis.Is(NsC, "catAx") ? CCatAxView.Order
                : axis.Is(NsC, "dateAx") ? CDateAxView.Order : CValAxView.Order);
        }
        SaveChartSpace();
        return this;
    }

    private WordChart SetAxisTitleTextStyle(bool category, OfficeLength? fontSize, bool? bold, bool? italic, OfficeColor? color,
        string? fontFamily, OfficeChartAxisGroup axisGroup) {
        int? size = null;
        if (fontSize is OfficeLength length) {
            double hundredths = Math.Round(length.ToPoints() * 100D, MidpointRounding.AwayFromZero);
            if (double.IsNaN(hundredths) || hundredths < 100D || hundredths > 400000D)
                throw new ArgumentOutOfRangeException(nameof(fontSize), "Font size must be between 1 and 4000 points.");
            size = (int)hundredths;
        }
        if (fontFamily != null && string.IsNullOrWhiteSpace(fontFamily))
            throw new ArgumentException("Font name cannot be empty.", nameof(fontFamily));
        OfficeXmlNode axis = FindAxis(category, axisGroup);
        OfficeXmlNode title = axis.IsNone ? default : axis.Child(NsC, "title");
        if (title.IsNone) return this;
        foreach (OfficeXmlNode properties in TitleRunProperties(title)) {
            if (size.HasValue) properties.SetAttribute("sz", OfficeChartXml.Text(size.Value));
            if (bold.HasValue) properties.SetAttribute("b", bold.Value ? "1" : "0");
            if (italic.HasValue) properties.SetAttribute("i", italic.Value ? "1" : "0");
            OfficeXmlChildOrder order = DmlTextCharacterPropertiesView.Order;
            if (color is OfficeColor fill) {
                foreach (string name in FillNames) properties.RemoveChildren(NsA, name);
                OfficeChartXml.SetOrdered(properties, CreateChartFill(properties, fill), order);
            }
            if (fontFamily != null) {
                properties.RemoveChildren(NsA, "latin");
                OfficeXmlNode latin = properties.CreateElement(NsA, "latin");
                latin.SetAttribute("typeface", fontFamily);
                OfficeChartXml.SetOrdered(properties, latin, order);
            }
        }
        SaveChartSpace();
        return this;
    }

    /// <summary>
    /// The run properties of a title's text: each paragraph's default run properties and those of its runs and fields.
    /// A title that shows a cell reference or its cache is formatted through <c>c:txPr</c>, created when it has none.
    /// </summary>
    private static List<OfficeXmlNode> TitleRunProperties(OfficeXmlNode title) {
        OfficeXmlNode chartText = title.Child(NsC, "tx");
        OfficeXmlNode textBody = chartText.IsNone ? default : chartText.Child(NsC, "rich");
        if (textBody.IsNone) textBody = GetOrCreateTitleTextProperties(title);
        if (textBody.Child(NsA, "p").IsNone) AddA(AddA(textBody, "p"), "endParaRPr");
        var result = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode paragraph in textBody.Children(NsA, "p").ToList()) {
            OfficeXmlNode paragraphProperties = paragraph.Child(NsA, "pPr");
            if (paragraphProperties.IsNone) paragraphProperties = paragraph.InsertBefore(paragraph.CreateElement(NsA, "pPr"), paragraph.FirstChild);
            OfficeXmlNode defaults = paragraphProperties.Child(NsA, "defRPr");
            if (defaults.IsNone) defaults = AddA(paragraphProperties, "defRPr");
            result.Add(defaults);
            foreach (OfficeXmlNode run in paragraph.Children(NsA, "r").ToList()) result.Add(GetOrPrependRunProperties(run));
            foreach (OfficeXmlNode field in paragraph.Children(NsA, "fld").ToList()) result.Add(GetOrPrependRunProperties(field));
        }
        return result;
    }
}
