using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

/// <summary>How a three-dimensional chart is built, which the chart type doesn't say.</summary>
/// <param name="IsDeep">Whether the series stand behind each other.</param>
/// <param name="BarShape">The shape of the bars, such as <c>box</c> or <c>cone</c>, or none when bars differ.</param>
internal readonly record struct ExcelChartDepthForm(bool IsDeep, string? BarShape);

/// <summary>The formulas behind one bubble series, each none when the series has no such cells. The name is empty when the series has none.</summary>
internal readonly record struct ExcelBubbleSource(string? Name, string? X, string? Y, string? Sizes);

public sealed partial class ExcelChart {
    /// <summary>How the chart shows an empty value cell.</summary>
    internal OfficeChartBlankDisplay BlankDisplay {
        get => OfficeOpenXmlChartPlotSemantics.ReadBlankDisplay(ChartNode());
        set {
            ChartNode().Child(C, "dispBlanksAs").SetVal(value switch {
                OfficeChartBlankDisplay.Span => "span",
                OfficeChartBlankDisplay.Zero => "zero",
                _ => "gap"
            });
            Save();
        }
    }

    /// <summary>Whether bars connect the first and the last series of the chart, as in an open-high-low-close chart.</summary>
    internal bool HasUpDownBars => ChartNode().Child(C, "plotArea").Children().ToList().Any(static node => node.Child(C, "upDownBars").Exists);

    /// <summary>Reads the cells of the bubble series in chart order, or nothing when there are more than stated.</summary>
    internal IReadOnlyList<ExcelBubbleSource>? ReadBubbleSources(int maximumSeries) {
        List<OfficeXmlNode> series = ChartNode().Child(C, "plotArea").Child(C, "bubbleChart").Children(C, "ser").ToList();
        if (series.Count == 0 || series.Count > maximumSeries) return null;
        static string? Formula(OfficeXmlNode source) => source.Child(C, "numRef").ChildText(C, "f");
        return series.OrderBy(static item => item.Child(C, "order").UInt32Val() ?? uint.MaxValue).Select(static item => new ExcelBubbleSource(
            item.Child(C, "tx").IsNone ? string.Empty : item.Child(C, "tx").Child(C, "strRef").ChildText(C, "f"), Formula(item.Child(C, "xVal")),
            Formula(item.Child(C, "yVal")), Formula(item.Child(C, "bubbleSize")))).ToArray();
    }

    /// <summary>Whether the chart combines kinds that its series types don't tell apart, such as three-dimensional ones.</summary>
    internal bool CombinesUntypedKinds {
        get {
            var kinds = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode node in ChartNode().Child(C, "plotArea").Children()) {
                if (node.NamespaceId == C && node.LocalName.EndsWith("Chart", StringComparison.Ordinal)) kinds.Add(node.LocalName);
            }
            return kinds.Count > 1 && kinds.Any(static kind => kind is not ("barChart" or "lineChart" or "areaChart" or "scatterChart"
                or "radarChart" or "pieChart" or "doughnutChart"));
        }
    }

    internal ExcelChartDepthForm ReadDepthForm() {
        OfficeXmlNode plot = ChartNode().Child(C, "plotArea");
        if (plot.Child(C, "line3DChart").Exists) return new ExcelChartDepthForm(true, "box");
        OfficeXmlNode area = plot.Child(C, "area3DChart");
        if (area.Exists) return new ExcelChartDepthForm((area.ChildVal(C, "grouping") ?? "standard") == "standard", "box");
        OfficeXmlNode bars = plot.Child(C, "bar3DChart");
        if (bars.IsNone) return new ExcelChartDepthForm(false, "box");
        string shape = bars.ChildVal(C, "shape") ?? "box";
        string? shared = null;
        bool differs = false;
        foreach (OfficeXmlNode series in bars.Children(C, "ser")) {
            string own = series.ChildVal(C, "shape") ?? shape;
            differs |= shared != null && shared != own;
            shared = own;
        }
        return new ExcelChartDepthForm(bars.ChildVal(C, "grouping") == "standard", differs ? null : shared ?? shape);
    }

    /// <summary>Applies the depth and the bar shape to a chart of three-dimensional bars. Other charts have only one form.</summary>
    internal void ApplyDepthForm(ExcelChartDepthForm form) {
        OfficeXmlNode bars = ChartNode().Child(C, "plotArea").Child(C, "bar3DChart");
        if (bars.IsNone) return;
        if (form.IsDeep && bars.ChildVal(C, "grouping") == "clustered") bars.Child(C, "grouping").SetVal("standard");
        if (form.BarShape != null) bars.Child(C, "shape").SetVal(form.BarShape);
        Save();
    }
}
