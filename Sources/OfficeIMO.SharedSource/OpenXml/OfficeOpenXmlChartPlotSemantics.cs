using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads chart-wide plotting rules that every native chart adapter projects the same way.</summary>
internal static class OfficeOpenXmlChartPlotSemantics {
    /// <summary>Applies the chart's blank-cell rule, manual layouts, colour variation, the physical axis
    /// crossings and scales, and the value-axis display units.</summary>
    internal static OfficeChartLayout WithPlotSemantics(this OfficeChartLayout layout, OfficeXmlNode chart, bool includeDisplayUnits = true) {
        if (chart.IsNone) return layout;
        layout = layout with { BlankDisplay = ReadBlankDisplay(chart) };
        OfficeXmlNode overMaximum = chart.Child(NsC, "showDLblsOverMax");
        layout = layout with { ShowDataLabelsOverMaximum = overMaximum.IsNone || overMaximum.BoolVal() != false };
        OfficeXmlNode plot = chart.Child(NsC, "plotArea");
        layout = layout with { PlotAreaLayout = ReadManualLayout(plot), TitleLayout = ReadManualLayout(chart.Child(NsC, "title")), LegendLayout = ReadManualLayout(chart.Child(NsC, "legend")) };
        layout = layout with { VaryColorsByPoint = !GetPointColoredSeries(plot).IsNone };
        if (ListsPointsInLegend(plot))
            layout = layout with {
                ListsPointsInLegend = true,
                HiddenCategoryLegendIndexes = layout.HiddenCategoryLegendIndexes ?? chart.Child(NsC, "legend").Children(NsC, "legendEntry").ToList()
                    .Where(entry => entry.Child(NsC, "delete") is { IsNone: false } delete && delete.BoolVal() != false)
                    .Select(entry => entry.Child(NsC, "idx").UIntVal()).Where(index => index <= int.MaxValue).Select(index => (int)index!.Value).ToArray()
            };
        if (!TryGetPhysicalAxes(plot, out OfficeXmlNode horizontal, out OfficeXmlNode vertical))
            return layout;
        OfficeXmlNode horizontalScale = OfficeOpenXmlChartSecondaryAxis.ResolveScale(plot, horizontal), verticalScale = OfficeOpenXmlChartSecondaryAxis.ResolveScale(plot, vertical);
        layout = (layout with { HorizontalAxisLogBase = ReadLogBase(horizontalScale), VerticalAxisLogBase = ReadLogBase(verticalScale) }) with { ReverseHorizontalValueAxis = IsReversedValueAxis(horizontal), ReverseVerticalValueAxis = IsReversedValueAxis(vertical) };
        // An axis's c:crosses or c:crossesAt places that axis on the perpendicular one: a category axis with
        // crosses="autoZero" runs along the value axis's zero line, and a value axis with crosses="max" sits after
        // the last category.
        layout = layout with { HorizontalAxisCrossingPosition = ReadCrossing(horizontal), HorizontalAxisCrossesAt = ReadCrossesAt(horizontal), VerticalAxisCrossingPosition = ReadCrossing(vertical), VerticalAxisCrossesAt = ReadCrossesAt(vertical) };
        if (!includeDisplayUnits) return layout;
        (double? Divisor, string? Label) horizontalUnits = horizontal.IsChart("valAx") ? ReadDisplayUnits(horizontal) : default;
        (double? Divisor, string? Label) verticalUnits = vertical.IsChart("valAx") ? ReadDisplayUnits(vertical) : default;
        return layout with { HorizontalAxisDisplayUnitDivisor = horizontalUnits.Divisor, HorizontalAxisDisplayUnitLabel = horizontalUnits.Label, VerticalAxisDisplayUnitDivisor = verticalUnits.Divisor, VerticalAxisDisplayUnitLabel = verticalUnits.Label };
    }

    /// <summary>The placeholder Office shows for an automatic title it cannot take from a series name, in English.</summary>
    internal const string AutomaticTitlePlaceholder = "Chart Title";

    /// <summary>Resolves the text Office draws for a c:title that has no text of its own, or for a chart with no
    /// c:title whose c:autoTitleDeleted is off.</summary>
    /// <remarks>Office titles a chart with one series by that series' name. Otherwise it shows a placeholder in the
    /// user interface language; the placeholder is returned only when the chart's c:lang is English or absent, so a
    /// chart in another language is not given English text. Returns null when the chart has no such title, when its
    /// automatic title was deleted (c:autoTitleDeleted), or when no text applies.</remarks>
    /// <param name="chart">The native chart.</param>
    /// <param name="singleSeriesName">The series name a caller resolved from current source cells, used in place of the cached name.</param>
    internal static string? ReadAutomaticTitle(OfficeXmlNode chart, string? singleSeriesName = null) {
        OfficeXmlNode title = chart.Child(NsC, "title");
        if (!title.Child(NsC, "tx").IsNone) return null;
        OfficeXmlNode deleted = chart.Child(NsC, "autoTitleDeleted");
        if (!deleted.IsNone && deleted.BoolVal() != false) return null;
        // Without a c:title element Excel still titles a one-series chart with the series name when
        // c:autoTitleDeleted is present and off; with the element missing, or several series, it shows no title.
        bool implicitTitle = title.IsNone;
        if (implicitTitle && deleted.IsNone) return null;
        List<OfficeXmlNode> series = FirstSeries(chart.Child(NsC, "plotArea"), 2);
        if (series.Count == 0) return null;
        if (series.Count == 1) {
            string? name = string.IsNullOrWhiteSpace(singleSeriesName) ? ReadSeriesName(series[0]) : singleSeriesName;
            if (!string.IsNullOrWhiteSpace(name)) return name!.Trim();
        }

        if (implicitTitle) return null;
        OfficeXmlNode chartSpace = chart.Parent;
        string? language = chartSpace.IsChart("chartSpace") ? chartSpace.ChildVal(NsC, "lang") : null;
        return string.IsNullOrWhiteSpace(language) || language!.StartsWith("en", StringComparison.OrdinalIgnoreCase)
            ? AutomaticTitlePlaceholder : null;
    }

    // The first series (elements named ser) of the plot's chart layers, at most limit of them.
    private static List<OfficeXmlNode> FirstSeries(OfficeXmlNode plot, int limit) {
        var series = new List<OfficeXmlNode>(limit);
        foreach (OfficeXmlNode layer in plot.Children()) {
            if (!layer.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
            foreach (OfficeXmlNode item in layer.Children()) {
                if (item.LocalName != "ser") continue;
                series.Add(item);
                if (series.Count == limit) return series;
            }
        }
        return series;
    }

    internal static string? ReadSeriesName(OfficeXmlNode series) {
        OfficeXmlNode text = series.Child(NsC, "tx");
        if (text.IsNone) return null;
        string? direct = text.ChildText(NsC, "v");
        if (!string.IsNullOrWhiteSpace(direct)) return direct;
        OfficeXmlNode point = text.ContentDescendants(NsC, "pt")
            .FirstOrDefault(item => (item.UIntAttr("idx") ?? 0U) == 0U);
        return point.ChildText(NsC, "v");
    }

    /// <summary>Returns the only series of a chart whose group sets c:varyColors, so Office colours its points
    /// individually; none for radial charts (which always vary), area charts and charts with several series.</summary>
    internal static OfficeXmlNode GetPointColoredSeries(OfficeXmlNode plot) {
        if (plot.IsNone) return default;
        List<OfficeXmlNode> series = FirstSeries(plot, 2);
        if (series.Count != 1) return default;
        OfficeXmlNode layer = series[0].Parent;
        if (!(layer.IsChart("barChart") || layer.IsChart("bar3DChart") || layer.IsChart("lineChart") ||
                layer.IsChart("line3DChart") || layer.IsChart("radarChart") || layer.IsChart("scatterChart") ||
                layer.IsChart("bubbleChart"))) return default;
        OfficeXmlNode vary = layer.Child(NsC, "varyColors");
        return !vary.IsNone && vary.BoolVal() != false ? series[0] : default;
    }

    /// <summary>Whether the legend lists the points of the only series: when their colours vary, and for bars also when a
    /// data point has a fill of its own.</summary>
    internal static bool ListsPointsInLegend(OfficeXmlNode plot) {
        if (plot.IsNone) return false;
        if (!GetPointColoredSeries(plot).IsNone) return true;
        List<OfficeXmlNode> series = FirstSeries(plot, 2);
        if (series.Count != 1 || !series[0].Parent.IsChart("barChart")) return false;
        string own = DescribeFill(series[0]);
        return series[0].Children(NsC, "dPt").ToList().Select(DescribeFill).Any(fill => fill.Length > 0 && fill != own);
    }

    private static string DescribeFill(OfficeXmlNode owner) => string.Concat(owner.Child(NsC, "spPr").Child(NsA, "solidFill").Children().ToList()
        .Select(color => color.LocalName + color.Val() + string.Concat(color.Children().ToList().Select(change => change.LocalName + change.Val()))));

    // c:layout/c:manualLayout. A missing mode is factor and a missing target is outer, as the schema defaults.
    private static OfficeChartManualLayout? ReadManualLayout(OfficeXmlNode owner) {
        OfficeXmlNode manual = owner.Child(NsC, "layout").Child(NsC, "manualLayout");
        if (manual.IsNone) return null;
        double? x = manual.Child(NsC, "x").DoubleVal();
        double? y = manual.Child(NsC, "y").DoubleVal();
        double? width = manual.Child(NsC, "w").DoubleVal();
        double? height = manual.Child(NsC, "h").DoubleVal();
        if (!x.HasValue && !y.HasValue && !width.HasValue && !height.HasValue) return null;
        OfficeChartLayoutMode xMode = ReadMode(manual.ChildVal(NsC, "xMode"));
        OfficeChartLayoutMode yMode = ReadMode(manual.ChildVal(NsC, "yMode"));
        try {
            return new OfficeChartManualLayout(x ?? 0D, y ?? 0D, width, height,
                x.HasValue ? xMode : OfficeChartLayoutMode.Factor, y.HasValue ? yMode : OfficeChartLayoutMode.Factor,
                ReadMode(manual.ChildVal(NsC, "wMode")), ReadMode(manual.ChildVal(NsC, "hMode")),
                manual.ChildVal(NsC, "layoutTarget") == "inner"
                    ? OfficeChartLayoutTarget.Inner : OfficeChartLayoutTarget.Outer);
        } catch (ArgumentOutOfRangeException) {
            // Office ignores a layout far outside the chart and places the element automatically.
            return null;
        }
    }

    private static OfficeChartLayoutMode ReadMode(string? value) =>
        value == "edge" ? OfficeChartLayoutMode.Edge : OfficeChartLayoutMode.Factor;

    internal static double? ReadLogBase(OfficeXmlNode axis) {
        if (axis.IsNone || !axis.IsChart("valAx")) return null;
        double? value = axis.Child(NsC, "scaling").Child(NsC, "logBase").DoubleVal();
        return value is double logBase && logBase >= 2D && logBase <= 1000D ? logBase : null;
    }

    private static bool IsReversedValueAxis(OfficeXmlNode axis) =>
        axis.IsChart("valAx") && axis.Child(NsC, "scaling").ChildVal(NsC, "orientation") == "maxMin";

    /// <summary>Reads c:dispBlanksAs. Office treats a missing element or value as gaps.</summary>
    internal static OfficeChartBlankDisplay ReadBlankDisplay(OfficeXmlNode chart) {
        string? value = chart.ChildVal(NsC, "dispBlanksAs");
        if (value == "span") return OfficeChartBlankDisplay.Span;
        if (value == "zero") return OfficeChartBlankDisplay.Zero;
        return OfficeChartBlankDisplay.Gap;
    }

    /// <summary>Resolves the primary axes drawn horizontally (bottom or top) and vertically (left or right).</summary>
    internal static bool TryGetPhysicalAxes(OfficeXmlNode plot, out OfficeXmlNode horizontal, out OfficeXmlNode vertical) {
        horizontal = default;
        vertical = default;
        if (plot.IsNone) return false;
        var groups = OfficeOpenXmlChartAxisGroups.Create(plot);
        OfficeXmlNode layer = default;
        foreach (OfficeXmlNode element in plot.Children()) {
            if (element.LocalName.EndsWith("Chart", StringComparison.Ordinal) && !element.Child(NsC, "axId").IsNone &&
                groups.Read(element) == OfficeChartAxisGroup.Primary) {
                layer = element;
                break;
            }
        }
        if (layer.IsNone) return false;
        OfficeXmlNode[] axes = layer.Children(NsC, "axId").ToList().Select(reference => groups.Resolve(reference.UIntVal())).ToArray();
        horizontal = axes.FirstOrDefault(axis => IsHorizontal(axis) == true);
        vertical = axes.FirstOrDefault(axis => IsHorizontal(axis) == false);
        return !horizontal.IsNone && !vertical.IsNone;
    }

    private static bool? IsHorizontal(OfficeXmlNode axis) {
        string? position = axis.ChildVal(NsC, "axPos");
        if (position == "b" || position == "t") return true;
        if (position == "l" || position == "r") return false;
        return null;
    }

    private static OfficeChartAxisCrossingPosition ReadCrossing(OfficeXmlNode axis) {
        string? value = axis.ChildVal(NsC, "crosses");
        if (value == "max") return OfficeChartAxisCrossingPosition.Maximum;
        if (value == "min") return OfficeChartAxisCrossingPosition.Minimum;
        return OfficeChartAxisCrossingPosition.AutoZero;
    }

    private static double? ReadCrossesAt(OfficeXmlNode axis) {
        double? value = axis.Child(NsC, "crossesAt").DoubleVal();
        return value.HasValue && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value) ? value : null;
    }

    /// <summary>Reads a value axis's c:dispUnits divisor and, when c:dispUnitsLbl is present, its label.</summary>
    internal static (double? Divisor, string? Label) ReadDisplayUnits(OfficeXmlNode axis) {
        OfficeXmlNode displayUnits = axis.Child(NsC, "dispUnits");
        if (displayUnits.IsNone) return default;
        OfficeXmlNode builtIn = displayUnits.Child(NsC, "builtInUnit");
        // The attribute as written, or the element's text when it has none.
        string? builtInUnit = builtIn.IsNone ? null : builtIn.Attribute("val") ?? builtIn.InnerText;
        double? divisor = builtInUnit == null
            ? displayUnits.Child(NsC, "custUnit").DoubleVal()
            : GetBuiltInDivisor(builtInUnit);
        if (!divisor.HasValue || divisor.Value <= 0D || double.IsNaN(divisor.Value) || double.IsInfinity(divisor.Value))
            return default;
        OfficeXmlNode displayUnitsLabel = displayUnits.Child(NsC, "dispUnitsLbl");
        string? label = ReadChartTextValue(displayUnitsLabel.Child(NsC, "tx"));
        if (!displayUnitsLabel.IsNone && string.IsNullOrWhiteSpace(label)) {
            label = builtInUnit == null
                ? divisor.Value.ToString("0.##", CultureInfo.InvariantCulture)
                : GetBuiltInLabel(builtInUnit);
        }

        return (divisor.Value, string.IsNullOrWhiteSpace(label) ? null : label!.Trim());
    }

    // The displayed text of c:tx: its rich-text runs, or the first cached point of a formula reference.
    // InnerText would also include the formula itself.
    private static string? ReadChartTextValue(OfficeXmlNode text) {
        if (text.IsNone) return null;
        OfficeXmlNode rich = text.Child(NsC, "rich");
        if (!rich.IsNone) return string.Concat(rich.ContentDescendants(NsA, "t").Select(run => run.InnerText));
        OfficeXmlNode point = default;
        foreach (OfficeXmlNode item in text.Child(NsC, "strRef").Child(NsC, "strCache").Children(NsC, "pt")) {
            if ((item.UIntAttr("idx") ?? 0U) == 0U) {
                point = item;
                break;
            }
        }
        return point.ChildText(NsC, "v") ?? text.Child(NsC, "strLit").Children(NsC, "pt").First().ChildText(NsC, "v");
    }

    private static double? GetBuiltInDivisor(string builtInUnit) => NormalizeBuiltInUnit(builtInUnit) switch {
        "hundreds" => 100D,
        "thousands" => 1_000D,
        "tenthousands" => 10_000D,
        "hundredthousands" => 100_000D,
        "millions" => 1_000_000D,
        "tenmillions" => 10_000_000D,
        "hundredmillions" => 100_000_000D,
        "billions" => 1_000_000_000D,
        "trillions" => 1_000_000_000_000D,
        _ => null
    };

    private static string GetBuiltInLabel(string builtInUnit) => NormalizeBuiltInUnit(builtInUnit) switch {
        "hundreds" => "Hundreds",
        "thousands" => "Thousands",
        "tenthousands" => "Ten Thousands",
        "hundredthousands" => "Hundred Thousands",
        "millions" => "Millions",
        "tenmillions" => "Ten Millions",
        "hundredmillions" => "Hundred Millions",
        "billions" => "Billions",
        "trillions" => "Trillions",
        _ => builtInUnit
    };

    private static string NormalizeBuiltInUnit(string builtInUnit) =>
        builtInUnit.Replace(" ", string.Empty).Replace("-", string.Empty).Replace("_", string.Empty).ToLowerInvariant();
}
