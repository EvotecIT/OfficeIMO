using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads the line, marker and plot decorations that every native chart adapter draws the same way.</summary>
internal static class OfficeOpenXmlChartPlotDetails {
    /// <summary>Reads curves and marker paint of one line, scatter or radar series; null when it has neither.</summary>
    internal static OfficeSeriesLineDetails? ReadLineDetails(OfficeXmlNode series) {
        OfficeXmlNode group = series.Parent;
        if (!(group.IsChart("lineChart") || group.IsChart("stockChart") || group.IsChart("scatterChart") || group.IsChart("radarChart"))) return null;
        OfficeXmlNode markers = series.Child(NsC, "marker").Child(NsC, "spPr");
        var details = new OfficeSeriesLineDetails(IsSmoothed(series), markers.Child(NsA, "noFill").Exists,
            markers.Child(NsA, "ln").Child(NsA, "noFill").Exists,
            !group.IsChart("radarChart") && series.Child(NsC, "spPr").Child(NsA, "ln").IsNone && ReadChartStyle(group) <= 8);
        return details.Smooth || details.UnfilledMarkers || details.HideMarkerOutlines || details.AutomaticWidth ? details : null;
    }

    /// <summary>Whether the line of a series is drawn as a curve.</summary>
    internal static bool IsSmoothed(OfficeXmlNode series) {
        OfficeXmlNode group = series.Parent;
        bool scatter = group.IsChart("scatterChart");
        string? scatterStyle = scatter ? group.ChildVal(NsC, "scatterStyle") : null;
        if (!(scatter || group.IsChart("lineChart") || group.IsChart("stockChart")) || scatterStyle == "marker" ||
            series.Child(NsC, "spPr").Child(NsA, "ln").Child(NsA, "noFill").Exists) return false;
        OfficeXmlNode smoothing = series.Child(NsC, "smooth");
        if (smoothing.IsNone) smoothing = group.Child(NsC, "smooth");
        return smoothing.IsNone ? scatterStyle is "smooth" or "smoothMarker" : smoothing.BoolVal() != false;
    }

    // The chart group's plot area, chart and chart space.
    private static int ReadChartStyle(OfficeXmlNode group) => OfficeOpenXmlChartAutomaticColors.ReadStyle(group.Parent.Parent.Parent);

    /// <summary>
    /// Applies the colour Office stores for the negative bars of a series that inverts them, or the white bar with a
    /// dark outline it draws without one. Inverted patterns and gradients keep the series fill and are reported.
    /// </summary>
    internal static IReadOnlyList<OfficeChartPointStyle?>? ApplyNegativeFill(OfficeXmlNode series, IReadOnlyList<double> values,
        IReadOnlyList<OfficeChartPointStyle?>? styles, OfficeXmlNode scheme, string seriesName) {
        if (!InvertsNegativeValues(series) || !values.Any(value => value < 0D)) return styles;
        OfficeColor? stored = ReadNegativeFill(series, scheme);
        if (stored == null && !HasSolidOrAutomaticFill(series)) {
            OfficeOpenXmlChartFidelityScope.Record("The negative bars of series '" + seriesName + "' are drawn in the series colour instead of inverted.");
            return styles;
        }
        OfficeChartPointStyle?[] result = styles?.ToArray() ?? new OfficeChartPointStyle?[values.Count];
        OfficeChartPointStyle inverted = stored.HasValue || series.Child(NsC, "spPr").Child(NsA, "ln").Exists
            ? new OfficeChartPointStyle(stored ?? OfficeColor.White)
            : new OfficeChartPointStyle(OfficeColor.White, outlineColor: ReadDarkColor(scheme), outlineWidth: OfficeLength.Points(0.75D));
        for (int index = 0; index < values.Count; index++)
            if (values[index] < 0D) result[index] = OfficeChartPointStyle.Inherit(result[index], inverted);
        return result;
    }

    /// <summary>Whether a series inverts its bars in a way that is not drawn.</summary>
    internal static bool HasUnsupportedInversion(OfficeXmlNode series) =>
        InvertsNegativeValues(series) && ReadNegativeFill(series, OfficeXmlNode.None) == null && !HasSolidOrAutomaticFill(series);

    private static bool HasSolidOrAutomaticFill(OfficeXmlNode series) {
        OfficeXmlNode properties = series.Child(NsC, "spPr");
        return !(properties.Child(NsA, "gradFill").Exists || properties.Child(NsA, "pattFill").Exists || properties.Child(NsA, "blipFill").Exists);
    }

    /// <summary>The colour of automatic drop, series and high-low lines and outlines.</summary>
    internal static OfficeColor ReadDarkColor(OfficeXmlNode scheme) => OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, "dk1") ?? OfficeColor.Black;

    private static bool InvertsNegativeValues(OfficeXmlNode series) =>
        series.Parent.IsChart("barChart") && series.Child(NsC, "invertIfNegative") is { IsNone: false } invert && invert.BoolVal() != false;

    /// <summary>The solid colour Office 2010 and later stores for inverted bars, or null when it is chosen automatically.</summary>
    internal static OfficeColor? ReadNegativeFill(OfficeXmlNode series, OfficeXmlNode scheme) {
        foreach (OfficeXmlNode extension in series.Child(NsC, "extLst").Children()) {
            foreach (OfficeXmlNode inverted in extension.Children()) {
                if (inverted.LocalName != "invertSolidFillFmt") continue;
                foreach (OfficeXmlNode properties in inverted.Children())
                    if (properties.LocalName == "spPr")
                        return OfficeOpenXmlThemeColorResolver.ResolveColor(properties.Child(NsA, "solidFill"), scheme);
            }
        }
        return null;
    }

    /// <summary>Whether up and down bars take their colours from a chart style other than Office's default.</summary>
    internal static bool HasStyledUpDownBars(OfficeXmlNode group) {
        OfficeXmlNode bars = group.Child(NsC, "upDownBars");
        return bars.Exists && ReadChartStyle(group) != 2 && (!HasFill(bars.Child(NsC, "upBars")) || !HasFill(bars.Child(NsC, "downBars")));
    }

    /// <summary>Whether up or down bars have formatting that is not drawn.</summary>
    internal static bool HasUnsupportedUpDownBars(OfficeXmlNode group, OfficeXmlNode scheme) =>
        new[] { "upBars", "downBars" }.Select(name => group.Child(NsC, "upDownBars").Child(NsC, name).Child(NsC, "spPr"))
            .Any(properties => properties.Exists && !OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme));

    /// <summary>Whether drop, series or connector lines have formatting that is not drawn.</summary>
    internal static bool HasUnsupportedLines(OfficeXmlNode group, OfficeXmlNode scheme) =>
        new[] { "dropLines", "serLines" }.Any(name => HasUnsupportedLineFormatting(group.Child(NsC, name).Child(NsC, "spPr"), scheme));

    private static bool HasUnsupportedLineFormatting(OfficeXmlNode properties, OfficeXmlNode scheme) =>
        properties.Child(NsA, "ln").Child(NsA, "prstDash").Val() is string dash && dash != "solid" ||
        properties.Exists && !OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme);

    private static bool HasFill(OfficeXmlNode bars) => bars.IsNone ||
        bars.Child(NsC, "spPr").Children().ToList().Any(child => child.NamespaceId == NsA && child.LocalName.EndsWith("Fill", StringComparison.Ordinal));

    /// <summary>Adds the plot decorations of all chart groups to the layout and reports the ones that are not drawn.</summary>
    internal static OfficeChartLayout WithPlotDetails(this OfficeChartLayout layout, OfficeXmlNode plot, OfficeXmlNode scheme) {
        var primary = new OfficeChartPlotDetails { OfficeAxisSteps = true };
        OfficeChartPlotDetails? secondary = null;
        foreach (OfficeXmlNode group in plot.Children()) {
            bool decorated = group.Child(NsC, "dropLines").Exists || group.Child(NsC, "upDownBars").Exists || group.Child(NsC, "serLines").Exists;
            bool onSecondaryAxes = decorated && !group.IsChart("ofPieChart") &&
                OfficeOpenXmlChartAxisGroups.Read(plot, group) == OfficeChartAxisGroup.Secondary;
            OfficeChartPlotDetails details = onSecondaryAxes ? secondary ?? new OfficeChartPlotDetails() : primary;
            switch (group.NamespaceId == NsC ? group.LocalName : string.Empty) {
                case "lineChart":
                case "stockChart":
                    details = details with {
                        LineDropLines = ReadLines(group.Child(NsC, "dropLines"), scheme) ?? details.LineDropLines,
                        UpDownBars = ReadUpDownBars(group, scheme) ?? details.UpDownBars
                    };
                    break;
                case "areaChart":
                    details = details with { AreaDropLines = ReadLines(group.Child(NsC, "dropLines"), scheme) ?? details.AreaDropLines };
                    break;
                case "barChart":
                    details = details with { SeriesLines = ReadLines(group.Child(NsC, "serLines"), scheme) ?? details.SeriesLines };
                    break;
                case "ofPieChart":
                    details = details with { SecondPlot = ReadSecondPlot(group, scheme) };
                    break;
                case "dateAx":
                    if (!group.Child(NsC, "delete").BoolVal().GetValueOrDefault() && !LooksEvenlySpaced(group))
                        OfficeOpenXmlChartFidelityScope.Record("The points of the date axis are drawn evenly spaced instead of by date and without its limits.");
                    break;
                case "dTable":
                    OfficeOpenXmlChartFidelityScope.Record("The data table below the chart is left out.");
                    break;
            }
            if (onSecondaryAxes) secondary = details; else primary = details;
        }
        return layout with { PlotDetails = primary with { Secondary = secondary } };
    }

    private static OfficeChartPointStyle? ReadLines(OfficeXmlNode lines, OfficeXmlNode scheme) {
        if (lines.IsNone) return null;
        OfficeXmlNode properties = lines.Child(NsC, "spPr");
        if (properties.Child(NsA, "ln").Child(NsA, "prstDash").Val() is string dash && dash != "solid")
            OfficeOpenXmlChartFidelityScope.Record("Dashed drop lines and series lines are drawn solid.");
        else if (properties.Exists && !OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme))
            OfficeOpenXmlChartFidelityScope.Record("Drop lines and series lines are drawn without the formatting that cannot be reproduced.");
        OfficeChartPointStyle style = OfficeChartPointStyle.Inherit(OfficeOpenXmlChartPointStyles.ReadStyle(properties, scheme),
            new OfficeChartPointStyle(outlineColor: ReadDarkColor(scheme), outlineWidth: OfficeLength.Points(1D)))!;
        return style.ShowOutline == false ? null : style;
    }

    private static OfficeChartUpDownBars? ReadUpDownBars(OfficeXmlNode group, OfficeXmlNode scheme) {
        OfficeXmlNode bars = group.Child(NsC, "upDownBars");
        if (bars.IsNone) return null;
        if (HasStyledUpDownBars(group))
            OfficeOpenXmlChartFidelityScope.Record("Up and down bars without a stored fill are drawn in the colours of the default chart style.");
        int gap = bars.Child(NsC, "gapWidth").UShortVal() is ushort value ? Math.Min((int)value, 500) : 150;
        OfficeColor dark = ReadDarkColor(scheme);
        return new OfficeChartUpDownBars(gap,
            ReadBars(bars.Child(NsC, "upBars"), OfficeColor.FromRgb(0xF9, 0xF9, 0xF9)),
            ReadBars(bars.Child(NsC, "downBars"), OfficeColor.FromRgb(0x3F, 0x3F, 0x3F)));

        OfficeChartPointStyle ReadBars(OfficeXmlNode side, OfficeColor automatic) {
            // A chart may show only one of the two kinds.
            if (side.IsNone) return new OfficeChartPointStyle(noFill: true, showOutline: false);
            OfficeXmlNode properties = side.Child(NsC, "spPr");
            if (!OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme))
                OfficeOpenXmlChartFidelityScope.Record("Up and down bars are drawn without the fill, line or effect that cannot be reproduced.");
            // Only bars without any stored formatting get the automatic outline.
            return OfficeChartPointStyle.Inherit(OfficeOpenXmlChartPointStyles.ReadStyle(properties, scheme),
                new OfficeChartPointStyle(automatic, outlineColor: properties.IsNone ? dark : null, outlineWidth: OfficeLength.Points(1D)))!;
        }
    }

    private static OfficeChartSecondPlot ReadSecondPlot(OfficeXmlNode group, OfficeXmlNode scheme) {
        OfficeChartSecondPlotSplit split = group.ChildVal(NsC, "splitType") switch {
            "pos" => OfficeChartSecondPlotSplit.Position,
            "percent" => OfficeChartSecondPlotSplit.Percent,
            "val" => OfficeChartSecondPlotSplit.Value,
            "cust" => OfficeChartSecondPlotSplit.Custom,
            _ => OfficeChartSecondPlotSplit.Automatic
        };
        double? position = group.Child(NsC, "splitPos").DoubleVal();
        if (!position.HasValue && split is not (OfficeChartSecondPlotSplit.Automatic or OfficeChartSecondPlotSplit.Custom))
            split = OfficeChartSecondPlotSplit.Automatic;
        var custom = new List<int>();
        foreach (OfficeXmlNode point in group.Child(NsC, "custSplit").Children(NsC, "secondPiePt"))
            if (point.UIntVal() is uint index && index <= int.MaxValue) custom.Add((int)index);
        int gap = group.Child(NsC, "gapWidth").UShortVal() is ushort gapWidth ? Math.Min((int)gapWidth, 500) : 150;
        int size = group.Child(NsC, "secondPieSize").UShortVal() is ushort pieSize ? Math.Max(5, Math.Min((int)pieSize, 200)) : 75;
        OfficeXmlNode lines = group.Child(NsC, "serLines");
        OfficeChartPointStyle? connector = ReadLines(lines, scheme);
        return new OfficeChartSecondPlot(group.ChildVal(NsC, "ofPieType") == "bar", split, position ?? 0D, custom, gap, size,
            connector != null, connector, ReadCombinedSlice(group, scheme));
    }

    // Office stores the slice that stands for the second plot as the point after the last category.
    private static OfficeChartPointStyle? ReadCombinedSlice(OfficeXmlNode group, OfficeXmlNode scheme) {
        OfficeXmlNode series = group.Child(NsC, "ser");
        uint? count = series.Child(NsC, "val").ContentDescendants(NsC, "ptCount").FirstOrDefault().UIntVal();
        foreach (OfficeXmlNode point in series.Children(NsC, "dPt"))
            if (count.HasValue && point.Child(NsC, "idx").UIntVal() == count)
                return OfficeOpenXmlChartPointStyles.ReadStyle(point.Child(NsC, "spPr"), scheme);
        return null;
    }

    /// <summary>Whether evenly spaced categories look the same as the points of a date axis.</summary>
    internal static bool LooksEvenlySpaced(OfficeXmlNode axis) {
        OfficeXmlNode scaling = axis.Child(NsC, "scaling");
        return !scaling.Child(NsC, "min").Exists && !scaling.Child(NsC, "max").Exists && HasEvenDates(axis);
    }

    // A date axis has one slot per day, month or year and places points in the slot of their date. That looks the same
    // as evenly spaced categories when the slots rise by a constant step.
    internal static bool HasEvenDates(OfficeXmlNode axis) {
        uint? id = axis.Child(NsC, "axId").UIntVal();
        foreach (OfficeXmlNode group in axis.Parent.Children()) {
            if (!group.LocalName.EndsWith("Chart", StringComparison.Ordinal) ||
                !group.Children(NsC, "axId").ToList().Any(reference => reference.UIntVal() == id)) continue;
            foreach (OfficeXmlNode series in group.Children())
                if (series.LocalName == "ser" && !HasEvenDates(axis, series)) return false;
        }
        return true;
    }

    private static bool HasEvenDates(OfficeXmlNode axis, OfficeXmlNode series) {
        var days = new List<double>();
        foreach (OfficeXmlNode point in series.Child(NsC, "cat").ContentDescendants(NsC, "pt").OrderBy(point => point.UIntAttr("idx") ?? 0U)) {
            if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(point.ChildText(NsC, "v"), NumberStyles.Float, CultureInfo.InvariantCulture, out double day) ||
                day < 0D || day > 2958465D) return true;
            days.Add(Math.Floor(day));
        }
        string unit = ReadBaseUnit(axis, days);
        return days.Count < 3 || IsEven(days.ConvertAll(day => ToSlot(day, unit)));
    }

    // Without a stored unit the smallest distance between two dates decides.
    private static string ReadBaseUnit(OfficeXmlNode axis, List<double> days) {
        if (axis.ChildVal(NsC, "baseTimeUnit") is "days" or "months" or "years") return axis.ChildVal(NsC, "baseTimeUnit")!;
        double least = double.PositiveInfinity;
        for (int index = 1; index < days.Count; index++) least = Math.Min(least, Math.Abs(days[index] - days[index - 1]));
        return least < 28D ? "days" : least < 365D ? "months" : "years";
    }

    private static double ToSlot(double day, string unit) {
        if (unit == "days") return day;
        DateTime date = DateTime.FromOADate(day);
        return unit == "years" ? date.Year : date.Year * 12D + date.Month;
    }

    private static bool IsEven(List<double> positions) {
        double step = positions[1] - positions[0];
        for (int index = 1; index < positions.Count; index++)
            if (positions[index] - positions[index - 1] is double current && (current <= 0D || Math.Abs(current - step) > 1E-6)) return false;
        return true;
    }
}
