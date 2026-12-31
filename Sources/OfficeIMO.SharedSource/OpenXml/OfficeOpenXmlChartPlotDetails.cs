using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads the line, marker and plot decorations that every native chart adapter draws the same way.</summary>
internal static class OfficeOpenXmlChartPlotDetails {
    /// <summary>Reads curves and marker paint of one line, scatter or radar series; null when it has neither.</summary>
    internal static OfficeSeriesLineDetails? ReadLineDetails(OfficeXmlNode series, OfficeOpenXmlChartSourceFormats.CellReader? cells = null, OfficeXmlNode scheme = default) {
        OfficeXmlNode group = series.Parent;
        OfficeXmlNode values = series.Child(NsC, "val");
        OfficeChartSourceFormats? valueFormats = DropGeneral(OfficeOpenXmlChartSourceFormats.ReadValues(values.IsNone ? series.Child(NsC, "yVal") : values, cells));
        OfficeChartSourceFormats? xFormats = DropGeneral(OfficeOpenXmlChartSourceFormats.Read(series.Child(NsC, "xVal"), cells));
        OfficeChartSourceFormats? sizeFormats = DropGeneral(OfficeOpenXmlChartSourceFormats.Read(series.Child(NsC, "bubbleSize"), cells));
        bool formatted = valueFormats != null || xFormats != null || sizeFormats != null;
        OfficeChartSolid solid = group.IsChart("bar3DChart") ? OfficeOpenXmlChartThreeD.ReadSolid(series) : OfficeChartSolid.Box;
        OfficeChartPointStyle? ribbon = group.IsChart("line3DChart") ? OfficeOpenXmlChartPointStyles.ReadStyle(series.Child(NsC, "spPr"), scheme) : null;
        if (!(group.IsChart("lineChart") || group.IsChart("stockChart") || group.IsChart("scatterChart") || group.IsChart("radarChart")))
            return !formatted && solid == OfficeChartSolid.Box && ribbon == null ? null
                : new OfficeSeriesLineDetails(false, false, false) { ValueFormats = valueFormats, XFormats = xFormats, SizeFormats = sizeFormats, Solid = solid, Ribbon = ribbon };
        OfficeXmlNode markers = series.Child(NsC, "marker").Child(NsC, "spPr");
        var details = new OfficeSeriesLineDetails(IsSmoothed(series), markers.Child(NsA, "noFill").Exists,
            markers.Child(NsA, "ln").Child(NsA, "noFill").Exists,
            group.ChildVal(NsC, "radarStyle") != "filled" && series.Child(NsC, "spPr").Child(NsA, "ln").IsNone
                ? OfficeOpenXmlChartAutomaticColors.ResolveLineWidth(ReadChartStyle(group)) : null) { ValueFormats = valueFormats, XFormats = xFormats, LineGroup = ReadLineGroup(group),
                    AutomaticMarker = series.Child(NsC, "marker").ChildVal(NsC, "symbol") is null or "auto",
                    MarkerEffects = OfficeOpenXmlChartPointStyles.ReadEffects(series, markers, scheme, marker: true),
                    MarkerFill = OfficeOpenXmlChartPointStyles.ReadStyle(markers, scheme) is { HasDrawnFill: true } fill ? fill.FillOnly(null) : null };
        return details.Smooth || details.UnfilledMarkers || details.HideMarkerOutlines || details.AutomaticWidth.HasValue || formatted || details.LineGroup != null || details.MarkerEffects != null || details.MarkerFill != null
            ? details : null;

        // General cells need no entry.
        static OfficeChartSourceFormats? DropGeneral(OfficeChartSourceFormats? formats) => formats?.Distinct().Any() == true ? formats : null;
    }

    private static bool IsLineGroup(OfficeXmlNode group) => group.IsChart("lineChart") || group.IsChart("stockChart");

    /// <summary>The position of a line chart group among those of the plot; null when it is the only one.</summary>
    private static int? ReadLineGroup(OfficeXmlNode group) {
        if (!IsLineGroup(group)) return null;
        List<OfficeXmlNode> groups = group.Parent.Children().ToList().Where(IsLineGroup).ToList();
        return groups.Count > 1 ? groups.IndexOf(group) : null;
    }

    /// <summary>Whether the line of a series is drawn as a curve, as Office does unless <c>c:smooth</c> turns it off. The
    /// scatter style has no part in it.</summary>
    internal static bool IsSmoothed(OfficeXmlNode series) {
        OfficeXmlNode group = series.Parent;
        if (!(group.IsChart("scatterChart") || group.IsChart("lineChart") || group.IsChart("stockChart")) ||
            series.Child(NsC, "spPr").Child(NsA, "ln").Child(NsA, "noFill").Exists) return false;
        OfficeXmlNode smoothing = series.Child(NsC, "smooth");
        if (smoothing.IsNone) smoothing = group.Child(NsC, "smooth");
        return smoothing.IsNone ? !group.IsChart("stockChart") : smoothing.BoolVal() != false;
    }

    // The chart group's plot area, chart and chart space.
    private static int ReadChartStyle(OfficeXmlNode group) => OfficeOpenXmlChartAutomaticColors.ReadStyle(group.Parent.Parent.Parent);

    /// <summary>
    /// Applies the colour Office stores for inverted negative bars, or the white bar with a dark outline it draws without
    /// one. Bars are inverted unless <c>c:invertIfNegative</c> turns it off, and a stored data point answers for itself, not
    /// its series. On a logarithmic axis every bar whose value is below the crossing counts as
    /// negative, also in a stack that ends above it.
    /// An inverted pattern swaps its colors, a gradient runs the other way, and a picture stays as it is. The offsets are the stored
    /// positions of the values when hidden cells are left out.
    /// </summary>
    internal static IReadOnlyList<OfficeChartPointStyle?>? ApplyNegativeFill(OfficeXmlNode series, IReadOnlyList<double> values,
        IReadOnlyList<OfficeChartPointStyle?>? styles, OfficeXmlNode scheme, string seriesName, IReadOnlyList<int>? offsets = null) {
        // Bars without a fill stay transparent.
        if (!series.Parent.IsChart("barChart") || series.Child(NsC, "spPr").Child(NsA, "noFill").Exists) return styles;
        double crossing = ReadBarCrossing(series.Parent);
        if (!values.Any(value => value < crossing)) return styles;
        bool all = InvertsNegativeValues(series);
        Dictionary<uint, bool>? own = null;
        foreach (OfficeXmlNode point in OfficeOpenXmlChartPointStyles.GetBoundedPoints(series))
            if (point.Child(NsC, "idx").UIntVal() is uint position)
                (own ??= new Dictionary<uint, bool>())[position] = InvertsNegativeValues(point) && !point.Child(NsC, "spPr").Child(NsA, "noFill").Exists;
        if (!all && own?.ContainsValue(true) != true) return styles;
        OfficeColor? stored = ReadNegativeFill(series, scheme);
        OfficeChartPointStyle? drawn = stored == null && !HasSolidOrAutomaticFill(series) ? OfficeOpenXmlChartPointStyles.ReadSeriesStyle(series, scheme) : null;
        if (stored == null && !HasSolidOrAutomaticFill(series) && drawn?.HasDrawnFill != true) {
            OfficeOpenXmlChartFidelityScope.Record("The negative bars of series '" + seriesName + "' are drawn in the series colour instead of inverted.");
            return styles;
        }
        OfficeChartPointStyle?[] result = styles?.ToArray() ?? new OfficeChartPointStyle?[values.Count];
        OfficeChartPointStyle inverted = stored.HasValue || series.Child(NsC, "spPr").Child(NsA, "ln").Exists
            ? new OfficeChartPointStyle(stored ?? OfficeColor.White)
            : new OfficeChartPointStyle(OfficeColor.White, outlineColor: ReadDarkColor(scheme), outlineWidth: OfficeLength.Points(0.75D));
        for (int index = 0; index < values.Count; index++) {
            int source = offsets != null && index < offsets.Count ? offsets[index] : index;
            if (values[index] < crossing && (own != null && own.TryGetValue((uint)source, out bool inverts) ? inverts : all))
                result[index] = Invert(result[index]);
        }
        return result;

        // The fill of an inverted bar replaces that of its point, which keeps its outline.
        OfficeChartPointStyle Invert(OfficeChartPointStyle? point) =>
            stored == null && point?.HasDrawnFill == true ? point.InvertFill() :
            drawn != null && point?.FillColor == null ? OfficeChartPointStyle.Inherit(point, drawn.InvertFill())! :
            point == null ? inverted : new OfficeChartPointStyle(inverted.FillColor, outlineColor: point.OutlineColor ?? inverted.OutlineColor,
                outlineWidth: point.OutlineWidth ?? inverted.OutlineWidth, showOutline: point.ShowOutline, outlineJoin: point.OutlineJoin);
    }

    // The value the bars of a group start from: 0, or the crossing of a logarithmic axis.
    private static double ReadBarCrossing(OfficeXmlNode group) {
        if (group.ChildVal(NsC, "grouping") == "percentStacked") return 0D;
        List<OfficeXmlNode> axes = group.Children(NsC, "axId").ToList().Select(reference => group.Parent.Children().ToList()
            .FirstOrDefault(axis => axis.LocalName.EndsWith("Ax", StringComparison.Ordinal) && axis.Child(NsC, "axId").UIntVal() == reference.UIntVal())).ToList();
        if (OfficeOpenXmlChartPlotSemantics.ReadLogBase(axes.FirstOrDefault(axis => axis.IsChart("valAx"))) == null) return 0D;
        OfficeXmlNode categories = axes.FirstOrDefault(axis => !axis.IsNone && !axis.IsChart("valAx"));
        return categories.Child(NsC, "crossesAt").DoubleVal() ?? categories.ChildVal(NsC, "crosses") switch {
            "max" => double.PositiveInfinity,
            "min" => 0D,
            _ => 1D
        };
    }

    /// <summary>The outline that the chart style gives to the columns, bars, slices or areas of a series without a stored
    /// one; null when it has none.</summary>
    internal static OfficeChartPointStyle? ReadAutomaticOutline(OfficeXmlNode series, OfficeXmlNode scheme, OfficeColor? own) {
        OfficeXmlNode group = series.Parent;
        if (!(group.IsChart("barChart") || group.IsChart("areaChart") || group.IsChart("pieChart") || group.IsChart("ofPieChart") ||
            group.IsChart("doughnutChart")) || series.Child(NsC, "spPr").Child(NsA, "ln").Exists) return null;
        return OfficeOpenXmlChartAutomaticColors.ResolveOutline(ReadChartStyle(group), own, scheme) is OfficeColor color
            ? new OfficeChartPointStyle(outlineColor: color, outlineWidth: OfficeLength.Points(OfficeOpenXmlChartAutomaticFrame.LineWidth)) : null;
    }

    /// <summary>Gives slices the outline of the chart style, which takes the colour of each slice in one style.</summary>
    internal static IReadOnlyList<OfficeChartPointStyle?>? ApplySliceOutlines(OfficeXmlNode series, int count,
        IReadOnlyList<OfficeChartPointStyle?>? styles, OfficeXmlNode scheme, bool useSpreadsheetDefaultTheme = false) {
        OfficeXmlNode group = series.Parent;
        if (!(group.IsChart("pieChart") || group.IsChart("ofPieChart") || group.IsChart("doughnutChart"))) return styles;
        OfficeXmlNode chartSpace = series.Ancestor(NsC, "chartSpace");
        if (OfficeOpenXmlChartAutomaticColors.ReadStyle(chartSpace) != OfficeOpenXmlChartAutomaticColors.OwnOutlineStyle) return styles;
        OfficeColor[]? colors = OfficeOpenXmlChartAutomaticColors.ResolvePoints(chartSpace, count, scheme, useSpreadsheetDefaultTheme);
        if (colors == null) return styles;
        OfficeColor? seriesFill = OfficeOpenXmlThemeColorResolver.ResolveColor(series.Child(NsC, "spPr").Child(NsA, "solidFill"), scheme);
        OfficeChartPointStyle?[] result = styles?.ToArray() ?? new OfficeChartPointStyle?[count];
        for (int index = 0; index < result.Length && index < colors.Length; index++)
            result[index] = OfficeChartPointStyle.Inherit(result[index], ReadAutomaticOutline(series, scheme, result[index]?.FillColor ?? seriesFill ?? colors[index]));
        return result;
    }

    /// <summary>Whether a series inverts its bars in a way that is not drawn.</summary>
    internal static bool HasUnsupportedInversion(OfficeXmlNode series, OfficeXmlNode scheme) =>
        series.Parent.IsChart("barChart") && series.Child(NsC, "invertIfNegative").Exists && InvertsNegativeValues(series) &&
        ReadNegativeFill(series, OfficeXmlNode.None) == null && !HasSolidOrAutomaticFill(series) &&
        OfficeOpenXmlChartPointStyles.ReadStyle(series.Child(NsC, "spPr"), scheme)?.HasDrawnFill != true;

    private static bool HasSolidOrAutomaticFill(OfficeXmlNode series) {
        OfficeXmlNode properties = series.Child(NsC, "spPr");
        return !(properties.Child(NsA, "gradFill").Exists || properties.Child(NsA, "pattFill").Exists || properties.Child(NsA, "blipFill").Exists);
    }

    /// <summary>The colour of automatic drop, series and high-low lines and outlines.</summary>
    internal static OfficeColor ReadDarkColor(OfficeXmlNode scheme) => OfficeOpenXmlThemeColorResolver.ResolveSchemeColor(scheme, "dk1") ?? OfficeColor.Black;

    /// <summary>Whether Office inverts the negative bars of a bar series or data point: without <c>c:invertIfNegative</c> it does.</summary>
    internal static bool InvertsNegativeValues(OfficeXmlNode owner) =>
        owner.Child(NsC, "invertIfNegative") is not { IsNone: false } invert || invert.BoolVal() != false;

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

    /// <summary>Whether up or down bars have formatting that is not drawn.</summary>
    internal static bool HasUnsupportedUpDownBars(OfficeXmlNode group, OfficeXmlNode scheme) =>
        new[] { "upBars", "downBars" }.Select(name => group.Child(NsC, "upDownBars").Child(NsC, name).Child(NsC, "spPr"))
            .Any(properties => properties.Exists && !OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme));

    /// <summary>Whether drop, series or connector lines have formatting that is not drawn.</summary>
    internal static bool HasUnsupportedLines(OfficeXmlNode group, OfficeXmlNode scheme) =>
        new[] { "dropLines", "serLines" }.Any(name => HasUnsupportedLineFormatting(group.Child(NsC, name).Child(NsC, "spPr"), scheme));

    internal static bool HasUnsupportedLineFormatting(OfficeXmlNode properties, OfficeXmlNode scheme) =>
        properties.Child(NsA, "ln").Child(NsA, "prstDash").Val() is string dash && dash != "solid" ||
        properties.Exists && !OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme);

    /// <summary>Adds the plot decorations of all chart groups to the layout and reports the ones that are not drawn.</summary>
    internal static OfficeChartLayout WithPlotDetails(this OfficeChartLayout layout, OfficeXmlNode plot, OfficeXmlNode scheme,
        OfficeOpenXmlChartSourceFormats.CellReader? cells = null) {
        // Labels without a number format of their own show those of their cells; beside a percentage their own belongs to that.
        if (layout.ShowDataLabels) {
            bool linked = layout.DataLabelNumberFormat == null;
            // The cells are read once for all labels.
            IEnumerable<OfficeChartLabelSettings> linkedLabels = layout.DataLabelOverrides?.Values.Where(labels => labels.NumberFormat == null) ?? Enumerable.Empty<OfficeChartLabelSettings>();
            OfficeOpenXmlChartSourceFormats.QualifyLabels(plot,
                values: layout.ShowDataLabelValues && (linked || layout.ShowDataLabelPercentages) || linkedLabels.Any(labels => labels.Shows(OfficeChartLabelField.Value)),
                categories: layout.ShowDataLabelCategoryNames || layout.DataLabelOverrides?.Values.Any(labels => labels.Shows(OfficeChartLabelField.Category)) == true,
                xValues: layout.ShowDataLabelCategoryNames && linked || linkedLabels.Any(labels => labels.Shows(OfficeChartLabelField.XValue)),
                sizes: layout.ShowDataLabelBubbleSizes && linked || linkedLabels.Any(labels => labels.Shows(OfficeChartLabelField.BubbleSize)), cells);
        }
        var primary = new OfficeChartPlotDetails { OfficeAxisSteps = true };
        OfficeChartPlotDetails? secondary = null;
        var lineGroups = new Dictionary<int, OfficeChartPlotDetails>();
        foreach (OfficeXmlNode group in plot.Children()) {
            bool decorated = group.Child(NsC, "dropLines").Exists || group.Child(NsC, "upDownBars").Exists || group.Child(NsC, "serLines").Exists;
            bool onSecondaryAxes = decorated && !group.IsChart("ofPieChart") &&
                OfficeOpenXmlChartAxisGroups.Read(plot, group) == OfficeChartAxisGroup.Secondary;
            OfficeChartPlotDetails details = onSecondaryAxes ? secondary ?? new OfficeChartPlotDetails() : primary;
            switch (group.NamespaceId == NsC ? group.LocalName : string.Empty) {
                case "lineChart":
                case "stockChart":
                    if (ReadLineGroup(group) is int lineGroup) {
                        lineGroups[lineGroup] = new OfficeChartPlotDetails {
                            LineDropLines = ReadLines(group.Child(NsC, "dropLines"), scheme),
                            UpDownBars = ReadUpDownBars(group, scheme),
                            HighLowLines = group.Child(NsC, "hiLowLines").Exists
                        };
                        break;
                    }
                    details = details with {
                        LineDropLines = ReadLines(group.Child(NsC, "dropLines"), scheme) ?? details.LineDropLines,
                        UpDownBars = ReadUpDownBars(group, scheme) ?? details.UpDownBars
                    };
                    break;
                case "line3DChart":
                    details = details with { LineDropLines = ReadLines(group.Child(NsC, "dropLines"), scheme) ?? details.LineDropLines };
                    break;
                case "areaChart":
                case "area3DChart":
                    details = details with { AreaDropLines = ReadLines(group.Child(NsC, "dropLines"), scheme) ?? details.AreaDropLines };
                    break;
                case "bubbleChart":
                    // A bubble without a fill of its own takes a colour by its point, if the chart asks for that.
                    details = details with {
                        ShowNegativeBubbles = group.Child(NsC, "showNegBubbles") is { IsNone: false } negative && negative.BoolVal() != false,
                        KeepsBubbleFill = !group.Child(NsC, "ser").Child(NsC, "spPr").Child(NsA, "solidFill").IsNone
                    };
                    break;
                case "barChart":
                    details = details with { SeriesLines = ReadLines(group.Child(NsC, "serLines"), scheme) ?? details.SeriesLines };
                    break;
                case "ofPieChart":
                    details = details with { SecondPlot = ReadSecondPlot(group, scheme) };
                    break;
            }
            if (onSecondaryAxes) secondary = details; else primary = details;
        }
        return layout with { PlotDetails = OfficeOpenXmlChartCategoryDetails.WithCategories(primary, plot, scheme, cells) with {
            ThreeD = OfficeOpenXmlChartThreeD.Read(plot, scheme),
            SphericalBubbles = plot.Child(NsC, "bubbleChart") is { IsNone: false } bubbles && HasSphericalBubbles(bubbles),
            Secondary = secondary,
            Waterfall = OfficeOpenXmlChartExReader.ReadWaterfall(plot, scheme),
            Calculation = OfficeOpenXmlChartExReader.ReadCalculation(plot, scheme),
            LineGroups = lineGroups.Count > 0 ? lineGroups : null
        } };
    }

    /// <summary>Whether all bubbles of a chart are drawn as spheres.</summary>
    internal static bool HasSphericalBubbles(OfficeXmlNode bubble) =>
        bubble.Children(NsC, "ser").ToList() is { Count: > 0 } series && series.TrueForAll(item => IsSpherical(bubble, item)) && !HasMixedBubbles(bubble, 1_000_000);

    internal static bool HasMixedBubbles(OfficeXmlNode bubble, int maximumPointOverrides) {
        bool? first = null;
        foreach (OfficeXmlNode series in bubble.Children(NsC, "ser")) {
            bool spherical = IsSpherical(bubble, series);
            first ??= spherical;
            if (spherical != first || OfficeOpenXmlChartPointStyles.GetBoundedPoints(series, maximumPointOverrides)
                    .Any(point => point.Child(NsC, "bubble3D") is { IsNone: false } flag && IsEnabledFlag(flag) != first)) return true;
        }
        return false;
    }

    private static bool IsSpherical(OfficeXmlNode bubble, OfficeXmlNode series) =>
        IsEnabledFlag(series.Child(NsC, "bubble3D").IsNone ? bubble.Child(NsC, "bubble3D") : series.Child(NsC, "bubble3D"));

    // c:bubble3D: present with a val other than false.
    private static bool IsEnabledFlag(OfficeXmlNode flag) =>
        !flag.IsNone && flag.BoolVal() != false;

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
        int gap = bars.Child(NsC, "gapWidth").UShortVal() is ushort value ? Math.Min((int)value, 500) : 150;
        (OfficeColor up, OfficeColor down, OfficeColor? outline) = OfficeOpenXmlChartAutomaticColors.ResolveUpDownBars(ReadChartStyle(group), scheme);
        return new OfficeChartUpDownBars(gap, ReadBars(bars.Child(NsC, "upBars"), up), ReadBars(bars.Child(NsC, "downBars"), down));

        OfficeChartPointStyle ReadBars(OfficeXmlNode side, OfficeColor automatic) {
            // A chart may show only one of the two kinds.
            if (side.IsNone) return new OfficeChartPointStyle(noFill: true, showOutline: false);
            OfficeXmlNode properties = side.Child(NsC, "spPr");
            if (!OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme))
                OfficeOpenXmlChartFidelityScope.Record("Up and down bars are drawn without the fill, line or effect that cannot be reproduced.");
            // Only bars without any stored formatting get the automatic outline.
            return OfficeChartPointStyle.Inherit(OfficeOpenXmlChartPointStyles.ReadStyle(properties, scheme),
                new OfficeChartPointStyle(automatic, outlineColor: properties.IsNone ? outline : null, outlineWidth: OfficeLength.Points(1D),
                    showOutline: properties.IsNone && outline == null ? false : null))!;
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
        var seen = new HashSet<int>();
        foreach (OfficeXmlNode point in group.Child(NsC, "custSplit").Children(NsC, "secondPiePt"))
            if (point.UIntVal() is uint index && index < 100_000 && seen.Add((int)index))
                custom.Add((int)index);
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
}
