using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal;

/// <summary>Reads the view, walls and solids of 3-D charts and the bands of surface charts.</summary>
internal static class OfficeOpenXmlChartThreeD {
    // A value axis has far fewer steps than this.
    private const int MaximumBandColors = 40;

    /// <summary>Whether a chart group is drawn with depth.</summary>
    internal static bool IsThreeD(OfficeXmlNode group) => group.NamespaceId == NsC &&
        group.LocalName is "bar3DChart" or "line3DChart" or "area3DChart" or "pie3DChart" or "surfaceChart" or "surface3DChart";

    /// <summary>The axes that a chart group is drawn along. The axis along the depth is not among them, nor is an unused third reference.</summary>
    internal static OfficeXmlNode[] ReadPlaneAxes(OfficeXmlNode group, OfficeOpenXmlChartAxisGroups.Groups groups) {
        OfficeXmlNode[] axes = group.Children(NsC, "axId").ToList().Select(reference => groups.Resolve(reference.UIntVal())).ToArray();
        return IsThreeD(group) && axes.Length == 3 ? axes.Where((axis, index) => index < 2 || !axis.IsNone && !axis.IsChart("serAx")).ToArray() : axes;
    }

    /// <summary>The view of a plot whose only chart group is a 3-D one; null for flat charts and combinations.</summary>
    internal static OfficeChartThreeD? Read(OfficeXmlNode plot, OfficeXmlNode scheme) {
        OfficeXmlNode group = GetOnlyGroup(plot);
        if (group.IsNone || !IsThreeD(group)) return null;
        OfficeXmlNode chart = plot.Parent, view = chart.Child(NsC, "view3D");
        bool pie = group.IsChart("pie3DChart"), surface = group.IsChart("surfaceChart") || group.IsChart("surface3DChart");
        bool? rightAngles = view.Child(NsC, "rAngAx") is { IsNone: false } right ? right.BoolVal() != false : null;
        string? grouping = group.ChildVal(NsC, "grouping");
        // PowerPoint turns a chart without a view, and leaves one with a view that has no angles facing the reader.
        return new OfficeChartThreeD {
            Elevation = Limit(view.Child(NsC, "rotX").DoubleVal() ?? (view.IsNone ? 15D : 0D), -90D, 90D),
            Rotation = Limit(view.Child(NsC, "rotY").DoubleVal() ?? (view.IsNone && !pie ? 20D : 0D), 0D, 360D),
            Perspective = Limit(view.Child(NsC, "perspective").DoubleVal() ?? (pie && view.IsNone ? 0D : 30D), 0D, 240D),
            // A view has right angles unless it says otherwise; a pie never has them.
            RightAngles = !pie && (rightAngles ?? view.Exists),
            HeightPercent = view.Child(NsC, "hPercent") is { IsNone: false } height ? Limit(height.DoubleVal() ?? 100D, 5D, 500D) : null,
            DepthPercent = Limit(view.Child(NsC, "depthPercent").DoubleVal() ?? 100D, 20D, 2000D),
            GapDepthPercent = Limit(group.Child(NsC, "gapDepth").DoubleVal() ?? 150D, 0D, 500D),
            SeriesAlongDepth = surface || !pie && grouping is not "clustered" and not "stacked" and not "percentStacked" &&
                (grouping == "standard" || !group.IsChart("bar3DChart")),
            SeriesAxis = ReadSeriesAxis(plot, group, scheme),
            BackWall = ReadWall(chart.Child(NsC, "backWall"), scheme),
            SideWall = ReadWall(chart.Child(NsC, "sideWall"), scheme),
            Floor = ReadWall(chart.Child(NsC, "floor"), scheme),
            BackWallThickness = ReadThickness(chart.Child(NsC, "backWall")),
            SideWallThickness = ReadThickness(chart.Child(NsC, "sideWall")),
            FloorThickness = ReadThickness(chart.Child(NsC, "floor")),
            Surface = surface ? ReadSurface(group, scheme) : null
        };
    }

    /// <summary>The solid of the bars of a series: its own, or that of its group.</summary>
    internal static OfficeChartSolid ReadSolid(OfficeXmlNode series) => (series.ChildVal(NsC, "shape") ?? series.Parent.ChildVal(NsC, "shape")) switch {
        "cylinder" => OfficeChartSolid.Cylinder,
        "cone" => OfficeChartSolid.Cone,
        "coneToMax" => OfficeChartSolid.ConeToMaximum,
        "pyramid" => OfficeChartSolid.Pyramid,
        "pyramidToMax" => OfficeChartSolid.PyramidToMaximum,
        _ => OfficeChartSolid.Box
    };

    private static OfficeXmlNode GetOnlyGroup(OfficeXmlNode plot) {
        OfficeXmlNode only = default;
        foreach (OfficeXmlNode element in plot.Children()) {
            if (!element.LocalName.EndsWith("Chart", StringComparison.Ordinal)) continue;
            if (!only.IsNone) return default;
            only = element;
        }
        return only;
    }

    private static double Limit(double value, double least, double most) =>
        double.IsNaN(value) ? least : Math.Max(least, Math.Min(most, value));

    private static OfficeChartPointStyle? ReadWall(OfficeXmlNode wall, OfficeXmlNode scheme) {
        if (wall.IsNone) return null;
        OfficeXmlNode properties = wall.Child(NsC, "spPr");
        if (properties.Exists && !OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme, true))
            OfficeOpenXmlChartFidelityScope.Record("Chart walls and floors are drawn without the formatting that cannot be reproduced.");
        return OfficeOpenXmlChartPointStyles.ReadStyle(properties, scheme);
    }

    // Files store the thickness in percent, with or without the sign.
    private static double ReadThickness(OfficeXmlNode wall) =>
        double.TryParse(wall.Child(NsC, "thickness").Val()?.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) ? Limit(percent, 0D, 1000D) / 100D : 0D;

    private static OfficeChartSeriesAxis? ReadSeriesAxis(OfficeXmlNode plot, OfficeXmlNode group, OfficeXmlNode scheme) {
        foreach (OfficeXmlNode id in group.Children(NsC, "axId")) {
            foreach (OfficeXmlNode axis in plot.Children(NsC, "serAx")) {
                if (id.UIntVal() is not uint value || axis.Child(NsC, "axId").UIntVal() != value) continue;
                bool reversed = axis.Child(NsC, "scaling").ChildVal(NsC, "orientation") == "maxMin";
                if (axis.Child(NsC, "delete") is { IsNone: false } delete && delete.BoolVal() != false)
                    return new OfficeChartSeriesAxis(false, new OfficeChartPointStyle(showOutline: false), null, reversed);
                OfficeXmlNode gridLines = axis.Child(NsC, "majorGridlines");
                return new OfficeChartSeriesAxis(axis.ChildVal(NsC, "tickLblPos") != "none",
                    OfficeOpenXmlChartPointStyles.ReadStyle(axis.Child(NsC, "spPr"), scheme),
                    gridLines.IsNone ? null : OfficeChartPointStyle.Inherit(OfficeOpenXmlChartPointStyles.ReadStyle(gridLines.Child(NsC, "spPr"), scheme),
                        new OfficeChartPointStyle(outlineColor: OfficeOpenXmlChartPlotDetails.ReadDarkColor(scheme), outlineWidth: OfficeLength.Points(0.75D))),
                    reversed) {
                    Title = ReadAxisTitle(axis) is { } title && !string.IsNullOrWhiteSpace(title) ? title : null,
                    TitleUpright = axis.Child(NsC, "title").ContentDescendants(NsA, "bodyPr").Any(body => body.Attribute("rot") == "-5400000")
                };
            }
        }
        return null;
    }

    /// <summary>The title that is stored with an axis.</summary>
    internal static string? ReadAxisTitle(OfficeXmlNode axis) {
        var text = axis.Child(NsC, "title").Child(NsC, "tx");
        OfficeXmlNode rich = text.Child(NsC, "rich");
        if (!rich.IsNone) return string.Join("\n", rich.Children(NsA, "p").ToList().Select(paragraph =>
            string.Concat(paragraph.Children().ToList().Select(run => run.IsDrawing("br") ? "\n" : run.InnerText))));
        OfficeXmlNode cache = text.Child(NsC, "strRef").Child(NsC, "strCache");
        return cache.IsNone ? null : cache.InnerText;
    }

    private static OfficeChartSurface ReadSurface(OfficeXmlNode group, OfficeXmlNode scheme) {
        // The colours of the bands depend on their number, which only the drawn axis tells.
        OfficeXmlNode chartSpace = group.Ancestor(NsC, "chartSpace");
        var colors = new List<IReadOnlyList<OfficeColor>>();
        for (int count = 1; count <= MaximumBandColors; count++) {
            if (OfficeOpenXmlChartAutomaticColors.ResolvePoints(chartSpace, count, scheme) is not { } resolved) break;
            colors.Add(resolved);
        }
        Dictionary<int, OfficeChartPointStyle>? bands = null;
        foreach (OfficeXmlNode band in group.Child(NsC, "bandFmts").Children(NsC, "bandFmt")) {
            if (band.Child(NsC, "idx").UIntVal() is not uint index || index >= 1000U) continue;
            OfficeXmlNode properties = band.Child(NsC, "spPr");
            if (properties.Exists && !OfficeOpenXmlChartPointStyles.IsSupported(properties, scheme, true))
                OfficeOpenXmlChartFidelityScope.Record("Surface bands are drawn without the formatting that cannot be reproduced.");
            if (OfficeOpenXmlChartPointStyles.ReadStyle(properties, scheme) is { } style) (bands ??= new Dictionary<int, OfficeChartPointStyle>())[(int)index] = style;
        }
        OfficeXmlNode wireframe = group.Child(NsC, "wireframe");
        int[] hidden = OfficeOpenXmlChartLegendEntries.ReadHiddenPoints(chartSpace.Child(NsC, "chart"));
        return new OfficeChartSurface(wireframe.Exists && wireframe.BoolVal() != false, colors, bands, hidden);
    }
}
