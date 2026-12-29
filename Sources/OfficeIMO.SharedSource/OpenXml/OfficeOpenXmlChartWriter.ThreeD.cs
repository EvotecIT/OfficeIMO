using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;

namespace OfficeIMO.OpenXml.Internal {
    // 3-D column, bar, line, area and pie charts share the series markup of their flat families.
    internal static partial class OfficeOpenXmlChartWriter {
        private static bool Is3DKind(OfficeChartType kind) => FlatKind(kind) != kind;

        /// <summary>The two-dimensional family with the same data, grouping and series markup as a 3-D kind.</summary>
        private static OfficeChartType FlatKind(OfficeChartType kind) => kind switch {
            OfficeChartType.Column3DClustered => OfficeChartType.ColumnClustered,
            OfficeChartType.Column3DStacked => OfficeChartType.ColumnStacked,
            OfficeChartType.Column3DStacked100 => OfficeChartType.ColumnStacked100,
            OfficeChartType.Bar3DClustered => OfficeChartType.BarClustered,
            OfficeChartType.Bar3DStacked => OfficeChartType.BarStacked,
            OfficeChartType.Bar3DStacked100 => OfficeChartType.BarStacked100,
            OfficeChartType.Line3D => OfficeChartType.Line,
            OfficeChartType.Area3D => OfficeChartType.Area,
            OfficeChartType.Area3DStacked => OfficeChartType.AreaStacked,
            OfficeChartType.Area3DStacked100 => OfficeChartType.AreaStacked100,
            OfficeChartType.Pie3D => OfficeChartType.Pie,
            _ => kind
        };

        // One sequence covers the four 3-D groups: each uses a subset of these children in this order.
        private static readonly OfficeXmlChildOrder ThreeDLayerOrder = CreateThreeDLayerOrder(
            "barDir", "grouping", "varyColors", "ser", "dLbls", "dropLines", "gapWidth", "gapDepth", "shape", "axId", "extLst");

        private static OfficeXmlChildOrder CreateThreeDLayerOrder(params string[] names) =>
            new(names.Select(_ => NsC).ToArray(), names);

        // Rewrites the single flat layer of a new plot area as its 3-D counterpart.
        private static void Convert3DLayer(OfficeXmlNode plotArea) {
            OfficeXmlNode flat = GetSharedNativeChartLayers(plotArea).First();
            OfficeXmlNode layer = plotArea.CreateElement(NsC, flat.LocalName switch {
                "barChart" => "bar3DChart",
                "lineChart" => "line3DChart",
                "areaChart" => "area3DChart",
                _ => "pie3DChart"
            });
            List<OfficeXmlNode> axisIds = flat.Children(NsC, "axId").ToList();
            foreach (OfficeXmlNode child in flat.Children().ToList()) {
                // Overlap and the first slice angle exist only in the flat groups.
                if (child.Is(NsC, "overlap") || child.Is(NsC, "firstSliceAng") || child.Is(NsC, "axId")) continue;
                layer.Append(child.Clone());
            }
            if (axisIds.Count > 0) {
                layer.AppendVal(NsC, "gapDepth", "150");
                if (layer.LocalName == "bar3DChart") layer.AppendVal(NsC, "shape", "box");
                foreach (OfficeXmlNode axisId in axisIds) layer.Append(axisId.Clone());
            }
            if (layer.LocalName == "line3DChart") {
                // A 3-D line chart places its series along a third axis.
                uint seriesAxisId = GetNextAxisId();
                layer.AppendVal(NsC, "axId", Text(seriesAxisId));
                plotArea.Append(CreateSharedSeriesAxis(plotArea, seriesAxisId, axisIds[1].UIntVal()!.Value));
            }
            flat.ReplaceWith(layer);
        }

        // New 3-D column, bar and area groups have no series axis, but one from Office can. The matching new group gets an
        // axis to pair with it, so the update keeps the original axis, its title and what it crosses.
        private static void CarrySharedSeriesAxes(OfficeXmlNode source, OfficeXmlNode replacement) {
            OfficeOpenXmlChartAxisGroups.Groups sourceGroups = OfficeOpenXmlChartAxisGroups.Create(source);
            OfficeOpenXmlChartAxisGroups.Groups replacementGroups = OfficeOpenXmlChartAxisGroups.Create(replacement);
            foreach (OfficeXmlNode generated in SharedChartLayers(replacement)) {
                if (!generated.LocalName.EndsWith("3DChart", StringComparison.Ordinal)) continue;
                OfficeXmlNode match = SharedChartLayers(source).FirstOrDefault(layer =>
                    AreCompatibleSharedChartLayers(layer, generated, sourceGroups, replacementGroups));
                OfficeXmlNode sourceAxis = match.IsNone ? default : ReferencedAxis(match, sourceGroups, "serAx");
                if (sourceAxis.IsNone) continue;
                bool crossesCategories = IsSharedCategoryAxis(sourceGroups.Resolve(sourceAxis.Child(NsC, "crossAx").UIntVal()));
                OfficeXmlNode crossing = crossesCategories
                    ? ReferencedAxis(generated, replacementGroups, "catAx") : ReferencedAxis(generated, replacementGroups, "valAx");
                uint crossingId = crossing.Child(NsC, "axId").UIntVal()!.Value;
                OfficeXmlNode axis = ReferencedAxis(generated, replacementGroups, "serAx");
                if (axis.IsNone) {
                    uint axisId = GetNextAxisId();
                    OfficeXmlNode reference = generated.CreateElement(NsC, "axId");
                    reference.SetAttribute("val", Text(axisId));
                    generated.Children(NsC, "axId").Last().InsertAfterSelf(reference);
                    replacement.Append(CreateSharedSeriesAxis(replacement, axisId, crossingId));
                } else {
                    axis.Child(NsC, "crossAx").SetAttribute("val", Text(crossingId));
                }
            }
        }

        private static OfficeXmlNode ReferencedAxis(OfficeXmlNode layer, OfficeOpenXmlChartAxisGroups.Groups groups, string name) =>
            layer.Children(NsC, "axId").ToList().Select(id => groups.Resolve(id.UIntVal())).FirstOrDefault(axis => axis.Is(NsC, name));

        // Office needs a 3-D view to draw the 3-D groups, and a contour is a surface seen from straight above. An existing
        // view keeps its rotation.
        private static void EnsureSharedView3D(OfficeXmlNode chart, OfficeChartType kind, bool previousContour = false) {
            bool contour = IsContourKind(kind);
            if (contour != previousContour) ShowSharedValueAxisLabels(chart, show: !contour);
            OfficeXmlNode existing = chart.Child(NsC, "view3D");
            // A chart changed from a contour to another kind drops the top-down view; any other view, and a top-down view
            // another kind was given, is kept.
            if (previousContour && !contour && existing.Exists && IsContourView(existing)) {
                existing.Remove();
                existing = default;
            }
            if (!Is3DKind(kind) && !contour || existing.Exists) return;
            bool pie = kind == OfficeChartType.Pie3D;
            OfficeXmlNode view = chart.CreateElement(NsC, "view3D");
            view.AppendVal(NsC, "rotX", contour ? "90" : pie ? "30" : "15");
            view.AppendVal(NsC, "rotY", pie || contour ? "0" : "20");
            view.AppendVal(NsC, "rAngAx", Text(!pie && !contour && kind != OfficeChartType.Line3D));
            if (contour) view.AppendVal(NsC, "perspective", "0");
            // The schema puts the view before any floor or walls another producer wrote.
            OfficeXmlNode before = chart.Child(NsC, "floor");
            if (before.IsNone) before = chart.Child(NsC, "sideWall");
            if (before.IsNone) before = chart.Child(NsC, "backWall");
            if (before.IsNone) before = chart.Child(NsC, "plotArea");
            chart.InsertBefore(view, before);
        }

        // Seen from above, every number of the value axis stands on the same spot. The legend names the values.
        private static void ShowSharedValueAxisLabels(OfficeXmlNode chart, bool show) {
            foreach (OfficeXmlNode axis in chart.Child(NsC, "plotArea").Children(NsC, "valAx")) {
                OfficeXmlNode position = axis.Child(NsC, "tickLblPos");
                if (!position.IsNone) position.SetAttribute("val", show ? "nextTo" : "none");
            }
        }

        private static bool IsContourView(OfficeXmlNode view) =>
            view.Child(NsC, "rotX").Attribute("val") == "90" && view.Child(NsC, "rotY").Attribute("val") is null or "0"
            && view.Child(NsC, "perspective").Attribute("val") == "0";

        private static OfficeChartType SharedPlotKind(OfficeChartData data, OfficeChartType defaultKind) =>
            data.Series.FirstOrDefault()?.ChartType ?? defaultKind;
    }
}
