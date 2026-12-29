using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.OpenXml.Internal {
    /// <summary>
    /// Writes Office 2016 chart parts (<c>cx:chartSpace</c>) for the chart types the classic chart schema has no element
    /// for: funnel, waterfall, box and whisker, treemap, sunburst, histogram and Pareto.
    /// </summary>
    internal static class OfficeOpenXmlChartExWriter {
        internal const string Namespace = "http://schemas.microsoft.com/office/drawing/2014/chartex";
        internal const string ContentType = "application/vnd.ms-office.chartex+xml";
        internal const string RelationshipType = "http://schemas.microsoft.com/office/2014/relationships/chartEx";

        /// <summary>The namespace of the first Office release that draws the chart, which a compatibility choice requires.</summary>
        internal const string Office2016Namespace = "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex";

        /// <summary>The namespace Office added the funnel chart in.</summary>
        internal const string FunnelNamespace = "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex";

        private const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private const string RelationshipNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>Where the chart's data lives: worksheet formulas for the categories, series values and names.</summary>
        internal sealed class DataSource {
            internal DataSource(string categoriesFormula, Func<int, string> valuesFormula, Func<int, string>? nameFormula = null,
                string? externalDataRelationshipId = null) {
                CategoriesFormula = categoriesFormula;
                ValuesFormula = valuesFormula;
                NameFormula = nameFormula;
                ExternalDataRelationshipId = externalDataRelationshipId;
            }

            internal string CategoriesFormula { get; }
            internal Func<int, string> ValuesFormula { get; }
            internal Func<int, string>? NameFormula { get; }

            /// <summary>The relationship to an embedded workbook the formulas read, or null when they read the host workbook.</summary>
            internal string? ExternalDataRelationshipId { get; }
        }

        /// <summary>Whether the chart type is written as a ChartEx part.</summary>
        internal static bool IsChartExKind(OfficeChartType kind) => kind is OfficeChartType.Funnel or OfficeChartType.Waterfall or
            OfficeChartType.BoxWhisker or OfficeChartType.Treemap or OfficeChartType.Sunburst or OfficeChartType.Histogram or
            OfficeChartType.Pareto;

        /// <summary>The namespace a compatibility choice that shows the chart requires.</summary>
        internal static string RequiredNamespace(OfficeChartType kind) =>
            kind == OfficeChartType.Funnel ? FunnelNamespace : Office2016Namespace;

        internal static OfficeChartType? ParseType(IReadOnlyList<OfficeXmlNode> series) {
            string? layout = series.Count == 0 ? null : series[0].Attribute("layoutId");
            return layout switch {
                "funnel" => OfficeChartType.Funnel,
                "waterfall" => OfficeChartType.Waterfall,
                "boxWhisker" => OfficeChartType.BoxWhisker,
                "treemap" => OfficeChartType.Treemap,
                "sunburst" => OfficeChartType.Sunburst,
                "clusteredColumn" => series.Any(item => item.Attribute("layoutId") == "paretoLine")
                    ? OfficeChartType.Pareto : OfficeChartType.Histogram,
                _ => null
            };
        }

        /// <summary>The <c>layoutId</c> of the chart's data series.</summary>
        internal static string Layout(OfficeChartType kind) => kind switch {
            OfficeChartType.Funnel => "funnel",
            OfficeChartType.Waterfall => "waterfall",
            OfficeChartType.BoxWhisker => "boxWhisker",
            OfficeChartType.Treemap => "treemap",
            OfficeChartType.Sunburst => "sunburst",
            OfficeChartType.Histogram or OfficeChartType.Pareto => "clusteredColumn",
            _ => throw new ArgumentOutOfRangeException(nameof(kind), "The chart type is not a ChartEx layout.")
        };

        /// <summary>
        /// The <c>type</c> of the chart's value dimension. Treemap and sunburst read sizes; given plain values, Office
        /// opens the file and draws nothing.
        /// </summary>
        internal static string ValueDimension(OfficeChartType kind) =>
            kind is OfficeChartType.Treemap or OfficeChartType.Sunburst ? "size" : "val";

        /// <summary>
        /// Builds the chart part. Every series has one value per category. A histogram bins its values automatically and
        /// a Pareto chart sorts its categories and adds a cumulative percentage line, as Office does for these types.
        /// <paramref name="totals"/> gives the positions of a waterfall series' totals. <paramref name="seriesFill"/> gives a series' fill as RGB hex, or null to keep the chart style's colour.
        /// </summary>
        internal static string BuildChartSpace(OfficeChartType kind, IReadOnlyList<string> categories,
            IReadOnlyList<(string Name, IReadOnlyList<double> Values)> series, string? title, DataSource source,
            Func<int, string?>? seriesFill = null, Func<int, IReadOnlyList<int>?>? totals = null) {
            string layout = Layout(kind);
            XNamespace cx = Namespace;
            XNamespace r = RelationshipNamespace;

            var chartData = new XElement(cx + "chartData");
            if (!string.IsNullOrEmpty(source.ExternalDataRelationshipId)) {
                chartData.Add(new XElement(cx + "externalData",
                    new XAttribute(r + "id", source.ExternalDataRelationshipId!),
                    new XAttribute(cx + "autoUpdate", "0")));
            }

            var region = new XElement(cx + "plotAreaRegion");
            for (int index = 0; index < series.Count; index++) {
                (string name, IReadOnlyList<double> values) = series[index];
                var text = new XElement(cx + "txData");
                if (source.NameFormula != null) text.Add(new XElement(cx + "f", source.NameFormula(index)));
                text.Add(new XElement(cx + "v", name));
                int position = region.Elements().Count();
                // Only a derived series has an owner: a Pareto line names the column series it accumulates.
                // Excel and PowerPoint refuse to open a file whose data series carries ownerIdx.
                var element = new XElement(cx + "series",
                    new XAttribute("layoutId", layout),
                    new XAttribute("uniqueId", NewUniqueId()),
                    new XElement(cx + "tx", text));
                if (seriesFill?.Invoke(index) is string fill) {
                    XNamespace a = DrawingNamespace;
                    element.Add(new XElement(cx + "spPr", new XElement(a + "solidFill",
                        new XElement(a + "srgbClr", new XAttribute("val", fill)))));
                }
                // Without a line of its own a box draws its median, whiskers and average in the color of its fill.
                if (kind == OfficeChartType.BoxWhisker) {
                    XNamespace a = DrawingNamespace;
                    XElement? properties = element.Element(cx + "spPr");
                    if (properties == null) element.Add(properties = new XElement(cx + "spPr"));
                    properties.Add(new XElement(a + "ln", new XAttribute("w", "9525"), new XElement(a + "solidFill",
                        new XElement(a + "schemeClr", new XAttribute("val", "tx1"),
                            new XElement(a + "lumMod", new XAttribute("val", "75000")), new XElement(a + "lumOff", new XAttribute("val", "25000"))))));
                }
                // These two have no axes, so the categories are named on the plot, in the theme's light text color as Office
                // does for a new chart. The shared chart style's label color is too dark to read on the filled areas.
                if (kind is OfficeChartType.Treemap or OfficeChartType.Sunburst) {
                    element.Add(new XElement(cx + "dataLabels",
                        new XAttribute("pos", kind == OfficeChartType.Treemap ? "inEnd" : "ctr"),
                        LightText(cx),
                        new XElement(cx + "visibility", new XAttribute("seriesName", "0"),
                            new XAttribute("categoryName", "1"), new XAttribute("value", "0"))));
                }
                element.Add(new XElement(cx + "dataId", new XAttribute("val", Text(index))));
                XElement? layoutProperties = LayoutProperties(cx, kind, totals?.Invoke(index));
                if (layoutProperties != null) element.Add(layoutProperties);
                if (kind == OfficeChartType.Pareto) element.Add(AxisReference(cx, 1));
                region.Add(element);
                if (kind == OfficeChartType.Pareto) {
                    region.Add(new XElement(cx + "series",
                        new XAttribute("layoutId", "paretoLine"),
                        new XAttribute("ownerIdx", Text(position)),
                        new XAttribute("uniqueId", NewUniqueId()),
                        AxisReference(cx, 2)));
                }

                var data = new XElement(cx + "data", new XAttribute("id", Text(index)));
                // A histogram bins the values themselves; a category dimension would make Office count categories instead.
                if (kind != OfficeChartType.Histogram) {
                    var categoryLevel = new XElement(cx + "lvl", new XAttribute("ptCount", Text(categories.Count)));
                    for (int point = 0; point < categories.Count; point++) {
                        categoryLevel.Add(new XElement(cx + "pt", new XAttribute("idx", Text(point)), categories[point] ?? string.Empty));
                    }
                    data.Add(new XElement(cx + "strDim", new XAttribute("type", "cat"),
                        new XElement(cx + "f", source.CategoriesFormula), categoryLevel));
                }
                var valueLevel = new XElement(cx + "lvl", new XAttribute("ptCount", Text(values.Count)),
                    new XAttribute("formatCode", "General"));
                for (int point = 0; point < values.Count; point++) {
                    valueLevel.Add(new XElement(cx + "pt", new XAttribute("idx", Text(point)),
                        OfficeIMO.Core.Internal.OfficeRoundTripText.Format(values[point], CultureInfo.InvariantCulture)));
                }
                data.Add(new XElement(cx + "numDim", new XAttribute("type", ValueDimension(kind)),
                    new XElement(cx + "f", source.ValuesFormula(index)), valueLevel));
                chartData.Add(data);
            }

            var chart = new XElement(cx + "chart");
            if (!string.IsNullOrWhiteSpace(title)) {
                chart.Add(new XElement(cx + "title",
                    new XAttribute("pos", "t"),
                    new XAttribute("align", "ctr"),
                    new XAttribute("overlay", "0"),
                    new XElement(cx + "tx", new XElement(cx + "txData", new XElement(cx + "v", title!.Trim())))));
            }
            var plotArea = new XElement(cx + "plotArea", region);
            foreach (XElement axis in Axes(cx, kind)) plotArea.Add(axis);
            chart.Add(plotArea);

            var root = new XElement(cx + "chartSpace",
                new XAttribute(XNamespace.Xmlns + "cx", cx),
                new XAttribute(XNamespace.Xmlns + "a", DrawingNamespace),
                new XAttribute(XNamespace.Xmlns + "r", r),
                chartData,
                chart);
            return root.ToString(SaveOptions.DisableFormatting);
        }

        private static XElement? LayoutProperties(XNamespace cx, OfficeChartType kind, IReadOnlyList<int>? totals) => kind switch {
            OfficeChartType.Waterfall when totals is { Count: > 0 } => new XElement(cx + "layoutPr", new XElement(cx + "subtotals",
                totals.Select(point => new XElement(cx + "idx", new XAttribute("val", Text(point)))))),
            OfficeChartType.Treemap => new XElement(cx + "layoutPr",
                new XElement(cx + "parentLabelLayout", new XAttribute("val", "overlapping"))),
            OfficeChartType.BoxWhisker => new XElement(cx + "layoutPr",
                new XElement(cx + "visibility", new XAttribute("meanLine", "0"), new XAttribute("meanMarker", "1"),
                    new XAttribute("nonoutliers", "0"), new XAttribute("outliers", "1")),
                new XElement(cx + "statistics", new XAttribute("quartileMethod", "exclusive"))),
            OfficeChartType.Histogram => new XElement(cx + "layoutPr",
                new XElement(cx + "binning", new XAttribute("intervalClosed", "r"))),
            OfficeChartType.Pareto => new XElement(cx + "layoutPr", new XElement(cx + "aggregation")),
            _ => null
        };

        // Hierarchical layouts have no axes; a funnel has a category axis only.
        private static IEnumerable<XElement> Axes(XNamespace cx, OfficeChartType kind) {
            if (kind is OfficeChartType.Treemap or OfficeChartType.Sunburst) yield break;
            string gapWidth = kind switch {
                OfficeChartType.Funnel => "0.06",
                OfficeChartType.Histogram or OfficeChartType.Pareto => "0",
                _ => "0.5"
            };
            yield return new XElement(cx + "axis", new XAttribute("id", "0"),
                new XElement(cx + "catScaling", new XAttribute("gapWidth", gapWidth)),
                new XElement(cx + "tickLabels"));
            if (kind == OfficeChartType.Funnel) yield break;
            yield return new XElement(cx + "axis", new XAttribute("id", "1"),
                new XElement(cx + "valScaling"),
                new XElement(cx + "majorGridlines"),
                new XElement(cx + "tickLabels"));
            if (kind != OfficeChartType.Pareto) yield break;
            yield return new XElement(cx + "axis", new XAttribute("id", "2"),
                new XElement(cx + "valScaling", new XAttribute("max", "1"), new XAttribute("min", "0")),
                new XElement(cx + "units", new XAttribute("unit", "percentage")),
                new XElement(cx + "tickLabels"));
        }

        private static XElement LightText(XNamespace cx) {
            XNamespace a = DrawingNamespace;
            XElement Fill() => new(a + "solidFill", new XElement(a + "schemeClr", new XAttribute("val", "bg1")));
            return new XElement(cx + "txPr", new XElement(a + "bodyPr"), new XElement(a + "lstStyle"),
                new XElement(a + "p",
                    new XElement(a + "pPr", new XElement(a + "defRPr", Fill())),
                    new XElement(a + "endParaRPr", new XAttribute("lang", "en-US"), Fill())));
        }

        private static XElement AxisReference(XNamespace cx, int axis) =>
            new(cx + "axisId", new XAttribute("val", Text(axis)));

        private static string NewUniqueId() => "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";

        private static string Text(int value) => value.ToString(CultureInfo.InvariantCulture);
    }
}
