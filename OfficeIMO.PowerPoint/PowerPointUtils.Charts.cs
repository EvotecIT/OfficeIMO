using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.OpenXml.Internal.OfficeChartXml;
using static OfficeIMO.OpenXml.Internal.OfficeOpenXmlChartWriter;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointUtils {
        private static readonly Lazy<byte[]> ChartStyle251Bytes =
            new(() => LoadEmbeddedResource("OfficeIMO.PowerPoint.Resources.chart-style-251.xml"));

        private static readonly Lazy<byte[]> ChartColorStyle10Bytes =
            new(() => LoadEmbeddedResource("OfficeIMO.PowerPoint.Resources.chart-colors-10.xml"));

        internal static byte[] DefaultChartStyle => ChartStyle251Bytes.Value;
        internal static byte[] DefaultChartColorStyle => ChartColorStyle10Bytes.Value;

        internal static void PopulateChart(IOfficeChartPart part, string workbookRelationship, OfficeChartData data,
            OfficeChartType kind) {
            OfficeXmlNode chartSpace = part.ChartSpace;
            chartSpace.DeclareNamespace("c", OfficeXmlNamespaces.KnownUri(NsC)!);
            chartSpace.DeclareNamespace("a", OfficeXmlNamespaces.KnownUri(NsA)!);
            chartSpace.DeclareNamespace("r", OfficeXmlNamespaces.KnownUri(NsR)!);
            chartSpace.AppendVal(NsC, "date1904", Text(false));
            chartSpace.AppendVal(NsC, "lang", "en-US");
            chartSpace.AppendVal(NsC, "roundedCorners", Text(false));

            OfficeXmlNode chart = chartSpace.AppendNew(NsC, "chart");
            chart.AppendVal(NsC, "autoTitleDeleted", Text(true));
            OfficeXmlNode plot = chart.AppendNew(NsC, "plotArea");
            plot.AppendNew(NsC, "layout");
            AppendClassicChartContent(plot, data, kind);

            OfficeXmlNode legend = chart.AppendNew(NsC, "legend");
            legend.AppendVal(NsC, "legendPos", "b");
            legend.AppendNew(NsC, "layout");
            legend.AppendVal(NsC, "overlay", Text(false));
            chart.AppendVal(NsC, "plotVisOnly", Text(true));
            chart.AppendVal(NsC, "dispBlanksAs", "gap");
            chart.AppendVal(NsC, "showDLblsOverMax", Text(false));

            OfficeXmlNode externalData = chartSpace.AppendNew(NsC, "externalData");
            externalData.SetAttribute(NsR, "id", workbookRelationship);
            externalData.AppendVal(NsC, "autoUpdate", Text(false));
        }

        private static void AppendClassicChartContent(OfficeXmlNode plot, OfficeChartData data, OfficeChartType kind) {
            switch (kind) {
                case OfficeChartType.ColumnClustered:
                case OfficeChartType.Line:
                    AppendClassicCategoryChart(plot, data, kind);
                    break;
                case OfficeChartType.Scatter:
                    OfficeXmlNode scatter = CreateScatterChart(plot, data, out uint xAxis, out uint yAxis);
                    SetClassicSeriesColors(scatter, kind);
                    plot.Append(scatter);
                    plot.Append(CreateClassicValueAxis(plot, xAxis, yAxis, "b"));
                    plot.Append(CreateClassicValueAxis(plot, yAxis, xAxis, "l"));
                    break;
                case OfficeChartType.Pie:
                    plot.Append(CreatePieChart(plot, data));
                    break;
                case OfficeChartType.Doughnut:
                    plot.Append(CreateDoughnutChart(plot, data));
                    break;
                default:
                    throw new NotSupportedException($"Chart kind {kind} is not supported.");
            }
        }

        private static void AppendClassicCategoryChart(OfficeXmlNode plot, OfficeChartData data, OfficeChartType kind) {
            bool bars = kind == OfficeChartType.ColumnClustered;
            uint categoryAxis = PowerPointChartAxisIdGenerator.GetNextId();
            uint valueAxis = PowerPointChartAxisIdGenerator.GetNextId();
            OfficeXmlNode chart = plot.AppendNew(NsC, bars ? "barChart" : "lineChart");
            if (bars) {
                chart.AppendVal(NsC, "barDir", "col");
                chart.AppendVal(NsC, "grouping", "clustered");
            } else {
                chart.AppendVal(NsC, "grouping", "standard");
            }
            chart.AppendVal(NsC, "varyColors", Text(false));

            for (int index = 0; index < data.Series.Count; index++) {
                OfficeXmlNode series = bars ? CreateBarChartSeries(chart, index, data.Series[index], data.Categories)
                    : CreateLineChartSeries(chart, index, data.Series[index], data.Categories);
                MaterializeDefaultSeriesColor(series, kind, index);
                chart.Append(series);
            }
            chart.Append(CreateDefaultDataLabels(chart));
            if (bars) {
                chart.AppendVal(NsC, "gapWidth", Text(checked((uint)OfficeTheme.Default.ChartStyle.BarGapPercent)));
                chart.AppendVal(NsC, "overlap", "0");
            }
            chart.AppendVal(NsC, "axId", Text(categoryAxis));
            chart.AppendVal(NsC, "axId", Text(valueAxis));
            AppendClassicCategoryAxis(plot, categoryAxis, valueAxis);
            plot.Append(CreateClassicValueAxis(plot, valueAxis, categoryAxis, "l"));
        }

        private static void SetClassicSeriesColors(OfficeXmlNode layer, OfficeChartType kind) {
            int index = 0;
            foreach (OfficeXmlNode series in layer.Children(NsC, "ser")) {
                MaterializeDefaultSeriesColor(series, kind, index++);
            }
        }

        private static void AppendClassicCategoryAxis(OfficeXmlNode plot, uint id, uint crossingAxis) {
            OfficeXmlNode axis = plot.AppendNew(NsC, "catAx");
            axis.AppendVal(NsC, "axId", Text(id));
            axis.AppendNew(NsC, "scaling").AppendVal(NsC, "orientation", "minMax");
            axis.AppendVal(NsC, "delete", Text(false));
            axis.AppendVal(NsC, "axPos", "b");
            OfficeXmlNode format = axis.AppendNew(NsC, "numFmt");
            format.SetAttribute("formatCode", "General");
            format.SetAttribute("sourceLinked", Text(true));
            axis.AppendVal(NsC, "majorTickMark", "none");
            axis.AppendVal(NsC, "minorTickMark", "none");
            axis.AppendVal(NsC, "tickLblPos", "nextTo");
            axis.AppendVal(NsC, "crossAx", Text(crossingAxis));
            axis.AppendVal(NsC, "crosses", "autoZero");
            axis.AppendVal(NsC, "auto", Text(true));
            axis.AppendVal(NsC, "lblAlgn", "ctr");
            axis.AppendVal(NsC, "lblOffset", "100");
            axis.AppendVal(NsC, "noMultiLvlLbl", Text(false));
        }

        private static OfficeXmlNode CreateClassicValueAxis(OfficeXmlNode plot, uint id, uint crossingAxis, string position) {
            OfficeXmlNode axis = CreateValueAxis(plot, id, crossingAxis, position);
            axis.Child(NsC, "numFmt").SetAttribute("sourceLinked", Text(true));
            return axis;
        }
    }
}
