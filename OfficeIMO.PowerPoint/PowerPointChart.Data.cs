using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointChart {
        internal PowerPointChart UpdateData(PowerPointChartData data) {
            ArgumentNullException.ThrowIfNull(data);
            IOfficeChartPart part = SharedChartPart;
            IOfficeChartEmbeddedPackage? workbook = OfficeOpenXmlChartWriter.GetSharedEmbeddedWorkbook(part);
            byte[]? bytes = workbook == null ? null : PowerPointUtils.BuildChartWorkbook(data);
            Action? preserveBindings = workbook == null ? null : OfficeOpenXmlChartWriter.PrepareSharedWorkbookBindings(
                part, data.Series.Select(series => series.Values.Count).ToArray());

            OfficeXmlNode plotArea = part.ChartSpace.Child(CNs, "chart").Child(CNs, "plotArea");
            if (plotArea.IsNone) throw new InvalidOperationException("Chart plot area not found.");
            OfficeXmlNode[] layers = OfficeOpenXmlChartWriter.GetSharedNativeChartLayers(plotArea).Take(2).ToArray();
            if (layers.Length != 1) {
                throw new NotSupportedException("Category-only updates require a single native chart layer; use shared chart data for combinations.");
            }
            if (layers[0].LocalName is not ("barChart" or "lineChart" or "areaChart" or "pieChart" or "doughnutChart")) {
                throw new NotSupportedException("Chart type is not supported for data updates.");
            }
            UpdateCategorySeries(layers[0], data);
            preserveBindings?.Invoke();
            workbook?.Replace(bytes!);
            MarkChartEdited();
            return this;
        }

        internal PowerPointChart UpdateData(PowerPointScatterChartData data) {
            ArgumentNullException.ThrowIfNull(data);
            IOfficeChartPart part = SharedChartPart;
            IOfficeChartEmbeddedPackage? workbook = OfficeOpenXmlChartWriter.GetSharedEmbeddedWorkbook(part);
            byte[]? bytes = workbook == null ? null : PowerPointUtils.BuildChartWorkbook(data);
            Action? preserveBindings = workbook == null ? null : OfficeOpenXmlChartWriter.PrepareSharedWorkbookBindings(
                part, data.Series.Select(series => series.YValues.Count).ToArray());
            OfficeChartData shared = PowerPointUtils.ToSharedChartData(data);
            OfficeOpenXmlChartWriter.UpdateScatterData(part, shared);
            preserveBindings?.Invoke();
            workbook?.Replace(bytes!);
            MarkChartEdited();
            return this;
        }

        private static void UpdateCategorySeries(OfficeXmlNode layer, PowerPointChartData data) {
            List<OfficeXmlNode> existing = layer.Children(CNs, "ser").ToList();
            OfficeXmlNode template = existing.LastOrDefault();
            OfficeXmlNode insertionPoint = default;
            foreach (OfficeXmlNode child in layer.Children()) {
                if (child.Is(CNs, child.LocalName) && child.LocalName is
                    "dLbls" or "gapWidth" or "overlap" or "axId" or "firstSliceAng" or "holeSize" or "marker" or "smooth" or "serLines" or "extLst") {
                    insertionPoint = child;
                    break;
                }
            }
            for (int index = 0; index < data.Series.Count; index++) {
                OfficeXmlNode series;
                if (index < existing.Count) {
                    series = existing[index];
                } else {
                    series = template.Tree is { } tree ? new OfficeXmlNode(tree, tree.ImportFragment(tree, template.Node))
                        : template.Exists ? template.Clone() : layer.CreateElement(CNs, "ser");
                    OfficeOpenXmlChartWriter.ClearAddedSeriesMetadata(series);
                    series = layer.InsertBefore(series, insertionPoint);
                }
                OfficeOpenXmlChartWriter.UpdateCategorySeriesData(series, index,
                    data.Series[index].Name, data.Categories, data.Series[index].Values);
            }
            for (int index = existing.Count - 1; index >= data.Series.Count; index--) {
                OfficeXmlNode series = existing[index];
                if (series.Tree is { } tree) tree.RemoveKeepingAdjacentMarkup(series.Node);
                else series.Remove();
            }
        }
    }
}
