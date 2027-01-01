using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel;

public sealed partial class ExcelChart {
    /// <summary>The labels of a chart, and the <c>c:idx</c> of each drawn series in the order of the chart data.</summary>
    private sealed record ChartLabels(OfficeOpenXmlChartSeriesReader.LabelLayout Labels, IReadOnlyList<uint> Series);

    private ChartLabels? ReadChartLabels(OfficeXmlNode plot, SourceFormatReader cells) {
        if (!plot.Descendants(C, "dLbls").Any(IsImageExportSchemaPlaced)) return null;
        // The chart data lists series by their index, and those of a bubble chart in their plotting order.
        (OfficeXmlNode Series, uint Key)[] series = plot.Descendants(C, "ser")
            .Where(item => item.Parent.Parent == plot && IsImageExportSeriesElement(item))
            .Select((item, index) => (Series: item, Key: item.Child(C, "idx").UInt32Val() ?? (uint)index))
            .OrderBy(item => item.Series.Parent.Is(C, "bubbleChart")
                ? item.Series.Child(C, "order").UInt32Val() ?? uint.MaxValue
                : item.Series.Child(C, "idx").UInt32Val() ?? uint.MaxValue).ToArray();
        bool[]? hidden = cells.HiddenSeries?.Length == series.Length ? cells.HiddenSeries : null;
        var visible = new Dictionary<OfficeXmlNode, int[]>();
        bool boxes = OfficeOpenXmlChartExReader.HasBoxes(plot);
        for (int index = 0; index < series.Length; index++)
            foreach (string name in new[] { "val", "xVal", "yVal", "bubbleSize" }) {
                OfficeXmlNode source = series[index].Series.Child(C, name);
                if (source.Exists && (hidden?[index] == true ? Array.Empty<int>() : cells.FindVisible(source)) is { } offsets && (!boxes || offsets.Length == 0)) visible[source] = offsets;
            }
        return new ChartLabels(OfficeOpenXmlChartFidelityScope.ReadApproximately(() => OfficeOpenXmlChartSeriesReader.ReadLabels(
                ChartSpaceNode().Child(C, "chart"), ImageExportTextScheme(ExcelPartRef.Workbook(_document)), new OfficeOpenXmlChartSeriesReader.SourceVisibility(visible))),
            series.Where((_, index) => hidden?[index] != true).Select(item => item.Key).ToArray());
    }
}
