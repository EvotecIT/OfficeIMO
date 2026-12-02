using OfficeIMO.Drawing;
using OfficeIMO.IWork;

namespace OfficeIMO.Excel.IWork;

public static partial class ExcelIWorkConverter {
    private static IEnumerable<IWorkDiagnostic> ChartDiagnostics(IWorkNumbersProjection projection) {
        foreach (IWorkNumbersChart chart in projection.Sheets.SelectMany(sheet => sheet.Charts)) {
            yield return new IWorkDiagnostic(IWorkDiagnosticSeverity.Warning, "IWORK_NUMBERS_XLSX_CHART_APPEARANCE_APPROXIMATED",
                "The editable chart is placed beside its data and uses Excel chart styling. The original chart frame is available on the source projection.",
                chart.SourceIdentity.EntryPath, chart.SourceIdentity.RecordIdentifier, OfficeConversionLossKind.Approximation);
        }
    }

    private static void AddLinkedNumbersCharts(IWorkNumbersProjection projection,
        Dictionary<IWorkTable, ExcelSheet> worksheets, CancellationToken cancellationToken) {
        foreach (IWorkNumbersSheet source in projection.Sheets) {
            cancellationToken.ThrowIfCancellationRequested();
            if (source.Charts.Count == 0) continue;

            IWorkTable table = source.Tables[0];
            ExcelSheet sheet = worksheets[table];
            foreach (IWorkNumbersChart chart in source.Charts) {
                string range = CellReference(chart.HeaderRow, chart.CategoryColumn)
                    + ":" + CellReference(chart.LastDataRow, chart.LastSeriesColumn);
                ExcelChart target = sheet.AddChart(OfficeChartType.ColumnClustered, range, new ExcelChartOptions {
                    Row = 1,
                    Column = table.ColumnCount + 1,
                    Width = OfficeLength.Points(chart.Geometry.WidthPoints),
                    Height = OfficeLength.Points(chart.Geometry.HeightPoints),
                    Title = chart.Title,
                    HasHeaders = true
                });
                if (chart.Title == null) target.ClearTitle();
                if (chart.HasLegend) target.SetLegend(OfficeChartLegendPosition.Bottom, overlay: false);
                else target.HideLegend();
                target.SetCategoryAxisTickLabelPosition(chart.ShowCategoryLabels
                    ? OfficeChartAxisTickLabelPosition.Low : OfficeChartAxisTickLabelPosition.None);
                if (!chart.ShowValueLabels) target.SetValueAxisTickLabelPosition(OfficeChartAxisTickLabelPosition.None);
            }
        }
    }
}
