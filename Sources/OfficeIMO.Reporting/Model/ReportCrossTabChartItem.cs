using OfficeIMO.Drawing;

namespace OfficeIMO.Reporting.Model;

/// <summary>Plots a column total for each category from the same evaluated matrix used by the report.</summary>
internal sealed class ReportCrossTabChartItem(ReportRectangle rectangle, ReportCrossTab crossTab,
    string title, string categoryTitle, string valueTitle, string fontFamily)
    : ReportSeriesChartItem(rectangle, title, categoryTitle, valueTitle, fontFamily) {
    internal ReportCrossTab CrossTab { get; } = crossTab;

    protected override (OfficeChartData Data, bool HasData) ReadData(ReportScope scope, CancellationToken token) {
        var matrix = scope.CrossTab(CrossTab, token);
        scope.SpendWork(matrix.Columns.Count + 1L);
        var labels = new List<string>(matrix.Columns.Count);
        var values = new List<double>(matrix.Columns.Count);
        for (int i = 0; i < matrix.Columns.Count; i++) {
            token.ThrowIfCancellationRequested();
            string label = Convert.ToString(matrix.Columns[i].Value, scope.Culture) ?? string.Empty;
            scope.SpendWork(label.Length);
            labels.Add(label);
            values.Add(Convert.ToDouble(matrix.Value(matrix.Rows.Count, i), scope.Culture));
        }

        return CategoryData(labels, values);
    }

    protected override OfficeChartStyle ChartStyle =>
        new OfficeChartStyle() { FontFamily = FontFamily, TitleFontFamily = FontFamily, ShowBorder = false };

    protected override OfficeChartLayout ChartLayout(bool hasData) =>
        new OfficeChartLayout() {
            LegendFontFamily = FontFamily,
            AxisTextFontFamily = FontFamily,
            ShowLegend = hasData,
            CategoryAxisTitle = CategoryTitle,
            ValueAxisTitle = ValueTitle,
            VaryColorsByPoint = true
        };
}
