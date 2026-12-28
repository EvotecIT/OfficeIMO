using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private static int ConvertExcelCharts(ExcelDocument source, OdsDocument target,
        ExcelOdsExportOptions options,
        Dictionary<string, HashSet<(int Row, int Column)>> convertedCellsBySheet,
        ref long materializedCells, ref bool truncated, out int sourceChartFrames,
        out int unsupportedRadialGeometry, ref int replacedTexts) {
        int converted = 0;
        sourceChartFrames = 0;
        unsupportedRadialGeometry = 0;
        // Many charts can show the same cells, so their points share one budget.
        long chartCellsLeft = options.MaxCells;
        foreach (ExcelSheet sourceSheet in source.Sheets) {
            ExcelChart[] charts = sourceSheet.ClassicCharts.ToArray();
            sourceChartFrames += charts.Length;
            OdsSheet? targetSheet = target.GetSheet(sourceSheet.Name);
            if (targetSheet == null || !convertedCellsBySheet.TryGetValue(sourceSheet.Name,
                    out HashSet<(int Row, int Column)>? anchorCells)) continue;
            foreach (ExcelChart chart in charts) {
                try {
                    OfficeChartType type = default;
                    if (chart.IsPivotChart || chart.HasAbsoluteAnchor
                        || !OdsSheet.IsSupportedChartType(type = chart.ChartType)
                        || chart.GetSourceDataRange(OdsChart.MaximumSeries, (OdsChart.MaximumSeries + 1L) * OdsSheet.MaximumChartPoints) is not ExcelChartDataRange range
                        || !range.HasHeaderRow
                        || range.CategoryCount < 1 || range.CategoryCount > OdsSheet.MaximumChartPoints
                        || range.SeriesCount < 1 || range.SeriesCount > OdsChart.MaximumSeries
                        || type == OfficeChartType.Pie && range.SeriesCount != 1
                        || !chart.HasCanonicalWorksheetReferences(range)
                        || source.Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, range.SheetName,
                            StringComparison.OrdinalIgnoreCase)) is not ExcelSheet dataSourceSheet
                        || !convertedCellsBySheet.TryGetValue(dataSourceSheet.Name,
                            out HashSet<(int Row, int Column)>? dataCells)
                        || target.GetSheet(dataSourceSheet.Name) is not OdsSheet dataSheet) continue;
                    long chartCells = (range.CategoryCount + 1L) * (range.SeriesCount + 1);
                    if (chartCells > chartCellsLeft) { truncated = true; continue; }
                    if (!HasChartSourceCoordinates(range, dataCells)) continue;
                    chartCellsLeft -= chartCells;
                    if (!chart.TryGetSnapshot(out ExcelChartInfo snapshot)) continue;
                    if ((type == OfficeChartType.Pie || type == OfficeChartType.Doughnut) &&
                        (snapshot.RadialLayout.FirstSliceAngleDegrees != OfficeChartRadialLayout.Default.FirstSliceAngleDegrees ||
                         type == OfficeChartType.Doughnut && snapshot.RadialLayout.DoughnutHolePercent !=
                            OfficeChartRadialLayout.Default.DoughnutHolePercent)) {
                        unsupportedRadialGeometry++;
                        continue;
                    }
                    if (snapshot.SourceData.Categories.Count != range.CategoryCount
                        || snapshot.SourceData.Series.Count != range.SeriesCount
                        || !OdsSheet.TakesPointStyles(type) && snapshot.SourceData.Series.Any(series =>
                            series.PointStyles?.Any(style => style != null) == true)
                        || snapshot.SourceData.Series.Any(series =>
                            series.ChartType.HasValue && series.ChartType.Value != chart.ChartType
                            || series.AxisGroup != OfficeChartAxisGroup.Primary
                            || series.PointExplosions?.Any(offset => offset != 0) == true)
                        || snapshot.RowIndex < 1 || snapshot.ColumnIndex < 1
                        || snapshot.RowIndex > options.MaxRows || snapshot.ColumnIndex > options.MaxColumns
                        || snapshot.OffsetX.ToPixels() < 0 || snapshot.OffsetY.ToPixels() < 0
                        || snapshot.Width.ToPixels() < 1 || snapshot.Height.ToPixels() < 1
                        || snapshot.Width.ToPixels() > 2000 || snapshot.Height.ToPixels() > 2000
                        || snapshot.Title?.Length > 32767
                        || !HasAllChartSourceCells(range, dataCells, dataSheet, snapshot.SourceData, type == OfficeChartType.Scatter)) continue;
                    var series = new OdsChartSeries[range.SeriesCount];
                    bool valid = true;
                    for (int index = 0; index < series.Length; index++) {
                        if (snapshot.SourceData.Series[index].Values.Count != range.CategoryCount ||
                            snapshot.SourceData.Series[index].Values.Any(number => double.IsNaN(number) || double.IsInfinity(number))) {
                            valid = false;
                            break;
                        }
                        string values = SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
                            range.SeriesValuesRangeA1(index), dataSourceSheet.Name);
                        string label = SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
                            range.SeriesNameCellA1(index), dataSourceSheet.Name);
                        if (values.Length == 0 || label.Length == 0) { valid = false; break; }
                        series[index] = new OdsChartSeries(values, label)
                            .WithPointStyles(OdsSheet.TakesPointStyles(type) ? snapshot.SourceData.Series[index].PointStyles : null)
                            .WithLines(snapshot.SourceData.Series[index].ConnectLine != false, snapshot.SourceData.Series[index].ShowMarkers != false);
                    }
                    if (!valid) continue;
                    string categories = SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
                        range.CategoriesRangeA1, dataSourceSheet.Name);
                    if (categories.Length == 0) continue;
                    var coordinate = (snapshot.RowIndex, snapshot.ColumnIndex);
                    if (!anchorCells.Contains(coordinate) && materializedCells >= options.MaxCells) {
                        truncated = true;
                        continue;
                    }
                    if (targetSheet.Cell(snapshot.RowIndex - 1L, snapshot.ColumnIndex - 1L).IsCovered)
                        continue;
                    string? title = OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(snapshot.Title);
                    string? name = OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(snapshot.Name);
                    targetSheet.AddChart(type, categories, series,
                        snapshot.RowIndex - 1L, snapshot.ColumnIndex - 1L,
                        new OfficeRect(snapshot.OffsetX, snapshot.OffsetY, snapshot.Width, snapshot.Height),
                        title, name);
                    if (!string.Equals(title, snapshot.Title, StringComparison.Ordinal)) replacedTexts++;
                    if (!string.Equals(name, snapshot.Name, StringComparison.Ordinal)) replacedTexts++;
                    if (anchorCells.Add(coordinate)) materializedCells++;
                    converted++;
                } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or
                    InvalidCastException or ArgumentException or KeyNotFoundException or InvalidDataException or System.Xml.XmlException) {
                    // A malformed drawing relationship or chart part is an unsupported chart,
                    // not a failure of the whole workbook conversion.
                }
            }
        }
        return converted;
    }


    private static bool HasAllChartSourceCells(ExcelChartDataRange range,
        HashSet<(int Row, int Column)> converted, OdsSheet dataSheet, ExcelChartData data, bool numericCategories) {
        var reader = new ChartCellReader(dataSheet);
        if (range.HasHeaderRow) {
            for (int series = 0; series < range.SeriesCount; series++) {
                int row = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.StartRow : range.SeriesStartRow + series;
                int column = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartColumn + series : range.StartColumn;
                if (!converted.Contains((row, column))) return false;
            }
        }
        for (int point = 0; point < range.CategoryCount; point++) {
            int categoryRow = range.Orientation == ExcelChartDataOrientation.Vertical
                ? range.CategoryStartRow + point : range.CategoryStartRow;
            int categoryColumn = range.Orientation == ExcelChartDataOrientation.Vertical
                ? range.CategoryStartColumn : range.CategoryStartColumn + point;
            if (!converted.Contains((categoryRow, categoryColumn))) return false;
            if (numericCategories && reader.GetValue(categoryRow - 1L, categoryColumn - 1).Kind
                is not (OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency)) return false;
            for (int series = 0; series < range.SeriesCount; series++) {
                int valueRow = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartRow + point : range.SeriesStartRow + series;
                int valueColumn = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartColumn + series : range.SeriesStartColumn + point;
                if (!converted.Contains((valueRow, valueColumn))) return false;
                OdsCellValue value = reader.GetValue(valueRow - 1L, valueColumn - 1);
                if (value.Kind is not (OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency)
                    || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.LexicalValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                    || double.IsNaN(number) || double.IsInfinity(number)
                    || number != data.Series[series].Values[point]) return false;
            }
        }
        return data.Series.All(series => !string.IsNullOrWhiteSpace(series.Name));
    }

    private static bool HasChartSourceCoordinates(ExcelChartDataRange range,
        HashSet<(int Row, int Column)> converted) {
        if (range.HasHeaderRow) {
            for (int series = 0; series < range.SeriesCount; series++) {
                int row = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.StartRow : range.SeriesStartRow + series;
                int column = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartColumn + series : range.StartColumn;
                if (!converted.Contains((row, column))) return false;
            }
        }
        for (int point = 0; point < range.CategoryCount; point++) {
            int categoryRow = range.Orientation == ExcelChartDataOrientation.Vertical
                ? range.CategoryStartRow + point : range.CategoryStartRow;
            int categoryColumn = range.Orientation == ExcelChartDataOrientation.Vertical
                ? range.CategoryStartColumn : range.CategoryStartColumn + point;
            if (!converted.Contains((categoryRow, categoryColumn))) return false;
            for (int series = 0; series < range.SeriesCount; series++) {
                int valueRow = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartRow + point : range.SeriesStartRow + series;
                int valueColumn = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartColumn + series : range.SeriesStartColumn + point;
                if (!converted.Contains((valueRow, valueColumn))) return false;
            }
        }
        return true;
    }
}
