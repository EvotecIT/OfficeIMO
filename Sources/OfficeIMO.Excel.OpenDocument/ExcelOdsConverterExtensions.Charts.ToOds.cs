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
        out int unsupportedRadialGeometry, Dictionary<string, int> omitted, ref int replacedTexts, ref int changedBarShapes, ref int changedBubbleSizes) {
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
                void Omit(string reason) => omitted[reason] = omitted.TryGetValue(reason, out int count) ? count + 1 : 1;
                try {
                    if (chart.IsPivotChart) { Omit(ChartPivotReason); continue; }
                    if (chart.HasAbsoluteAnchor) { Omit(ChartPlacementReason); continue; }
                    OfficeChartType type = chart.ChartType;
                    if (chart.CombinesUntypedKinds) { Omit(ChartKindsReason); continue; }
                    bool bubble = type == OfficeChartType.Bubble;
                    if (!bubble && !OdsSheet.IsSupportedChartType(type)) { Omit(ChartTypeReason); continue; }
                    OdsChartSeries[] series;
                    ExcelChartInfo snapshot;
                    OfficeChartType plotType;
                    ExcelChartDepthForm depth;
                    string categories;
                    if (bubble) {
                        if (!TryReadBubbleRanges(chart, source, target, out BubbleRanges[] bubbleRanges)) { Omit(ChartSourceReason); continue; }
                        long bubbleCells = bubbleRanges.Sum(static item => item.X.Count + item.Y.Count + item.Sizes.Count + 1L);
                        if (bubbleCells > chartCellsLeft) { truncated = true; continue; }
                        chartCellsLeft -= bubbleCells;
                        if (!chart.TryGetSnapshot(out snapshot)) { Omit(ChartUnreadableReason); continue; }
                        if (snapshot.SourceData.Series.Any(static item => item.PointStyles?.Any(static style => style != null) == true)) {
                            Omit(ChartAppearanceReason);
                            continue;
                        }
                        if (!TryPlanBubbleSeries(bubbleRanges, snapshot.SourceData.Series, out series)) { Omit(ChartSourceReason); continue; }
                        plotType = type;
                        depth = new ExcelChartDepthForm(false, "box");
                        categories = series[0].ValuesAddress;
                    } else {
                        if (chart.GetSourceDataRange(OdsChart.MaximumSeries, (OdsChart.MaximumSeries + 1L) * OdsSheet.MaximumChartPoints) is not ExcelChartDataRange range
                            || !range.HasHeaderRow
                            || range.CategoryCount < 1 || range.CategoryCount > OdsSheet.MaximumChartPoints
                            || range.SeriesCount < 1 || range.SeriesCount > OdsChart.MaximumSeries
                            || type is OfficeChartType.Pie or OfficeChartType.Pie3D && range.SeriesCount != 1
                            || type == OfficeChartType.Stock && range.SeriesCount is not (3 or 4)
                            || !chart.HasCanonicalWorksheetReferences(range)
                            || source.Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, range.SheetName,
                                StringComparison.OrdinalIgnoreCase)) is not ExcelSheet dataSourceSheet
                            || !convertedCellsBySheet.TryGetValue(dataSourceSheet.Name,
                                out HashSet<(int Row, int Column)>? dataCells)
                            || target.GetSheet(dataSourceSheet.Name) is not OdsSheet dataSheet) { Omit(ChartSourceReason); continue; }
                        long chartCells = (range.CategoryCount + 1L) * (range.SeriesCount + 1);
                        if (chartCells > chartCellsLeft) { truncated = true; continue; }
                        if (!HasChartSourceCoordinates(range, dataCells, dataSourceSheet)) { Omit(ChartSourceReason); continue; }
                        chartCellsLeft -= chartCells;
                        if (!chart.TryGetSnapshot(out snapshot)) { Omit(ChartUnreadableReason); continue; }
                        if ((type == OfficeChartType.Pie || type == OfficeChartType.Doughnut) &&
                            (snapshot.RadialLayout.FirstSliceAngleDegrees != OfficeChartRadialLayout.Default.FirstSliceAngleDegrees ||
                             type == OfficeChartType.Doughnut && snapshot.RadialLayout.DoughnutHolePercent !=
                                OfficeChartRadialLayout.Default.DoughnutHolePercent)) {
                            unsupportedRadialGeometry++;
                            continue;
                        }
                        IReadOnlyList<ExcelChartSeries> sourceSeries = snapshot.SourceData.Series;
                        if (snapshot.SourceData.Categories.Count != range.CategoryCount || sourceSeries.Count != range.SeriesCount) {
                            Omit(ChartSourceReason);
                            continue;
                        }
                        if (PlanCombinedChart(type, sourceSeries, out plotType,
                            out (OfficeChartType? Kind, bool Secondary)[] plan) is string combination) { Omit(combination); continue; }
                        depth = chart.ReadDepthForm();
                        if (depth.BarShape == null || Enumerable.Range(0, plan.Length).Any(index =>
                                !OdsSheet.TakesPointStyles(plan[index].Kind ?? plotType) && sourceSeries[index].PointStyles?.Any(static style => style != null) == true
                                || sourceSeries[index].PointExplosions?.Any(static offset => offset != 0) == true)) {
                            Omit(ChartAppearanceReason);
                            continue;
                        }
                        if (!HasAllChartSourceCells(range, dataCells, dataSheet, snapshot.SourceData, type == OfficeChartType.Scatter)) {
                            Omit(ChartSourceReason);
                            continue;
                        }
                        series = new OdsChartSeries[range.SeriesCount];
                        bool valid = true;
                        for (int index = 0; index < series.Length; index++) {
                            if (sourceSeries[index].Values.Count != range.CategoryCount ||
                                sourceSeries[index].Values.Any(double.IsInfinity)) {
                                valid = false;
                                break;
                            }
                            string values = SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
                                range.SeriesValuesRangeA1(index), dataSourceSheet.Name);
                            string label = SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
                                range.SeriesNameCellA1(index), dataSourceSheet.Name);
                            if (values.Length == 0 || label.Length == 0) { valid = false; break; }
                            series[index] = new OdsChartSeries(values, label)
                                .WithPointStyles(OdsSheet.TakesPointStyles(plan[index].Kind ?? plotType) ? sourceSeries[index].PointStyles : null)
                                .WithLines(sourceSeries[index].ConnectLine != false, sourceSeries[index].ShowMarkers != false)
                                .WithKind(plan[index].Kind, plan[index].Secondary);
                        }
                        if (!valid) { Omit(ChartSourceReason); continue; }
                        categories = SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
                            range.CategoriesRangeA1, dataSourceSheet.Name);
                        if (categories.Length == 0) { Omit(ChartSourceReason); continue; }
                    }
                    if (snapshot.RowIndex < 1 || snapshot.ColumnIndex < 1
                        || snapshot.RowIndex > options.MaxRows || snapshot.ColumnIndex > options.MaxColumns
                        || snapshot.OffsetX.ToPixels() < 0 || snapshot.OffsetY.ToPixels() < 0
                        || snapshot.Width.ToPixels() < 1 || snapshot.Height.ToPixels() < 1
                        || snapshot.Width.ToPixels() > 2000 || snapshot.Height.ToPixels() > 2000) { Omit(ChartPlacementReason); continue; }
                    if (snapshot.Title?.Length > 32767) { Omit(ChartUnreadableReason); continue; }
                    string? title = OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(snapshot.Title);
                    string? name = OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(snapshot.Name);
                    // Looking at the anchor creates its cell, so this comes after the checks of the chart.
                    var coordinate = (snapshot.RowIndex, snapshot.ColumnIndex);
                    if (!anchorCells.Contains(coordinate) && materializedCells >= options.MaxCells) {
                        truncated = true;
                        continue;
                    }
                    OdsCell anchor = targetSheet.Cell(snapshot.RowIndex - 1L, snapshot.ColumnIndex - 1L);
                    if (anchorCells.Add(coordinate)) materializedCells++;
                    if (anchor.IsCovered) { Omit(ChartPlacementReason); continue; }
                    targetSheet.AddChart(plotType, categories, series,
                        snapshot.RowIndex - 1L, snapshot.ColumnIndex - 1L,
                        new OfficeRect(snapshot.OffsetX, snapshot.OffsetY, snapshot.Width, snapshot.Height),
                        title, name, new OdsChartForm(depth.IsDeep, ToOdfSolidType(depth.BarShape),
                            bubble ? null : ToOdfEmptyCells(chart.BlankDisplay, plotType), type == OfficeChartType.Stock && chart.HasUpDownBars));
                    if (bubble && (snapshot.BubbleSizeMode != OfficeChartBubbleSizeMode.Area || snapshot.ShowNegativeBubbles
                        || snapshot.BubbleScalePercent != 100D)) changedBubbleSizes++;
                    if (depth.BarShape is "coneToMax" or "pyramidToMax") changedBarShapes++;
                    if (!string.Equals(title, snapshot.Title, StringComparison.Ordinal)) replacedTexts++;
                    if (!string.Equals(name, snapshot.Name, StringComparison.Ordinal)) replacedTexts++;
                    converted++;
                } catch (Exception exception) when (exception is InvalidOperationException or NotSupportedException or
                    InvalidCastException or ArgumentException or KeyNotFoundException or InvalidDataException or System.Xml.XmlException) {
                    // A malformed drawing relationship or chart part is an unsupported chart,
                    // not a failure of the whole workbook conversion.
                    Omit(ChartUnreadableReason);
                }
            }
        }
        return converted;
    }

    /// <summary>Names what ODF does with empty value cells, unless the chart type already does it by default.</summary>
    private static string? ToOdfEmptyCells(OfficeChartBlankDisplay display, OfficeChartType type) => display switch {
        OfficeChartBlankDisplay.Zero => "use-zero",
        OfficeChartBlankDisplay.Span => type == OfficeChartType.Scatter ? null : "ignore",
        _ => type == OfficeChartType.Scatter ? "leave-gap" : null
    };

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
            OdsCellValueKind categoryKind = reader.GetValue(categoryRow - 1L, categoryColumn - 1).Kind;
            if (numericCategories && categoryKind is not (OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency)) {
                // A row without any number has no point in either format.
                if (categoryKind != OdsCellValueKind.Empty || data.Series.Any(series => !double.IsNaN(series.Values[point]))) return false;
            }
            for (int series = 0; series < range.SeriesCount; series++) {
                int valueRow = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartRow + point : range.SeriesStartRow + series;
                int valueColumn = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartColumn + series : range.SeriesStartColumn + point;
                OdsCellValue value = reader.GetValue(valueRow - 1L, valueColumn - 1);
                if (value.Kind == OdsCellValueKind.Empty && double.IsNaN(data.Series[series].Values[point])) continue;
                if (value.Kind is not (OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency)
                    || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.LexicalValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                    || double.IsNaN(number) || double.IsInfinity(number)
                    || number != data.Series[series].Values[point]) return false;
            }
        }
        return data.Series.All(series => !string.IsNullOrWhiteSpace(series.Name));
    }

    /// <summary>Whether every cell of a chart was converted or is empty. Names cannot be empty.</summary>
    private static bool HasChartSourceCoordinates(ExcelChartDataRange range,
        HashSet<(int Row, int Column)> converted, ExcelSheet sheet) {
        bool IsPresent(int row, int column) => converted.Contains((row, column))
            || !sheet.TryGetCellText(row, column, out string? text) || string.IsNullOrEmpty(text);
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
            if (!IsPresent(categoryRow, categoryColumn)) return false;
            for (int series = 0; series < range.SeriesCount; series++) {
                int valueRow = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartRow + point : range.SeriesStartRow + series;
                int valueColumn = range.Orientation == ExcelChartDataOrientation.Vertical
                    ? range.SeriesStartColumn + series : range.SeriesStartColumn + point;
                if (!IsPresent(valueRow, valueColumn)) return false;
            }
        }
        return true;
    }
}
