using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private const int MaximumConvertedChartSeries = 16;
    private const int MaximumConvertedChartPoints = 4096;

    private static int ConvertOdsCharts(OdsDocument source,
        IReadOnlyList<(OdsSheet Source, ExcelSheet Target)> chartTargets,
        OdsExcelExportOptions options, ref long expandedCells, ref bool truncated) {
        int converted = 0;
        long nextChartDataRow = 1;
        var readers = new Dictionary<string, ChartCellReader>(StringComparer.Ordinal);
        foreach ((OdsSheet odsSheet, ExcelSheet excelSheet) in chartTargets) {
            IReadOnlyList<OdsChart> charts = odsSheet.GetCharts(OdsSheet.DefaultMaxChartFrames,
                out bool chartFramesTruncated);
            if (chartFramesTruncated) truncated = true;
            foreach (OdsChart chart in charts) {
                (long Row, long Column, OfficeLength X, OfficeLength Y) anchor = FindChartAnchor(odsSheet, chart);
                if (!TryCreateExcelChartData(source, odsSheet.Name, chart, anchor.Row, anchor.Column, options, readers,
                    out OfficeChartData? data, out OfficeChartType chartType,
                    out OfficeLength width, out OfficeLength height, out bool sourceLimitExceeded)) {
                    if (sourceLimitExceeded) truncated = true;
                    continue;
                }
                if (data!.Series.Count + 1 > options.MaxColumns) {
                    truncated = true;
                    continue;
                }
                long chartCells = ((long)data!.Categories.Count + 1) * (data.Series.Count + 1);
                if (chartCells > options.MaxCells - expandedCells) {
                    truncated = true;
                    continue;
                }
                long reservedRows = (long)data.Categories.Count + 3;
                if (nextChartDataRow + reservedRows - 1 > options.MaxRows) {
                    truncated = true;
                    continue;
                }
                int row = checked((int)anchor.Row + 1), column = checked((int)anchor.Column + 1);
                ExcelChart added = excelSheet.AddChart(chartType, data!, new OfficeIMO.Excel.ExcelChartOptions { Row = row, Column = column, Width = width, Height = height, Title = chart.Title });
                if (anchor.X > OfficeLength.Zero || anchor.Y > OfficeLength.Zero) added.SetAt(ExcelA1.CellReference(row, column), anchor.X, anchor.Y);
                expandedCells += chartCells;
                nextChartDataRow += reservedRows;
                converted++;
            }
        }
        return converted;
    }

    /// <summary>Finds the cell a chart starts in. A chart placed on the sheet itself only says how far it is from the corner.</summary>
    private static (long Row, long Column, OfficeLength X, OfficeLength Y) FindChartAnchor(OdsSheet sheet, OdsChart chart) {
        if (chart.AnchorRow.HasValue && chart.AnchorColumn.HasValue)
            return (chart.AnchorRow.Value, chart.AnchorColumn.Value, OfficeLength.Zero, OfficeLength.Zero);
        (long column, double x) = Locate(chart.Bounds.Left.ToPoints(), 64D, sheet.ColumnRuns.Select(static run =>
            (run.StartColumn, run.RepeatCount, run.Hidden, run.Width)));
        (long row, double y) = Locate(chart.Bounds.Top.ToPoints(), 12.8D, sheet.RowRuns.Select(static run =>
            (run.StartRow, run.RepeatCount, run.Hidden, run.Height)));
        return (row, column, OfficeLength.Points(x), OfficeLength.Points(y));

        static (long Index, double Offset) Locate(double position, double usualSize,
            IEnumerable<(long Start, long Count, bool Hidden, OfficeLength? Size)> runs) {
            long end = 0;
            position = Math.Max(0D, position);
            foreach ((long start, long count, bool hidden, OfficeLength? length) in runs) {
                double size = hidden ? 0D : length?.ToPoints() ?? usualSize;
                if (size > 0D && position < size * count) {
                    long skipped = (long)(position / size);
                    return (start + skipped, position - skipped * size);
                }
                position -= size * count;
                end = start + count;
            }
            long remaining = (long)(position / usualSize);
            return (end + remaining, position - remaining * usualSize);
        }
    }

    private static bool TryCreateExcelChartData(OdsDocument document, string hostSheetName, OdsChart chart, long anchorRow, long anchorColumn,
        OdsExcelExportOptions options, Dictionary<string, ChartCellReader> readers,
        out OfficeChartData? data,
        out OfficeChartType type, out OfficeLength width, out OfficeLength height,
        out bool sourceLimitExceeded) {
        data = null;
        type = OfficeChartType.ColumnClustered;
        width = height = OfficeLength.Zero;
        sourceLimitExceeded = false;
        if (anchorRow >= options.MaxRows || anchorColumn >= options.MaxColumns) {
            sourceLimitExceeded = true;
            return false;
        }
        double widthPoints = chart.Bounds.Width.ToPoints(), heightPoints = chart.Bounds.Height.ToPoints();
        if (chart.IsStacked || chart.IsPercentage || chart.IsThreeDimensional
            || chart.TitleCellRangeAddress != null
            || chart.Series.Count < 1 || chart.Series.Count > MaximumConvertedChartSeries
            || widthPoints <= 0 || heightPoints <= 0
            || widthPoints > 1500 || heightPoints > 1500) return false;
        switch (chart.ChartClass) {
            case "chart:bar":
                type = chart.VerticalBars == true ? OfficeChartType.BarClustered : OfficeChartType.ColumnClustered;
                break;
            case "chart:line": type = OfficeChartType.Line; break;
            case "chart:area": type = OfficeChartType.Area; break;
            case "chart:radar": type = OfficeChartType.Radar; break;
            case "chart:circle":
                if (chart.Series.Count != 1) return false;
                type = OfficeChartType.Pie;
                break;
            case "chart:ring": type = OfficeChartType.Doughnut; break;
            default: return false;
        }
        if (type == OfficeChartType.Line && chart.Series.Any(series =>
                series.PointStyles?.Any(style => style != null) == true)) return false;
        if (!TryReadChartCells(document, hostSheetName, chart.CategoriesAddress, options, readers,
            out OdsCellValue[] categories, out bool categoryLimitExceeded)) {
            sourceLimitExceeded = categoryLimitExceeded;
            return false;
        }
        if (categories.Length < 1 || categories.Length > MaximumConvertedChartPoints) return false;
        var labels = new string[categories.Length];
        for (int index = 0; index < labels.Length; index++) {
            labels[index] = categories[index].DisplayText.Length > 0
                ? categories[index].DisplayText : categories[index].LexicalValue;
        }
        var series = new List<OfficeSeries>(chart.Series.Count);
        for (int seriesIndex = 0; seriesIndex < chart.Series.Count; seriesIndex++) {
            OdsChartSeries sourceSeries = chart.Series[seriesIndex];
            string expectedSeriesClass = chart.ChartClass == "chart:ring" ? "chart:circle" : chart.ChartClass;
            if (sourceSeries.ChartClass != null && sourceSeries.ChartClass != expectedSeriesClass) return false;
            if (sourceSeries.HasUnprojectedAppearance ||
                sourceSeries.PointStyles != null && sourceSeries.PointStyles.Count != labels.Length) return false;
            if (!TryReadChartCells(document, hostSheetName, sourceSeries.ValuesAddress, options, readers,
                out OdsCellValue[] values, out bool valuesLimitExceeded)) {
                sourceLimitExceeded = valuesLimitExceeded;
                return false;
            }
            if (values.Length != labels.Length) return false;
            string name = "Series " + (seriesIndex + 1).ToString(CultureInfo.InvariantCulture);
            if (sourceSeries.LabelAddress != null) {
                if (!TryReadChartCells(document, hostSheetName, sourceSeries.LabelAddress, options, readers,
                    out OdsCellValue[] nameCell, out bool labelLimitExceeded)) {
                    sourceLimitExceeded = labelLimitExceeded;
                    return false;
                }
                if (nameCell.Length != 1) return false;
                name = nameCell[0].DisplayText.Length > 0 ? nameCell[0].DisplayText : nameCell[0].LexicalValue;
                if (string.IsNullOrWhiteSpace(name)) return false;
            }
            var numbers = new double[values.Length];
            for (int index = 0; index < values.Length; index++) {
                if (values[index].Kind is not (OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency)
                    || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(values[index].LexicalValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                    || double.IsNaN(number) || double.IsInfinity(number)) return false;
                numbers[index] = number;
            }
            series.Add(new OfficeSeries(name, numbers) {
                PointStyles = sourceSeries.PointStyles
            });
        }
        data = new OfficeChartData(labels, series);
        width = OfficeLength.Points(widthPoints);
        height = OfficeLength.Points(heightPoints);
        return true;
    }

    private static bool TryReadChartCells(OdsDocument document, string hostSheetName, string? address,
        OdsExcelExportOptions options, Dictionary<string, ChartCellReader> readers,
        out OdsCellValue[] values, out bool sourceLimitExceeded) {
        values = Array.Empty<OdsCellValue>();
        sourceLimitExceeded = false;
        if (!SpreadsheetRangeReference.TryParse(address, SpreadsheetAddressDialect.OpenDocument,
                out SpreadsheetRangeReference? range) || !range!.Start.IsCell) return false;
        SpreadsheetCellReference start = range.Start;
        SpreadsheetCellReference end = range.End ?? start;
        string startSheetName = start.SheetName ?? hostSheetName;
        string endSheetName = end.SheetName ?? startSheetName;
        if (!end.IsCell || !string.Equals(startSheetName, endSheetName, StringComparison.Ordinal)) return false;
        long firstRow = start.Row!.Value, lastRow = end.Row!.Value;
        int firstColumn = start.Column!.Value, lastColumn = end.Column!.Value;
        if (lastRow > options.MaxRows || lastColumn > options.MaxColumns) {
            sourceLimitExceeded = true;
            return false;
        }
        if (firstRow > lastRow || firstColumn > lastColumn
            || (firstRow != lastRow && firstColumn != lastColumn)) return false;
        long count = firstRow == lastRow ? lastColumn - firstColumn + 1L : lastRow - firstRow + 1;
        if (count < 1 || count > MaximumConvertedChartPoints) return false;
        if (!readers.TryGetValue(startSheetName, out ChartCellReader? reader)) {
            OdsSheet? sheet = document.GetSheet(startSheetName);
            if (sheet == null) return false;
            reader = new ChartCellReader(sheet);
            readers.Add(startSheetName, reader);
        }
        values = new OdsCellValue[checked((int)count)];
        for (int index = 0; index < values.Length; index++) {
            long row = firstRow + (firstRow == lastRow ? 0 : index);
            int column = firstColumn + (firstColumn == lastColumn ? 0 : index);
            values[index] = reader.GetValue(row - 1, column - 1);
        }
        return true;
    }

    private sealed class ChartCellReader {
        private readonly IReadOnlyList<OdsRowRun> _rows;
        private readonly Dictionary<int, IReadOnlyList<OdsCellRun>> _cells = new Dictionary<int, IReadOnlyList<OdsCellRun>>();

        internal ChartCellReader(OdsSheet sheet) => _rows = sheet.RowRuns;

        internal OdsCellValue GetValue(long row, int column) {
            int low = 0, high = _rows.Count - 1;
            while (low <= high) {
                int middle = low + (high - low) / 2;
                OdsRowRun run = _rows[middle];
                if (row < run.StartRow) high = middle - 1;
                else if (row - run.StartRow >= run.RepeatCount) low = middle + 1;
                else {
                    if (!_cells.TryGetValue(middle, out IReadOnlyList<OdsCellRun>? cells)) {
                        cells = run.CellRuns;
                        _cells.Add(middle, cells);
                    }
                    int cellLow = 0, cellHigh = cells.Count - 1;
                    while (cellLow <= cellHigh) {
                        int cellMiddle = cellLow + (cellHigh - cellLow) / 2;
                        OdsCellRun cell = cells[cellMiddle];
                        if (column < cell.StartColumn) cellHigh = cellMiddle - 1;
                        else if (column - cell.StartColumn >= cell.RepeatCount) cellLow = cellMiddle + 1;
                        else return cell.Value;
                    }
                    return OdsCellValue.Empty;
                }
            }
            return OdsCellValue.Empty;
        }
    }
}
