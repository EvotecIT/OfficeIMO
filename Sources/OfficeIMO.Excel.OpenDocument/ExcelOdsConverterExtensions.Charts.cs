using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Spreadsheet;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    private static int ConvertOdsCharts(OdsDocument source,
        IReadOnlyList<(OdsSheet Source, ExcelSheet Target)> chartTargets,
        OdsExcelExportOptions options, ref long expandedCells, ref bool truncated, out int changedStockMarks) {
        int converted = 0;
        changedStockMarks = 0;
        long nextChartDataRow = 1;
        // Many charts can show the same cells, so what they read shares one budget.
        long chartReadsLeft = options.MaxCells;
        var readers = new Dictionary<string, ChartCellReader>(StringComparer.Ordinal);
        foreach ((OdsSheet odsSheet, ExcelSheet excelSheet) in chartTargets) {
            IReadOnlyList<OdsChart> charts = odsSheet.GetCharts(OdsSheet.DefaultMaxChartFrames,
                out bool chartFramesTruncated);
            if (chartFramesTruncated) truncated = true;
            foreach (OdsChart chart in charts) {
                (long Row, long Column, OfficeLength X, OfficeLength Y) anchor = FindChartAnchor(odsSheet, chart);
                if (!TryCreateExcelChartData(source, odsSheet.Name, chart, anchor.Row, anchor.Column, options, readers, ref chartReadsLeft,
                    out OfficeChartData? data, out List<(string Name, double[] X, double[] Y, double[] Sizes)> bubbles,
                    out OfficeChartType chartType, out string? title,
                    out OfficeLength width, out OfficeLength height, out bool hasUnplacedPoints, out bool sourceLimitExceeded)) {
                    if (sourceLimitExceeded) truncated = true;
                    continue;
                }
                // The numbers of a chart move to a hidden sheet: the names and one row for every point.
                bool isBubble = chartType == OfficeChartType.Bubble;
                int chartColumns = isBubble ? bubbles.Count * 3 : data!.Series.Count + 1;
                long points = isBubble ? bubbles.Max(static item => item.Sizes.Length) : data!.Categories.Count;
                if (chartColumns > options.MaxColumns) {
                    truncated = true;
                    continue;
                }
                long chartCells = (points + 1) * chartColumns;
                if (chartCells > options.MaxCells - expandedCells) {
                    truncated = true;
                    continue;
                }
                long reservedRows = points + 3;
                if (nextChartDataRow + reservedRows - 1 > options.MaxRows) {
                    truncated = true;
                    continue;
                }
                int row = checked((int)anchor.Row + 1), column = checked((int)anchor.Column + 1);
                var placement = new OfficeIMO.Excel.ExcelChartOptions { Row = row, Column = column, Width = width, Height = height, Title = title };
                ExcelChart added = isBubble ? excelSheet.AddBubbleChart(bubbles, placement) : excelSheet.AddChart(chartType, data!, placement);
                if (anchor.X > OfficeLength.Zero || anchor.Y > OfficeLength.Zero) added.SetAt(ExcelA1.CellReference(row, column), anchor.X, anchor.Y);
                added.ApplyDepthForm(new ExcelChartDepthForm(chart.IsDeep, chart.SolidType is "cylinder" or "cone" or "pyramid" ? chart.SolidType : null));
                if (chartType is OfficeChartType.Pie or OfficeChartType.Pie3D or OfficeChartType.Doughnut) {
                    // ODF counts against the clock from the right, Excel with it from the top.
                    if (chart.AngleOffset is { } offset) added.SliceAngle = (int)Math.Round(((90D - offset) % 360D + 360D) % 360D) % 360;
                    if (chartType == OfficeChartType.Doughnut && chart.HolePercent is { } hole)
                        added.SetRadialLayout(new OfficeChartRadialLayout(added.SliceAngle, (int)Math.Round(Math.Min(Math.Max(hole, 10D), 90D))));
                }
                added.BlankDisplay = chart.EmptyCells switch {
                    // Zero would bring back the points that have no X value.
                    "use-zero" => hasUnplacedPoints ? OfficeChartBlankDisplay.Gap : OfficeChartBlankDisplay.Zero,
                    "leave-gap" => OfficeChartBlankDisplay.Gap,
                    "ignore" => OfficeChartBlankDisplay.Span,
                    // Only scatter charts go on over an empty cell when the file says nothing.
                    _ => chartType == OfficeChartType.Scatter ? OfficeChartBlankDisplay.Span : OfficeChartBlankDisplay.Gap
                };
                if (chartType == OfficeChartType.Stock && !chart.HasCandleSticks && data!.Series.Count == 4) changedStockMarks++;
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
        OdsExcelExportOptions options, Dictionary<string, ChartCellReader> readers, ref long chartReadsLeft,
        out OfficeChartData? data, out List<(string Name, double[] X, double[] Y, double[] Sizes)> bubbles,
        out OfficeChartType type, out string? title, out OfficeLength width, out OfficeLength height,
        out bool hasUnplacedPoints, out bool sourceLimitExceeded) {
        data = null;
        hasUnplacedPoints = false;
        bubbles = new List<(string Name, double[] X, double[] Y, double[] Sizes)>();
        title = chart.Title;
        type = OfficeChartType.ColumnClustered;
        width = height = OfficeLength.Zero;
        sourceLimitExceeded = false;
        if (anchorRow >= options.MaxRows || anchorColumn >= options.MaxColumns) {
            sourceLimitExceeded = true;
            return false;
        }
        double widthPoints = chart.Bounds.Width.ToPoints(), heightPoints = chart.Bounds.Height.ToPoints();
        if (chart.Series.Count < 1 || chart.Series.Count > OdsChart.MaximumSeries
            || widthPoints <= 0 || heightPoints <= 0
            || widthPoints > 1500 || heightPoints > 1500
            || !TryPlanExcelCombinedChart(chart, out (OfficeChartType Type, OfficeChartAxisGroup Axis)[]? combined)) return false;
        if (combined != null) type = combined[0].Type;
        else if (!TryGetExcelChartType(chart, out type)) return false;
        bool TryReadCells(string? address, out OdsCellValue[] cells, ref bool exceeded, ref long left) {
            bool read = TryReadChartCells(document, hostSheetName, address, options, readers, ref left, out cells, out bool limitExceeded);
            exceeded |= limitExceeded;
            return read;
        }
        static string ReadText(OdsCellValue cell) => cell.DisplayText.Length > 0 ? cell.DisplayText : cell.LexicalValue;
        static bool TryReadNumbers(OdsCellValue[] cells, out double[] numbers) {
            numbers = new double[cells.Length];
            for (int index = 0; index < cells.Length; index++) {
                if (cells[index].Kind == OdsCellValueKind.Empty) {
                    numbers[index] = double.NaN;
                    continue;
                }
                if (cells[index].Kind is not (OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency)
                    || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(cells[index].LexicalValue, NumberStyles.Float, CultureInfo.InvariantCulture, out numbers[index])
                    || double.IsNaN(numbers[index]) || double.IsInfinity(numbers[index])) return false;
            }
            return true;
        }
        if (chart.TitleCellRangeAddress != null) {
            if (!TryReadCells(chart.TitleCellRangeAddress, out OdsCellValue[] titleCells, ref sourceLimitExceeded, ref chartReadsLeft)) return false;
            title = string.Join(" ", titleCells.Select(ReadText).Where(static text => text.Length > 0));
        }
        string[]? labels = null;
        if (type is not (OfficeChartType.Scatter or OfficeChartType.Bubble) && !string.IsNullOrEmpty(chart.CategoriesAddress)) {
            if (!TryReadCells(chart.CategoriesAddress, out OdsCellValue[] categories, ref sourceLimitExceeded, ref chartReadsLeft)) return false;
            labels = categories.Select(ReadText).ToArray();
        }
        var series = new List<OfficeSeries>(chart.Series.Count);
        double[]? sharedX = null, sharedY = null;
        bool hasSharedX = false;
        // ODF names the lowest value of a stock chart before the highest one, Excel after it.
        int[]? stockOrder = type != OfficeChartType.Stock ? null : chart.Series.Count == 3 ? new[] { 1, 0, 2 } : new[] { 0, 2, 1, 3 };
        for (int seriesIndex = 0; seriesIndex < chart.Series.Count; seriesIndex++) {
            OdsChartSeries sourceSeries = chart.Series[stockOrder?[seriesIndex] ?? seriesIndex];
            if (!TryReadCells(sourceSeries.ValuesAddress, out OdsCellValue[] values, ref sourceLimitExceeded, ref chartReadsLeft)
                || !TryReadNumbers(values, out double[] numbers)) return false;
            string name = "Series " + (seriesIndex + 1).ToString(CultureInfo.InvariantCulture);
            if (sourceSeries.LabelAddress != null) {
                if (!TryReadCells(sourceSeries.LabelAddress, out OdsCellValue[] nameCells, ref sourceLimitExceeded, ref chartReadsLeft)) return false;
                string text = string.Join(" ", nameCells.Select(ReadText).Where(static part => part.Length > 0));
                if (!string.IsNullOrWhiteSpace(text)) name = text;
            }
            if (type == OfficeChartType.Bubble) {
                // The first domain has the Y values and the second one the X values. Series without them use the ones before.
                if (sourceSeries.DomainAddress != null) {
                    if (!TryReadCells(sourceSeries.DomainAddress, out OdsCellValue[] domain, ref sourceLimitExceeded, ref chartReadsLeft)
                        || !TryReadNumbers(domain, out sharedY)) return false;
                }
                if (sourceSeries.SecondDomainAddress != null) {
                    if (!TryReadCells(sourceSeries.SecondDomainAddress, out OdsCellValue[] domain, ref sourceLimitExceeded, ref chartReadsLeft)) return false;
                    sharedX = TryReadNumbers(domain, out double[] xValues) && !xValues.All(double.IsNaN) ? xValues : null;
                    hasSharedX = true;
                }
                if (sharedY == null || !hasSharedX) return false;
                double[] bubbleX = sharedX ?? CountPoints(numbers.Length);
                if (sharedY.Length != numbers.Length || bubbleX.Length != numbers.Length) return false;
                bubbles.Add((name, bubbleX, sharedY, numbers));
                continue;
            }
            // A chart without a category range counts its points.
            labels ??= Enumerable.Range(1, values.Length).Select(static number => number.ToString(CultureInfo.InvariantCulture)).ToArray();
            if (values.Length != labels.Length) return false;
            double[]? scatterX = null;
            if (type == OfficeChartType.Scatter) {
                // Series without X values of their own use the first ones that the chart names.
                double[]? x = sharedX;
                if (sourceSeries.DomainAddress != null) {
                    if (!TryReadCells(sourceSeries.DomainAddress, out OdsCellValue[] domain, ref sourceLimitExceeded, ref chartReadsLeft)) return false;
                    // Text cannot be placed on an axis of numbers, so the points are counted instead.
                    x = TryReadNumbers(domain, out double[] xValues) && !xValues.All(double.IsNaN) ? xValues : null;
                    if (!hasSharedX) sharedX = x;
                    hasSharedX = true;
                }
                x ??= CountPoints(numbers.Length);
                if (x.Length != numbers.Length) return false;
                if (x.Any(double.IsNaN)) {
                    hasUnplacedPoints = true;
                    // A point without an X value has no place. Excel would put it at zero, so it loses its Y value.
                    numbers = numbers.Select((number, index) => double.IsNaN(x[index]) ? double.NaN : number).ToArray();
                    double first = x.First(static number => !double.IsNaN(number));
                    x = x.Select(number => double.IsNaN(number) ? first : number).ToArray();
                }
                scatterX = x;
            }
            // The series colors are the application's own when a point has a look that Excel cannot take over.
            bool keepsPoints = !sourceSeries.HasUnprojectedAppearance && sourceSeries.PointStyles?.Count == labels.Length
                && OdsSheet.TakesPointStyles(combined?[seriesIndex].Type ?? type);
            var target = new OfficeSeries(name, numbers) { PointStyles = keepsPoints ? sourceSeries.PointStyles : null };
            if (combined != null) target = target with { ChartType = combined[seriesIndex].Type, AxisGroup = combined[seriesIndex].Axis };
            // The lines between highest and lowest values and the bars make a stock chart. Without bars a dash marks the closing value.
            if (type == OfficeChartType.Stock) target = target with {
                ConnectLine = false, ShowMarkers = chart.Series.Count == 3 && seriesIndex == 2, MarkerShape = OfficeChartMarkerShape.Dash
            };
            if (scatterX != null) target = target with { XValues = scatterX };
            series.Add(target);
        }
        if (type != OfficeChartType.Bubble) {
            if (labels == null || labels.Length < 1) return false;
            data = new OfficeChartData(labels, series);
        }
        width = OfficeLength.Points(widthPoints);
        height = OfficeLength.Points(heightPoints);
        return true;
    }

    private static double[] CountPoints(int count) => Enumerable.Range(1, count).Select(static number => (double)number).ToArray();

    private static bool TryGetExcelChartType(OdsChart chart, out OfficeChartType type) {
        type = OfficeChartType.ColumnClustered;
        bool deep = chart.IsThreeDimensional;
        OfficeChartType Pick(OfficeChartType plain, OfficeChartType stacked, OfficeChartType percentage) =>
            chart.IsPercentage ? percentage : chart.IsStacked ? stacked : plain;
        switch (chart.ChartClass) {
            case "chart:bar" when chart.VerticalBars == true:
                type = deep ? Pick(OfficeChartType.Bar3DClustered, OfficeChartType.Bar3DStacked, OfficeChartType.Bar3DStacked100)
                    : Pick(OfficeChartType.BarClustered, OfficeChartType.BarStacked, OfficeChartType.BarStacked100);
                return true;
            case "chart:bar":
                type = deep ? Pick(OfficeChartType.Column3DClustered, OfficeChartType.Column3DStacked, OfficeChartType.Column3DStacked100)
                    : Pick(OfficeChartType.ColumnClustered, OfficeChartType.ColumnStacked, OfficeChartType.ColumnStacked100);
                return true;
            case "chart:area":
                type = deep ? Pick(OfficeChartType.Area3D, OfficeChartType.Area3DStacked, OfficeChartType.Area3DStacked100)
                    : Pick(OfficeChartType.Area, OfficeChartType.AreaStacked, OfficeChartType.AreaStacked100);
                return true;
            case "chart:line" when !deep || !chart.IsStacked && !chart.IsPercentage:
                type = deep ? OfficeChartType.Line3D
                    : Pick(OfficeChartType.Line, OfficeChartType.LineStacked, OfficeChartType.LineStacked100);
                return true;
            case "chart:circle" when chart.Series.Count == 1:
                type = deep ? OfficeChartType.Pie3D : OfficeChartType.Pie;
                return true;
            case "chart:radar" when !deep && !chart.IsStacked && !chart.IsPercentage: type = OfficeChartType.Radar; return true;
            case "chart:ring" when !deep: type = OfficeChartType.Doughnut; return true;
            case "chart:scatter" when !deep: type = OfficeChartType.Scatter; return true;
            case "chart:stock" when !deep && chart.Series.Count is 3 or 4: type = OfficeChartType.Stock; return true;
            case "chart:bubble" when !deep: type = OfficeChartType.Bubble; return true;
            default: return false;
        }
    }

    private static bool TryReadChartCells(OdsDocument document, string hostSheetName, string? address,
        OdsExcelExportOptions options, Dictionary<string, ChartCellReader> readers, ref long readsLeft,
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
        if (count < 1 || count > OdsSheet.MaximumChartPoints) return false;
        if (count > readsLeft) {
            sourceLimitExceeded = true;
            return false;
        }
        readsLeft -= count;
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
