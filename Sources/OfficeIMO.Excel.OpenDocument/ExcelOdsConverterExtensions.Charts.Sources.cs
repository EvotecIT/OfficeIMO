using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

// Every series names its own cells in both formats, so its ranges need not lie next to those of the others.
public static partial class ExcelOdsConverterExtensions {
    /// <summary>One row or column of cells that a chart shows, in the workbook and as converted.</summary>
    private readonly record struct ChartRange(ExcelSheet Source, HashSet<(int Row, int Column)> Converted, ChartCellReader Cells, int Row, int Column, int Count, bool IsRow) {
        internal string Address => SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
            ExcelA1.CellReference(Row, Column) + ":" + ExcelA1.CellReference(IsRow ? Row : Row + Count - 1, IsRow ? Column + Count - 1 : Column), Source.Name);
        internal string CellAddress => SpreadsheetAddressConverter.ExcelRangeToOpenAddress(ExcelA1.CellReference(Row, Column), Source.Name);
        internal OdsCellValue Read(int index) => Cells.GetValue(Row - 1L + (IsRow ? 0 : index), Column - 1 + (IsRow ? index : 0));

        /// <summary>Whether every cell was converted or is empty.</summary>
        internal bool IsPresent() {
            for (int index = 0; index < Count; index++) {
                int row = Row + (IsRow ? 0 : index), column = Column + (IsRow ? index : 0);
                if (!Converted.Contains((row, column)) && Source.TryGetCellText(row, column, out string? text) && !string.IsNullOrEmpty(text)) return false;
            }
            return true;
        }

        internal bool Covers(ChartRange other) => string.Equals(Source.Name, other.Source.Name, StringComparison.OrdinalIgnoreCase) && Row == other.Row && Column == other.Column
            && Count == other.Count && IsRow == other.IsRow;

        /// <summary>Whether the converted cells hold the numbers that Excel shows, with <paramref name="empty"/> for an empty cell.</summary>
        internal bool Matches(IReadOnlyList<double>? expected, double empty) {
            if (expected == null || expected.Count != Count) return false;
            for (int index = 0; index < Count; index++) {
                OdsCellValue cell = Read(index);
                double number = empty;
                if (cell.Kind != OdsCellValueKind.Empty && !TryReadNumber(cell, out number) || !number.Equals(expected[index])) return false;
            }
            return true;
        }

        internal static bool TryReadNumber(OdsCellValue cell, out double number) {
            number = 0D;
            return cell.Kind is OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency
                && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(cell.LexicalValue, NumberStyles.Float, CultureInfo.InvariantCulture, out number)
                && !double.IsNaN(number) && !double.IsInfinity(number);
        }
    }

    /// <param name="Name">The cell with the name, or none for a bubble series without one.</param>
    /// <param name="Categories">The categories, or the X values of a scatter or bubble series.</param>
    /// <param name="Values">The values, or the Y values of a scatter or bubble series.</param>
    /// <param name="Sizes">The sizes of bubbles, or none.</param>
    private readonly record struct ChartSeriesRanges(ChartRange? Name, ChartRange Categories, ChartRange Values, ChartRange? Sizes);

    /// <summary>Finds the cells of every series. Fails when one has typed numbers or a typed name instead.</summary>
    private static bool TryReadSeriesRanges(ExcelChart chart, OfficeChartType type, ExcelDocument source, OdsDocument target,
        Dictionary<string, HashSet<(int Row, int Column)>> convertedCellsBySheet, out ChartSeriesRanges[] ranges) {
        ranges = Array.Empty<ChartSeriesRanges>();
        if (chart.ReadSeriesSources(OdsChart.MaximumSeries, (OdsChart.MaximumSeries + 1L) * OdsSheet.MaximumChartPoints)
            is not IReadOnlyList<ExcelChartSeriesSource> sources) return false;
        bool bubble = type == OfficeChartType.Bubble;
        var readers = new Dictionary<string, ChartCellReader>(StringComparer.Ordinal);
        bool TryFind(string? formula, out ChartRange range) {
            range = default;
            if (!ExcelChartUtils.TryParseSheetQualifiedRange(formula, out string sheetName, out string cells)) return false;
            int firstRow, firstColumn, lastRow, lastColumn;
            if (!ExcelA1.TryParseRange(cells, out firstRow, out firstColumn, out lastRow, out lastColumn)) {
                (firstRow, firstColumn) = ExcelA1.ParseCellRef(cells);
                (lastRow, lastColumn) = (firstRow, firstColumn);
            }
            if (firstRow < 1 || firstColumn < 1 || firstRow != lastRow && firstColumn != lastColumn
                || source.Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase)) is not ExcelSheet found
                || !convertedCellsBySheet.TryGetValue(found.Name, out HashSet<(int Row, int Column)>? converted)) return false;
            if (!readers.TryGetValue(found.Name, out ChartCellReader? reader)) {
                if (target.GetSheet(found.Name) is not OdsSheet sheet) return false;
                readers.Add(found.Name, reader = new ChartCellReader(sheet));
            }
            int count = Math.Max(lastRow - firstRow, lastColumn - firstColumn) + 1;
            range = new ChartRange(found, converted, reader, firstRow, firstColumn, count, firstRow == lastRow && count > 1);
            return count <= OdsSheet.MaximumChartPoints;
        }
        var result = new ChartSeriesRanges[sources.Count];
        for (int index = 0; index < result.Length; index++) {
            ChartRange? name = null, sizes = null;
            if (!bubble || sources[index].Name != string.Empty) {
                if (!TryFind(sources[index].Name, out ChartRange cell) || cell.Count != 1 || cell.Read(0).Kind == OdsCellValueKind.Empty) return false;
                name = cell;
            }
            if (!TryFind(sources[index].Categories, out ChartRange categories) || !TryFind(sources[index].Values, out ChartRange values)
                || categories.Count != values.Count) return false;
            if (bubble) {
                if (!TryFind(sources[index].Sizes, out ChartRange found) || found.Count != values.Count) return false;
                sizes = found;
            } else if (index > 0 && (values.Count != result[0].Values.Count
                // ODF has one range of categories for the whole chart, but X values for every scatter series.
                || type != OfficeChartType.Scatter && !categories.Covers(result[0].Categories))) {
                return false;
            }
            result[index] = new ChartSeriesRanges(name, categories, values, sizes);
        }
        ranges = result;
        return true;
    }

    /// <summary>Counts the cells a chart shows. Series that share their categories read them once.</summary>
    private static long CountCells(ChartSeriesRanges[] ranges) {
        long cells = 0;
        for (int index = 0; index < ranges.Length; index++) {
            if (index == 0 || !ranges[index].Categories.Covers(ranges[index - 1].Categories)) cells += ranges[index].Categories.Count;
            cells += 1L + ranges[index].Values.Count + (ranges[index].Sizes?.Count ?? 0);
        }
        return cells;
    }

    private static bool ArePresent(ChartSeriesRanges[] ranges) {
        for (int index = 0; index < ranges.Length; index++) {
            if (!ranges[index].Values.IsPresent() || ranges[index].Sizes?.IsPresent() == false
                || (index == 0 || !ranges[index].Categories.Covers(ranges[index - 1].Categories)) && !ranges[index].Categories.IsPresent()) return false;
        }
        return true;
    }

    /// <summary>Whether the converted cells hold the numbers and names that Excel shows for a series with categories or X values.</summary>
    private static bool HoldsSeries(ChartSeriesRanges ranges, ExcelChartSeries data, bool scatter) {
        if (string.IsNullOrWhiteSpace(data.Name) || !ranges.Values.Matches(data.Values, double.NaN)) return false;
        for (int point = 0; scatter && point < ranges.Categories.Count; point++) {
            OdsCellValue x = ranges.Categories.Read(point);
            // A row without any number has no point in either format.
            if (!ChartRange.TryReadNumber(x, out _) && (x.Kind != OdsCellValueKind.Empty || !double.IsNaN(data.Values[point]))) return false;
        }
        return true;
    }

    /// <summary>Links the ODF series of a bubble chart to the same cells, once these hold the numbers that Excel shows.</summary>
    private static bool TryPlanBubbleSeries(ChartSeriesRanges[] ranges, IReadOnlyList<ExcelChartSeries> data, out OdsChartSeries[] series) {
        series = new OdsChartSeries[ranges.Length];
        if (data.Count != ranges.Length) return false;
        for (int index = 0; index < series.Length; index++) {
            ChartSeriesRanges item = ranges[index];
            // A bubble without a size reads as zero, one without a place as missing.
            if (!item.Categories.Matches(data[index].XValues, double.NaN) || !item.Values.Matches(data[index].Values, double.NaN)
                || item.Sizes is not { } sizes || !sizes.Matches(data[index].BubbleSizes, 0D)) return false;
            series[index] = new OdsChartSeries(sizes.Address, item.Name?.CellAddress, null, domainAddress: item.Values.Address) {
                SecondDomainAddress = item.Categories.Address
            };
        }
        return true;
    }
}
