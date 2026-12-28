using System.Globalization;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

// Every bubble series names its own cells in both formats, so its ranges need not lie next to each other.
public static partial class ExcelOdsConverterExtensions {
    private readonly record struct BubbleRange(ExcelSheet Source, ChartCellReader Cells, int Row, int Column, int Count, bool IsRow) {
        internal string Address => SpreadsheetAddressConverter.ExcelRangeToOpenAddress(
            ExcelA1.CellReference(Row, Column) + ":" + ExcelA1.CellReference(IsRow ? Row : Row + Count - 1, IsRow ? Column + Count - 1 : Column), Source.Name);
        internal string CellAddress => SpreadsheetAddressConverter.ExcelRangeToOpenAddress(ExcelA1.CellReference(Row, Column), Source.Name);
        internal OdsCellValue Read(int index) => Cells.GetValue(Row - 1L + (IsRow ? 0 : index), Column - 1 + (IsRow ? index : 0));
    }

    private readonly record struct BubbleRanges(BubbleRange? Name, BubbleRange X, BubbleRange Y, BubbleRange Sizes);

    /// <summary>Finds the cells of every bubble series. Fails when one has typed numbers or a typed name instead.</summary>
    private static bool TryReadBubbleRanges(ExcelChart chart, ExcelDocument source, OdsDocument target, out BubbleRanges[] ranges) {
        ranges = Array.Empty<BubbleRanges>();
        if (chart.ReadBubbleSources(OdsChart.MaximumSeries) is not IReadOnlyList<ExcelBubbleSource> sources) return false;
        var readers = new Dictionary<string, ChartCellReader>(StringComparer.Ordinal);
        bool TryFind(string? formula, out BubbleRange range) {
            range = default;
            if (!ExcelChartUtils.TryParseSheetQualifiedRange(formula, out string sheetName, out string cells)) return false;
            int firstRow, firstColumn, lastRow, lastColumn;
            if (!ExcelA1.TryParseRange(cells, out firstRow, out firstColumn, out lastRow, out lastColumn)) {
                (firstRow, firstColumn) = ExcelA1.ParseCellRef(cells);
                (lastRow, lastColumn) = (firstRow, firstColumn);
            }
            if (firstRow < 1 || firstColumn < 1 || firstRow != lastRow && firstColumn != lastColumn
                || source.Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, sheetName, StringComparison.OrdinalIgnoreCase)) is not ExcelSheet found) return false;
            if (!readers.TryGetValue(found.Name, out ChartCellReader? reader)) {
                if (target.GetSheet(found.Name) is not OdsSheet sheet) return false;
                readers.Add(found.Name, reader = new ChartCellReader(sheet));
            }
            int count = Math.Max(lastRow - firstRow, lastColumn - firstColumn) + 1;
            range = new BubbleRange(found, reader, firstRow, firstColumn, count, firstRow == lastRow && count > 1);
            return count <= OdsSheet.MaximumChartPoints;
        }
        var result = new BubbleRanges[sources.Count];
        for (int index = 0; index < result.Length; index++) {
            BubbleRange? name = null;
            if (sources[index].Name != string.Empty) {
                if (!TryFind(sources[index].Name, out BubbleRange cell) || cell.Count != 1 || cell.Read(0).Kind == OdsCellValueKind.Empty) return false;
                name = cell;
            }
            if (!TryFind(sources[index].X, out BubbleRange x) || !TryFind(sources[index].Y, out BubbleRange y)
                || !TryFind(sources[index].Sizes, out BubbleRange sizes) || x.Count != sizes.Count || y.Count != sizes.Count) return false;
            result[index] = new BubbleRanges(name, x, y, sizes);
        }
        ranges = result;
        return true;
    }

    /// <summary>Links the ODF series to the same cells, once these hold the numbers that Excel shows.</summary>
    private static bool TryPlanBubbleSeries(BubbleRanges[] ranges, IReadOnlyList<ExcelChartSeries> data, out OdsChartSeries[] series) {
        series = new OdsChartSeries[ranges.Length];
        if (data.Count != ranges.Length) return false;
        for (int index = 0; index < series.Length; index++) {
            BubbleRanges item = ranges[index];
            // A bubble without a size reads as zero, one without a place as missing.
            if (!Matches(item.X, data[index].XValues, double.NaN) || !Matches(item.Y, data[index].Values, double.NaN)
                || !Matches(item.Sizes, data[index].BubbleSizes, 0D)) return false;
            series[index] = new OdsChartSeries(item.Sizes.Address, item.Name?.CellAddress, null, domainAddress: item.Y.Address) {
                SecondDomainAddress = item.X.Address
            };
        }
        return true;

        static bool Matches(BubbleRange range, IReadOnlyList<double>? expected, double empty) {
            if (expected == null || expected.Count != range.Count) return false;
            for (int index = 0; index < range.Count; index++) {
                OdsCellValue cell = range.Read(index);
                double number = empty;
                if (cell.Kind != OdsCellValueKind.Empty && (cell.Kind is not (OdsCellValueKind.Number or OdsCellValueKind.Percentage or OdsCellValueKind.Currency)
                    || !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(cell.LexicalValue, NumberStyles.Float, CultureInfo.InvariantCulture, out number)))
                    return false;
                if (!number.Equals(expected[index])) return false;
            }
            return true;
        }
    }
}
