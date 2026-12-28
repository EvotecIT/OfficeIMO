namespace OfficeIMO.Excel;

/// <summary>
/// The values of whole rule ranges, which top and bottom, average, duplicate, scale, bar and icon rules compare a cell with.
/// Rules with the same range share them. Cells without content are skipped, so a rule for a whole column costs what the column holds.
/// </summary>
internal sealed class ExcelConditionalRuleValues {
    private readonly ExcelSheet _sheet;
    private readonly Dictionary<string, double[]> _numbers = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Dictionary<string, int>> _texts = new(StringComparer.Ordinal);
    private (int LastRow, int LastColumn, long Count)? _stored;

    internal ExcelConditionalRuleValues(ExcelSheet sheet) => _sheet = sheet;

    /// <summary>The numbers of a range, row by row.</summary>
    internal double[] Numbers(string range) {
        if (_numbers.TryGetValue(range, out double[]? known)) return known;
        var values = new List<double>();
        foreach ((int row, int column) in Cells(range)) {
            if (ExcelConditionalVisualEvaluator.TryGetCellNumericValue(_sheet, row, column, out double value)) values.Add(value);
        }
        return _numbers[range] = values.ToArray();
    }

    /// <summary>The texts of a range and how often each occurs, whatever its case.</summary>
    internal IReadOnlyDictionary<string, int> Texts(string range) {
        if (_texts.TryGetValue(range, out Dictionary<string, int>? known)) return known;
        var texts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach ((int row, int column) in Cells(range)) {
            if (!ExcelConditionalVisualEvaluator.TryGetCellTextValue(_sheet, row, column, out string value)) continue;
            texts.TryGetValue(value, out int count);
            texts[value] = count + 1;
        }
        return _texts[range] = texts;
    }

    /// <summary>How many cells it takes to read a range.</summary>
    internal long CountInspected(string range) => Math.Min(Limit(ExcelCellAreas.Parse(range)), Stored.Count);

    private (int LastRow, int LastColumn, long Count) Stored => _stored ??= _sheet.MeasureStoredCells();

    private long Limit(ExcelCellAreas areas) => areas.Limit(Stored.LastRow, Stored.LastColumn);

    private IEnumerable<(int Row, int Column)> Cells(string range) {
        ExcelCellAreas areas = ExcelCellAreas.Parse(range);
        return Limit(areas) <= Stored.Count ? areas.Cells() : _sheet.ListStoredCells(areas);
    }
}
