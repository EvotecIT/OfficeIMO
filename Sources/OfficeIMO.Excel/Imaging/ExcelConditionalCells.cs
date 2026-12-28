namespace OfficeIMO.Excel;

/// <summary>The exported cells that conditional formats can color, known by their index. The cells of a rule are found by row, so a rule for a few rows costs little on a long sheet.</summary>
internal sealed class ExcelConditionalCells {
    private readonly int[] _rows, _columns;
    private readonly Func<int, string> _text;
    private readonly List<(int Row, int Start)> _runs = new();
    // Cells of merged areas that start outside the exported range follow the others, so only the first runs are in order.
    private readonly int _ordered;

    /// <param name="rows">The row of every cell, one row after the other.</param>
    /// <param name="columns">The column of every cell, or zero when a merged area hides the cell.</param>
    /// <param name="text">The text that rules read from the cell with an index.</param>
    internal ExcelConditionalCells(int[] rows, int[] columns, Func<int, string> text) {
        _rows = rows;
        _columns = columns;
        _text = text;
        for (int index = 0; index < rows.Length; index++) {
            if (index == 0 || rows[index] != rows[index - 1]) _runs.Add((rows[index], index));
        }
        while (_ordered < _runs.Count && (_ordered == 0 || _runs[_ordered].Row > _runs[_ordered - 1].Row)) _ordered++;
    }

    internal static ExcelConditionalCells From(IReadOnlyList<ExcelVisualCell> cells) {
        var rows = new int[cells.Count];
        var columns = new int[cells.Count];
        for (int index = 0; index < rows.Length; index++) {
            ExcelVisualCell cell = cells[index];
            rows[index] = cell.Row;
            columns[index] = cell.CoveredByMerge ? 0 : cell.Column;
        }
        return new ExcelConditionalCells(rows, columns, index => cells[index].RuleText);
    }

    internal int Count => _rows.Length;

    internal int Row(int index) => _rows[index];

    internal int Column(int index) => _columns[index];

    internal string Text(int index) => _text(index);

    /// <summary>The cells that a reference list covers, in the order of the list of cells.</summary>
    internal IEnumerable<int> In(string referenceList) {
        ExcelCellAreas areas = ExcelCellAreas.Parse(referenceList);
        foreach ((int start, int end) in RunsOf(areas)) {
            for (int index = start; index < end; index++) {
                if (areas.Contains(_rows[index], _columns[index])) yield return index;
            }
        }
    }

    /// <summary>How many cells <see cref="In"/> looks at.</summary>
    internal long CountInspected(string referenceList) => RunsOf(ExcelCellAreas.Parse(referenceList)).Sum(static run => (long)run.End - run.Start);

    private IEnumerable<(int Start, int End)> RunsOf(ExcelCellAreas areas) {
        if (!areas.TryGetRows(out int first, out int last)) yield break;
        int run = 0;
        for (int high = _ordered; run < high;) {
            int middle = (run + high) / 2;
            if (_runs[middle].Row < first) run = middle + 1;
            else high = middle;
        }
        int end = run;
        for (int high = _ordered; end < high;) {
            int middle = (end + high) / 2;
            if (_runs[middle].Row <= last) end = middle + 1;
            else high = middle;
        }
        if (end > run) yield return (_runs[run].Start, StartOf(end));
        for (int index = _ordered; index < _runs.Count; index++) {
            if (_runs[index].Row >= first && _runs[index].Row <= last) yield return (_runs[index].Start, StartOf(index + 1));
        }
    }

    private int StartOf(int run) => run < _runs.Count ? _runs[run].Start : _rows.Length;
}
