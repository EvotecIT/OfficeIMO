namespace OfficeIMO.Excel.OpenDocument;

/// <summary>The cells of one conditional style, joined into areas. They arrive row by row, from the left to the right.</summary>
internal sealed class OdsConditionalCells {
    private readonly List<(int Row, int Column, int LastRow, int LastColumn)> _areas = new();
    // The last area with these columns, which the same columns of the next row continue.
    private readonly Dictionary<(int Column, int LastColumn), int> _open = new();
    private (int Row, int Column, int LastColumn) _run;

    internal IReadOnlyList<(int Row, int Column, int LastRow, int LastColumn)> Areas {
        get {
            EndRun();
            return _areas;
        }
    }

    internal void Add(int row, int column) {
        if (_run.Row == row && _run.LastColumn == column - 1) {
            _run.LastColumn = column;
            return;
        }
        EndRun();
        _run = (row, column, column);
    }

    private void EndRun() {
        (int row, int column, int lastColumn) = _run;
        if (row == 0) return;
        _run = default;
        if (_open.TryGetValue((column, lastColumn), out int index) && _areas[index].LastRow == row - 1) {
            _areas[index] = (_areas[index].Row, column, row, lastColumn);
            return;
        }
        _open[(column, lastColumn)] = _areas.Count;
        _areas.Add((row, column, row, lastColumn));
    }
}
