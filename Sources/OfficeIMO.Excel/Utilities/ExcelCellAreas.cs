namespace OfficeIMO.Excel;

/// <summary>Areas of a sheet that answer whether they cover a cell. Asking row by row downwards costs little, however many areas there are.</summary>
internal sealed class ExcelCellAreas {
    private readonly List<(int Row, int Column, int LastRow, int LastColumn)> _areas = new();
    private readonly List<(int Row, int Column, int LastRow, int LastColumn)> _active = new();
    // The columns that the active areas cover, in order and without overlaps.
    private readonly List<(int First, int Last)> _columns = new();
    private int _next, _row = -1, _activeUntil = int.MaxValue;
    private bool _sorted;

    internal void Add(IEnumerable<(int Row, int Column, int LastRow, int LastColumn)> areas) {
        _areas.AddRange(areas);
        _sorted = false;
    }

    /// <summary>Reads the areas of a reference list such as <c>A1:B4 D2</c>. Parts that are no reference are left out.</summary>
    internal static ExcelCellAreas Parse(string? referenceList) {
        var result = new ExcelCellAreas();
        foreach (string part in (referenceList ?? string.Empty).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
            string token = part.Substring(part.LastIndexOf('!') + 1).Replace("$", string.Empty);
            if (ExcelA1.TryParseRange(token, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn))
                result._areas.Add((firstRow, firstColumn, lastRow, lastColumn));
            else if (ExcelA1.TryParseCellReferenceFast(token, out int row, out int column)) result._areas.Add((row, column, row, column));
        }
        return result;
    }

    internal bool Contains(int row, int column) {
        if (_areas.Count == 0) return false;
        if (!_sorted || row != _row) MoveTo(row);
        int low = 0, high = _columns.Count - 1;
        while (low <= high) {
            int middle = (low + high) / 2;
            if (column < _columns[middle].First) high = middle - 1;
            else if (column > _columns[middle].Last) low = middle + 1;
            else return true;
        }
        return false;
    }

    /// <summary>Every covered cell once, row by row, however much the areas overlap.</summary>
    internal IEnumerable<(int Row, int Column)> Cells() {
        for (int row = _areas.Count == 0 ? 0 : _areas.Min(static area => area.Row); row > 0;) {
            MoveTo(row);
            foreach ((int first, int last) in _columns)
                for (int column = first; column <= last; column++) yield return (row, column);
            row = _columns.Count > 0 ? row + 1 : _next < _areas.Count ? _areas[_next].Row : 0;
        }
    }

    private void MoveTo(int row) {
        if (!_sorted) _areas.Sort(static (first, second) => first.Row.CompareTo(second.Row));
        if (!_sorted || row < _row) {
            _active.Clear();
            _columns.Clear();
            _next = 0;
            _activeUntil = int.MaxValue;
            _sorted = true;
        }
        _row = row;
        bool changed = row > _activeUntil;
        if (changed) _active.RemoveAll(area => area.LastRow < row);
        for (; _next < _areas.Count && _areas[_next].Row <= row; _next++) {
            if (_areas[_next].LastRow < row) continue;
            _active.Add(_areas[_next]);
            changed = true;
        }
        if (!changed) return;
        _active.Sort(static (first, second) => first.Column.CompareTo(second.Column));
        _columns.Clear();
        _activeUntil = int.MaxValue;
        foreach ((_, int first, int lastRow, int last) in _active) {
            _activeUntil = Math.Min(_activeUntil, lastRow);
            if (_columns.Count > 0 && first <= _columns[_columns.Count - 1].Last + 1)
                _columns[_columns.Count - 1] = (_columns[_columns.Count - 1].First, Math.Max(_columns[_columns.Count - 1].Last, last));
            else _columns.Add((first, last));
        }
    }
}
