namespace OfficeIMO.Excel.OpenDocument;

/// <summary>The conditional formats that a sheet lists itself, read before its cells, and what became of the style maps that repeat them.</summary>
internal sealed class OdsSheetConditions {
    /// <summary>The rules for Excel, the one that counts first in front.</summary>
    internal List<ExcelConditionalFormat> Rules { get; } = new();
    internal int Converted { get; set; }
    internal int Unsupported { get; set; }
    /// <summary>The cells of the formats that gave Excel a rule.</summary>
    internal OdsCellAreas Replaced { get; } = new();
    /// <summary>The cells of formats of which a condition is missing or incomplete in Excel.</summary>
    internal OdsCellAreas Incomplete { get; } = new();
}

/// <summary>Areas of a sheet that answer whether they cover a cell. Asking row by row downwards costs little, however many areas there are.</summary>
internal sealed class OdsCellAreas {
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
