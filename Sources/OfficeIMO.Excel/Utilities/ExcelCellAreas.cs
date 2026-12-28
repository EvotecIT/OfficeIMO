namespace OfficeIMO.Excel;

/// <summary>Areas of a sheet that answer whether they cover a cell. Asking row by row downwards costs little, however many areas there are.</summary>
internal sealed class ExcelCellAreas {
    private readonly List<(int Row, int Column, int LastRow, int LastColumn)> _areas = new();
    // The columns reached so far with the last row that covers them, in order and without overlaps. An area that ends needs no
    // upkeep: its columns stay until a later area takes them or until all cells of a row are read.
    private readonly List<(int First, int Last, int Until)> _columns = new();
    private readonly List<(int First, int Last, int Until)> _pieces = new();
    private int _next, _row = -1;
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

    /// <summary>The first and the last row that an area covers. False without areas.</summary>
    internal bool TryGetRows(out int first, out int last) {
        first = int.MaxValue;
        last = 0;
        foreach ((int row, _, int lastRow, _) in _areas) {
            first = Math.Min(first, row);
            last = Math.Max(last, lastRow);
        }
        return last > 0;
    }

    /// <summary>Leaves out the cells beyond a row and a column. Returns how many are left, those in several areas counted for each.</summary>
    internal long Limit(int lastRow, int lastColumn) {
        long count = 0;
        int kept = 0;
        for (int index = 0; index < _areas.Count; index++) {
            (int row, int column, int endRow, int endColumn) = _areas[index];
            if (row > lastRow || column > lastColumn) continue;
            (int Row, int Column, int LastRow, int LastColumn) area = (row, column, Math.Min(endRow, lastRow), Math.Min(endColumn, lastColumn));
            count += (area.LastRow - row + 1L) * (area.LastColumn - column + 1L);
            _areas[kept++] = area;
        }
        _areas.RemoveRange(kept, _areas.Count - kept);
        _sorted = false;
        return count;
    }

    internal bool Contains(int row, int column) {
        if (_areas.Count == 0) return false;
        if (!_sorted || row != _row) MoveTo(row);
        int low = 0, high = _columns.Count - 1;
        while (low <= high) {
            int middle = (low + high) / 2;
            if (column < _columns[middle].First) high = middle - 1;
            else if (column > _columns[middle].Last) low = middle + 1;
            else return _columns[middle].Until >= row;
        }
        return false;
    }

    /// <summary>Every covered cell once, row by row, however much the areas overlap.</summary>
    internal IEnumerable<(int Row, int Column)> Cells() {
        for (int row = _areas.Count == 0 ? 0 : _areas.Min(static area => area.Row); row > 0;) {
            MoveTo(row);
            bool ended = false;
            foreach ((int first, int last, int until) in _columns) {
                ended |= until <= row;
                if (until < row) continue;
                for (int column = first; column <= last; column++) yield return (row, column);
            }
            if (ended) {
                int current = row;
                _columns.RemoveAll(columns => columns.Until <= current);
            }
            row = _columns.Count > 0 ? row + 1 : _next < _areas.Count ? _areas[_next].Row : 0;
        }
    }

    private void MoveTo(int row) {
        if (!_sorted) _areas.Sort(static (first, second) => first.Row.CompareTo(second.Row));
        if (!_sorted || row < _row) {
            _columns.Clear();
            _next = 0;
            _sorted = true;
        }
        _row = row;
        for (; _next < _areas.Count && _areas[_next].Row <= row; _next++) {
            (_, int first, int lastRow, int last) = _areas[_next];
            if (lastRow >= row) Cover(first, last, lastRow);
        }
    }

    private void Cover(int first, int last, int until) {
        int start = 0;
        for (int high = _columns.Count; start < high;) {
            int middle = (start + high) / 2;
            if (_columns[middle].Last < first) start = middle + 1;
            else high = middle;
        }
        _pieces.Clear();
        int end = start, next = first;
        for (; end < _columns.Count && _columns[end].First <= last; end++) {
            (int from, int to, int reached) = _columns[end];
            if (from < next) AddPiece(from, next - 1, reached);
            else if (from > next) AddPiece(next, from - 1, until);
            AddPiece(Math.Max(from, next), Math.Min(to, last), Math.Max(reached, until));
            if (to > last) AddPiece(last + 1, to, reached);
            next = to + 1;
        }
        if (next <= last) AddPiece(next, last, until);
        int kept = Math.Min(end - start, _pieces.Count);
        for (int index = 0; index < kept; index++) _columns[start + index] = _pieces[index];
        if (_pieces.Count > kept) _columns.InsertRange(start + kept, _pieces.GetRange(kept, _pieces.Count - kept));
        else _columns.RemoveRange(start + kept, end - start - kept);
    }

    private void AddPiece(int first, int last, int until) {
        int previous = _pieces.Count - 1;
        if (previous >= 0 && _pieces[previous].Until == until) _pieces[previous] = (_pieces[previous].First, last, until);
        else _pieces.Add((first, last, until));
    }
}
