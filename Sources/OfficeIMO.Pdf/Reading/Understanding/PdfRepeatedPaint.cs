namespace OfficeIMO.Pdf;

/// <summary>
/// Finds text painted again over itself, which producers do for a bolder look, a shadow or an outline.
/// A copy has the same text, size, width and direction and lies closer than repeated letters or lines can.
/// Reading keeps one text of each group and redaction removes them all, so both ask here.
/// </summary>
internal sealed class PdfRepeatedPaint {
    private const double MaximumCopyOffset = 6D;
    private readonly IReadOnlyList<PdfTextSpan> _runs;
    private readonly Action<long> _consumeWork;
    private readonly Dictionary<(string Text, long X, long Y), List<int>> _cells = new();
    private readonly Dictionary<int, int> _firstPaint = new();
    private readonly Dictionary<int, int> _kept = new();
    private readonly HashSet<int> _copies = new();
    private readonly List<int> _painted = new();

    /// <param name="runs">Runs in paint order, decoded for reading, with their font size on the page.</param>
    /// <param name="consumeWork">Counts the compared runs towards the limit of the caller.</param>
    internal PdfRepeatedPaint(IReadOnlyList<PdfTextSpan> runs, Action<long> consumeWork) {
        _runs = runs;
        _consumeWork = consumeWork;
        for (int index = 0; index < runs.Count; index++) {
            consumeWork(1L);
            Add(index);
        }
    }

    /// <summary>The runs to leave out so that each text is read once.</summary>
    internal HashSet<int> Copies => _copies;

    /// <summary>The number shared by all runs that paint the same text over itself.</summary>
    internal int GetGroup(int index) {
        while (_firstPaint.TryGetValue(index, out int first)) {
            _consumeWork(1L);
            index = first;
        }
        return index;
    }

    private void Add(int index) {
        PdfTextSpan run = _runs[index];
        string text = run.Text.Trim();
        if (text.Length == 0 || !IsFinite(run.X) || !IsFinite(run.Y) || Math.Abs(run.X) > 1E9D || Math.Abs(run.Y) > 1E9D) return;
        long cellX = (long)Math.Floor(run.X / MaximumCopyOffset), cellY = (long)Math.Floor(run.Y / MaximumCopyOffset);
        FindPainted(run, text, cellX, cellY);
        if (_painted.Count > 0) {
            int first = GetGroup(_painted[0]);
            // A step painted between two others joins them.
            for (int position = 1; position < _painted.Count; position++) {
                int other = GetGroup(_painted[position]);
                if (other == first) continue;
                _firstPaint[other] = first;
                Keep(first, _kept.TryGetValue(other, out int otherBest) ? otherBest : other);
            }
            Keep(first, index);
            _firstPaint.Add(index, first);
            // The next step of a shadow lies close to this one, but maybe not to the first.
            if (_painted.Any(near => Math.Abs(run.X - _runs[near].X) < 0.1D && Math.Abs(run.Y - _runs[near].Y) < 0.1D)) return;
        }
        if (!_cells.TryGetValue((text, cellX, cellY), out List<int>? cell)) _cells.Add((text, cellX, cellY), cell = new List<int>(1));
        cell.Add(index);
    }

    private void FindPainted(PdfTextSpan run, string text, long cellX, long cellY) {
        _painted.Clear();
        for (long x = cellX - 1; x <= cellX + 1; x++) {
            for (long y = cellY - 1; y <= cellY + 1; y++) {
                if (!_cells.TryGetValue((text, x, y), out List<int>? cell)) continue;
                _consumeWork(cell.Count);
                foreach (int candidate in cell) {
                    if (LiesOver(_runs[candidate], run)) _painted.Add(candidate);
                }
            }
        }
    }

    // The tags of a document refer to one of the copies. Without tags, the visible one is the text to keep.
    private void Keep(int first, int candidate) {
        int best = _kept.TryGetValue(first, out int chosen) ? chosen : first;
        bool keepsNew = Rank(_runs[candidate]) > Rank(_runs[best]);
        _copies.Add(keepsNew ? best : candidate);
        if (keepsNew) _kept[first] = candidate;
    }

    private static int Rank(PdfTextSpan run) => (run.IsArtifactContent ? 0 : run.MarkedContentId.HasValue ? 4 : 2) + (run.IsVisible ? 1 : 0);

    private static bool LiesOver(PdfTextSpan first, PdfTextSpan second) {
        double firstAdvance = Math.Abs(first.Advance), secondAdvance = Math.Abs(second.Advance);
        double reach = Math.Min(MaximumCopyOffset, Math.Min(second.FontSize * 0.2D, Math.Min(firstAdvance, secondAdvance) * 0.5D));
        return Math.Abs(first.X - second.X) <= reach && Math.Abs(first.Y - second.Y) <= reach &&
            Math.Abs(firstAdvance - secondAdvance) <= Math.Max(firstAdvance, secondAdvance) * 0.1D &&
            Math.Abs(first.FontSize - second.FontSize) <= second.FontSize * 0.05D &&
            Math.Abs(first.RotationDegrees - second.RotationDegrees) <= 1D;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
