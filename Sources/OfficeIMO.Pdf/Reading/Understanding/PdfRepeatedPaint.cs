namespace OfficeIMO.Pdf;

/// <summary>
/// Finds text painted again over itself, which producers do for a bolder look, a shadow or an outline.
/// A copy has the same text, size, width and direction and lies closer than repeated letters or lines can.
/// Spaces around the text do not count, because padded values can start at one point and stand apart.
/// Reading keeps one text of each group and redaction removes them all, so both ask here.
/// </summary>
internal sealed class PdfRepeatedPaint {
    private const double MaximumCopyOffset = 6D;
    private readonly IReadOnlyList<PdfTextSpan> _runs;
    private readonly Action<long> _consumeWork;
    private readonly Dictionary<(int Text, long X, long Y), List<int>> _cells = new();
    private readonly Dictionary<string, int> _texts = new(StringComparer.Ordinal);
    private readonly Dictionary<int, int> _firstPaint = new();
    private readonly Dictionary<int, int> _kept = new();
    private readonly HashSet<int> _copies = new();
    private readonly List<int> _painted = new();
    private readonly (double X, double Y, double Length)[] _places;

    /// <param name="runs">Runs in paint order, decoded for reading, with their font size on the page.</param>
    /// <param name="consumeWork">Counts the compared runs towards the limit of the caller.</param>
    internal PdfRepeatedPaint(IReadOnlyList<PdfTextSpan> runs, Action<long> consumeWork) {
        _runs = runs;
        _consumeWork = consumeWork;
        _places = new (double X, double Y, double Length)[runs.Count];
        for (int index = 0; index < runs.Count; index++) {
            consumeWork(1L);
            _places[index] = GetPlace(runs[index]);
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

    /// <summary>The distance between the first visible characters of two runs.</summary>
    internal (double X, double Y) GetOffset(int from, int to) => (_places[to].X - _places[from].X, _places[to].Y - _places[from].Y);

    private static (double X, double Y, double Length) GetPlace(PdfTextSpan run) {
        // Decoded text has no spaces at its ends, but the run still starts and ends with them.
        double start = 0D, length = Math.Abs(run.Advance);
        if (run.LeadingTrimmedCharacterBoundaries is { Length: > 1 } boundaries) {
            start = boundaries[0];
            length = boundaries[boundaries.Length - 1] - start;
        } else if (run.CharacterAdvances is { } advances && advances.Count == run.Text.Length) {
            double sum = 0D;
            for (int index = 0; index < advances.Count; index++) sum += advances[index];
            length = Math.Abs(sum);
        }
        double radians = run.RotationDegrees * Math.PI / 180D;
        return (run.X + start * Math.Cos(radians), run.Y + start * Math.Sin(radians), length);
    }

    private void Add(int index) {
        PdfTextSpan run = _runs[index];
        string text = run.Text.Trim();
        (double x, double y, _) = _places[index];
        if (text.Length == 0 || !IsFinite(x) || !IsFinite(y) || Math.Abs(x) > 1E9D || Math.Abs(y) > 1E9D) return;
        long cellX = (long)Math.Floor(x / MaximumCopyOffset), cellY = (long)Math.Floor(y / MaximumCopyOffset);
        // Most texts of a page occur once, and a new text has no copy to look for.
        _painted.Clear();
        if (_texts.TryGetValue(text, out int textId)) FindPainted(index, textId, cellX, cellY);
        else _texts.Add(text, textId = _texts.Count);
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
            if (_painted.Any(near => Math.Abs(x - _places[near].X) < 0.1D && Math.Abs(y - _places[near].Y) < 0.1D)) return;
        }
        if (!_cells.TryGetValue((textId, cellX, cellY), out List<int>? cell)) _cells.Add((textId, cellX, cellY), cell = new List<int>(1));
        cell.Add(index);
    }

    private void FindPainted(int index, int text, long cellX, long cellY) {
        for (long x = cellX - 1; x <= cellX + 1; x++) {
            for (long y = cellY - 1; y <= cellY + 1; y++) {
                if (!_cells.TryGetValue((text, x, y), out List<int>? cell)) continue;
                _consumeWork(cell.Count);
                foreach (int candidate in cell) {
                    if (LiesOver(candidate, index)) _painted.Add(candidate);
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

    private bool LiesOver(int firstIndex, int secondIndex) {
        PdfTextSpan first = _runs[firstIndex], second = _runs[secondIndex];
        double firstLength = _places[firstIndex].Length, secondLength = _places[secondIndex].Length;
        double reach = Math.Min(MaximumCopyOffset, Math.Min(second.FontSize * 0.2D, Math.Min(firstLength, secondLength) * 0.5D));
        (double x, double y) = GetOffset(firstIndex, secondIndex);
        return Math.Abs(x) <= reach && Math.Abs(y) <= reach &&
            Math.Abs(firstLength - secondLength) <= Math.Max(firstLength, secondLength) * 0.1D &&
            Math.Abs(first.FontSize - second.FontSize) <= second.FontSize * 0.05D &&
            Math.Abs(first.RotationDegrees - second.RotationDegrees) <= 1D;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
}
