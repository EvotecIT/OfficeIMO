using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>
/// Finds the words that a provider read in columns of vertical writing or in lines at a quarter turn. Providers report
/// upright boxes, which say nothing about the direction of the text; the order and place of the words in a line do.
/// </summary>
internal static class PdfOcrTextTurns {
    /// <summary>The ratio of height to width from which a box with several characters holds them below each other.</summary>
    private const double TallBox = 1.5D;

    /// <summary>Returns the clockwise quarter turns of each word, 1 for text that runs down the page and 3 for text that runs up, or null when all stand upright.</summary>
    internal static int[]? Find<T>(IReadOnlyList<T> words, Func<T, string> getText, Func<T, PdfLogicalVisualBounds> getBounds,
        Func<T, int> getSequence, Func<T, (string? Block, string? Paragraph, string? Line)> getLine, CancellationToken cancellationToken) {
        int[]? turns = null;
        var blocks = new Dictionary<(string?, string?), int>();
        var unnamed = new List<(PdfLogicalVisualBounds[] Line, int Turn)>();
        var single = new List<int>();
        foreach (var line in Enumerable.Range(0, words.Count).Where(index => getLine(words[index]).Line is not null).GroupBy(index => getLine(words[index]))) {
            int[] members = line.OrderBy(index => getSequence(words[index])).ToArray();
            if (members.Length == 1) {
                single.Add(members[0]);
                continue;
            }
            PdfLogicalVisualBounds[] bounds = members.Select(index => getBounds(words[index])).ToArray();
            int turn = GetLineTurn(bounds);
            if (turn == 0 || !StandBelowEachOther(members)) continue;
            foreach (int index in members) Set(index, turn);
            if (line.Key.Block is null && line.Key.Paragraph is null) unnamed.Add((bounds, turn));
            else blocks[(line.Key.Block, line.Key.Paragraph)] = turn;
        }
        foreach (int index in single) {
            cancellationToken.ThrowIfCancellationRequested();
            T word = words[index];
            if (!IsTall(word)) continue;
            var line = getLine(word);
            // Without a block or paragraph only a turned line close by says something about the word.
            if (!blocks.TryGetValue((line.Block, line.Paragraph), out int turn) && line.Block is null && line.Paragraph is null)
                turn = unnamed.FirstOrDefault(other => StandsBeside(other.Line, getBounds(word))).Turn;
            if (turn != 0) Set(index, turn);
            else if (IsIdeographic(getText(word))) Set(index, 1);
        }

        // Without lines only a word of several ideographs shows that they stand below each other.
        int[] columns = Enumerable.Range(0, words.Count).Where(index => getLine(words[index]).Line is null && IsIdeographic(getText(words[index])) && IsTall(words[index])).ToArray();
        if (columns.Length == 0) return turns;
        foreach (int index in columns) Set(index, 1);
        int[] continuing = Enumerable.Range(0, words.Count).Where(index => turns![index] == 0 && getLine(words[index]).Line is null && getText(words[index]).Length <= 2).ToArray();
        if (continuing.Length == 0) return turns;
        var places = new ColumnPlaces<int>(columns.Concat(continuing).Max(index => getBounds(words[index]).Width));
        foreach (int index in continuing) places.Add(getBounds(words[index]), index);
        // Each word found goes on with the next one: "東京", "人" and "間" are one column.
        var reached = new Queue<int>(columns);
        while (reached.Count > 0) {
            cancellationToken.ThrowIfCancellationRequested();
            int previous = reached.Dequeue();
            PdfLogicalVisualBounds bounds = getBounds(words[previous]);
            foreach (int next in places.Near(bounds).ToArray()) {
                // Words of ordinary lines can stand below each other as well, such as the numbers of a list.
                if (turns![next] != 0 || !MayShareBlock(previous, next) || !ContinuesColumn(bounds, getBounds(words[next])) ||
                    !IsIdeographic(getText(words[previous])) && !IsIdeographic(getText(words[next]))) continue;
                Set(next, 1);
                places.Remove(getBounds(words[next]), next);
                reached.Enqueue(next);
            }
        }
        return turns;

        bool MayShareBlock(int first, int second) {
            var one = getLine(words[first]);
            var other = getLine(words[second]);
            return MayBeSame(one.Block, other.Block) && MayBeSame(one.Paragraph, other.Paragraph);
        }

        void Set(int index, int turn) => (turns ??= new int[words.Count])[index] = turn;

        // A provider can also give two ordinary lines as one. Their words are wide, while those of a turned line are tall.
        bool StandBelowEachOther(int[] members) {
            int[] several = members.Where(index => getText(words[index]).Length > 1).ToArray();
            return several.Length == 0
                ? members.All(index => IsIdeographic(getText(words[index])))
                : several.Count(index => getBounds(words[index]) is var bounds && bounds.Height > bounds.Width) * 2 > several.Length;
        }

        bool IsTall(T word) {
            PdfLogicalVisualBounds bounds = getBounds(word);
            return getText(word).Length > 1 && bounds.Height > bounds.Width * TallBox;
        }
    }

    /// <summary>Names the corners of an upright box after the text in it, so that its lower edge is the baseline.</summary>
    internal static PdfSelectionQuad Turn(PdfSelectionQuad box, int turn) => turn switch {
        1 => new PdfSelectionQuad(box.TopRight, box.BottomRight, box.BottomLeft, box.TopLeft),
        3 => new PdfSelectionQuad(box.BottomLeft, box.TopLeft, box.TopRight, box.BottomRight),
        _ => box
    };

    /// <summary>Places the words that are not in a line of the provider in columns, from right to left.</summary>
    internal static IReadOnlyList<Column> BuildColumns(IEnumerable<PdfRecognizedWord> source, CancellationToken cancellationToken) {
        PdfRecognizedWord[] words = source.OrderBy(static word => word.ReadingBounds.Top).ToArray();
        if (words.Length == 0) return Array.Empty<Column>();
        var columns = new List<Column>();
        var places = new ColumnPlaces<Column>(words.Max(static word => word.ReadingBounds.Width));
        foreach (PdfRecognizedWord word in words) {
            cancellationToken.ThrowIfCancellationRequested();
            Column? column = places.Near(word.ReadingBounds).FirstOrDefault(candidate => MayBeSame(candidate.BlockId, word.BlockId) &&
                MayBeSame(candidate.ParagraphId, word.ParagraphId) && ContinuesColumn(candidate.Last.ReadingBounds, word.ReadingBounds));
            if (column is null) columns.Add(column = new Column());
            else places.Remove(column.Last.ReadingBounds, column);
            column.Words.Add(word);
            column.BlockId ??= word.BlockId;
            column.ParagraphId ??= word.ParagraphId;
            places.Add(word.ReadingBounds, column);
        }

        // Columns that start above the middle of the first one stand beside it. The others are in a row of columns further down.
        var ordered = new List<Column>(columns.Count);
        for (int start = 0, end; start < columns.Count; start = end) {
            double middle = (columns[start].Words[0].ReadingBounds.Top + columns[start].Last.ReadingBounds.Bottom) / 2D;
            for (end = start + 1; end < columns.Count && columns[end].Words[0].ReadingBounds.Top < middle;) end++;
            ordered.AddRange(columns.GetRange(start, end - start).OrderByDescending(static column => column.Words.Max(static word => word.ReadingBounds.Right)));
        }
        return ordered;
    }

    /// <summary>A column of words, with the block and the paragraph that the provider named for any of them.</summary>
    internal sealed class Column {
        internal List<PdfRecognizedWord> Words { get; } = new();
        internal PdfRecognizedWord Last => Words[Words.Count - 1];
        internal string? BlockId { get; set; }
        internal string? ParagraphId { get; set; }
    }

    // A provider doesn't have to name the block or paragraph of every word.
    private static bool MayBeSame(string? first, string? second) => first is null || second is null || first == second;

    private static int GetLineTurn(PdfLogicalVisualBounds[] line) {
        bool down = true, up = true;
        for (int index = 1; index < line.Length; index++) {
            PdfLogicalVisualBounds previous = line[index - 1], next = line[index];
            double shared = Math.Min(previous.Right, next.Right) - Math.Max(previous.Left, next.Left);
            if (shared < Math.Min(previous.Width, next.Width) * 0.5D) return 0;
            double overlap = Math.Min(previous.Height, next.Height) * 0.25D;
            down &= next.Top >= previous.Bottom - overlap;
            up &= next.Bottom <= previous.Top + overlap;
        }
        return down ? 1 : up ? 3 : 0;
    }

    // The lines of a paragraph stand about one line apart, across the text as well as at its ends.
    private static bool StandsBeside(PdfLogicalVisualBounds[] line, PdfLogicalVisualBounds word) {
        double reach = line.Max(static part => part.Width) * 1.5D;
        return Math.Max(line.Min(static part => part.Left) - word.Right, word.Left - line.Max(static part => part.Right)) <= reach &&
            Math.Max(line.Min(static part => part.Top) - word.Bottom, word.Top - line.Max(static part => part.Bottom)) <= reach;
    }

    private static bool ContinuesColumn(PdfLogicalVisualBounds previous, PdfLogicalVisualBounds next) {
        double width = Math.Max(previous.Width, next.Width);
        double gap = Math.Max(next.Top - previous.Bottom, previous.Top - next.Bottom);
        return Math.Abs((previous.Left + previous.Right) - (next.Left + next.Right)) <= width && gap <= width * 1.25D && gap >= -width * 0.5D;
    }

    /// <summary>Finds what stands near a place on the page without looking at the rest of it.</summary>
    private sealed class ColumnPlaces<T> {
        private readonly Dictionary<(long X, long Y), List<T>> _cells = new();
        private readonly double _size;

        /// <param name="maximumWidth">The widest box, which limits how far apart two boxes of one column are.</param>
        internal ColumnPlaces(double maximumWidth) => _size = Math.Max(0.01D, maximumWidth * 1.25D);

        // A box goes on at its upper or at its lower end.
        internal void Add(PdfLogicalVisualBounds bounds, T item) {
            (long X, long Y) top = GetCell(bounds, bounds.Top), bottom = GetCell(bounds, bounds.Bottom);
            AddTo(top, item);
            if (bottom != top) AddTo(bottom, item);
        }

        internal void Remove(PdfLogicalVisualBounds bounds, T item) {
            if (_cells.TryGetValue(GetCell(bounds, bounds.Top), out List<T>? items)) items.Remove(item);
            if (_cells.TryGetValue(GetCell(bounds, bounds.Bottom), out items)) items.Remove(item);
        }

        internal IEnumerable<T> Near(PdfLogicalVisualBounds bounds) {
            (long x, long top) = GetCell(bounds, bounds.Top);
            long bottom = GetCell(bounds, bounds.Bottom).Y;
            for (long column = x - 1; column <= x + 1; column++) {
                for (long row = top - 1; row <= bottom + 1; row++) {
                    // Only the cells at both ends of a tall box matter.
                    if (row == top + 2 && row < bottom - 1) row = bottom - 1;
                    if (!_cells.TryGetValue((column, row), out List<T>? items)) continue;
                    foreach (T item in items) yield return item;
                }
            }
        }

        private (long X, long Y) GetCell(PdfLogicalVisualBounds bounds, double y) =>
            ((long)Math.Floor((bounds.Left + bounds.Right) / 2D / _size), (long)Math.Floor(y / _size));

        private void AddTo((long, long) cell, T item) {
            if (!_cells.TryGetValue(cell, out List<T>? items)) _cells.Add(cell, items = new List<T>());
            items.Add(item);
        }
    }

    private static bool IsIdeographic(string text) => text.Any(PdfVerticalText.IsUprightCharacter);
}
