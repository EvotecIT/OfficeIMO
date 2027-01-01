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
        Func<T, int> getSequence, Func<T, (string? Block, string? Paragraph, string? Line)> getLine) {
        int[]? turns = null;
        var blocks = new Dictionary<(string?, string?), int>();
        var single = new List<int>();
        foreach (var line in Enumerable.Range(0, words.Count).Where(index => getLine(words[index]).Line is not null).GroupBy(index => getLine(words[index]))) {
            int[] members = line.OrderBy(index => getSequence(words[index])).ToArray();
            if (members.Length == 1) {
                single.Add(members[0]);
                continue;
            }
            int turn = GetLineTurn(members.Select(index => getBounds(words[index])).ToArray());
            if (turn == 0 || !StandBelowEachOther(members)) continue;
            foreach (int index in members) Set(index, turn);
            blocks[(line.Key.Block, line.Key.Paragraph)] = turn;
        }
        foreach (int index in single) {
            T word = words[index];
            if (!IsTall(word)) continue;
            var line = getLine(word);
            if (blocks.TryGetValue((line.Block, line.Paragraph), out int turn)) Set(index, turn);
            else if (IsIdeographic(getText(word))) Set(index, 1);
        }

        // Without lines only a word of several ideographs shows that they stand below each other.
        int[] columns = Enumerable.Range(0, words.Count).Where(index => getLine(words[index]).Line is null && IsIdeographic(getText(words[index])) && IsTall(words[index])).ToArray();
        if (columns.Length == 0) return turns;
        foreach (int index in columns) Set(index, 1);
        for (int index = 0; index < words.Count; index++) {
            if (turns![index] != 0 || getLine(words[index]).Line is not null || getText(words[index]).Length > 2) continue;
            PdfLogicalVisualBounds bounds = getBounds(words[index]);
            if (columns.Any(column => ContinuesColumn(getBounds(words[column]), bounds))) Set(index, 1);
        }
        return turns;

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
    internal static IEnumerable<IReadOnlyList<PdfRecognizedWord>> BuildColumns(IEnumerable<PdfRecognizedWord> words) {
        var columns = new List<List<PdfRecognizedWord>>();
        foreach (PdfRecognizedWord word in words.OrderBy(static word => word.ReadingBounds.Top)) {
            List<PdfRecognizedWord>? column = columns.Find(candidate => ContinuesColumn(candidate[candidate.Count - 1].ReadingBounds, word.ReadingBounds));
            if (column is null) columns.Add(column = new List<PdfRecognizedWord>());
            column.Add(word);
        }
        return columns.OrderByDescending(static column => column.Max(static word => word.ReadingBounds.Right));
    }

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

    private static bool ContinuesColumn(PdfLogicalVisualBounds previous, PdfLogicalVisualBounds next) {
        double width = Math.Max(previous.Width, next.Width);
        double gap = Math.Max(next.Top - previous.Bottom, previous.Top - next.Bottom);
        return Math.Abs((previous.Left + previous.Right) - (next.Left + next.Right)) <= width && gap <= width * 1.25D && gap >= -width * 0.5D;
    }

    private static bool IsIdeographic(string text) => text.Any(PdfVerticalText.IsUprightCharacter);
}
