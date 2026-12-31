namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    /// <summary>One line of the text in a table cell.</summary>
    internal readonly record struct CellLine(string Text, double Start, double End);

    /// <summary>
    /// Whether the cells of a column break words in two. A word too long for its column fills the line to the last letter
    /// and goes on in lower case on the next. One such line can be chance, so several different words have to show it.
    /// </summary>
    internal static bool BreaksWords(IReadOnlyList<List<CellLine>> cells, Func<int, double> rightEdge, int minimumWords) {
        var words = new HashSet<string>(StringComparer.Ordinal);
        int broken = 0, whole = 0;
        for (int cell = 0; cell < cells.Count; cell++) {
            double edge = rightEdge(cell);
            for (int index = 0; index + 1 < cells[cell].Count; index++) {
                if (!GoesOn(cells[cell][index], cells[cell][index + 1])) continue;
                if (FillsLine(cells[cell][index], edge)) {
                    broken++;
                    words.Add(cells[cell][index].Text + cells[cell][index + 1].Text);
                } else whole++;
            }
        }
        return words.Count >= minimumWords && broken > whole * 2;
    }

    private static void AddWrappedCell(List<(int Row, List<CellLine> Lines)>?[] columns, int row, int column, List<TextLayoutEngine.TextLine> lines) =>
        (columns[column] ??= new List<(int Row, List<CellLine> Lines)>()).Add((row,
            lines.ConvertAll(static line => new CellLine(line.Text.Trim(), line.XStart, line.XEnd))));

    /// <summary>Joins the words that the columns of a grid break in two.</summary>
    private static void JoinBrokenWords(string[][] rows, List<(int Row, List<CellLine> Lines)>?[] columns, double[] x) {
        for (int column = 0; column < columns.Length; column++) {
            if (columns[column] is not { } wrapped) continue;
            // The text keeps as far from the right side of its cell as from the left one.
            double inset = wrapped.Min(static cell => cell.Lines.Min(static line => line.Start)) - x[column];
            double edge = x[column + 1] - Math.Max(0D, inset);
            if (!BreaksWords(wrapped.ConvertAll(static cell => cell.Lines), _ => edge, minimumWords: 2)) continue;
            foreach ((int row, List<CellLine> lines) in wrapped) rows[row][column] = JoinLines(lines, edge);
        }
    }

    internal static string JoinLines(List<CellLine> lines, double rightEdge) {
        var text = new System.Text.StringBuilder();
        for (int index = 0; index < lines.Count; index++) {
            if (index > 0 && !(GoesOn(lines[index - 1], lines[index]) && FillsLine(lines[index - 1], rightEdge))) text.Append(' ');
            text.Append(lines[index].Text.Trim());
        }
        return text.ToString().Trim();
    }

    private static bool GoesOn(CellLine line, CellLine next) {
        string text = line.Text.Trim(), following = next.Text.Trim();
        return text.Length >= 2 && following.Length >= 2 && char.IsLetter(text[text.Length - 1]) && char.IsLower(following[0]) &&
            char.IsLetter(following[1]) && !text.Any(char.IsWhiteSpace);
    }

    // Not even one more letter would have fitted.
    private static bool FillsLine(CellLine line, double rightEdge) =>
        line.End > line.Start && rightEdge - line.End < (line.End - line.Start) / line.Text.Trim().Length * 1.3D;
}
