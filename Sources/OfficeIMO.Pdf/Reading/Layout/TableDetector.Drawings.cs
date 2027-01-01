using System.Globalization;

namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    // A year next to a year steps by one as the marks of an axis do.
    private const double EarliestYear = 1900D, LatestYear = 2100D;

    /// <summary>
    /// Whether the lines are the text of something drawn or set in place: a formula, the marks of an axis, the legend or the
    /// bars of a chart, or a list that goes on in the next column.
    /// </summary>
    private static bool BelongsToDrawing(List<RegionLine> lines, double[]? x, PdfPageTableCandidates candidates) {
        candidates.Context.ConsumeWork(lines.Sum(static line => (long)line.Words.Count) * 4L);
        if (StacksMarks(lines) || HoldsBars(lines, candidates)) return true;
        return x is not null && (HoldsAxisMarks(lines, x) || ListsInColumns(lines, x) || HoldsLegend(lines, x, candidates));
    }

    /// <summary>
    /// Fractions, limits and raised signs put lines closer together than lines of text can be, and what they hold is short.
    /// Cells centred beside taller ones overlap too, but are made of words and amounts.
    /// </summary>
    private static bool StacksMarks(List<RegionLine> lines) {
        int overlapping = 0, rows = 1, words = 0, marks = 0, formulaRows = 0;
        bool inFormula = false;
        for (int index = 0; index < lines.Count; index++) {
            RegionLine line = lines[index];
            if (index > 0) {
                if (lines[index - 1].Y - line.Y < Math.Max(lines[index - 1].FontSize, line.FontSize) * 0.75D) overlapping++;
                else {
                    rows++;
                    inFormula = false;
                }
            }
            foreach (NumberPiece word in line.Words) {
                words++;
                if (word.Text.Length <= 3) marks++;
                if (!inFormula && HoldsFormulaSign(word.Text)) {
                    inFormula = true;
                    formulaRows++;
                }
            }
        }
        if (overlapping == 0 || overlapping * 2 < lines.Count - 1 || marks * 2 < words) return false;
        return formulaRows * 2 >= rows || rows <= 3 && overlapping >= rows && marks * 5 >= words * 4;
    }

    // Signs of comparison stand beside the amounts of a table, and a plus or minus sign before them.
    private static bool HoldsFormulaSign(string text) {
        for (int index = 0; index < text.Length; index++) {
            if (text[index] is '<' or '>' or '+' or '|' or '~' or '\u00B1' or '\u2212' or '\u2264' or '\u2265' or '\u00AC') continue;
            UnicodeCategory category = CharUnicodeInfo.GetUnicodeCategory(text, index);
            // Glyphs of formula fonts without a name of their own are read as private characters.
            if (category is UnicodeCategory.MathSymbol or UnicodeCategory.PrivateUse || text[index] is >= '\u0370' and <= '\u03FF' && text.Length <= 3) return true;
        }
        return false;
    }

    /// <summary>
    /// Whether a column is the scale of an axis, from the highest mark down, or one of the cells holds an axis from end to end.
    /// The charts of a row of charts have the same marks beside each other.
    /// </summary>
    private static bool HoldsAxisMarks(List<RegionLine> lines, double[] x) {
        int columnCount = x.Length - 1, same = 0;
        var columns = new List<string>[columnCount];
        var letters = new int[columnCount];
        var named = new int[columnCount];
        for (int column = 0; column < columnCount; column++) columns[column] = new List<string>();
        foreach (RegionLine line in lines) {
            NumberPiece?[] cells = line.GetCells(x);
            for (int column = 0; column < columnCount; column++) {
                if (cells[column] is not { } cell) continue;
                string[] parts = cell.Text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
                if (CountEvenSteps(parts) >= 4 || parts.Length <= 2 && Array.Exists(parts, HoldsJoinedMarks)) return true;
                columns[column].AddRange(parts);
                letters[column] += cell.Text.Count(char.IsLetter);
                if (Array.Exists(cells, other => other is { } text && text.From != cell.From && text.Text.Any(char.IsLetter))) named[column]++;
            }
            if (cells[0] is { } first && TryReadMark(first.Text, out _) && Array.TrueForAll(cells, cell => cell is { } other && other.Text == first.Text)) same++;
        }
        if (same >= 3 && same * 4 >= lines.Count * 3 || IsAxis(lines[lines.Count - 1])) return true;
        for (int column = 0; column < columnCount; column++) {
            List<string> marks = columns[column];
            if (marks.Count < 3 || CountEvenSteps(marks) < marks.Count || !TryReadMark(marks[0], out double top) || !TryReadMark(marks[1], out double next) || top <= next) continue;
            // Grades have what they mean beside each of them. Marks beside whole lines of text are a scale.
            if (marks.Count >= 4 && named[column] < marks.Count || letters.Where((_, other) => other != column).All(count => count >= lines.Count * 25)) return true;
        }
        return false;
    }

    // The line below a chart: nothing but marks at even steps, or the powers of ten. The last row of a table has a name.
    private static bool IsAxis(RegionLine line) {
        if (line.Words.Count < 4 || !line.Words.TrueForAll(static word => TryReadMark(word.Text, out _))) return false;
        return CountEvenSteps(line.Words.ConvertAll(static word => word.Text)) >= 4 || line.Words.Count(static word => word.Text == "10") * 2 >= line.Words.Count;
    }

    // The most numbers in a row that differ by the same amount, years apart.
    internal static int CountEvenSteps(IReadOnlyList<string> parts) {
        int best = 0, run = 0;
        double previous = 0D, step = 0D;
        foreach (string part in parts) {
            if (!TryReadMark(part, out double value)) {
                run = 0;
                continue;
            }
            double difference = value - previous;
            bool years = Math.Abs(difference) == 1D && value is >= EarliestYear and <= LatestYear;
            if (run == 0 || difference == 0D || years) run = 1;
            else if (run > 1 && Math.Abs(difference - step) <= Math.Abs(step) * 0.01D) run++;
            else run = 2;
            step = difference;
            previous = value;
            best = Math.Max(best, run);
        }
        return best;
    }

    internal static bool IsScaleMark(string text) => TryReadMark(text, out _);

    private static bool TryReadMark(string text, out double value) {
        text = text.Trim().Replace('\u2212', '-').Replace('\u2013', '-');
        int comma = text.IndexOf(',');
        // A comma parts thousands when three digits follow it.
        text = comma > 0 && text.Length - text.LastIndexOf(',') == 4 && text.IndexOf('.') < 0 ? text.Replace(",", string.Empty) : text.Replace(',', '.');
        return double.TryParse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out value);
    }

    private static long ReadDigits(string text, int start, int count) {
        long value = 0;
        for (int index = start; index < start + count; index++) value = value * 10 + text[index] - '0';
        return value;
    }

    // "5004003002001000": the marks of an axis without the spaces between them.
    private static bool HoldsJoinedMarks(string text) {
        if (text.Length < 8 || !text.All(static character => character is >= '0' and <= '9')) return false;
        for (int first = 1; first <= 5; first++) {
            for (int second = 1; second <= 5 && first + second < text.Length; second++) {
                if (text[0] == '0' && first > 1 || text[first] == '0' && second > 1) continue;
                long value = ReadDigits(text, 0, first), next = ReadDigits(text, first, second);
                long step = next - value;
                if (step == 0 || Math.Abs(step) == 1 && value >= EarliestYear && value <= LatestYear) continue;
                int position = first + second, marks = 2;
                while (position < text.Length) {
                    next += step;
                    if (next < 0) break;
                    string mark = next.ToString(CultureInfo.InvariantCulture);
                    if (string.CompareOrdinal(text, position, mark, 0, mark.Length) != 0) break;
                    position += mark.Length;
                    marks++;
                }
                if (position == text.Length && marks >= 4) return true;
            }
        }
        return false;
    }

    /// <summary>Whether every column is a list of its own, its entries set off by bullets or numbers.</summary>
    private static bool ListsInColumns(List<RegionLine> lines, double[] x) {
        for (int column = 0; column < x.Length - 1; column++) {
            int filled = 0, marked = 0;
            foreach (RegionLine line in lines) {
                if (line.GetCells(x)[column] is not { } cell) continue;
                bool starts = StartsListEntry(cell.Text);
                if (filled++ == 0 && !starts) return false;
                if (starts) marked++;
            }
            if (marked < 2 || marked * 3 < filled) return false;
        }
        return true;
    }

    private static bool StartsListEntry(string text) {
        int digits = 0;
        while (digits < text.Length && char.IsDigit(text[digits])) digits++;
        int after = digits == 0 ? 1 : digits + 1;
        if (text.Length <= after || !text.Skip(after).Any(char.IsLetter)) return false;
        if (digits == 0) return IsBullet(text.Substring(0, 1)) || text[0] is '-' or '\u2212' or '\u2013' or '*' && text[1] == ' ';
        string rest = text.Substring(after).TrimStart();
        return digits <= 2 && text[digits] is '.' or ')' or '-' or '\u2013' && rest.Length > 0 && char.IsLetter(rest[0]);
    }

    /// <summary>Whether the page draws a bar for the amounts of the rows: from one edge on, as long as the amount is large.</summary>
    private static bool HoldsBars(List<RegionLine> lines, PdfPageTableCandidates candidates) {
        // Charts side by side have an amount at each of their bars. A table with bars in one column has others without.
        bool sideBySide = lines.Exists(static line => line.Phrases.Count > 2);
        double left = lines.Min(static line => line.Words[0].From), right = lines.Max(static line => line.Words[line.Words.Count - 1].To);
        var bars = new List<(double Length, double Value, double Left)>();
        int amounts = 0;
        foreach (RegionLine line in lines) {
            // The amounts stand at the ends of the bars, seldom below each other.
            for (int index = sideBySide ? 0 : line.Words.Count - 1; index < line.Words.Count; index++) {
                NumberPiece word = line.Words[index];
                if (!TryReadMark(word.Text.TrimEnd('%'), out double value) || value <= 0D) continue;
                amounts++;
                if (candidates.GetFills().Count == 0) return false;
                foreach (PdfTableFill fill in candidates.GetVisibleFills(line.Middle)) {
                    if (fill.Top - fill.Bottom > line.FontSize * 4D || fill.Right < left || fill.Left > right) continue;
                    if (sideBySide && (fill.Left > word.From || fill.Right < word.From - line.FontSize * 2D)) continue;
                    bars.Add((fill.Right - fill.Left, value, fill.Left));
                }
            }
        }
        if (amounts < 3) return false;
        // Shading behind the rows is as wide in each of them.
        List<int> charts = bars.GroupBy(static bar => Math.Round(bar.Left / 2D)).Where(HasOneScale).Select(static group => group.Count()).ToList();
        return sideBySide ? charts.Count > 1 && charts.Sum() * 4 >= amounts * 3 : charts.Exists(count => count * 4 >= amounts * 3);

        static bool HasOneScale(IEnumerable<(double Length, double Value, double Left)> group) {
            List<double> scales = group.Select(static bar => bar.Length / bar.Value).ToList();
            if (scales.Count < 3) return false;
            double spread = group.Max(static bar => bar.Length) / group.Min(static bar => bar.Length) - 1D, error = scales.Max() / scales.Min() - 1D;
            return spread > 0.03D && error <= Math.Min(spread * 0.5D, 0.15D);
        }
    }

    /// <summary>Whether a small box in a colour of its own stands before each of the names, as in the legend of a chart.</summary>
    private static bool HoldsLegend(List<RegionLine> lines, double[] x, PdfPageTableCandidates candidates) {
        if (x.Length != 3 || lines.Count > 12) return false;
        if (candidates.GetFills().Count < 3) return false;
        var colors = new HashSet<OfficeColor>();
        var named = new int[2];
        var keyed = new int[2];
        foreach (RegionLine line in lines) {
            NumberPiece?[] cells = line.GetCells(x);
            List<PdfTableFill> fills = candidates.GetVisibleFills(line.Middle);
            for (int column = 0; column < 2; column++) {
                if (cells[column] is not { } cell || !cell.Text.Any(char.IsLetter)) continue;
                named[column]++;
                PdfTableFill box = fills.Find(fill => fill.Right <= cell.From + 1D && fill.Right > cell.From - line.FontSize * 2D &&
                    fill.Top - fill.Bottom <= line.FontSize * 1.3D && fill.Right - fill.Left <= line.FontSize * 2.5D);
                if (box.Right > box.Left && colors.Add(box.Color)) keyed[column]++;
            }
        }
        return keyed[0] + keyed[1] >= 3 && keyed[0] * 3 >= named[0] * 2 && keyed[1] * 3 >= named[1] * 2;
    }

    /// <summary>
    /// Whether the rules are the grid lines of a chart: most rows between them are empty and no line of names stands above.
    /// </summary>
    private static bool IsChartGrid(PdfStructuredTable table) {
        if (table.Rows.Count < 4) return false;
        int empty = 0, full = 0;
        foreach (string[] row in table.Rows) {
            int filled = row.Count(static cell => !string.IsNullOrWhiteSpace(cell));
            if (filled == 0) empty++;
            if (filled * 2 < row.Length) continue;
            full++;
            if (row.Count(static cell => PdfUnicodeScalarAnalysis.ContainsLetter(cell)) * 2 >= row.Length) return false;
        }
        // Blank rows between filled ones are left open in a table. A chart has its marks in a few of its cells.
        if (table.HasClosedCells && full * 2 > table.Rows.Count) return false;
        return empty * 5 >= table.Rows.Count * 2 && table.Rows.Any(static row => row.Any(static cell => IsFigure(cell)));
    }

    /// <summary>
    /// Whether one of the columns is a piece of a paragraph beside a figure: full lines at the spacing of a text, which go
    /// on above or below the table where the other columns have ended.
    /// </summary>
    private static bool CutsParagraph(List<RegionLine> lines, double[] x, List<RegionLine> page, PdfUnderstandingPageContext context) {
        for (int column = 0; column < x.Length - 1; column++) {
            var texts = new List<(double Y, double From, double To)>();
            foreach (RegionLine line in lines) {
                if (line.GetCells(x)[column] is { } cell && cell.Text.Count(char.IsLetter) * 2 > cell.Text.Length) texts.Add((line.Y, cell.From, cell.To));
            }
            if (texts.Count < 2) continue;
            double fontSize = lines.Max(static line => line.FontSize), left = texts.Min(static text => text.From);
            texts.RemoveAll(text => text.From > left + 1D);
            double width = texts.Max(static text => text.To) - left;
            if (texts.Count < 2 || width < fontSize * 15D || texts.Count(text => text.To - left >= width * 0.75D) * 4 < texts.Count * 3) continue;
            double pitch = double.MaxValue, widest = 0D;
            for (int index = 1; index < texts.Count; index++) {
                pitch = Math.Min(pitch, texts[index - 1].Y - texts[index].Y);
                widest = Math.Max(widest, texts[index - 1].Y - texts[index].Y);
            }
            if (pitch > fontSize * 1.6D || widest > pitch * 1.1D) continue;
            context.ConsumeWork(page.Count * 2L);
            int first = page.FindIndex(line => line.Y < texts[0].Y + 0.5D), last = page.FindLastIndex(line => line.Y > texts[texts.Count - 1].Y - 0.5D);
            if (CountOutside(first - 1, -1, texts[0].Y) + CountOutside(last + 1, 1, texts[texts.Count - 1].Y) >= 2) return true;

            int CountOutside(int index, int direction, double y) {
                int count = 0;
                for (; index >= 0 && index < page.Count && Math.Abs(page[index].Y - y) <= pitch * 1.1D; index += direction) {
                    context.ConsumeWork(page[index].Words.Count);
                    if (Math.Abs(Math.Abs(page[index].Y - y) - pitch) > pitch * 0.1D) continue;
                    if (page[index].Phrases.Find(phrase => Math.Abs(phrase.From - left) <= 1D) is not { Text.Length: > 0 } text || text.To - left < width * 0.75D) continue;
                    count++;
                    y = page[index].Y;
                }
                return count;
            }
        }
        return false;
    }

    /// <summary>Whether two lines hold no more than names above each other, or figures without a name: the head of a table or a piece of a chart.</summary>
    private static bool NamesNoRow(List<RegionLine> lines, double[] x) => lines.Count == 2 && !lines.Exists(line => {
        NumberPiece?[] cells = line.GetCells(x);
        return cells[0] is { } name && name.Text.Any(char.IsLetter) && cells.Skip(1).Any(static cell => cell is { } value && IsFigure(value.Text));
    });
}
