namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    /// <summary>
    /// Adds the row of years above a table of figures when it stands apart from the rows, as in statistics that set
    /// "2022" and "2023" over their amounts. A year looks like a value, so the label rows found earlier leave it out.
    /// Every year must stand over a column of figures of its own, and other text only over the labels.
    /// </summary>
    private static void AttachYearRows(List<PdfStructuredTable> tables, List<List<TextLayoutEngine.TextLine>> bands,
        double? pageHeight, Action<long>? consumeWork, Action? cancellationCheck) {
        HashSet<PdfTextSpan>? owned = null;
        foreach (PdfStructuredTable table in tables) {
            cancellationCheck?.Invoke();
            if (string.Equals(table.Kind, "leaders", StringComparison.Ordinal) || table.Columns.Count < 2 || table.SourceLines.Count < 2) continue;
            double top = table.SourceLines.Max(static line => line.Y);
            double fontSize = table.SourceLines.Max(static line => line.Spans.Count == 0 ? 0D : line.Spans.Max(static span => span.FontSize));
            double reach = fontSize * 2.4D;
            var above = new List<TextLayoutEngine.TextLine>();
            bool hasDigits = false;
            foreach (List<TextLayoutEngine.TextLine> band in bands) {
                consumeWork?.Invoke(band.Count + 1L);
                foreach (TextLayoutEngine.TextLine line in band) {
                    if (line.Y <= top + 0.5D || line.Y - top > reach * 2D || string.IsNullOrWhiteSpace(line.Text)) continue;
                    above.Add(line);
                    hasDigits = hasDigits || line.Text.Any(char.IsDigit);
                }
            }
            if (!hasDigits) continue;
            if (owned is null) {
                owned = new HashSet<PdfTextSpan>();
                foreach (PdfStructuredTable other in tables) {
                    consumeWork?.Invoke(other.SourceRuns.Count + 1L);
                    owned.UnionWith(other.SourceRuns);
                }
            }
            (double From, double To)?[] figures = GetFigureColumns(table, owned, consumeWork);
            int firstFigure = Array.FindIndex(figures, static column => column is not null);
            if (firstFigure < 0) continue;

            // The lines include some with partly clipped text, which must not reach a cell in full.
            // Footnote marks of the row below are raised above it. They are smaller than the text they belong to.
            List<PdfTextSpan> text = above.SelectMany(static line => line.Spans)
                .Where(span => span.FontSize >= fontSize * 0.8D && !string.IsNullOrWhiteSpace(span.Text) && span.CanProjectCompleteText(pageHeight)).ToList();
            List<PdfTextSpan> marks = above.SelectMany(static line => line.Spans)
                .Where(span => span.FontSize < fontSize * 0.8D && span.Text.Trim().Length is > 0 and <= 3 &&
                    !owned.Contains(span) && span.CanProjectCompleteText(pageHeight)).ToList();
            var rows = new List<(TextLayoutEngine.TextLine Line, string[] Cells)>();
            double previous = top;
            while (rows.Count < 2) {
                List<PdfTextSpan> next = text.Where(span => span.Y > previous + 0.5D && span.Y - previous <= reach).ToList();
                if (next.Count == 0) break;
                double baseline = next.Min(static span => span.Y);
                next.RemoveAll(span => span.Y - baseline > 1.5D);
                if (next.Exists(owned.Contains)) break;
                if (ReadYearRow(table, figures, firstFigure, next, marks, baseline, fontSize, consumeWork) is not { } row) break;
                rows.Add((row.Line, row.Cells));
                if (row.HasYears) {
                    foreach ((TextLayoutEngine.TextLine line, string[] cells) in rows) {
                        table.MutableRows.Insert(0, cells);
                        table.SourceLines = new[] { line }.Concat(table.SourceLines).ToList();
                        table.SourceRuns = line.Spans.Concat(table.SourceRuns).Distinct().ToArray();
                        table.YTop = Math.Max(table.YTop, line.Y);
                        owned.UnionWith(line.Spans);
                    }
                    table.VisualBounds = null;
                    break;
                }
                previous = baseline;
            }
        }
    }

    // Where the figures of each column stand, for the columns that hold mostly figures. Columns of years are not figures.
    private static (double From, double To)?[] GetFigureColumns(PdfStructuredTable table, HashSet<PdfTextSpan> owned, Action<long>? consumeWork) {
        int count = table.Columns.Count;
        var figures = new (double From, double To)?[count];
        var values = new int[count];
        var others = new int[count];
        var amounts = new int[count];
        foreach (TextLayoutEngine.TextLine line in table.SourceLines) {
            consumeWork?.Invoke(line.Spans.Count + 1L);
            // The lines of the rows can also hold text that stands beside the table.
            List<PdfTextSpan> spans = line.Spans.Where(owned.Contains).ToList();
            if (spans.Count == 0) continue;
            TextLayoutEngine.TextLine cells = spans.Count == line.Spans.Count ? line :
                new TextLayoutEngine.TextLine(line.Y, line.XStart, line.XEnd, line.Text, spans, line.ReadingDirection);
            foreach (NumberPiece piece in new NumberLine(cells).Pieces) {
                // A lone letter is a footnote mark or stands for a withheld figure.
                if (piece.Text.Length == 1 && char.IsLetter(piece.Text[0])) continue;
                int column = 0;
                while (column + 1 < count && (piece.From + piece.To) / 2D >= table.Columns[column].To) column++;
                if (!IsNumberValue(piece.Text)) {
                    others[column]++;
                    continue;
                }
                values[column]++;
                if (!IsYear(piece.Text) && PdfUnicodeScalarAnalysis.ContainsDecimalDigit(piece.Text)) amounts[column]++;
                figures[column] = figures[column] is { } known
                    ? (Math.Min(known.From, piece.From), Math.Max(known.To, piece.To)) : (piece.From, piece.To);
            }
        }
        for (int column = 0; column < count; column++) {
            if (values[column] < 2 || values[column] <= others[column] * 2 || amounts[column] * 2 < values[column] && column == 0) figures[column] = null;
        }
        return figures;
    }

    private static (TextLayoutEngine.TextLine Line, string[] Cells, bool HasYears)? ReadYearRow(PdfStructuredTable table,
        (double From, double To)?[] figures, int firstFigure, List<PdfTextSpan> spans, List<PdfTextSpan> marks,
        double baseline, double fontSize, Action<long>? consumeWork) {
        double left = table.Columns[0].From - fontSize * 2D;
        PdfStableSort.Sort(spans, static (first, second) => first.X.CompareTo(second.X));
        consumeWork?.Invoke(spans.Count);
        var row = new NumberLine(CreateLine(spans));
        var cells = Enumerable.Repeat(string.Empty, figures.Length).ToArray();
        double[] ends = Enumerable.Repeat(double.NaN, figures.Length).ToArray();
        double[] runEnds = Enumerable.Repeat(double.NaN, figures.Length).ToArray();
        int years = 0, firstYear = -1, lastYear = -1;
        NumberPiece[] phrases = row.GetPhrases().ToArray();
        for (int index = 0; index < phrases.Length; index++) {
            NumberPiece phrase = phrases[index];
            if (IsYearLabel(phrase.Text)) {
                int column = Array.FindIndex(figures, figure => figure is { } known && phrase.From < known.To + fontSize * 0.5D && phrase.To > known.From - fontSize * 0.5D);
                if (column < 0 || cells[column].Length > 0) return null;
                // A year between two columns belongs to neither.
                for (int next = column + 1; next < figures.Length; next++) {
                    if (figures[next] is { } following && phrase.To > following.From) return null;
                }
                cells[column] = phrase.Text;
                ends[column] = phrase.To;
                // The run of a year can end with a space, unless it goes on to the next year.
                double nextFrom = index + 1 < phrases.Length ? phrases[index + 1].From : double.MaxValue;
                foreach (PdfTextSpan span in spans) {
                    double end = span.X + Math.Max(0D, span.Advance);
                    if (span.X < phrase.To && end > phrase.To && end <= nextFrom) runEnds[column] = end;
                }
                years++;
                if (firstYear < 0) firstYear = column;
                lastYear = column;
            } else {
                if (firstFigure == 0 || phrase.From < left || phrase.To > figures[firstFigure]!.Value.From || cells[0].Length > 0 || years > 0) return null;
                cells[0] = phrase.Text;
                ends[0] = phrase.To;
            }
        }
        if (years == 0) return cells[0].Length == 0 ? null : (row.Line, cells, false);
        // One year over several columns names a group of them or the whole table.
        int covered = 0;
        for (int column = 0; column < figures.Length; column++) if (figures[column] is not null) covered++;
        if (years < 2 && covered > 1 || years * 2 < covered) return null;
        for (int column = firstYear; column <= lastYear; column++) if (figures[column] is not null && cells[column].Length == 0) return null;

        // "2023" with a raised "e" for an estimate.
        foreach (PdfTextSpan mark in marks.Where(span => span.Y > baseline && span.Y - baseline <= fontSize * 0.6D)) {
            // One operator can draw all the years, so the mark is matched with the end of a year rather than of its run.
            int column = Array.FindIndex(ends, end => Math.Abs(mark.X - end) <= fontSize * 0.2D);
            if (column < 0) column = Array.FindIndex(runEnds, end => Math.Abs(mark.X - end) <= fontSize * 0.2D);
            if (column < 0) continue;
            cells[column] += mark.Text.Trim();
            ends[column] = mark.X + Math.Max(0D, mark.Advance);
            spans.Insert(spans.FindLastIndex(span => span.X <= mark.X) + 1, mark);
        }
        return (CreateLine(spans), cells, true);

        TextLayoutEngine.TextLine CreateLine(List<PdfTextSpan> parts) => new(baseline, parts[0].X,
            parts.Max(static span => span.X + Math.Max(0D, span.Advance)), string.Join(" ", parts.Select(static span => span.Text)),
            new List<PdfTextSpan>(parts), table.SourceLines[0].ReadingDirection);
    }

    // "2023", "2023e", "2023*" and "2022-23".
    private static bool IsYearLabel(string text) {
        if (text.Length < 4 || !IsYear(text.Substring(0, 4)) || text[1] is not ('8' or '9' or '0' or '1')) return false;
        if (text.Length == 4 || text.Length == 5 && (char.IsLetter(text[4]) || text[4] == '*')) return true;
        return text[4] is '-' or '\u2013' or '/' && text.Length is 7 or 9 && PdfUnicodeScalarAnalysis.IsAllDecimalDigits(text.Substring(5));
    }
}
