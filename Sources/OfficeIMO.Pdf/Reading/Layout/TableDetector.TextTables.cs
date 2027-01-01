namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    /// <summary>
    /// Reads the tables found by their text alone once more, against every line between their edges. The columns have to be
    /// strips that the lines leave empty, which also gives their limits. What has none, or is texts set side by side, is no table.
    /// </summary>
    internal static void VerifyTextTables(List<PdfStructuredTable> tables, PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        List<RegionLine>? lines = null;
        for (int index = 0; index < tables.Count; index++) {
            context.ConsumeWork();
            PdfStructuredTable table = tables[index];
            if (table.Kind == "ruling-lattice" && IsChartGrid(table)) {
                tables.RemoveAt(index--);
                continue;
            }
            if (table.Kind is not ("band-group" or "band-splits" or "positioned-cells-bounded" or "wrapped-positioned-cells-bounded" or "number-columns") || table.SourceRuns.Count == 0) continue;
            // Lines this close are the parts of a formula.
            context.ConsumeWork(table.SourceRuns.Count * 4L + 1L);
            double[] sizes = table.SourceRuns.Select(static run => run.FontSize).OrderBy(static size => size).ToArray();
            // Most letters of a formula are large, and a heading beside a table is larger than the table's own.
            if (sizes.Length > 0 && table.Rows.Count > 1 && table.YTop - table.YBottom < sizes[sizes.Length * 3 / 4] * (table.Rows.Count - 1) * 0.5D) {
                tables.RemoveAt(index--);
                continue;
            }
            lines ??= ReadRegionLines(candidates.Lines, context);
            if (lines.Count == 0) return;
            if (!TryVerify(table, lines, candidates, out PdfStructuredTable? whole)) tables.RemoveAt(index--);
            else if (whole is not null) {
                tables[index] = whole;
                // The pieces it was read as before are part of it.
                for (int other = tables.Count - 1; other >= 0; other--) {
                    PdfStructuredTable piece = tables[other];
                    if (other == index || piece.Kind == "leaders" || !Holds(whole, piece.YTop, piece.YBottom, piece.Columns.Count == 0 ? double.MaxValue : piece.Columns[0].From)) continue;
                    tables.RemoveAt(other);
                    if (other < index) index--;
                }
            }
        }
        if (lines is { Count: > 0 } && tables.Count > 1) JoinPieces(tables, lines, candidates);

        static bool Holds(PdfStructuredTable whole, double top, double bottom, double left) => top <= whole.YTop && bottom >= whole.YBottom &&
            left >= whole.Columns[0].From - 1D && left <= whole.Columns[whole.Columns.Count - 1].To;
    }

    /// <summary>
    /// Joins tables below each other that are parts of one: the same columns, no names of columns in between, and at most the
    /// heading of a group of rows between them.
    /// </summary>
    private static void JoinPieces(List<PdfStructuredTable> tables, List<RegionLine> lines, PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        for (int index = 0; index < tables.Count; index++) {
            for (int other = 0; other < tables.Count; other++) {
                context.ConsumeWork();
                if (other == index || !IsTextTable(tables[index]) || !IsTextTable(tables[other]) || tables[other].YTop > tables[index].YBottom + 1D ||
                    Join(tables[index], tables[other]) is not { } joined) continue;
                joined.Kind = tables[index].Kind;
                tables[index] = joined;
                tables.RemoveAt(other);
                if (other < index) index--;
                other = -1;
            }
        }

        static bool IsTextTable(PdfStructuredTable table) => table.Columns.Count > 1 && table.SourceRuns.Count > 0 &&
            table.Kind is "band-group" or "positioned-cells-bounded" or "wrapped-positioned-cells-bounded" or "number-columns";

        PdfStructuredTable? Join(PdfStructuredTable upper, PdfStructuredTable lower) {
            (double Left, double Right, double Bottom, double Top) above = GetExtent(upper, context), below = GetExtent(lower, context);
            double left = Math.Min(above.Left, below.Left), right = Math.Max(above.Right, below.Right);
            if (Math.Abs(above.Left - below.Left) > 12D && Math.Abs(above.Right - below.Right) > 12D || Math.Min(above.Right, below.Right) - Math.Max(above.Left, below.Left) < (right - left) * 0.45D) return null;
            List<RegionLine> all = TakeRegion(lines, left - 1D, right + 1D, below.Bottom, above.Top, context);
            int first = all.FindLastIndex(line => line.Middle > above.Bottom), last = all.FindIndex(line => line.Middle < below.Top);
            if (first < 1 || last <= first || last >= all.Count - 1 || last - first > 3) return null;
            double fontSize = all[first].FontSize, pitch = fontSize * 1.3D;
            for (int line = 1; line < all.Count; line++) {
                if (line <= first || line > last) pitch = Math.Max(pitch, all[line - 1].Y - all[line].Y);
                if (Math.Abs(all[line].FontSize - fontSize) > fontSize * 0.1D) return null;
            }
            // An empty line sets off the heading of a group.
            double reach = Math.Min(pitch, fontSize * 2.5D) * (last - first > 1 ? 2.1D : 1.5D);
            for (int line = first + 1; line <= last; line++) if (all[line - 1].Y - all[line].Y > reach) return null;
            if (FindTextColumns(all, new List<RegionLine>(), left, right, context, joinMarks: false) is not { } x || x.Length != Math.Max(upper.Columns.Count, lower.Columns.Count) + 1 ||
                all.Exists(line => line.Phrases.Count > 1 && line.CrossesAny(x))) return null;
            for (int line = first + 1; line < last; line++) {
                if (all[line].Phrases.Count > 1 && all[line].GetCells(x).Count(static cell => cell is not null) > 1 || all[line].Phrases[0].To - left > (right - left) * 0.8D) return null;
            }
            // The rows of the lower part name what is in them and hold figures; a line of names starts a table of its own.
            if (!HoldsFigures(all[last], x) || !HoldsFigures(all[first], x)) return null;
            bool[] starts = FindRowStarts(all, x, static _ => false, context);
            var y = new List<double> { all[0].Y + all[0].FontSize };
            var rows = new List<List<RegionLine>> { new() { all[0] } };
            for (int line = 1; line < all.Count; line++) {
                if (starts[line]) {
                    y.Add((all[line].Middle + all[line - 1].Middle) / 2D);
                    rows.Add(new List<RegionLine>());
                }
                rows[rows.Count - 1].Add(all[line]);
            }
            y.Add(all[all.Count - 1].Y - all[all.Count - 1].FontSize * 0.3D);
            PdfStructuredTable? joined = BuildFromRows(rows, new[] { x[0] - 1D }.Concat(x.Skip(1).Take(x.Length - 2)).Concat(new[] { x[x.Length - 1] + 1D }).ToArray(), y, candidates);
            return joined is not null && joined.Rows.Count >= upper.Rows.Count + lower.Rows.Count ? joined : null;
        }
    }

    // Names with as many figures at least. Years alone name the columns.
    private static bool HoldsFigures(RegionLine line, double[] x) {
        int names = 0, figures = 0, years = 0;
        foreach (NumberPiece? cell in line.GetCells(x)) {
            if (cell is not { } value) continue;
            if (value.Text.Any(char.IsLetter) && !IsFigure(value.Text)) names++;
            else if (IsFigure(value.Text)) {
                figures++;
                if (TryReadMark(value.Text, out double year) && year is >= EarliestYear and <= LatestYear && value.Text.Length == 4) years++;
            }
        }
        return names > 0 && figures >= names && years < figures;
    }

    private static (double Left, double Right, double Bottom, double Top) GetExtent(PdfStructuredTable table, PdfUnderstandingPageContext context) {
        context.ConsumeWork(table.SourceRuns.Count);
        double left = double.MaxValue, right = double.MinValue, top = double.MinValue, bottom = double.MaxValue;
        foreach (PdfTextSpan run in table.SourceRuns) {
            if (string.IsNullOrWhiteSpace(run.Text) || IsQuarterTurned(run)) continue;
            left = Math.Min(left, run.X);
            right = Math.Max(right, run.X + Math.Max(0D, run.Advance));
            top = Math.Max(top, run.Y + run.FontSize);
            bottom = Math.Min(bottom, run.Y);
        }
        return (left, right, bottom, top);
    }

    private static bool TryVerify(PdfStructuredTable table, List<RegionLine> lines, PdfPageTableCandidates candidates, out PdfStructuredTable? whole) {
        whole = null;
        PdfUnderstandingPageContext context = candidates.Context;
        (double left, double right, double bottom, double top) = GetExtent(table, context);
        List<RegionLine> inside = TakeRegion(lines, left - 1D, right + 1D, bottom, top, context);
        // Raised and lowered signs are part of their line, and one line is no table.
        if (inside.Count < 2) return inside.Count == 0;
        if (table.Kind == "number-columns") return !BelongsToDrawing(inside, null, candidates);
        double[]? x = null;
        List<RegionLine> body = inside;
        // The names of groups of columns run across the strips. Without them the lines below still show the columns.
        for (int skipped = 0; skipped <= 2 && inside.Count - skipped >= Math.Max(2, skipped * 3); skipped++) {
            List<RegionLine> below = inside.GetRange(skipped, inside.Count - skipped);
            if (FindTextColumns(below, new List<RegionLine>(), left, right, context, joinMarks: false) is not { } found || x is not null && found.Length <= x.Length) continue;
            x = found;
            body = below;
        }
        if (x is null || BelongsToDrawing(body, x, candidates)) return false;
        int crossed = body.Count(line => line.CrossesAny(x));
        if (crossed * 4 > body.Count) return false;
        List<RegionLine>? list = x.Length == 3 && body.Count == inside.Count ? GrowList(lines, body, x, context) : null;
        if (list is not null) body = list;
        context.ConsumeWork(body.Sum(static line => (long)line.Words.Count) * x.Length);
        bool headed = HasBoldHeader(table.SourceRuns, inside[0]);
        if ((!headed && (HoldsTooLittle(body, x) || x.Length == 3 && NumbersHeadings(body, x)) || !headed && NamesNoRow(body, x) || SetsTextsSideBySide(body, x) || HoldsContacts(body, x) || CutsParagraph(body, x, lines, context)) && !HoldsRowRules(body, x, candidates)) return false;
        if (list is not null && ReadList(list, x, candidates) is { } read) {
            read.Kind = table.Kind;
            whole = read;
        } else if (x.Length == table.Columns.Count + 1) {
            KeepLimitsInGaps(table, body, x);
        }
        return true;
    }

    // Moves a limit that runs through the text of a column to the edge of the gap beside it.
    private static void KeepLimitsInGaps(PdfStructuredTable table, List<RegionLine> lines, double[] x) {
        List<NumberPiece> words = lines.Where(line => !line.CrossesAny(x)).SelectMany(static line => line.Words).ToList();
        for (int column = 1; column < table.Columns.Count; column++) {
            double from = x[column - 1], to = x[column + 1];
            foreach (NumberPiece word in words) {
                if (word.From < x[column]) from = Math.Max(from, word.To);
                else to = Math.Min(to, word.From);
            }
            if (from > to) continue;
            table.MutableColumns[column - 1].To = Math.Max(from, Math.Min(to, table.Columns[column - 1].To));
            table.MutableColumns[column].From = Math.Max(from, Math.Min(to, table.Columns[column].From));
        }
    }

    /// <summary>
    /// The lines of a list of names and what they mean, with the ones above and below that start where its columns do.
    /// </summary>
    private static List<RegionLine>? GrowList(List<RegionLine> lines, List<RegionLine> known, double[] x, PdfUnderstandingPageContext context) {
        double fontSize = Median(known.Select(static line => line.FontSize).ToList());
        double[] starts = new double[2];
        for (int column = 0; column < 2; column++) {
            List<double> cells = known.Select(line => line.GetCells(x)[column]).Where(static cell => cell is not null).Select(static cell => cell!.Value.From).ToList();
            if (cells.Count < 2) return null;
            starts[column] = Median(cells);
            if (cells.Count(from => Math.Abs(from - starts[column]) <= fontSize * 0.3D) * 5 < cells.Count * 4) return null;
        }
        if (known.Count(line => line.GetCells(x)[1] is { } cell && IsFigure(cell.Text)) * 2 > known.Count) return null;
        double pitch = fontSize * 1.3D;
        for (int index = 1; index < known.Count; index++) pitch = Math.Max(pitch, known[index - 1].Y - known[index].Y);
        pitch = Math.Min(pitch, fontSize * 3D) * 1.25D;
        // Text that starts past the right end of the list is beside it, and so is text far behind the meaning on a line added to it.
        List<RegionLine> page = TakeRegion(lines, x[0] - fontSize * 0.3D, double.MaxValue, double.MinValue, double.MaxValue, context)
            .ConvertAll(line => TakePhrases(line, x[1], x[2], line.Y > known[0].Y + 0.5D || line.Y < known[known.Count - 1].Y - 0.5D ? line.FontSize * 4D : double.MaxValue));
        int first = page.FindIndex(line => line.Y <= known[0].Y + 0.5D), last = page.FindLastIndex(line => line.Y >= known[known.Count - 1].Y - 0.5D);
        if (first < 0 || last < first) return null;
        int top = first, bottom = last;
        for (int index = first - 1; index >= 0 && page[index].Y - page[index + 1].Y <= pitch && Fits(page[index]); index--) if (HasBoth(page[index])) top = index;
        for (int index = last + 1; index < page.Count && page[index - 1].Y - page[index].Y <= pitch && Fits(page[index]); index++) {
            if (page[index].GetCells(x)[1] is not null) bottom = index;
        }
        // A title above the list runs across its columns or stands in the middle.
        while (top < bottom && (page[top].Crosses(x[1]) || !HasBoth(page[top]) && !Fits(page[top]))) top++;
        while (top < bottom && page[bottom].Crosses(x[1])) bottom--;
        return page.GetRange(top, bottom - top + 1);

        bool HasBoth(RegionLine line) => Array.TrueForAll(line.GetCells(x), static cell => cell is not null);

        bool Fits(RegionLine line) {
            context.ConsumeWork(line.Words.Count);
            if (Math.Abs(line.FontSize - fontSize) > fontSize * 0.25D || line.Crosses(x[1])) return false;
            NumberPiece?[] cells = line.GetCells(x);
            for (int column = 0; column < 2; column++) if (cells[column] is { } cell && Math.Abs(cell.From - starts[column]) > fontSize * 0.3D) return false;
            return true;
        }
    }

    /// <summary>The line without the phrases that start to the right of a limit, or after a wide gap in the last column, unless none is left.</summary>
    private static RegionLine TakePhrases(RegionLine line, double lastColumn, double right, double widestGap) {
        int beside = line.Phrases.FindIndex(phrase => phrase.From > right);
        for (int index = 1; index < (beside < 0 ? line.Phrases.Count : beside); index++) {
            if (line.Phrases[index - 1].From >= lastColumn && line.Phrases[index].From - line.Phrases[index - 1].To > widestGap) beside = index;
        }
        return beside < 1 ? line : new RegionLine(line.Y, line.FontSize, line.Words.FindAll(word => word.From < line.Phrases[beside].From)) { BesideFrom = line.Phrases[beside].From };
    }

    private static PdfStructuredTable? ReadList(List<RegionLine> lines, double[] x, PdfPageTableCandidates candidates) {
        double right = lines.Max(static line => line.Words.Max(static word => word.To)) + 1D;
        double[] columns = { x[0] - 1D, x[1], right };
        bool[] starts = FindRowStarts(lines, columns, static _ => false, candidates.Context);
        var y = new List<double> { lines[0].Y + lines[0].FontSize };
        var rows = new List<List<RegionLine>> { new() { lines[0] } };
        for (int index = 1; index < lines.Count; index++) {
            if (starts[index]) {
                y.Add((lines[index].Middle + lines[index - 1].Middle) / 2D);
                rows.Add(new List<RegionLine>());
            }
            rows[rows.Count - 1].Add(lines[index]);
        }
        y.Add(lines[lines.Count - 1].Y - lines[lines.Count - 1].FontSize * 0.3D);
        if (rows.Count < 2) return null;
        // A longer line of the list can reach below text that stands beside another one.
        List<PdfTextSpan> spans = candidates.GetLatticeSpans();
        List<RegionLine> cut = lines.FindAll(line => line.BesideFrom < right);
        if (cut.Count > 0) {
            candidates.Context.ConsumeWork((long)spans.Count * cut.Count);
            spans = spans.FindAll(span => !cut.Exists(line => span.X >= line.BesideFrom - 0.5D && Math.Abs(span.Y - line.Y) <= line.FontSize * 0.5D));
        }
        return BuildFromRows(rows, columns, y, candidates, spans);
    }

    // Two texts that start below each other are found on any page. Few of them show no columns, unless they hold figures or
    // stand further apart than the lines of a text.
    private static bool HoldsTooLittle(List<RegionLine> lines, double[] x) {
        int rows = 0, figures = 0;
        foreach (RegionLine line in lines) {
            NumberPiece?[] cells = line.GetCells(x);
            if (cells[0] is null || !cells.Skip(1).Any(static cell => cell is not null)) continue;
            rows++;
            if (cells.Skip(1).Any(static cell => cell is { } value && IsFigure(value.Text))) figures++;
        }
        return figures * 2 < rows && (rows < 3 || rows == 3 && !IsSpaced(lines));
    }

    // Headings below each other, as 2, 2.1 and 2.1.1: each number goes on from the one above.
    private static bool NumbersHeadings(List<RegionLine> lines, double[] x) {
        string? above = null;
        int nested = 0;
        foreach (RegionLine line in lines) {
            if (line.GetCells(x)[0] is not { } cell) continue;
            string number = cell.Text.Trim().TrimEnd('.');
            if (number.Length == 0 || !char.IsDigit(number[0]) || above is not null && !number.StartsWith(above + ".", StringComparison.Ordinal)) return false;
            if (above is not null) nested++;
            above = number;
        }
        return nested > 0;
    }

    private static bool HasBoldHeader(IReadOnlyList<PdfTextSpan> runs, RegionLine first) {
        bool header = false;
        foreach (PdfTextSpan run in runs) {
            if (string.IsNullOrWhiteSpace(run.Text)) continue;
            bool isFirst = Math.Abs(run.Y - first.Y) <= first.FontSize * 0.5D;
            if (isFirst != run.Bold) return false;
            header |= isFirst;
        }
        return header;
    }

    /// <summary>
    /// Whether the columns are texts of their own: panels, addresses or the boxes of a diagram. Their lines are words at the
    /// spacing of a paragraph, about as wide in each column, and go on in small letters from line to line or hold house and
    /// telephone numbers. A table has short names beside its values, amounts or more room between its rows.
    /// </summary>
    private static bool SetsTextsSideBySide(List<RegionLine> lines, double[] x) {
        int columnCount = x.Length - 1;
        if (columnCount > 3 || lines.Count < 3) return false;
        var widths = new List<double>[columnCount];
        for (int column = 0; column < columnCount; column++) widths[column] = new List<double>();
        int cellCount = 0, continued = 0;
        var numbered = new bool[columnCount];
        foreach (RegionLine line in lines) {
            NumberPiece?[] cells = line.GetCells(x);
            for (int column = 0; column < columnCount; column++) {
                if (cells[column] is not { } cell) continue;
                PdfUnicodeScalarAnalysis.CountCharacters(cell.Text, out int letters, out int digits, out _);
                // Digits with a short unit at most are an amount.
                if (digits > 0 && letters <= 2) return false;
                cellCount++;
                numbered[column] |= digits > 0;
                if (char.IsLower(cell.Text[0])) continued++;
                widths[column].Add((cell.To - cell.From) / line.FontSize);
            }
        }
        if (continued * 4 < cellCount && numbered.Count(static holds => holds) < 2) return false;
        // Values that mostly begin with their number are a column of amounts.
        for (int column = 1; column < columnCount; column++) {
            if (lines.Count(line => line.GetCells(x)[column] is { } cell && char.IsDigit(cell.Text[0])) * 2 >= widths[column].Count) return false;
        }
        if (IsSpaced(lines)) return false;
        double[] typical = widths.Select(static values => Median(values)).ToArray();
        return typical[0] >= typical.Max() * 0.45D && typical.Min() >= 5D;
    }

    /// <summary>
    /// Whether each column is the block of a person or an office: now and then a line with a mail or web address or a
    /// telephone number. A list of contacts has them in every row of their column.
    /// </summary>
    private static bool HoldsContacts(List<RegionLine> lines, double[] x) {
        for (int column = 0; column < x.Length - 1; column++) {
            int filled = 0, contacts = 0;
            foreach (RegionLine line in lines) {
                if (line.GetCells(x)[column] is not { } cell) continue;
                filled++;
                if (IsContact(cell.Text)) contacts++;
            }
            if (contacts == 0 || contacts * 2 > filled) return false;
        }
        return true;

        static bool IsContact(string text) {
            if (text.IndexOf('@') > 0 || text.IndexOf("www.", StringComparison.OrdinalIgnoreCase) is not -1 || text.IndexOf("://", StringComparison.Ordinal) > 0) return true;
            // Groups of digits, as many as a telephone number has.
            int digits = text.Count(char.IsDigit), groups = 0;
            for (int index = 0; index < text.Length; index++) if (char.IsDigit(text[index]) && (index == 0 || !char.IsDigit(text[index - 1]))) groups++;
            return digits is >= 8 and <= 15 && groups >= 3 && text.IndexOf(',') < 0;
        }
    }

    private static bool IsSpaced(List<RegionLine> lines) {
        int close = 0;
        for (int index = 1; index < lines.Count; index++) {
            if (lines[index - 1].Y - lines[index].Y <= lines[index].FontSize * 1.35D) close++;
        }
        return close * 5 < (lines.Count - 1) * 4;
    }

    private static bool HoldsRowRules(List<RegionLine> lines, double[] x, PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        double middle = x[1];
        try {
            using (context.UseBorderBudget()) {
                List<PdfTableRuling> horizontal = candidates.GetLatticeRules().Horizontal;
                context.ConsumeWork(horizontal.Count + 1L);
                return horizontal.Count(rule => rule.Left < middle && rule.Right > middle && rule.Top < lines[0].Y && rule.Top > lines[lines.Count - 1].Y) * 2 >= lines.Count - 1;
            }
        } catch (OfficeLimitExceededException) when (context.IsBorderBudgetExhausted) {
            // Borders are optional: without them the text decides alone.
            context.SkippedTableBorders = true;
            return false;
        }
    }
}
