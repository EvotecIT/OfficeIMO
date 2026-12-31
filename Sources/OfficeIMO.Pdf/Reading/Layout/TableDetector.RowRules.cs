namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    private const double RowRuleEndTolerance = 3D;
    private const double MinimumRuledRowHeight = 8D;
    private const int MinimumRowRules = 4;
    // Of tables whose rules follow each other, a short one needs fewer.
    private const int MinimumTableRowRules = 3;

    /// <summary>
    /// Recovers tables with a rule below every row and none between the columns, as web pages and statements draw them.
    /// The rules are the rows, whatever lines their texts take, and the gaps no row fills are the columns.
    /// </summary>
    internal static List<PdfStructuredTable> RecoverRowRuledTables(PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        var result = new List<PdfStructuredTable>();
        (List<PdfTableRuling> horizontal, List<PdfTableRuling> vertical) = candidates.GetLatticeRules();
        if (horizontal.Count < MinimumRowRules) return result;
        List<PdfTextSpan>? spans = null;
        // Rules between the same ends, from the top of the page down.
        var series = new List<List<PdfTableRuling>>();
        var open = new Dictionary<(long From, long To), List<PdfTableRuling>>();
        for (int index = horizontal.Count - 1; index >= 0; index--) {
            context.ConsumeWork();
            PdfTableRuling rule = horizontal[index];
            long from = (long)Math.Round(rule.Left / RowRuleEndTolerance), to = (long)Math.Round(rule.Right / RowRuleEndTolerance);
            List<PdfTableRuling>? rules = null;
            for (long left = from - 1; left <= from + 1 && rules is null; left++) {
                for (long right = to - 1; right <= to + 1 && rules is null; right++) open.TryGetValue((left, right), out rules);
            }
            if (rules is null) {
                open[(from, to)] = rules = new List<PdfTableRuling>();
                series.Add(rules);
            }
            // The two lines of a double rule are one boundary.
            if (rules.Count == 0 || rules[rules.Count - 1].Top - rule.Top >= LatticeMinimumCellSize) rules.Add(rule);
        }
        foreach (List<PdfTableRuling> rules in series) {
            for (int start = 0; start + MinimumRowRules <= rules.Count;) {
                int end = start + 1;
                // A gap much higher than the rows above it is the space between two tables.
                while (end < rules.Count && rules[end - 1].Top - rules[end].Top is >= MinimumRuledRowHeight and <= 120D) end++;
                if (end - start >= MinimumRowRules) {
                    spans ??= candidates.GetLatticeSpans();
                    foreach (List<PdfTableRuling> part in SplitTables(rules.GetRange(start, end - start), spans, context)) {
                        if (ReadRowRuledTable(part, vertical, spans, context) is { } table) result.Add(table);
                    }
                }
                start = end;
            }
        }
        return result;
    }

    /// <summary>
    /// Tables below each other can have rules between the same ends. Between them is a gap without text, or a heading or note
    /// that stands alone with more room around it, or in larger letters, than the rows have, or the headings of the next table
    /// at its foot.
    /// </summary>
    private static List<List<PdfTableRuling>> SplitTables(List<PdfTableRuling> rules, List<PdfTextSpan> spans, PdfUnderstandingPageContext context) {
        double left = rules[0].Left - RowRuleEndTolerance, right = rules[0].Right;
        double[] levels = rules.Select(static rule => rule.Top).ToArray();
        var gaps = new List<PdfTextSpan>?[rules.Count - 1];
        context.ConsumeWork(spans.Count);
        foreach (PdfTextSpan span in spans) {
            double middle = span.Y + Math.Max(0D, span.FontSize) * 0.3D;
            if (span.X < left || span.X > right || IsQuarterTurned(span) || middle >= levels[0] || middle <= levels[levels.Length - 1]) continue;
            (gaps[FirstCell(levels, middle, ascending: false)] ??= new List<PdfTextSpan>()).Add(span);
        }
        var room = new double[gaps.Length];
        var above = new double[gaps.Length];
        for (int gap = 0; gap < gaps.Length; gap++) {
            if (gaps[gap] is not { } texts) continue;
            double size = texts.Max(static span => span.FontSize), highest = texts.Max(static span => span.Y);
            room[gap] = levels[gap] - levels[gap + 1] - (highest - texts.Min(static span => span.Y)) - size;
            above[gap] = levels[gap] - highest - size;
        }
        double[] heads = above.Where((_, gap) => gaps[gap] is not null).OrderBy(static value => value).ToArray();
        double[] rooms = room.Where((_, gap) => gaps[gap] is not null).OrderBy(static value => value).ToArray();
        double[] sizes = gaps.Where(static texts => texts is not null).Select(static texts => texts!.Max(static span => span.FontSize)).OrderBy(static value => value).ToArray();
        var parts = new List<List<PdfTableRuling>>();
        int first = 0;
        for (int gap = 0; gap <= gaps.Length; gap++) {
            if (gap < gaps.Length && !StandsApart(gap)) continue;
            if (gap - first + 1 >= MinimumTableRowRules) parts.Add(rules.GetRange(first, gap - first + 1));
            first = gap + 1;
        }
        return parts;

        bool StandsApart(int gap) {
            if (gaps[gap] is not { } texts) return true;
            double size = texts.Max(static span => span.FontSize);
            if (above[gap] > Math.Max(heads[heads.Length / 2], 1D) * 2D + size) return true;
            if (room[gap] <= Math.Max(rooms[rooms.Length / 2], 1D) * 1.5D + 2D && size <= sizes[sizes.Length / 2] * 1.15D) return false;
            // Columns part the texts of a row, words of one text follow each other closely.
            var extents = texts.Select(span => (Start: span.X, End: span.X + Math.Max(0D, span.Advance))).OrderBy(static extent => extent.Start);
            double end = double.MaxValue;
            foreach ((double from, double to) in extents) {
                if (from - end >= size * 0.8D) return false;
                end = end == double.MaxValue ? to : Math.Max(end, to);
            }
            return true;
        }
    }

    private static PdfStructuredTable? ReadRowRuledTable(List<PdfTableRuling> rules, List<PdfTableRuling> verticals, List<PdfTextSpan> spans,
        PdfUnderstandingPageContext context) {
        double left = rules.Min(static rule => rule.Left), right = rules.Max(static rule => rule.Right);
        double top = rules[0].Top, bottom = rules[rules.Count - 1].Top;
        context.ConsumeWork(verticals.Count + spans.Count);
        // Dividers make a grid, which is read as one.
        if (verticals.Exists(rule => rule.Left > left + LatticeMinimumCellSize && rule.Left < right - LatticeMinimumCellSize &&
            rule.Top > bottom + LatticeMinimumCellSize && rule.Bottom < top - LatticeMinimumCellSize)) return null;
        var inside = new List<PdfTextSpan>();
        var headings = new List<PdfTextSpan>();
        double reach = rules[0].Top - rules[1].Top;
        foreach (PdfTextSpan span in spans) {
            if (span.X < left - RowRuleEndTolerance || span.X > right || IsQuarterTurned(span)) continue;
            double middle = span.Y + Math.Max(0D, span.FontSize) * 0.3D;
            if (middle < top && middle > bottom) inside.Add(span);
            else if (middle > top && middle < top + reach * 1.5D) headings.Add(span);
        }
        if (inside.Count < 4) return null;
        double[] levels = rules.Select(static rule => rule.Top).ToArray();
        List<(double From, double To)>?[] rows = ReadExtents(inside, levels, context);
        if (Array.Exists(rows, static row => row is null)) return null;
        if (HoldsSeveralRows(inside, levels, context)) return null;
        double fontSize = inside.Max(static span => span.FontSize);
        List<double> gutters = FindGutters(rows!, left, right, fontSize * 0.8D, context);
        if (gutters.Count == 0 || gutters.Count >= MaximumPositionedRecoveryColumns) return null;
        double[] x = new[] { left }.Concat(gutters).Concat(new[] { right }).ToArray();
        // A note above the table or below it runs across the columns.
        int skip = rows.TakeWhile(row => RunsAcross(row!, gutters)).Count();
        int kept = rows.Length - skip - rows.Skip(skip).Reverse().TakeWhile(row => RunsAcross(row!, gutters)).Count();
        if (kept + 1 < MinimumTableRowRules) return null;
        if (kept < rows.Length) {
            if (skip > 0) headings.Clear();
            rows = rows.Skip(skip).Take(kept).ToArray();
            levels = levels.Skip(skip).Take(kept + 1).ToArray();
            rules = rules.GetRange(skip, kept + 1);
            top = rules[0].Top;
        }
        int full = rows.Count(row => CountFilled(row!, x) >= 2);
        if (full * 10 < rows.Length * 7) return null;

        // The headings can stand above the first rule, on lines that keep to the columns.
        if (headings.Count > 0) {
            double lowest = headings.Min(static span => span.Y);
            double height = headings.Max(static span => span.FontSize);
            double highest = lowest;
            foreach (PdfTextSpan span in headings.OrderBy(static span => span.Y)) if (span.Y - highest <= height * 1.4D) highest = Math.Max(highest, span.Y);
            double edge = highest + height;
            headings.RemoveAll(span => span.Y > highest);
            List<(double From, double To)> extents = headings.Select(span => VisibleExtent(span, x)).Select(static extent => (extent.Start, extent.End)).ToList();
            if (lowest - top < height * 1.5D && !gutters.Exists(gutter => extents.Exists(extent => extent.From < gutter - LatticeAxisTolerance && extent.To > gutter + LatticeAxisTolerance)) &&
                CountFilled(extents, x) is int filled && filled >= 2 && filled * 2 >= x.Length - 1) {
                levels = new[] { edge }.Concat(levels).ToArray();
                rows = new[] { extents }.Concat(rows).ToArray();
            }
        }
        var ruled = levels.Select(level => CreateSegment(horizontal: true, level, left, right)).ToList();
        var dividers = new List<PdfTableRuling>();
        for (int column = 0; column < x.Length; column++) {
            for (int row = 0; row < rows.Length; row++) {
                context.ConsumeWork();
                if (rows[row]!.Exists(extent => extent.From < x[column] && extent.To > x[column])) continue;
                dividers.Add(CreateSegment(horizontal: false, x[column], levels[row + 1], levels[row]));
            }
        }
        return BuildLatticeTable(spans, x, levels, dividers, ruled, inSeries: false, context);
    }

    // Rules can part groups of rows only. Then figures stand below each other between two of them.
    private static bool HoldsSeveralRows(List<PdfTextSpan> spans, double[] levels, PdfUnderstandingPageContext context) {
        PdfTextSpan[] figures = spans.Where(static span => PdfLogicalTableAnalysis.LooksLikeNumericValue(span.Text.Trim())).ToArray();
        for (int first = 0; first < figures.Length; first++) {
            context.ConsumeWork();
            int row = FirstCell(levels, figures[first].Y, ascending: false);
            // Spans come line by line, so the figures of the next line follow soon.
            for (int second = first + 1; second < Math.Min(figures.Length, first + MaximumPositionedRecoveryColumns); second++) {
                context.ConsumeWork();
                PdfTextSpan above = figures[first], below = figures[second];
                if (Math.Abs(above.Y - below.Y) < above.FontSize * 0.5D || FirstCell(levels, below.Y, ascending: false) != row) continue;
                if (above.X < below.X + Math.Max(0D, below.Advance) && below.X < above.X + Math.Max(0D, above.Advance)) return true;
            }
        }
        return false;
    }

    // The places its texts take in every row, or null for a row without any.
    private static List<(double From, double To)>?[] ReadExtents(List<PdfTextSpan> spans, double[] levels, PdfUnderstandingPageContext context) {
        var rows = new List<(double From, double To)>?[levels.Length - 1];
        double[] none = { double.MinValue, double.MaxValue };
        foreach (PdfTextSpan span in spans) {
            context.ConsumeWork();
            int row = FirstCell(levels, span.Y + Math.Max(0D, span.FontSize) * 0.3D, ascending: false);
            (double start, double end, _) = VisibleExtent(span, none);
            (rows[row] ??= new List<(double From, double To)>()).Add((start, ClipEnd(span, end)));
        }
        return rows;
    }

    /// <summary>The middles of the gaps no row has text in. A row with one text alone can run across them.</summary>
    private static List<double> FindGutters(List<(double From, double To)>[] rows, double left, double right, double minimum, PdfUnderstandingPageContext context) {
        var extents = new List<(double From, double To)>();
        foreach (List<(double From, double To)> row in rows) {
            row.Sort(static (first, second) => first.From.CompareTo(second.From));
            double end = double.MinValue;
            bool apart = false;
            foreach ((double from, double to) in row) {
                apart |= end > double.MinValue && from - end >= minimum;
                end = Math.Max(end, to);
            }
            if (apart) extents.AddRange(row);
        }
        context.ConsumeWork(extents.Count + 1L);
        extents.Sort(static (first, second) => first.From.CompareTo(second.From));
        var gutters = new List<double>();
        double reach = double.MinValue;
        foreach ((double from, double to) in extents) {
            if (reach > double.MinValue && from - reach >= minimum && from > left && reach < right) gutters.Add((reach + from) / 2D);
            reach = Math.Max(reach, to);
        }
        return gutters;
    }

    private static bool RunsAcross(List<(double From, double To)> extents, List<double> gutters) =>
        extents.Exists(extent => gutters.Exists(gutter => extent.From < gutter - LatticeAxisTolerance && extent.To > gutter + LatticeAxisTolerance));

    private static int CountFilled(List<(double From, double To)> extents, double[] x) =>
        extents.Select(extent => FirstCell(x, extent.From + 0.5D, ascending: true)).Distinct().Count();
}
