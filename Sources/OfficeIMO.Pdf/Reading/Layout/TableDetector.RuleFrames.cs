namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    private const double RowRuleEndTolerance = 3D;
    private const int MinimumFrameRules = 3;
    // How far above the first rule the names of the columns can stand, in font sizes.
    private const double HeadingRowReach = 1.8D;
    // Every way to cut a series of rules into tables is tried from the longest down; no page needs many.
    private const int MaximumFrameAttempts = 24;

    /// <summary>
    /// Recovers tables drawn with rules across their whole width and none between the columns: a rule below every row, as
    /// web pages draw them, only the ones above and below the header and at the foot, as in print, or a box with a line
    /// below the header. The rules bound the table, the gaps no line fills are the columns, and what the rules leave
    /// together is parted into rows by the lines of its text.
    /// </summary>
    internal static List<PdfStructuredTable> RecoverRuleFramedTables(PdfPageTableCandidates candidates, List<PdfStructuredTable> grids) {
        PdfUnderstandingPageContext context = candidates.Context;
        var result = new List<PdfStructuredTable>();
        (List<PdfTableRuling> horizontal, List<PdfTableRuling> vertical) = candidates.GetLatticeRules();
        if (horizontal.Count < 2) return result;
        List<RegionLine>? lines = null;
        foreach (List<PdfTableRuling> rules in CollectRuleSeries(horizontal, context)) {
            if (rules.Count < 2) continue;
            lines ??= candidates.GetRegionLines();
            if (lines.Count == 0) return result;
            rules.RemoveAll(rule => Underlines(rule, lines, context));
            if (rules.Count < 2) continue;
            foreach ((List<PdfTableRuling> part, bool startsWithHeading) in SplitTables(rules, lines, context)) ReadFrames(part, startsWithHeading);
        }
        return result;

        void ReadFrames(List<PdfTableRuling> rules, bool startsWithHeading) {
            int attempts = 0;
            for (int first = 0; first + 1 < rules.Count;) {
                int next = first + 1;
                for (int last = rules.Count - 1; last > (startsWithHeading && first == 0 ? 1 : first) && attempts < MaximumFrameAttempts; last--) {
                    attempts++;
                    if (ReadRuleFrame(rules.GetRange(first, last - first + 1), horizontal, vertical, lines!, grids, candidates) is not { } table) continue;
                    result.Add(table);
                    next = last;
                    break;
                }
                first = next;
            }
        }
    }

    /// <summary>The rules between the same ends, each series from the top of the page down.</summary>
    private static List<List<PdfTableRuling>> CollectRuleSeries(List<PdfTableRuling> horizontal, PdfUnderstandingPageContext context) {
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
        return series;
    }

    /// <summary>
    /// Tables below each other can have rules between the same ends. Between them is a gap without text, a paragraph, or a
    /// heading or note that stands alone with more room around it, or in larger letters, than the rows have, or the headings
    /// of the next table at its foot. Each part tells whether nothing but its heading stands between its first two rules.
    /// </summary>
    private static List<(List<PdfTableRuling> Rules, bool StartsWithHeading)> SplitTables(List<PdfTableRuling> rules, List<RegionLine> lines, PdfUnderstandingPageContext context) {
        double left = rules[0].Left - RowRuleEndTolerance, right = rules[0].Right;
        var gaps = new List<RegionLine>[rules.Count - 1];
        var room = new double[gaps.Length];
        var above = new double[gaps.Length];
        for (int gap = 0; gap < gaps.Length; gap++) {
            List<RegionLine> texts = gaps[gap] = TakeRegion(lines, left, right, rules[gap + 1].Top, rules[gap].Top, context);
            if (texts.Count == 0) continue;
            double size = texts.Max(static line => line.FontSize), highest = texts[0].Y;
            room[gap] = rules[gap].Top - rules[gap + 1].Top - (highest - texts[texts.Count - 1].Y) - size;
            above[gap] = rules[gap].Top - highest - size;
        }
        List<double> heads = above.Where((_, gap) => gaps[gap].Count > 0).ToList(), rooms = room.Where((_, gap) => gaps[gap].Count > 0).ToList();
        List<double> sizes = gaps.Where(static texts => texts.Count > 0).Select(static texts => texts.Max(static line => line.FontSize)).ToList();
        double later = Median(heads.Skip(1).ToList()), usual = Median(heads);
        RegionLine? names = FindNamesAbove(lines, rules) ?? gaps[0].Find(static line => line.Phrases.Count > 1);
        context.ConsumeWork(lines.Count);
        // Whether a gap opens a table depends on the gaps after it, so the last one comes first.
        var opens = new bool[gaps.Length + 1];
        for (int gap = gaps.Length - 1; gap > 0; gap--) opens[gap] = OpensTable(gap);
        var parts = new List<(List<PdfTableRuling>, bool)>();
        int first = 0;
        for (int gap = 0; gap <= gaps.Length; gap++) {
            if (gap < gaps.Length && !StandsApart(gap)) continue;
            if (gap > first) parts.Add((rules.GetRange(first, gap - first + 1), first > 0 && RepeatsHeading(first)));
            first = opens[gap] ? gap : gap + 1;
        }
        return parts;

        // Names that come again between two rules belong to the table they start, with the rule above them.
        // Rows without rules can follow them, up to the rule that ends the table.
        bool OpensTable(int gap) => names is not null && gaps[gap].Count > 0 && (IsNames(gaps[gap][0]) || RepeatsHeading(gap)) &&
            (RepeatsHeading(gap) || gaps[gap].TrueForAll(IsNames) || gap + 1 == gaps.Length || StandsApart(gap + 1)) && above[gap] <= Math.Max(usual, 1D) * 2D + gaps[gap][0].FontSize;

        bool IsNames(RegionLine line) => IsSame(line, names!);

        // A name of two lines stands beside the others, above and below them. The rows follow below the next rule.
        bool RepeatsHeading(int gap) => gap + 1 < gaps.Length && gaps[gap].Count == gaps[0].Count && gaps[0].Exists(line => ReferenceEquals(line, names)) &&
            Math.Abs(rules[gap].Top - rules[gap + 1].Top - rules[0].Top + rules[1].Top) <= names!.FontSize && gaps[gap].Zip(gaps[0], IsSame).All(static same => same) && !StandsApart(gap + 1);

        static bool IsSame(RegionLine line, RegionLine expected) => line.Phrases.Count == expected.Phrases.Count &&
            line.Phrases.Zip(expected.Phrases, static (one, other) => string.Equals(one.Text, other.Text, StringComparison.Ordinal)).All(static same => same);

        bool StandsApart(int gap) {
            List<RegionLine> texts = gaps[gap];
            if (texts.Count == 0) return true;
            // The names of the columns come again for the next table, with its heading above them at most.
            if (names is not null && gap > 0 && texts.Find(static line => line.Phrases.Count > 1) is { } firstNames && IsNames(firstNames)) return true;
            if (opens[gap + 1] && texts.TrueForAll(static line => line.Phrases.Count == 1)) return true;
            double size = texts.Max(static line => line.FontSize);
            if (texts.Count(line => line.Phrases.Count == 1 && line.Phrases[0].To - line.Phrases[0].From >= (right - left) * 0.75D) is int full &&
                full >= 3 && full * 2 > texts.Count) return true;
            if (gaps.Length < 2) return false;
            // What a table starts with is as close to its rule as its rows are to theirs. A caption stands further down.
            if (gap == 0 && above[gap] > Math.Max(later, 0D) + size * 0.8D) return true;
            if (gaps.Length < 3) return false;
            if (above[gap] > Math.Max(usual, 1D) * 2D + size) return true;
            if (room[gap] <= Math.Max(Median(rooms), 1D) * 1.5D + 2D && size <= Median(sizes) * 1.15D) return false;
            // Columns part the texts of a row, words of one text follow each other closely.
            return texts.TrueForAll(static line => line.Phrases.Count == 1);
        }
    }

    private static RegionLine? FindNamesAbove(List<RegionLine> lines, List<PdfTableRuling> rules) => lines.FindLast(line => line.Phrases.Count > 1 &&
        line.Middle > rules[0].Top && line.Y - rules[0].Top <= line.FontSize * HeadingRowReach && line.Words[0].From >= rules[0].Left - RowRuleEndTolerance &&
        line.Words[line.Words.Count - 1].To <= rules[0].Right + RowRuleEndTolerance);

    private static PdfStructuredTable? ReadRuleFrame(List<PdfTableRuling> rules, List<PdfTableRuling> horizontals, List<PdfTableRuling> verticals,
        List<RegionLine> lines, List<PdfStructuredTable> grids, PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        double left = rules.Min(static rule => rule.Left), right = rules.Max(static rule => rule.Right);
        double top = rules[0].Top, bottom = rules[rules.Count - 1].Top;
        context.ConsumeWork(verticals.Count + horizontals.Count);
        // Dividers mostly make a grid, which is read as one. Those that leave cells open only show where columns end.
        List<PdfTableRuling> dividers = verticals.FindAll(rule => rule.Left > left + LatticeMinimumCellSize && rule.Left < right - LatticeMinimumCellSize &&
            rule.Top > bottom + LatticeMinimumCellSize && rule.Bottom < top - LatticeMinimumCellSize);
        if (dividers.Count > 0 && rules.Count < MinimumFrameRules) return null;
        List<RegionLine> inside = TakeRegion(lines, left - RowRuleEndTolerance, right, bottom, top, context);
        if (dividers.Count > 0 && (IsReadAsGrid() || EndsInsideCells())) return null;
        // Two rules alone can also bound a page with its title.
        if (rules.Count == 2 && HasOwnTitle(inside, (left + right) / 2D)) {
            inside.RemoveAt(0);
            top = inside[0].Y + inside[0].FontSize;
        }
        if (rules.Count >= MinimumFrameRules) {
            LeaveOutCaption(inside, rules[1].Top, left, right, ref top);
            LeaveOutSource(inside, rules[rules.Count - 2].Top, left, right, ref bottom);
        }
        if (inside.Count < 2 || ListsPages(inside)) return null;
        double fontSize = Median(inside.Select(static line => line.FontSize).ToList());

        // The part between the first two rules is the header, together with a title that runs across the columns before it.
        double[] levels = rules.Select(static rule => rule.Top).ToArray();
        levels[0] = top;
        levels[levels.Length - 1] = bottom;
        int[] parts = inside.Select(line => FirstCell(levels, line.Middle, ascending: false)).ToArray();
        List<PdfTableRuling> sides = dividers.Count == 0 ? dividers : verticals.FindAll(rule => Math.Abs(rule.Left - left) <= RowRuleEndTolerance || Math.Abs(rule.Left - right) <= RowRuleEndTolerance);
        if (PartsTables(dividers, sides, inside, fontSize, context)) return null;
        // The last rule is the first of a grid, and what stands above it is that grid's title.
        if (rules.Count > MinimumFrameRules && !inside.Where((_, index) => parts[index] == rules.Count - 2).Any(static line => line.Phrases.Count > 1) &&
            verticals.Exists(rule => Math.Abs(rule.Top - bottom) <= LatticeTouchTolerance && rule.Left >= left - RowRuleEndTolerance && rule.Left <= right)) return null;
        int headerPart = -1;
        if (rules.Count >= MinimumFrameRules) {
            headerPart = 0;
            while (headerPart + 1 < rules.Count - 1 && !inside.Where((_, index) => parts[index] == headerPart).Any(static line => line.Phrases.Count > 1)) headerPart++;
            // Names above the first rule leave rows below it: figures behind a label, line after line.
            if (headerPart == rules.Count - 2 || inside.Where((_, index) => parts[index] == headerPart).Count(static line => line.Phrases.Count > 1 &&
                !IsFigure(line.Phrases[0].Text) && line.Phrases.Skip(1).All(static phrase => IsFigure(phrase.Text))) > 1) headerPart = -1;
        }
        List<RegionLine> header = inside.Where((_, index) => parts[index] <= headerPart).ToList();
        List<RegionLine> body = inside.Where((_, index) => parts[index] > headerPart).ToList();
        if (FindTextColumns(body, header, left, right, context, above: FindNamesAbove(lines, rules)) is not { } x) return null;
        if (dividers.Count > 0) {
            if (MoveToDividers(x, dividers, inside, context) is not { } divided || !ShowColumns(dividers, divided, inside, bottom, fontSize, context)) return null;
            x = divided;
        }
        // With a row above them, the rules can stand below the rows instead of around the names of the columns.
        bool belowRows = rules.Count >= MinimumFrameRules && headerPart <= 0 &&
            Array.TrueForAll(FindSingleRowParts(inside, parts, -1, rules.Count - 1, x, dividers), static single => single);
        double leading = belowRows ? Enumerable.Range(1, inside.Count - 1).Where(index => parts[index] == parts[index - 1])
            .Select(index => inside[index - 1].Y - inside[index].Y).DefaultIfEmpty(0D).Max() : 0D;
        // Cells that are closed at their sides have no rows above them.
        List<List<RegionLine>> rowsAbove = dividers.Count > 0 ? new List<List<RegionLine>>() : ReadRowsAbove(lines, rules, x, inside, fontSize, belowRows, leading, context);
        belowRows &= rowsAbove.Count > 0;
        if (belowRows) {
            headerPart = -1;
            header.Clear();
            body = inside;
        } else if (rowsAbove.Count > 0) {
            rowsAbove.RemoveRange(0, rowsAbove.Count - 1);
            // Figures name no columns: they end what stands above the table.
            if (headerPart >= 0 && rowsAbove[0].SelectMany(static line => line.Phrases).All(static phrase => IsFigure(phrase.Text))) rowsAbove.Clear();
        }

        // Only a title of one line stands above the names of the columns, and no names take many lines.
        if (header.Count > 0 && (parts.Count(part => part < headerPart) > 1 && !SharesOneTitle(inside, parts, headerPart) || header.Count(line => line.CrossesAny(x)) > 4)) return null;
        bool[] crossing = inside.Select(line => line.CrossesAny(x)).ToArray();
        int crossed = 0, parted = 0;
        for (int index = 0; index < inside.Count; index++) {
            if (parts[index] <= headerPart) continue;
            if (crossing[index]) crossed++;
            else if (inside[index].GetCells(x).Count(static cell => cell is not null) > 1) parted++;
        }
        if (crossed > Math.Max(1, body.Count / 4)) return null;
        // Two rules alone also set off a pull quote or a page's text, so more of the lines have to show the columns.
        if (headerPart < 0 && !belowRows && (parted < 3 || parted * 2 < body.Count) || parted == 0) return null;
        // A chart between rules has its unit and dates on one line, and nothing else beside them.
        if (inside.Count(line => !line.CrossesAny(x) && line.GetCells(x).Skip(1).Any(static cell => cell is not null)) < 2) return null;
        if (HoldsPageColumns(inside, parts, x)) return null;

        double[] separators = FindRowRules(horizontals, rules, inside, x, left, right, context);
        bool[] rowParts = FindSingleRowParts(inside, parts, headerPart, rules.Count - 1, x, dividers);
        bool StartsPart(int index) {
            if (parts[index] != parts[index - 1]) return true;
            if (crossing[index] != crossing[index - 1] && inside[index - 1].Y - inside[index].Y >= inside[index].FontSize * 0.9D) return true;
            double from = inside[index].Middle, to = inside[index - 1].Middle;
            return Array.Exists(separators, level => level > from && level < to);
        }
        bool[] starts = FindRowStarts(inside, x, StartsPart, context);
        for (int index = 1; index < inside.Count; index++) {
            if (!StartsPart(index) && (parts[index] <= headerPart || rowParts[parts[index]])) starts[index] = false;
        }
        int names = headerPart < 0 && !belowRows ? CountHeaderLines(inside, x) : 0;
        for (int index = 1; index < names; index++) starts[index] = false;
        var y = new List<double> { top };
        var rows = new List<List<RegionLine>>();
        for (int index = 0; index < inside.Count; index++) {
            if (index > 0 && starts[index]) {
                double boundary = (inside[index].Middle + inside[index - 1].Middle) / 2D;
                if (parts[index] != parts[index - 1]) boundary = levels[parts[index]];
                y.Add(boundary);
            }
            if (rows.Count < y.Count) rows.Add(new List<RegionLine>());
            rows[rows.Count - 1].Add(inside[index]);
        }
        y.Add(bottom);
        for (int index = rowsAbove.Count - 1; index >= 0; index--) {
            List<RegionLine> row = rowsAbove[index];
            rows.Insert(0, row);
            y.Insert(0, index == 0 ? row[0].Y + row[0].FontSize : (row[0].Middle + rowsAbove[index - 1][rowsAbove[index - 1].Count - 1].Middle) / 2D);
        }
        AddRowsBelow(rows, y, lines, x, inside, fontSize, horizontals, context);
        if (rows.Count < 2) return null;
        if (dividers.Count > 0 && (rows.Count < MinimumFrameRules && !rowParts.Contains(true) || BelongsToDrawing(inside, x, candidates))) return null;
        PdfStructuredTable? table = BuildFromRows(rows, x, y, candidates);
        if (table is not null) table.HasOpenDividers = dividers.Count > 0;
        return table;

        // A closed grid with one label at most in each of its rows already tells all a frame would.
        bool IsReadAsGrid() {
            context.ConsumeWork(grids.Count + dividers.Count + inside.Count);
            double first = dividers.Min(static divider => divider.Left);
            return grids.Exists(grid => grid.HasClosedCells && grid.YTop >= rules[0].Top - RowRuleEndTolerance && grid.YBottom <= rules[rules.Count - 1].Top + RowRuleEndTolerance &&
                grid.Columns[0].From <= left + RowRuleEndTolerance && grid.Columns[grid.Columns.Count - 1].To >= right - RowRuleEndTolerance) &&
                inside.Count(line => line.Words[0].From < first) < rules.Count;
        }

        // A rule that crosses a divider and ends above or below the middle of a text parts no rows.
        bool EndsInsideCells() {
            double highest = rules[0].Top - LatticeMinimumCellSize, lowest = rules[rules.Count - 1].Top + LatticeMinimumCellSize;
            context.ConsumeWork(horizontals.Count * (dividers.Count + 1L));
            return horizontals.Exists(rule => rule.Top < highest && rule.Top > lowest &&
                dividers.Exists(divider => rule.Left < divider.Left - RowRuleEndTolerance && rule.Right > divider.Left + RowRuleEndTolerance) && (EndsInText(rule.Left) || EndsInText(rule.Right)));
        }

        bool EndsInText(double place) {
            if (place <= left + RowRuleEndTolerance || place >= right - RowRuleEndTolerance || dividers.Exists(divider => Math.Abs(divider.Left - place) <= RowRuleEndTolerance)) return false;
            context.ConsumeWork(inside.Sum(static line => line.Phrases.Count + 1L));
            return inside.Exists(line => line.Phrases.Exists(phrase => phrase.From < place && phrase.To > place));
        }
    }

    /// <summary>
    /// Whether lines between the rules part columns of text. The axes and grid lines of charts stand beside few texts, leave
    /// columns empty and have space for the drawing.
    /// </summary>
    private static bool ShowColumns(List<PdfTableRuling> dividers, double[] x, List<RegionLine> lines, double bottom, double fontSize, PdfUnderstandingPageContext context) {
        const double DrawingHeight = 5D;
        context.ConsumeWork(lines.Count * (long)x.Length);
        var filled = new int[x.Length - 1];
        for (int index = 0; index < lines.Count; index++) {
            if ((index + 1 < lines.Count ? lines[index + 1].Y : bottom) < lines[index].Y - fontSize * DrawingHeight) return false;
            if (lines[index].CrossesAny(x)) continue;
            NumberPiece?[] cells = lines[index].GetCells(x);
            for (int column = 0; column < cells.Length; column++) if (cells[column] is not null) filled[column]++;
        }
        if (filled.Any(static count => count < 2)) return false;
        for (int column = 1; column + 1 < x.Length; column++) {
            double limit = x[column];
            List<PdfTableRuling> own = dividers.FindAll(rule => Math.Abs(rule.Left - limit) <= LatticeAxisTolerance);
            context.ConsumeWork(dividers.Count + lines.Count * (long)own.Count + 1L);
            if (own.Count > 0 && !lines.Exists(line => own.Exists(rule => rule.Top > line.Middle && rule.Bottom < line.Middle))) return false;
        }
        return true;
    }

    /// <summary>
    /// The last rule can stand above the last rows, such as the sums. They go on below it as far apart as the rows above are,
    /// each with a label and figures in the columns. A wrapped label takes the lines that follow more closely. Another rule
    /// across all columns ends them, as the table below starts there.
    /// </summary>
    private static void AddRowsBelow(List<List<RegionLine>> rows, List<double> y, List<RegionLine> lines, double[] x, List<RegionLine> inside, double fontSize,
        List<PdfTableRuling> horizontals, PdfUnderstandingPageContext context) {
        double leading = double.MaxValue, pitch = 0D, end = double.MinValue;
        for (int index = 1; index < inside.Count; index++) {
            double distance = inside[index - 1].Y - inside[index].Y;
            leading = Math.Min(leading, distance);
            pitch = Math.Max(pitch, distance);
        }
        RegionLine above = inside[inside.Count - 1];
        List<RegionLine>? row = null;
        double bottom = y[y.Count - 1];
        context.ConsumeWork(horizontals.Count);
        foreach (PdfTableRuling rule in horizontals) {
            // The two lines of a double rule are one boundary.
            if (rule.Top <= bottom - LatticeMinimumCellSize && rule.Left <= x[0] + RowRuleEndTolerance && rule.Right >= x[x.Length - 1] - RowRuleEndTolerance) end = Math.Max(end, rule.Top);
        }
        foreach (RegionLine line in TakeRegion(lines, x[0] - RowRuleEndTolerance, x[x.Length - 1], end, bottom, context)) {
            double distance = above.Y - line.Y;
            context.ConsumeWork(line.Words.Count + x.Length);
            if (distance > pitch * 1.1D || Math.Abs(line.FontSize - fontSize) > fontSize * 0.1D || line.CrossesAny(x)) break;
            NumberPiece?[] cells = line.GetCells(x);
            if (cells[0] is not { } label || !label.Text.Any(char.IsLetter)) break;
            if (HoldsFigures(line, x) && NamesColumns(new List<RegionLine> { line }, x, inside, fontSize)) {
                if (row is not null) y.Add((above.Middle + line.Middle) / 2D);
                rows.Add(row = new List<RegionLine>());
            } else if (row is null || distance > leading * 1.1D || pitch < leading * 1.15D || cells.Count(static cell => cell is not null) > 1) {
                break;
            }
            row.Add(line);
            above = line;
        }
        if (row is not null) y.Add(above.Y - above.FontSize * 0.3D);
    }

    /// <summary>
    /// Whether space parts the dividers of one table from those of the next: space without text, or with a text that has no
    /// lines at its sides while the rows above and below have them.
    /// </summary>
    private static bool PartsTables(List<PdfTableRuling> dividers, List<PdfTableRuling> sides, List<RegionLine> lines, double fontSize, PdfUnderstandingPageContext context) {
        if (dividers.Count < 2) return false;
        // Dividers between the names of the next table start below the rows of this one.
        double highest = dividers.Max(static rule => rule.Top);
        if (lines.Count(line => line.Middle > highest && line.Phrases.Count > 1) > 1) return true;
        context.ConsumeWork(dividers.Count * 4L);
        double reached = double.MaxValue;
        foreach (PdfTableRuling rule in dividers.OrderByDescending(static rule => rule.Top)) {
            if (reached != double.MaxValue && reached - rule.Top >= fontSize) {
                context.ConsumeWork(lines.Count + sides.Count * 3L);
                List<RegionLine> between = lines.FindAll(line => line.Middle < reached && line.Middle > rule.Top);
                if (between.Count == 0) return true;
                // A row of several cells belongs to the table, whether its sides are drawn or not.
                if (between.Exists(static line => line.Phrases.Count > 1)) {
                    reached = Math.Min(reached, rule.Bottom);
                    continue;
                }
                double middle = (reached + rule.Top) / 2D;
                if (!sides.Exists(side => side.Top > middle && side.Bottom < middle) && sides.Exists(side => side.Bottom >= middle) && sides.Exists(side => side.Top <= middle)) return true;
            }
            reached = Math.Min(reached, rule.Bottom);
        }
        return false;
    }

    /// <summary>The columns with their limits on the dividers, or null when a text runs across one of them.</summary>
    private static double[]? MoveToDividers(double[] x, List<PdfTableRuling> dividers, List<RegionLine> lines, PdfUnderstandingPageContext context) {
        var limits = new List<double>(x);
        foreach (PdfTableRuling divider in dividers) {
            context.ConsumeWork(lines.Count + limits.Count);
            if (lines.Exists(line => line.Middle < divider.Top && line.Middle > divider.Bottom && line.Crosses(divider.Left))) return null;
            if (limits.Exists(limit => Math.Abs(limit - divider.Left) <= LatticeAxisTolerance)) continue;
            context.ConsumeWork(lines.Sum(static line => (long)line.Words.Count) * 2L);
            int after = limits.FindIndex(limit => limit > divider.Left);
            if (after > 1 && IsSameGap(limits[after - 1], divider.Left)) limits[after - 1] = divider.Left;
            else if (after > 0 && after < limits.Count - 1 && IsSameGap(divider.Left, limits[after])) limits[after] = divider.Left;
            else if (after > 0) limits.Insert(after, divider.Left);
        }
        return limits.Count > MaximumPositionedRecoveryColumns ? null : limits.ToArray();

        bool IsSameGap(double from, double to) => !lines.Exists(line => line.Phrases.Count > 1 && line.Words.Exists(word => word.From + word.To > from * 2D && word.From + word.To < to * 2D));
    }

    /// <summary>
    /// The rule above a table can stand over its caption. The lines of the caption start at the left edge, further from
    /// the names of the columns than lines of one text are from each other.
    /// </summary>
    private static void LeaveOutCaption(List<RegionLine> lines, double end, double left, double right, ref double top) {
        int count = 0;
        for (int index = 0; index + 1 < lines.Count && IsOneText(lines[index]) && lines[index + 1].Middle > end; index++) {
            if (lines[index].Words[0].From <= left + lines[index].FontSize && lines[index].Y - lines[index + 1].Y >= lines[index].FontSize * 1.5D) count = index + 1;
        }
        // One short line can be the name of the first column, above the others.
        if (count == 0 || count == 1 && lines[0].Phrases[0].To - lines[0].Phrases[0].From < (right - left) * 0.35D) return;
        lines.RemoveRange(0, count);
        top = lines[0].Y + lines[0].FontSize;

        // The number of a table stands a little apart from its title.
        static bool IsOneText(RegionLine line) => line.Phrases.Count == 1 || line.Phrases.Count == 2 && line.Phrases[1].From - line.Phrases[0].To < line.FontSize * 2D &&
            line.Phrases[1].To - line.Phrases[1].From > line.FontSize * 8D;
    }

    /// <summary>The rule at the foot can also stand below the source and the notes, which are set off from the last row.</summary>
    private static void LeaveOutSource(List<RegionLine> lines, double start, double left, double right, ref double bottom) {
        int last = lines.FindLastIndex(static line => line.Phrases.Count > 1);
        if (last < 2 || last + 1 >= lines.Count || lines[last].Middle > start) return;
        RegionLine source = lines[last + 1];
        double pitch = lines[last - 1].Y - lines[last].Y;
        if (source.Words[0].From > left + source.FontSize || lines[last].Y - source.Y < pitch * 1.5D ||
            source.Phrases[0].To - source.Phrases[0].From < (right - left) * 0.35D) return;
        lines.RemoveRange(last + 1, lines.Count - last - 1);
        bottom = lines[last].Y - lines[last].FontSize * 0.3D;
    }

    /// <summary>Whether the first line stands alone in the middle, further from the next one than the lines are from each other.</summary>
    private static bool HasOwnTitle(List<RegionLine> lines, double middle) {
        if (lines.Count < 4 || lines[0].Phrases.Count != 1) return false;
        NumberPiece title = lines[0].Phrases[0];
        if (Math.Abs((title.From + title.To) / 2D - middle) > lines[0].FontSize * 2D) return false;
        double pitch = Median(lines.Skip(2).Select((line, index) => lines[index + 1].Y - line.Y).ToList());
        return lines[0].Y - lines[1].Y > pitch * 1.2D;
    }

    /// <summary>
    /// Whether the lines are a table of contents: they end with page numbers that go back only where the next list
    /// starts, after a row of dots or behind numbered headings.
    /// </summary>
    private static bool ListsPages(List<RegionLine> lines) {
        const int MinimumEntries = 5;
        int entries = 0, dotted = 0, nested = 0, page = 0, restarts = 0;
        foreach (RegionLine line in lines) {
            string last = line.Words[line.Words.Count - 1].Text;
            int start = last.Length;
            while (start > 0 && last[start - 1] is >= '0' and <= '9') start--;
            if (start == last.Length || last.Length - start > 4 || start > 0 && last[start - 1] != '.') continue;
            int number = 0;
            for (int index = start; index < last.Length; index++) number = number * 10 + last[index] - '0';
            bool hasDots = line.Words.Exists(static word => word.Text.Contains("....", StringComparison.Ordinal)) || line.Words.Count(static word => word.Text == ".") > 3;
            if (start > 0 && !hasDots) continue;
            if (number < page) restarts++;
            page = number;
            entries++;
            if (hasDots) dotted++;
            // As 2.1 or 2.1.1, but no amount in the columns of figures: a heading follows it.
            string first = line.Words[0].Text;
            if (line.Words.Count > 2 && first.IndexOf('.') is > 0 and var dot && dot < first.Length - 1 && first.All(static character => character is >= '0' and <= '9' or '.') &&
                line.Words[1].Text.Any(char.IsLetter)) nested++;
        }
        return entries >= MinimumEntries && entries * 2 > lines.Count && restarts * 8 <= entries && (dotted * 2 > entries || nested * 3 >= entries);
    }

    // Without a rule below them, the lines of wrapped names are closer together than the rows of figures that follow.
    private static int CountHeaderLines(List<RegionLine> lines, double[] x) {
        int count = lines.FindIndex(line => line.GetCells(x).Any(static cell => cell is { } value && IsFigure(value.Text)));
        if (count < 2 || count > 4 || lines.Count - count < 3) return 0;
        double pitch = lines[count - 1].Y - lines[count].Y;
        for (int index = 0; index < count; index++) {
            if (lines[index].GetCells(x).Count(static cell => cell is not null) < 2 || index > 0 && lines[index - 1].Y - lines[index].Y > pitch * 0.9D) return 0;
        }
        for (int index = count; index < lines.Count; index++) {
            NumberPiece?[] cells = lines[index].GetCells(x);
            if (cells.Count(static cell => cell is { } value && IsFigure(value.Text)) * 2 < cells.Count(static cell => cell is not null)) return 0;
        }
        return count;
    }

    /// <summary>Builds the table as if rules parted its rows and columns, except where a text runs across a column.</summary>
    private static PdfStructuredTable? BuildFromRows(List<List<RegionLine>> rows, double[] x, List<double> y, PdfPageTableCandidates candidates, List<PdfTextSpan>? spans = null) {
        PdfUnderstandingPageContext context = candidates.Context;
        var ruled = y.Select(level => CreateSegment(horizontal: true, level, x[0], x[x.Length - 1])).ToList();
        var dividers = new List<PdfTableRuling>();
        for (int column = 0; column < x.Length; column++) {
            for (int row = 0; row < rows.Count; row++) {
                context.ConsumeWork();
                if (column > 0 && column < x.Length - 1 && rows[row].Exists(line => line.Crosses(x[column]))) continue;
                dividers.Add(CreateSegment(horizontal: false, x[column], y[row + 1], y[row]));
            }
        }
        return BuildLatticeTable(spans ?? candidates.GetLatticeSpans(), x, y.ToArray(), dividers, ruled, inSeries: true, context, rowsAreKnown: true);
    }

    // The first cell of a table that goes on from the page before can hold several lines without a name beside them.
    private static bool SharesOneTitle(List<RegionLine> lines, int[] parts, int headerPart) {
        double left = lines.Where((_, index) => parts[index] < headerPart).Min(static line => line.Words[0].From);
        return left > lines.Where((_, index) => parts[index] >= headerPart).Min(static line => line.Words[0].From) + lines[0].FontSize * 2D;
    }

    /// <summary>Whether the page's own text columns stand between the rules: lines that fill two columns, many in a row.</summary>
    private static bool HoldsPageColumns(List<RegionLine> lines, int[] parts, double[] x) {
        const int MinimumLines = 6;
        int columnCount = x.Length - 1;
        var filled = new int[columnCount];
        int part = -1, prose = 0, count = 0;
        for (int index = 0; index <= lines.Count; index++) {
            if (index == lines.Count || parts[index] != part) {
                if (part >= 0) {
                    count++;
                    if (filled.Count(static lines => lines >= MinimumLines) > 1 && filled[0] >= MinimumLines) prose++;
                }
                if (index == lines.Count) break;
                part = parts[index];
                Array.Clear(filled, 0, columnCount);
            }
            NumberPiece?[] cells = lines[index].GetCells(x);
            for (int column = 0; column < columnCount; column++) {
                if (cells[column] is not { } cell) continue;
                PdfUnicodeScalarAnalysis.CountCharacters(cell.Text, out int letters, out int digits, out _);
                if (letters > digits * 2 && cell.To - cell.From >= Math.Max(lines[index].FontSize * 10D, (x[column + 1] - x[column]) * 0.7D)) filled[column]++;
            }
        }
        return prose * 2 >= count;
    }

    /// <summary>
    /// The shorter rules between the rows, such as those below a heading over several columns. A line drawn under a word
    /// ends with the word.
    /// </summary>
    private static double[] FindRowRules(List<PdfTableRuling> horizontals, List<PdfTableRuling> rules, List<RegionLine> lines, double[] x,
        double left, double right, PdfUnderstandingPageContext context) {
        double top = rules[0].Top - LatticeMinimumCellSize, bottom = rules[rules.Count - 1].Top + LatticeMinimumCellSize;
        var result = new List<double>();
        foreach (PdfTableRuling rule in horizontals) {
            context.ConsumeWork();
            if (rule.Top >= top || rule.Top <= bottom || rule.Left < left - RowRuleEndTolerance || rule.Right > right + RowRuleEndTolerance ||
                rule.Right - rule.Left < (right - left) / (x.Length * 2D)) continue;
            if (!Underlines(rule, lines, context)) result.Add(rule.Top);
        }
        return result.ToArray();
    }

    private static bool Underlines(PdfTableRuling rule, List<RegionLine> lines, PdfUnderstandingPageContext context) {
        foreach (RegionLine line in lines) {
            context.ConsumeWork();
            if (line.Y - rule.Top <= -1D || line.Y - rule.Top >= line.FontSize * 0.4D) continue;
            // The text above such a line fills it from end to end. An entry of a contents page does so with its dots.
            List<NumberPiece> phrases = line.Phrases.FindAll(phrase => phrase.To > rule.Left && phrase.From < rule.Right);
            if (phrases.Count == 0 || phrases[0].From > rule.Left + 2D || phrases[phrases.Count - 1].To < rule.Right - 2D) continue;
            if (phrases.Sum(phrase => Math.Min(phrase.To, rule.Right) - Math.Max(phrase.From, rule.Left)) >= (rule.Right - rule.Left) * 0.85D) return true;
        }
        return false;
    }

    /// <summary>
    /// The parts between two rules that are one row, however many lines its cells take: each has one text at most in the first
    /// column and no figures below each other. When too few parts are, the rules group rows instead of parting them.
    /// </summary>
    private static bool[] FindSingleRowParts(List<RegionLine> lines, int[] parts, int headerPart, int partCount, double[] x, List<PdfTableRuling> dividers) {
        var single = new bool[partCount];
        var closed = new bool[partCount];
        int bodyParts = partCount - headerPart - 1, singles = 0;
        if (bodyParts < 2 && dividers.Count == 0) return single;
        for (int part = headerPart + 1; part < partCount; part++) {
            List<RegionLine> own = lines.Where((_, index) => parts[index] == part).ToList();
            if (own.Count == 0) continue;
            single[part] = true;
            bool listsEntries = false;
            int filledLines = 0;
            NumberPiece?[]? above = null;
            double labelY = double.NaN, labelSize = 0D;
            foreach (RegionLine line in own) {
                NumberPiece?[] cells = line.GetCells(x);
                for (int column = 0; column < cells.Length && above is not null; column++) {
                    if (cells[column] is { } cell && above[column] is { } other && IsFigure(cell.Text) && IsFigure(other.Text)) {
                        single[part] = false;
                        // References to other texts, such as "SP 800-53", are no amounts.
                        listsEntries |= !PdfUnicodeScalarAnalysis.ContainsLetter(cell.Text) && !PdfUnicodeScalarAnalysis.ContainsLetter(other.Text);
                    }
                    // No sentence says the same twice, one line below the other.
                    listsEntries |= cells[column] is { } entry && above[column] is { } same && entry.Text == same.Text;
                }
                if (cells.Count(static cell => cell is not null) > 1) filledLines++;
                if (cells[0] is not null) {
                    // A label may wrap, but one further down names the next row.
                    double size = Math.Max(labelSize, line.FontSize);
                    if (labelY - line.Y > size * MaximumParagraphLeading) {
                        single[part] = false;
                        listsEntries |= labelY - line.Y > size * 2D;
                    }
                    labelY = line.Y;
                    labelSize = line.FontSize;
                }
                above = cells;
            }
            if (single[part]) singles++;
            // Dividers from one rule to the next close cells around whole paragraphs.
            closed[part] = !listsEntries && dividers.Count > 0 && Enumerable.Range(1, x.Length - 2).All(column => dividers.Exists(rule =>
                Math.Abs(rule.Left - x[column]) <= LatticeAxisTolerance && rule.Top > own[0].Middle && rule.Bottom < own[own.Count - 1].Middle)) && (filledLines < 2 || HoldsParagraphs(own, x));
        }
        if (bodyParts < 2 || singles * 2 < bodyParts) Array.Clear(single, 0, single.Length);
        for (int part = 0; part < partCount; part++) single[part] |= closed[part];
        return single;
    }

    /// <summary>Whether the first row of a table names most of its columns. Years are names there.</summary>
    internal static bool NamesColumns(PdfStructuredTable table) {
        if (table.Rows.Count == 0) return false;
        int names = 0, figures = 0;
        for (int column = 1; column < table.Rows[0].Length; column++) {
            string cell = table.Rows[0][column].Trim();
            if (cell.Length == 0) continue;
            if (IsFigure(cell) && !IsYear(cell)) figures++;
            else names++;
        }
        return names > figures && names * 2 >= table.Columns.Count - 1;
    }

    /// <summary>Whether a table holds more rows of figures than a frame, or the same ones with the names the frame leaves out.</summary>
    internal static bool HoldsMoreFigureRows(PdfStructuredTable table, PdfStructuredTable frame) {
        int own = table.Rows.Count(IsFigureRow), framed = frame.Rows.Count(IsFigureRow);
        return own > framed || own == framed && own > 0 && IsFigureRow(frame.Rows[0]) && !IsFigureRow(table.Rows[0]);

        static bool IsFigureRow(string[] row) => row[0].Length > 0 && row.Skip(1).Count(static cell => IsFigure(cell)) > 1;
    }

    // Lines of a paragraph break where the next word has no room left. Short entries below each other leave room.
    private static bool HoldsParagraphs(List<RegionLine> lines, double[] x) {
        int stacked = 0, paragraphs = 0;
        double space = lines[0].FontSize * 0.25D;
        var cells = lines.ConvertAll(line => line.GetCells(x));
        for (int column = 0; column + 1 < x.Length; column++) {
            int pairs = 0, full = 0;
            double right = x[column + 1];
            if (cells.Exists(row => row[column] is not null)) right -= Math.Min(lines[0].FontSize, Math.Max(0D, cells.Min(row => row[column]?.From ?? double.MaxValue) - x[column]));
            for (int line = 1; line < lines.Count; line++) {
                if (cells[line - 1][column] is not { } above || cells[line][column] is not { } cell || lines[line - 1].Y - lines[line].Y > lines[line].FontSize * MaximumParagraphLeading) continue;
                pairs++;
                int word = cell.Text.IndexOf(' ');
                double width = (cell.To - cell.From) * (word < 0 ? 1D : (double)word / cell.Text.Length);
                if (above.To + space + width > right) full++;
            }
            if (pairs == 0) continue;
            // Short labels below each other, one beside each of the other texts, name rows.
            if (column == 0 && full == 0 && cells.TrueForAll(static row => row[0] is not null || row.Count(static cell => cell is not null) < 2)) return false;
            stacked++;
            if (full * 2 >= pairs) paragraphs++;
        }
        return paragraphs > 0 && paragraphs * 2 >= stacked;
    }

    // The names of the columns can stand above the first rule, each in line with the text of its column. Where the rules are
    // drawn below the rows, the first row stands there and its names above it.
    private static List<List<RegionLine>> ReadRowsAbove(List<RegionLine> lines, List<PdfTableRuling> rules, double[] x, List<RegionLine> inside, double fontSize,
        bool belowRows, double leading, PdfUnderstandingPageContext context) {
        double top = rules[0].Top, pitch = top - rules[1].Top;
        List<RegionLine> above = TakeRegion(lines, x[0] - RowRuleEndTolerance, x[x.Length - 1], top, top + Math.Max(fontSize * 5D, pitch * 3D), context);
        var rows = new List<List<RegionLine>>();
        int index = above.Count - 1;
        List<RegionLine>? first = ReadRow(top, HeadingRowReach, belowRows ? rules.Zip(rules.Skip(1), static (one, next) => one.Top - next.Top).Min() * 0.9D : double.MaxValue);
        // Lines that fill their columns can still be the end of a row whose label stands further up.
        if (first is null || !first.Exists(line => line.GetCells(x)[0] is not null)) first = ReadLabelledRow(first is not null) ?? first;
        if (first is null) return rows;
        rows.Add(first);
        index = above.IndexOf(first[0]) - 1;
        if (ReadRow(first[0].Y, pitch * 1.25D / fontSize, double.MaxValue) is { } names && names.TrueForAll(line => line.FontSize <= fontSize * 1.1D) &&
            !names.SelectMany(line => line.Phrases).Any(static phrase => IsFigure(phrase.Text))) rows.Insert(0, names);
        return rows;

        // The paragraphs of a cell are as far apart as those of the rows below. The row starts with its label.
        List<RegionLine>? ReadLabelledRow(bool besideText) {
            double next = top;
            for (int start = above.Count - 1; start >= 0; start--) {
                RegionLine line = above[start];
                if (line.Y - next > (start == above.Count - 1 ? line.FontSize * HeadingRowReach : leading * 1.1D) || line.CrossesAny(x)) return null;
                next = line.Y;
                NumberPiece?[] cells = line.GetCells(x);
                if (cells[0] is null) continue;
                // A title stands alone above lines that are a row without it.
                if (besideText && cells.Count(static cell => cell is not null) < 2) return null;
                // The text beside the label can stand slightly higher.
                while (start > 0 && above[start - 1].Y - line.Y < line.FontSize * 0.5D && !above[start - 1].CrossesAny(x)) start--;
                List<RegionLine> row = above.GetRange(start, above.Count - start);
                return NamesColumns(row, x, inside, fontSize) ? row : null;
            }
            return null;
        }

        // Where the rules part the rows, full lines as far apart as those are rows of their own.
        List<RegionLine>? ReadRow(double next, double reach, double rowPitch) {
            var row = new List<RegionLine>();
            for (; index >= 0; index--) {
                RegionLine line = above[index];
                if (next - line.Y > 0D || line.Y - next > line.FontSize * (row.Count == 0 ? reach : 1.4D) || line.CrossesAny(x)) break;
                // A title in larger letters can stand as close above the names as their own lines.
                if (row.Count > 0 && line.FontSize > row[0].FontSize * 1.1D) break;
                if (row.Count > 0 && line.Y - next >= rowPitch && FillsColumnsOf(row[0], line)) break;
                row.Insert(0, line);
                next = line.Y;
            }
            // So can a short text, which is left out when it does not stand in line with the columns.
            for (; row.Count > 0; row.RemoveAt(0)) {
                if (NamesColumns(row, x, inside, fontSize)) return row;
            }
            return null;
        }

        bool FillsColumnsOf(RegionLine line, RegionLine other) {
            NumberPiece?[] cells = line.GetCells(x), others = other.GetCells(x);
            return cells[0] is not null && !cells.Where((cell, column) => cell is null && others[column] is not null).Any();
        }
    }

    private static bool NamesColumns(List<RegionLine> heading, double[] x, List<RegionLine> inside, double fontSize) {
        var filled = new bool[x.Length - 1];
        int apart = 0;
        foreach (RegionLine line in heading) {
            NumberPiece?[] cells = line.GetCells(x);
            for (int column = 0; column < cells.Length; column++) {
                if (cells[column] is not { } cell) continue;
                if (filled[column]) continue;
                bool aligned = inside.Exists(other => other.GetCells(x)[column] is { } value && !other.Crosses(x[column]) &&
                    (Math.Abs(value.From - cell.From) <= fontSize * 0.35D || Math.Abs(value.To - cell.To) <= fontSize * 0.35D ||
                    Math.Abs(value.From + value.To - cell.From - cell.To) <= fontSize * 0.7D));
                if (!aligned) apart++;
                filled[column] = true;
            }
        }
        int count = filled.Count(static value => value);
        return count >= 2 && count * 2 > x.Length - 1 && apart * 4 <= count;
    }
}
