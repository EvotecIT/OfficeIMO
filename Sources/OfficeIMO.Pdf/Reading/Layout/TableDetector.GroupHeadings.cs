namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    private const int MaximumGroupLevels = 3;

    /// <summary>
    /// Adds the lines of headings that stand over groups of columns, such as "Group" and "Company" over two years each. They have
    /// fewer texts than the table has columns, so the rows are recognized without them. Every heading has to stand over the middle
    /// of a group and all groups have to be alike, or a rule below a heading has to show its columns. A caption or a sentence above
    /// the table does neither. What stands over the names of the rows in these lines goes on in the name below it.
    /// </summary>
    internal static void AttachGroupHeadings(List<PdfStructuredTable> tables, PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        HashSet<PdfTextSpan>? owned = null;
        foreach (PdfStructuredTable table in tables) {
            context.ConsumeWork();
            if (table.Columns.Count < 4 || table.Rows.Count < 3 || table.HasRuledBounds || table.Kind is "leaders") continue;
            context.ConsumeWork((long)table.Rows.Count * table.Columns.Count);
            if (PdfLogicalTableAnalysis.CountTypedColumnHeaderRows(table.Rows, table.Columns.Count) == 0 && !(NamesColumns(table) &&
                table.Rows.Skip(1).Count(static row => row.Skip(1).Count(static cell => IsFigure(cell)) > 1) * 2 >= table.Rows.Count)) continue;
            if (owned is null) {
                owned = new HashSet<PdfTextSpan>();
                foreach (PdfStructuredTable other in tables) {
                    context.ConsumeWork(other.SourceRuns.Count);
                    owned.UnionWith(other.SourceRuns);
                }
            }
            List<RegionLine> lines = candidates.GetRegionLines();
            var level = new GroupLevel();
            while (TryAttachGroupHeadings(table, level, lines, owned, candidates)) { }
        }
    }

    /// <summary>The headings attached last, which the line above can go on with or stand over.</summary>
    private sealed class GroupLevel {
        internal int Rows { get; set; }
        internal int Width { get; set; } = 1;
        internal List<NumberPiece> Headings { get; set; } = new();
        internal int[] Places { get; set; } = Array.Empty<int>();
    }

    private static bool TryAttachGroupHeadings(PdfStructuredTable table, GroupLevel level, List<RegionLine> lines, HashSet<PdfTextSpan> owned,
        PdfPageTableCandidates candidates) {
        PdfUnderstandingPageContext context = candidates.Context;
        double[] limits = table.Columns.Select(static column => column.From).Concat(new[] { table.Columns[table.Columns.Count - 1].To }).ToArray();
        double left = limits[0], right = limits[limits.Length - 1];
        bool ruled = table.Kind == "ruling-lattice";
        var labels = new List<(RegionLine Line, NumberPiece Phrase)>();
        double below = table.YTop, size = 0D;
        context.ConsumeWork(lines.Count);
        // The lines go down the page, so the nearest one above the table comes last.
        for (int index = lines.Count - 1; index >= 0; index--) {
            RegionLine line = lines[index];
            if (line.Y <= below + (ruled && labels.Count == 0 ? -1D : line.FontSize * 0.5D)) {
                if (labels.Count == 0 && line.Phrases.Exists(phrase => phrase.To > left && phrase.From < right)) size = line.FontSize;
                continue;
            }
            List<NumberPiece> phrases = line.Phrases.FindAll(phrase => phrase.To > left && phrase.From < right);
            context.ConsumeWork(line.Phrases.Count);
            if (phrases.Count == 0) continue;
            if (line.Y - below > line.FontSize * 3D || phrases[phrases.Count - 1].To > right + line.FontSize) return false;
            if (phrases[0].To <= limits[1]) {
                labels.Insert(0, (line, phrases[0]));
                phrases.RemoveAt(0);
                // The name of the rows can stand in the middle between two levels of headings.
                if (phrases.Count == 0) {
                    if (labels.Count > 2) return false;
                    below = line.Y;
                    continue;
                }
            }
            return Attach(line, phrases);
        }
        return false;

        bool Attach(RegionLine line, List<NumberPiece> headings) {
            if (headings.Exists(static heading => PdfLogicalTableAnalysis.LooksLikeNumericValue(heading.Text) && !IsYear(heading.Text))) return false;
            // A title has larger letters than the names of the columns.
            if (headings.Count == 1 && line.FontSize > size * 1.15D) return false;
            // Rules show the columns best. A drawn frame ends the table, unless a rule goes on to the heading.
            int[]? places = FindRuledGroups(line, headings, table, limits, candidates, out int columns);
            if (places is null && !ruled && line.Y - below <= line.FontSize * 2.2D) places = FindEqualGroups(headings, limits, line.FontSize, out columns);
            // A heading of two lines goes on below.
            bool goesOn = labels.Count == 0 && level.Rows > 0 && line.Y - table.YTop + (ruled ? line.FontSize : 0D) <= line.FontSize * 1.4D && (places is null || columns <= level.Width);
            if (goesOn) {
                places = headings.ConvertAll(heading => {
                    List<NumberPiece> under = level.Headings.FindAll(below => heading.From < below.To && heading.To > below.From);
                    return under.Count == 1 ? level.Headings.IndexOf(under[0]) : -1;
                }).ToArray();
                if (places.Distinct().Count() < places.Length || Array.Exists(places, static place => place < 0)) return false;
                places = Array.ConvertAll(places, place => level.Places[place]);
            } else if (places is null || columns <= level.Width || level.Rows == MaximumGroupLevels) {
                return false;
            }
            string[] row = Enumerable.Repeat(string.Empty, table.Columns.Count).ToArray();
            var spans = new List<PdfTextSpan>();
            for (int index = 0; index < headings.Count; index++) {
                if (ReadPhrase(line, headings[index]) is not { } text) return false;
                row[places[index]] = text;
            }
            string label = string.Empty;
            foreach ((RegionLine Line, NumberPiece Phrase) part in labels) {
                if (ReadPhrase(part.Line, part.Phrase) is not { } text) return false;
                label = label.Length == 0 ? text : label + " " + text;
            }
            if (label.Length > 0) {
                string[] named = table.MutableRows[level.Rows];
                named[0] = named[0].Length == 0 ? label : label + " " + named[0];
            }
            if (goesOn) {
                foreach (int place in places) table.MutableRows[0][place] = row[place] + " " + table.MutableRows[0][place];
            } else {
                table.MutableRows.Insert(0, row);
                level.Rows++;
                level.Width = columns;
                level.Headings = headings;
                level.Places = places;
            }
            table.SourceRuns = spans.Concat(table.SourceRuns).Distinct().ToArray();
            if (table.SourceLines.Count > 0) {
                string text = string.Join(" ", row.Where(static cell => cell.Length > 0));
                table.SourceLines = new[] { new TextLayoutEngine.TextLine(line.Y, spans.Min(static span => span.X), spans.Max(static span => span.X + Math.Max(0D, span.Advance)), text, spans) }
                    .Concat(table.SourceLines).ToArray();
                if (table.LeadingCaption?.Trim() == text) table.LeadingCaption = null;
            }
            table.YTop = ruled ? line.Y + line.FontSize : line.Y;
            owned.UnionWith(spans);
            return true;

            // The text of a phrase, whose runs then belong to the table, or null when they stand in another one or go on outside.
            string? ReadPhrase(RegionLine source, NumberPiece phrase) {
                var runs = new List<PdfTextSpan>();
                bool whole = true;
                context.ConsumeWork(candidates.Lines.Count);
                foreach (TextLayoutEngine.TextLine native in candidates.Lines) {
                    if (Math.Abs(native.Y - source.Y) > source.FontSize * 0.5D) continue;
                    context.ConsumeWork(native.Spans.Count);
                    foreach (PdfTextSpan span in native.Spans) {
                        double end = span.X + Math.Max(0D, span.Advance);
                        if (string.IsNullOrWhiteSpace(span.Text) || span.X > phrase.To - 0.1D || end < phrase.From + 0.1D) continue;
                        if (owned.Contains(span) || IsQuarterTurned(span) || end > right + source.FontSize || span.X < left - source.FontSize) return null;
                        whole &= span.X >= phrase.From - 0.5D && end <= phrase.To + source.FontSize * 0.5D;
                        runs.Add(span);
                    }
                }
                if (runs.Count == 0) return null;
                spans.AddRange(runs);
                return whole ? TextLayoutEngine.BuildLineText(runs, context.LayoutOptions.ToEngineOptions()).Trim() : phrase.Text;
            }
        }
    }

    /// <summary>
    /// The first column under each heading when all of them stand over the middle of equal groups, which together are all
    /// columns but the first one, or null.
    /// </summary>
    private static int[]? FindEqualGroups(List<NumberPiece> headings, double[] limits, double fontSize, out int width) {
        int columns = limits.Length - 2;
        width = headings.Count < 2 || columns % headings.Count != 0 ? 0 : columns / headings.Count;
        if (width < 2) return null;
        var places = new int[headings.Count];
        for (int index = 0; index < places.Length; index++) {
            places[index] = 1 + index * width;
            double from = limits[places[index]], to = limits[places[index] + width], start = headings[index].From, end = headings[index].To;
            // The outer limits are those of the figures, which a heading can be wider than.
            if (start < from - (index == 0 ? fontSize : 1D) || end > to + (index == places.Length - 1 ? fontSize : 1D) || Math.Abs(start + end - from - to) / 2D > (to - from) * 0.2D) return null;
        }
        return places;
    }

    /// <summary>
    /// The first column under each heading when a rule below the heading reaches over several columns, or null. A shorter rule
    /// right above it shows its columns better. Other texts of the line have to stand over one column each.
    /// </summary>
    private static int[]? FindRuledGroups(RegionLine line, List<NumberPiece> headings, PdfStructuredTable table, double[] limits, PdfPageTableCandidates candidates, out int width) {
        PdfUnderstandingPageContext context = candidates.Context;
        width = 0;
        List<PdfTableRuling> rules;
        try {
            using (context.UseBorderBudget()) {
                double lowest = table.YTop - (table.Kind == "ruling-lattice" ? line.FontSize : 0D);
                List<PdfTableRuling> horizontal = candidates.GetLatticeRules().Horizontal;
                context.ConsumeWork(horizontal.Count + 1L);
                rules = horizontal.FindAll(rule => rule.Top <= line.Y + line.FontSize * 1.8D && rule.Top > lowest && rule.Left > (limits[0] + limits[1]) / 2D && rule.Right > limits[1]);
            }
        } catch (OfficeLimitExceededException) when (context.IsBorderBudgetExhausted) {
            // Borders are optional: without them the text decides alone.
            context.SkippedTableBorders = true;
            return null;
        }
        var places = new int[headings.Count];
        int next = 1;
        for (int index = 0; index < places.Length; index++) {
            NumberPiece heading = headings[index];
            context.ConsumeWork(rules.Count + limits.Length);
            int first = 0, last = 0;
            List<PdfTableRuling> own = rules.FindAll(rule => rule.Left <= heading.From + 1D && rule.Right >= heading.To - 1D);
            PdfTableRuling? shown = own.Exists(rule => rule.Top <= line.Y + 1D) ? own.OrderBy(static rule => rule.Right - rule.Left).First() : null;
            for (int column = next; column < limits.Length - 1; column++) {
                double middle = (limits[column] + limits[column + 1]) / 2D;
                if (shown is { } rule ? middle < rule.Left || middle > rule.Right : heading.From < limits[column] - 1D || heading.To > limits[column + 1] + 1D) continue;
                if (first == 0) first = column;
                last = column;
            }
            if (first == 0) return null;
            places[index] = first;
            width = Math.Max(width, last - first + 1);
            next = last + 1;
            // It stands in the middle of the rule or at one of its ends.
            if (shown is { } wide && Math.Abs(heading.From + heading.To - wide.Left - wide.Right) > line.FontSize * 2D &&
                heading.From - wide.Left > line.FontSize && wide.Right - heading.To > line.FontSize) return null;
            // The upper edge of a frame does not belong to the title above it.
            if (table.Kind == "ruling-lattice" && last - first + 3 == limits.Length && !own.Exists(rule => rule.Top > line.Y + 1D)) return null;
        }
        return width > 1 ? places : null;
    }
}
