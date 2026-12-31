namespace OfficeIMO.Pdf;

internal static partial class PdfAdvancedUnderstandingStages {
    private const int MinimumFlowLines = 5;

    /// <summary>The space between two columns of running text, over the height both columns share.</summary>
    internal readonly struct ColumnGutter {
        internal ColumnGutter(double start, double end, double bottom, double top) {
            Start = start;
            End = end;
            Bottom = bottom;
            Top = top;
        }

        internal double Start { get; }
        internal double End { get; }
        internal double Bottom { get; }
        internal double Top { get; }
        internal bool Covers(double y) => y >= Bottom && y <= Top;
    }

    /// <summary>
    /// Finds the gutters between columns of running text. A column is a set of lines that start at the same place and
    /// mostly fill the same width, and two of them side by side leave a strip that almost no line crosses.
    /// </summary>
    internal static List<ColumnGutter> FindColumnGutters(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines,
        bool[]? runningText = null) {
        var gutters = new List<ColumnGutter>();
        if (context.LayoutOptions.ForceSingleColumn || lines.Count < MinimumFlowLines * 2) return gutters;
        bool[] running = runningText ?? FindRunningText(context, lines);
        PdfUnderstandingLine[] prose = lines.Where((line, index) => Math.Abs(line.RotationDegrees) <= 2D && running[index])
            .OrderBy(static line => line.XStart).ToArray();
        var columns = new List<PdfUnderstandingLine[]>();
        for (int start = 0; start < prose.Length;) {
            int end = start + 1;
            while (end < prose.Length && prose[end].XStart - prose[start].XStart <= 2D) end++;
            if (end - start >= MinimumFlowLines) columns.Add(new ArraySegment<PdfUnderstandingLine>(prose, start, end - start).ToArray());
            start = end;
        }
        for (int left = 0; left < columns.Count; left++) {
            for (int right = left + 1; right < columns.Count; right++) {
                context.ConsumeWork(lines.Count);
                if (TryGetGutter(context, columns[left], columns[right], lines, running, out ColumnGutter gutter)) gutters.Add(gutter);
            }
        }
        AddUnalignedColumnGutters(context, lines, gutters);
        return gutters;
    }

    /// <summary>Classifies the text of each line once, because every pair of columns looks at every line.</summary>
    internal static bool[] FindRunningText(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines) {
        var running = new bool[lines.Count];
        for (int index = 0; index < running.Length; index++) {
            context.ConsumeWork();
            running[index] = IsRunningText(lines[index]);
        }
        return running;
    }

    private static bool TryGetGutter(PdfUnderstandingPageContext context, PdfUnderstandingLine[] left, PdfUnderstandingLine[] right,
        IReadOnlyList<PdfUnderstandingLine> lines, bool[] running, out ColumnGutter gutter) {
        gutter = default;
        double end = right.Min(static line => line.XStart);
        PdfUnderstandingLine[] ending = left.Where(line => line.XEnd < end).ToArray();
        // One line of a short column can be joined with its neighbor and end there.
        int minimumEnding = left.Length > ending.Length ? MinimumFlowLines - 1 : MinimumFlowLines;
        if (ending.Length < minimumEnding) return false;
        double top = Math.Min(ending.Max(static line => line.BaselineY), right.Max(static line => line.BaselineY));
        double bottom = Math.Max(ending.Min(static line => line.BaselineY), right.Min(static line => line.BaselineY));
        ending = ending.Where(line => line.BaselineY >= bottom && line.BaselineY <= top).ToArray();
        PdfUnderstandingLine[] starting = right.Where(line => line.BaselineY >= bottom && line.BaselineY <= top).ToArray();
        if (ending.Length < minimumEnding || starting.Length < MinimumFlowLines || !FillsColumn(ending) || !FillsColumn(starting)) return false;
        double start = ending.Max(static line => line.XEnd);
        double fontSize = Math.Min(ending[0].FontSize, starting[0].FontSize);
        if (end - start < Math.Max(3D, fontSize * 0.5D)) return false;
        // Take in the rest of both columns, up to the nearest line that runs across them.
        double sharedTop = top, sharedBottom = bottom;
        // The first and last line of a column can themselves be joined with their neighbor, so look two lines further.
        top = Math.Max(left.Max(static line => line.BaselineY), right.Max(static line => line.BaselineY)) + fontSize * 2.5D;
        bottom = Math.Min(left.Min(static line => line.BaselineY), right.Min(static line => line.BaselineY)) - fontSize * 2.5D;
        int crossing = 0, cells = 0;
        for (int index = 0; index < lines.Count; index++) {
            PdfUnderstandingLine line = lines[index];
            bool shared = line.BaselineY >= sharedBottom && line.BaselineY <= sharedTop;
            bool crosses = line.XStart < start - 1.5D && line.XEnd > end + 1.5D;
            if (crosses) {
                context.ConsumeWork(line.Words.Count);
                crosses = line.Words.Any(word => word.XEnd > start + 1.5D && word.XStart < end - 1.5D);
            }
            if (shared && crosses) crossing++;
            else if (shared && !running[index]) cells++;
            else if (crosses && line.BaselineY > sharedTop) top = Math.Min(top, line.BaselineY - 0.1D);
            else if (crosses && line.BaselineY < sharedBottom) bottom = Math.Max(bottom, line.BaselineY + 0.1D);
        }
        // Many short pieces between the lines are the other cells of a table with long entries.
        int count = ending.Length + starting.Length;
        if (crossing * 5 > count || cells > count) return false;
        gutter = new ColumnGutter(start, end, bottom, top);
        return true;
    }

    // Wrapped text fills most lines. Labels and cells of a table do not.
    private static bool FillsColumn(PdfUnderstandingLine[] lines) {
        double[] widths = lines.Select(static line => line.XEnd - line.XStart).OrderBy(static width => width).ToArray();
        return widths[widths.Length / 2] >= widths[widths.Length - 1] * 0.8D;
    }

    // Counts letters instead of words, because Chinese and Japanese text has no spaces.
    private static bool IsRunningText(PdfUnderstandingLine line) {
        if (line.XEnd - line.XStart < line.FontSize * 10D) return false;
        PdfUnicodeScalarAnalysis.CountCharacters(line.Text, out int letters, out int digits, out int other);
        return letters >= 10 && letters >= (digits + other) * 2;
    }

    /// <summary>Splits lines that join the words of two text columns because their baselines meet.</summary>
    private static void SplitLinesAtGutters(PdfUnderstandingPageContext context, List<PdfUnderstandingLine> lines) {
        // A middle column shows its width only once its lines are apart from the next column, so look again after a split.
        const int MaximumPasses = 4;
        for (int pass = 0, count = -1; pass < MaximumPasses && count != lines.Count; pass++) {
            count = lines.Count;
            foreach (ColumnGutter gutter in FindColumnGutters(context, lines)) {
                for (int index = lines.Count - 1; index >= 0; index--) {
                    context.ConsumeWork();
                    PdfUnderstandingLine line = lines[index];
                    bool covered = gutter.Covers(line.BaselineY);
                    if (line.XStart >= gutter.Start || line.XEnd <= gutter.End || Math.Abs(line.RotationDegrees) > 2D ||
                        !covered && (gutter.End - gutter.Start < line.FontSize || !ReachesGutter(context, gutter, line, lines))) continue;
                    context.ConsumeWork(line.Words.Count);
                    PdfUnderstandingWord[] left = line.Words.Where(word => word.XEnd <= gutter.Start + 1.5D).ToArray();
                    PdfUnderstandingWord[] right = line.Words.Where(word => word.XEnd > gutter.Start + 1.5D).ToArray();
                    if (left.Length == 0 || right.Length == 0 || right.Any(word => word.XStart < gutter.End - 1.5D)) continue;
                    PdfUnderstandingLine leftLine = CreateLineSubset(context, line, left), rightLine = CreateLineSubset(context, line, right);
                    // Away from the lines that showed the gutter, only two pieces of text are two columns.
                    if (!covered && (!IsRunningText(leftLine) || !IsRunningText(rightLine))) continue;
                    context.ConsumeWork(lines.Count - index);
                    lines[index] = leftLine;
                    lines.Insert(index + 1, rightLine);
                }
            }
        }
        SplitSideLabels(context, lines);
    }

    /// <summary>
    /// Whether a table inferred from aligned text is not one: its cells lie in different columns of running text, its rows
    /// are a line and its raised or lowered marks, it is the page's running header or footer, it skips rows, or its cells swallowed whole lists of short lines.
    /// </summary>
    internal static bool IsAccidentalTable(PdfUnderstandingPageContext context, PdfUnderstandingTableCandidate table, IReadOnlyList<PdfUnderstandingLine> pageLines,
        bool[] runningText, List<ColumnGutter> gutters) {
        if (table.DetectionKind == "leaders" ||
            table.Evidence.Any(static item => item.Code is "table-closed-ruling-grid" or "table-ruling-lattice")) return false;
        IReadOnlyList<PdfUnderstandingLine> lines = table.SourceLines;
        double left = lines.Min(static line => line.XStart), right = lines.Max(static line => line.XEnd);
        double top = lines.Max(static line => line.BaselineY), bottom = lines.Min(static line => line.BaselineY);
        double fontSize = lines.Max(static line => line.FontSize);
        // Rows of the same grid between its own rows were left out, so the rows it has are a fragment.
        context.ConsumeWork(pageLines.Count + lines.Count);
        double[] baselines = lines.Select(static line => line.BaselineY).ToArray();
        Array.Sort(baselines);
        int skipped = pageLines.Where((line, index) => line.BaselineY < top && line.BaselineY > bottom && line.XStart < right && line.XEnd > left &&
            !runningText[index] && !IsNearBaseline(baselines, line.BaselineY, fontSize * 0.5D)).Count();
        if (skipped > lines.Count / 2) return true;
        if (table.DetectionKind == "number-columns") return false;
        double middle = (top + bottom) / 2D;
        foreach (ColumnGutter gutter in gutters) {
            if (gutter.Covers(middle) && left < gutter.Start - 1.5D && right > gutter.End + 1.5D && !HasHeadedEntries(context, table, gutter, top)) return true;
        }
        if (table.Rows.Count == 2 && top - bottom < fontSize * 0.8D) return true;
        if (IsPageHeaderOrFooter(context, table, pageLines, top, bottom)) return true;
        if (IsNumberedHeadings(context, table) || IsNumberedLines(context, table)) return true;
        return table.Rows.Count <= 3 && lines.Count > table.Rows.Count * table.Columns.Count * 6 && lines.Count(IsRunningText) * 4 < lines.Count;
    }

    private static bool HasEmphasizedHeader(PdfUnderstandingTableCandidate table) => table.Evidence.Any(static item => item.Code == "table-header-emphasis");

    // Bills, contracts and transcripts number their lines in the margin. The text beside the numbers goes on from line to line.
    private static bool IsNumberedLines(PdfUnderstandingPageContext context, PdfUnderstandingTableCandidate table) {
        const int MinimumLines = 8;
        if (table.Columns.Count != 2 || table.Rows.Count < MinimumLines || HasEmphasizedHeader(table)) return false;
        context.ConsumeWork(table.Rows.Count);
        int numbered = 0, consecutive = 0, continued = 0, previous = -1;
        foreach (IReadOnlyList<string> row in table.Rows) {
            if (row.Count == 2 && char.IsLower(row[1].TrimStart().FirstOrDefault())) continued++;
            if (row.Count != 2 || !int.TryParse(row[0].Trim(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int number)) continue;
            numbered++;
            if (number == previous + 1) consecutive++;
            previous = number;
        }
        return numbered * 5 >= table.Rows.Count * 4 && consecutive * 4 >= numbered * 3 && continued * 4 >= table.Rows.Count;
    }

    // Headings stand after their section numbers as values do beside their labels. A single row besides them is a line of text.
    private static bool IsNumberedHeadings(PdfUnderstandingPageContext context, PdfUnderstandingTableCandidate table) {
        if (table.Columns.Count != 2) return false;
        int headings = 0;
        foreach (IReadOnlyList<string> row in table.Rows) {
            context.ConsumeWork(table.SourceLines.Count * 2L + 1L);
            if (row.Count != 2 || row[1].Length == 0 || !char.IsLetter(row[1][0]) || !IsSectionNumber(row[0])) continue;
            // A wide gap leaves the number and its title in lines of their own.
            PdfUnderstandingLine? number = table.SourceLines.FirstOrDefault(line => line.Words[0].Text == row[0]);
            if (number is not null && table.SourceLines.All(line => Math.Abs(line.BaselineY - number.BaselineY) > 1.5D ||
                line.Words.All(static word => word.SourceRuns.All(static run => run.Bold)))) headings++;
        }
        return headings > 0 && table.Rows.Count - headings < 2;

        // Two levels or more: 5.2, 10.0 or 6.1.1.3.
        static bool IsSectionNumber(string text) {
            string[] levels = text.TrimEnd('.').Split('.');
            return levels.Length >= 2 && levels.All(static level => level.Length is 1 or 2 && level.All(char.IsDigit));
        }
    }

    // Lines of a running header or footer pair a title at the left margin with text set against the right one. Figures
    // against that margin can be the last rows of a table from the page before.
    private static bool IsPageHeaderOrFooter(PdfUnderstandingPageContext context, PdfUnderstandingTableCandidate table,
        IReadOnlyList<PdfUnderstandingLine> pageLines, double top, double bottom) {
        const double MarginShare = 0.12D;
        const int MaximumLines = 3;
        // Two figures below a column title are values too.
        bool hasFigures = table.Rows.Skip(table.Rows.Count == MaximumLines ? 1 : 0).All(static row => row.Count > 1 && IsFigure(row[1]));
        if (table.Columns.Count != 2 || table.Rows.Count > MaximumLines || hasFigures ||
            bottom < context.Height * (1D - MarginShare) && top > context.Height * MarginShare) return false;
        // A table with nothing before or after it is all the page has.
        bool outermost = true, hasBody = false;
        double pageLeft = double.MaxValue, pageRight = double.MinValue;
        context.ConsumeWork(pageLines.Count);
        bool atTop = bottom >= context.Height * (1D - MarginShare);
        foreach (PdfUnderstandingLine line in pageLines) {
            pageLeft = Math.Min(pageLeft, line.XStart);
            pageRight = Math.Max(pageRight, line.XEnd);
            if (atTop ? line.BaselineY > top + 1.5D : line.BaselineY < bottom - 1.5D) outermost = false;
            hasBody |= atTop ? line.BaselineY < bottom - 1.5D : line.BaselineY > top + 1.5D;
        }
        if (!outermost || !hasBody) return false;
        double leftEnd = double.MinValue, rightStart = double.MaxValue, rightEnd = double.MaxValue, firstStart = double.MinValue;
        foreach (PdfUnderstandingWord word in table.SourceLines.SelectMany(static line => line.Words)) {
            context.ConsumeWork();
            if ((word.XStart + word.XEnd) / 2D < (pageLeft + pageRight) / 2D) leftEnd = Math.Max(leftEnd, word.XEnd);
            else rightStart = Math.Min(rightStart, word.XStart);
        }
        // Every row reaches the right margin; the starts of the right-hand lines differ.
        foreach (PdfUnderstandingLine line in table.SourceLines) {
            PdfUnderstandingWord last = line.Words[line.Words.Count - 1];
            if (last.XEnd <= rightStart) continue;
            rightEnd = Math.Min(rightEnd, last.XEnd);
            foreach (PdfUnderstandingWord word in line.Words) {
                if (word.XStart < rightStart - 1.5D) continue;
                firstStart = Math.Max(firstStart, word.XStart);
                break;
            }
        }
        return rightEnd != double.MaxValue && rightEnd >= pageRight - 3D && rightStart - leftEnd >= (pageRight - pageLeft) / 4D &&
            firstStart - rightStart > 3D;
    }

    // Bold headings on both sides of the gutter, above entries that each start anew, make a table. The lines of a
    // wrapped paragraph mostly continue in lower case or, in a script without case, hold sentence punctuation.
    private static bool HasHeadedEntries(PdfUnderstandingPageContext context, PdfUnderstandingTableCandidate table, ColumnGutter gutter, double top) {
        if (!HasEmphasizedHeader(table)) return false;
        bool headsLeft = false, headsRight = false;
        int lines = 0, continued = 0;
        foreach (PdfUnderstandingLine line in table.SourceLines) {
            context.ConsumeWork(line.Text.Length + 1);
            if (line.BaselineY >= top - 2D) {
                foreach (PdfUnderstandingWord word in line.Words) {
                    if (word.XEnd <= gutter.Start + 1.5D) headsLeft = true;
                    else if (word.XStart >= gutter.End - 1.5D) headsRight = true;
                    else return false;
                }
            } else {
                lines++;
                if (ReadsAsWrappedText(line.Text)) continued++;
            }
        }
        return headsLeft && headsRight && continued * 4 <= lines;
    }

    private static bool ReadsAsWrappedText(string text) {
        int start = 0;
        while (start < text.Length && !char.IsLetterOrDigit(text, start)) start += char.IsSurrogatePair(text, start) ? 2 : 1;
        if (start == text.Length || char.IsDigit(text, start) || char.IsUpper(text, start)) return false;
        if (char.IsLower(text, start)) return true;
        for (int index = start; index < text.Length; index++) {
            // Chinese and Japanese, Arabic and Indic marks, and the common ones where they end a word.
            if (text[index] is '\u3001' or '\u3002' or '\uFF0C' or '\uFF0E' or '\uFF1B' or '\u060C' or '\u061B' or '\u06D4' or '\u0964') return true;
            if (text[index] is ',' or '.' or ';' && (index + 1 == text.Length || char.IsWhiteSpace(text[index + 1]))) return true;
        }
        return false;
    }

    private static bool IsFigure(string text) {
        PdfUnicodeScalarAnalysis.CountCharacters(text, out int letters, out int digits, out _);
        return digits > 0 && letters <= digits;
    }

    private static bool IsNearBaseline(double[] sorted, double baseline, double tolerance) {
        int index = Array.BinarySearch(sorted, baseline);
        if (index >= 0) return true;
        index = ~index;
        return index < sorted.Length && sorted[index] - baseline <= tolerance || index > 0 && baseline - sorted[index - 1] <= tolerance;
    }

    private sealed partial class AdvancedPageSegmentationStage {
        /// <summary>
        /// Keeps the rows of figures that no table owns together. Their cells line up under each other, so grouping by
        /// distance alone would read them column by column.
        /// </summary>
        private static void AddAlignedRowRegions(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines,
            HashSet<int> remaining, string[] columnKeys, List<PdfUnderstandingRegion> regions) {
            if (remaining.Count < 6) return;
            IEnumerable<int> cells = remaining.Where(index =>
                lines[index].SourceKind == PdfLogicalContentSourceKind.Native && Math.Abs(lines[index].RotationDegrees) <= 2D);
            // Each text column has its own rows.
            foreach (IGrouping<string, int> column in cells.GroupBy(index => columnKeys[index]).ToArray()) {
                AddAlignedRowRegions(context, lines, column, remaining, regions);
            }
        }

        private static void AddAlignedRowRegions(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines,
            IEnumerable<int> column, HashSet<int> remaining, List<PdfUnderstandingRegion> regions) {
            int[] candidates = CopyAndSort(context, column.ToArray(),
                (first, second) => {
                    int baseline = lines[second].BaselineY.CompareTo(lines[first].BaselineY);
                    return baseline != 0 ? baseline : first.CompareTo(second);
                });
            var block = new List<int[]>();
            int figureRows = 0;
            int[]? previousCells = null;
            for (int start = 0; start < candidates.Length;) {
                context.ConsumeWork();
                PdfUnderstandingLine first = lines[candidates[start]];
                int end = start + 1;
                while (end < candidates.Length && first.BaselineY - lines[candidates[end]].BaselineY <= Math.Max(0.75D, first.FontSize * 0.2D)) end++;
                int[] row = new ArraySegment<int>(candidates, start, end - start).OrderBy(index => lines[index].XStart).ToArray();
                start = end;
                int figures = row.Count(index => IsFigure(lines[index].Text));
                bool cells = figures > 0 ? row.Length >= 2 && figures * 4 >= row.Length : row.Length >= 3 && !row.Any(index => IsRunningText(lines[index]));
                double gap = block.Count == 0 ? 0D : lines[block[block.Count - 1][0]].BaselineY - first.BaselineY;
                bool continues = gap <= first.FontSize * 3D &&
                    (cells ? previousCells is null || SharesColumns(context, lines, previousCells, row) : row.Length == 1 && !IsRunningText(first));
                if (!continues) Flush();
                if (!cells && block.Count == 0) continue;
                block.Add(row);
                if (!cells) continue;
                previousCells = row;
                if (figures > 0) figureRows++;
            }
            Flush();

            void Flush() {
                // A label below the last row of figures belongs to what follows.
                while (block.Count > 0 && block[block.Count - 1].Length == 1) block.RemoveAt(block.Count - 1);
                if (figureRows >= 3) {
                    foreach (int[] row in block) {
                        PdfUnderstandingLine[] rowLines = row.Select(index => lines[index]).ToArray();
                        foreach (int index in row) remaining.Remove(index);
                        regions.Add(new PdfUnderstandingRegion(rowLines, PdfInference.Clamp(rowLines.Average(static line => line.Confidence)), new[] {
                            new PdfInferenceEvidence("region-aligned-row", "The line is one of several rows whose figures line up in columns.", 0.7D)
                        }));
                    }
                }
                block.Clear();
                figureRows = 0;
                previousCells = null;
            }
        }

        /// <summary>The side of each gutter a line lies on, so that equal keys mean the same text column.</summary>
        private static string GetColumnKey(PdfUnderstandingPageContext context, PdfUnderstandingLine line, List<ColumnGutter> gutters) {
            if (gutters.Count == 0) return string.Empty;
            context.ConsumeWork(gutters.Count);
            return string.Concat(gutters.Select(gutter => !gutter.Covers(line.BaselineY) ? "-" :
                line.XEnd <= gutter.Start + 1.5D ? "l" : line.XStart >= gutter.End - 1.5D ? "r" : "-"));
        }

        private static bool SharesColumns(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines, int[] above, int[] below) {
            int shared = 0;
            foreach (int cell in below) {
                context.ConsumeWork(above.Length);
                if (above.Any(other => lines[other].XStart < lines[cell].XEnd && lines[cell].XStart < lines[other].XEnd)) shared++;
            }
            return shared >= 2 && shared * 2 >= Math.Min(above.Length, below.Length);
        }
    }
}
