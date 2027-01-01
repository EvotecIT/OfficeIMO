namespace OfficeIMO.Pdf;

internal static partial class PdfAdvancedUnderstandingStages {
    private const int MinimumUnalignedLines = 12;
    private const int MinimumColumnEntries = 6;

    /// <summary>
    /// Finds columns of short lines, such as an index, that do not fill their width. A tall strip that no word crosses
    /// separates them when the lines on its sides stand at different heights; the rows of a table share theirs.
    /// </summary>
    private static void AddUnalignedColumnGutters(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines, List<ColumnGutter> gutters) {
        var words = new List<ColumnWord>(lines.Sum(static line => line.Words.Count));
        foreach (PdfUnderstandingLine line in lines) {
            if (Math.Abs(line.RotationDegrees) > 2D) continue;
            context.ConsumeWork(line.Words.Count);
            double previousEnd = double.NegativeInfinity;
            IEnumerable<PdfUnderstandingWord> ordered = IsOrderedByStart(line.Words) ? line.Words : line.Words.OrderBy(static word => word.XStart);
            foreach (PdfUnderstandingWord word in ordered) {
                words.Add(new ColumnWord(word.XStart, word.XEnd, line.BaselineY, line.FontSize, word.XStart - previousEnd >= GetNarrowGutter(line.FontSize), words.Count));
                previousEnd = Math.Max(previousEnd, word.XEnd);
            }
        }
        // Every column below reads its words from the top of the page to the bottom.
        ColumnWord[] sorted = words.ToArray();
        Array.Sort(sorted, static (first, second) => second.Baseline.CompareTo(first.Baseline));
        ColumnWord[] starts = Array.FindAll(sorted, static word => word.Begins);
        Array.Sort(starts, static (first, second) => first.Start.CompareTo(second.Start) is not 0 and int order ? order : first.Order.CompareTo(second.Order));
        for (int first = 0; first < starts.Length;) {
            int end = first + 1;
            while (end < starts.Length && starts[end].Start - starts[first].Start <= 2D) end++;
            // Subentries stand a little to the right of their entry and belong to its column.
            int indented = end;
            while (indented < starts.Length && starts[indented].Start - starts[first].Start <= starts[first].Size * 3D) indented++;
            if (end - first >= MinimumColumnEntries && indented - first >= MinimumUnalignedLines) {
                context.ConsumeWork(words.Count);
                TryAdd(new ArraySegment<ColumnWord>(starts, first, indented - first));
            }
            first = end;
        }

        void TryAdd(ArraySegment<ColumnWord> column) {
            var sizes = new double[column.Count];
            var baselines = new double[column.Count];
            for (int index = 0; index < sizes.Length; index++) {
                ColumnWord word = starts[column.Offset + index];
                sizes[index] = word.Size;
                baselines[index] = word.Baseline;
            }
            Array.Sort(sizes);
            Array.Sort(baselines);
            Array.Reverse(baselines);
            double right = starts[column.Offset].Start, size = sizes[sizes.Length / 2];
            double left = right - GetNarrowGutter(size);
            // The longest run of the column's lines beside which no word stands in the strip.
            double top = 0D, bottom = 0D;
            int longest = 0;
            int crossing = NextCrossing(0);
            for (int index = 0; index < baselines.Length;) {
                while (crossing < sorted.Length && sorted[crossing].Baseline >= baselines[index] - 0.5D) crossing = NextCrossing(crossing + 1);
                double limit = crossing < sorted.Length ? sorted[crossing].Baseline : double.NegativeInfinity;
                int run = index + 1;
                while (run < baselines.Length && baselines[run] > limit + 0.5D) run++;
                if (run - index > longest) (longest, top, bottom) = (run - index, baselines[index], baselines[run - 1]);
                index = run;
            }
            if (longest < MinimumUnalignedLines) return;
            top += size * 0.5D;
            bottom -= size * 0.5D;
            foreach (ColumnGutter gutter in gutters) {
                if (gutter.Start < right && gutter.End > left && gutter.Bottom < top && gutter.Top > bottom) return;
            }
            double reach = left - size * 30D, start = double.NegativeInfinity;
            List<double> leftLines = new(), rightLines = new();
            for (int index = sorted.Length - 1; index >= 0; index--) {
                ColumnWord word = sorted[index];
                if (word.Baseline < bottom || word.Baseline > top) continue;
                if (word.End <= left && word.End > reach) {
                    AddBaseline(leftLines, word.Baseline);
                    start = Math.Max(start, word.End);
                }
                if (word.Start >= right - 0.5D && word.Start < right + size * 30D) AddBaseline(rightLines, word.Baseline);
            }
            if (leftLines.Count < MinimumUnalignedLines || rightLines.Count < MinimumUnalignedLines) return;
            double[] facing = rightLines.ToArray();
            int shared = leftLines.Count(baseline => IsNearBaseline(facing, baseline, 0.75D));
            if (shared * 2 > Math.Min(leftLines.Count, rightLines.Count)) return;
            gutters.Add(new ColumnGutter(start, right, bottom, top));

            int NextCrossing(int index) {
                while (index < sorted.Length && !(sorted[index].Start < right - 0.5D && sorted[index].End > left)) index++;
                return index;
            }
        }
    }

    private readonly struct ColumnWord {
        internal ColumnWord(double start, double end, double baseline, double size, bool begins, int order) =>
            (Start, End, Baseline, Size, Begins, Order) = (start, end, baseline, size, begins, order);
        internal double Start { get; }
        internal double End { get; }
        internal double Baseline { get; }
        internal double Size { get; }
        /// <summary>Whether a gap stands before the word, so that it can start the line of a column.</summary>
        internal bool Begins { get; }
        internal int Order { get; }
    }

    private static bool IsOrderedByStart(IReadOnlyList<PdfUnderstandingWord> words) {
        for (int index = 1; index < words.Count; index++) {
            if (words[index].XStart < words[index - 1].XStart) return false;
        }
        return true;
    }

    private static double GetNarrowGutter(double fontSize) => Math.Max(3D, fontSize * 0.5D);

    /// <summary>Adds the next higher baseline unless it belongs to the line added last.</summary>
    private static void AddBaseline(List<double> lines, double baseline) {
        if (lines.Count == 0 || baseline - lines[lines.Count - 1] > 0.75D) lines.Add(baseline);
    }

    /// <summary>Whether no line between the gutter and the given line above or below it stands in the strip of the gutter.</summary>
    private static bool ReachesGutter(PdfUnderstandingPageContext context, ColumnGutter gutter, PdfUnderstandingLine line, List<PdfUnderstandingLine> lines) {
        context.ConsumeWork(lines.Count);
        double low = Math.Min(line.BaselineY, gutter.Bottom), high = Math.Max(line.BaselineY, gutter.Top);
        if (line.BaselineY > gutter.Top) low = gutter.Top; else high = gutter.Bottom;
        foreach (PdfUnderstandingLine other in lines) {
            if (ReferenceEquals(other, line) || other.BaselineY < low || other.BaselineY > high || other.XStart >= gutter.End - 1.5D || other.XEnd <= gutter.Start + 1.5D) continue;
            foreach (PdfUnderstandingWord word in other.Words) {
                if (word.XEnd > gutter.Start + 1.5D && word.XStart < gutter.End - 1.5D) return false;
            }
        }
        return true;
    }

    /// <summary>
    /// Takes the small label of an icon, such as "TIP" or "CAUTION", out of the text that runs beside the icon.
    /// </summary>
    private static void SplitSideLabels(PdfUnderstandingPageContext context, List<PdfUnderstandingLine> lines) {
        for (int index = lines.Count - 1; index >= 0; index--) {
            context.ConsumeWork();
            PdfUnderstandingLine line = lines[index];
            if (line.Words.Count < 4 || Math.Abs(line.RotationDegrees) > 2D) continue;
            PdfUnderstandingWord label = line.Words[0], next = line.Words[1];
            double gap = next.XStart - label.XEnd;
            bool sign = label.Text == "!";
            if (gap < next.FontSize * (sign || label.FontSize <= next.FontSize * 0.8D ? 0.5D : 0.9D) ||
                !sign && (label.FontSize > next.FontSize * 1.3D || label.Text.Length < 2 || !label.Text.All(static value => char.IsUpper(value)))) continue;
            context.ConsumeWork(lines.Count);
            bool beside = false, listed = false;
            foreach (PdfUnderstandingLine other in lines) {
                if (ReferenceEquals(other, line)) continue;
                // The line above begins beside the icon as well.
                beside |= (Math.Abs(other.XStart - next.XStart) <= 1.5D || other.Words.Count > 1 && other.Words[0].Text == "!" && Math.Abs(other.Words[1].XStart - next.XStart) <= 1.5D) &&
                    other.BaselineY > line.BaselineY && other.BaselineY - line.BaselineY <= next.FontSize * 1.6D;
                // Other labels before text at the same place are the terms of a list.
                listed |= other.Words.Count > 1 && Math.Abs(other.BaselineY - line.BaselineY) <= next.FontSize * 4D && Math.Abs(other.Words[0].XStart - label.XStart) <= 6D && Math.Abs(other.Words[1].XStart - next.XStart) <= 1.5D &&
                    other.Words[0].Text.Length > 1 && other.Words[0].Text != label.Text && other.Words[0].Text.All(static value => char.IsUpper(value));
            }
            if (!beside || listed) continue;
            lines[index] = CreateLineSubset(context, line, new[] { label });
            lines.Insert(index + 1, CreateLineSubset(context, line, line.Words.Skip(1).ToArray()));
        }
    }
}
