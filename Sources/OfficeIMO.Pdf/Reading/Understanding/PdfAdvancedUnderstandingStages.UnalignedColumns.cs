namespace OfficeIMO.Pdf;

internal static partial class PdfAdvancedUnderstandingStages {
    private const int MinimumUnalignedLines = 12;
    private const int MinimumColumnEntries = 6;

    /// <summary>
    /// Finds columns of short lines, such as an index, that do not fill their width. A tall strip that no word crosses
    /// separates them when the lines on its sides stand at different heights; the rows of a table share theirs.
    /// </summary>
    private static void AddUnalignedColumnGutters(PdfUnderstandingPageContext context, IReadOnlyList<PdfUnderstandingLine> lines, List<ColumnGutter> gutters) {
        var words = new List<(double Start, double End, double Baseline, double Size, bool Begins)>();
        foreach (PdfUnderstandingLine line in lines) {
            if (Math.Abs(line.RotationDegrees) > 2D) continue;
            context.ConsumeWork(line.Words.Count);
            double previousEnd = double.NegativeInfinity;
            foreach (PdfUnderstandingWord word in line.Words.OrderBy(static word => word.XStart)) {
                words.Add((word.XStart, word.XEnd, line.BaselineY, line.FontSize, word.XStart - previousEnd >= GetNarrowGutter(line.FontSize)));
                previousEnd = Math.Max(previousEnd, word.XEnd);
            }
        }
        var starts = words.Where(static word => word.Begins).OrderBy(static word => word.Start).ToArray();
        for (int first = 0; first < starts.Length;) {
            int end = first + 1;
            while (end < starts.Length && starts[end].Start - starts[first].Start <= 2D) end++;
            // Subentries stand a little to the right of their entry and belong to its column.
            int indented = end;
            while (indented < starts.Length && starts[indented].Start - starts[first].Start <= starts[first].Size * 3D) indented++;
            if (end - first >= MinimumColumnEntries && indented - first >= MinimumUnalignedLines) {
                context.ConsumeWork(words.Count);
                TryAdd(new ArraySegment<(double Start, double End, double Baseline, double Size, bool Begins)>(starts, first, indented - first)
                    .OrderByDescending(static word => word.Baseline).ToArray());
            }
            first = end;
        }

        void TryAdd((double Start, double End, double Baseline, double Size, bool Begins)[] column) {
            double right = column.Min(static word => word.Start), size = column.Select(static word => word.Size).OrderBy(static value => value).ElementAt(column.Length / 2);
            double left = right - GetNarrowGutter(size);
            // The longest run of the column's lines beside which no word stands in the strip.
            double[] crossings = words.Where(word => word.Start < right - 0.5D && word.End > left).Select(static word => word.Baseline).OrderByDescending(static value => value).ToArray();
            double top = 0D, bottom = 0D;
            int longest = 0;
            for (int index = 0, crossing = 0; index < column.Length;) {
                while (crossing < crossings.Length && crossings[crossing] >= column[index].Baseline - 0.5D) crossing++;
                double limit = crossing < crossings.Length ? crossings[crossing] : double.NegativeInfinity;
                int run = index + 1;
                while (run < column.Length && column[run].Baseline > limit + 0.5D) run++;
                if (run - index > longest) (longest, top, bottom) = (run - index, column[index].Baseline, column[run - 1].Baseline);
                index = run;
            }
            if (longest < MinimumUnalignedLines) return;
            top += size * 0.5D;
            bottom -= size * 0.5D;
            if (gutters.Any(gutter => gutter.Start < right && gutter.End > left && gutter.Bottom < top && gutter.Top > bottom)) return;
            double reach = left - size * 30D;
            var beside = words.Where(word => word.Baseline >= bottom && word.Baseline <= top && word.End <= left && word.End > reach).ToArray();
            double[] leftLines = GetBaselines(beside.Select(static word => word.Baseline));
            double[] rightLines = GetBaselines(words.Where(word => word.Baseline >= bottom && word.Baseline <= top && word.Start >= right - 0.5D && word.Start < right + size * 30D)
                .Select(static word => word.Baseline));
            if (leftLines.Length < MinimumUnalignedLines || rightLines.Length < MinimumUnalignedLines) return;
            int shared = leftLines.Count(baseline => IsNearBaseline(rightLines, baseline, 0.75D));
            if (shared * 2 > Math.Min(leftLines.Length, rightLines.Length)) return;
            gutters.Add(new ColumnGutter(beside.Max(static word => word.End), right, bottom, top));
        }
    }

    private static double GetNarrowGutter(double fontSize) => Math.Max(3D, fontSize * 0.5D);

    private static double[] GetBaselines(IEnumerable<double> values) {
        var result = new List<double>();
        foreach (double value in values.OrderBy(static value => value)) {
            if (result.Count == 0 || value - result[result.Count - 1] > 0.75D) result.Add(value);
        }
        return result.ToArray();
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
