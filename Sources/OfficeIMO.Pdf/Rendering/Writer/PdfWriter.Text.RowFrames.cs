namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private readonly record struct RichTextInterval(double X, double Width);
    private sealed record RichTextRowFrame(IReadOnlyList<RichTextInterval> Intervals, double Gap, bool StartsPage = false);

    /// <summary>Finds the free intervals of a row from its index, the height above it, its own height, the width its first word needs and the side to clear.</summary>
    private delegate RichTextRowFrame RichRowLayout(int row, double completedHeight, double height, double minimumWidth, PdfFloatClearance clearance);

    /// <summary>A segment range and its available interval on one physical text row.</summary>
    private sealed record RichLineFragment(int Start, int Count, double Origin, double Width);

    /// <summary>
    /// Tracks available intervals for the existing breaker. Moving to another interval does not
    /// consume source text or advance a baseline; only completing a physical row advances height.
    /// </summary>
    private sealed class RichRowComposition {
        private readonly RichRowLayout resolve;
        private readonly List<(int Row, double Origin, double Width, double Gap)> placements = new();
        private RichTextRowFrame? frame;
        private int interval;
        private int row;
        // Later fragments retain the clearance chosen when earlier fragments were empty.
        private double rowMinimumWidth;
        private PdfFloatClearance clearance;

        internal RichRowComposition(RichRowLayout resolve) => this.resolve = resolve;
        internal int RowIndex => row;

        /// <summary>Whether the row goes on beside the floating object that ends the current interval.</summary>
        internal bool HasNextInterval => frame != null && interval + 1 < frame.Intervals.Count;
        internal bool IsPastFirstInterval => interval > 0;

        /// <summary>The fragment the current row starts with.</summary>
        internal int RowStart { get; private set; }

        /// <summary>The next row starts below the floating objects on the given side.</summary>
        internal void StartRowBelowFloats(PdfFloatClearance side) => nextClearance = side;
        private PdfFloatClearance nextClearance;

        internal (double Width, double Origin, double Gap) Resolve(int fragment, double completedHeight,
            double height, double minimumWidth, bool empty, out bool invalidated) {
            invalidated = false;
            double requiredWidth = Math.Max(rowMinimumWidth, minimumWidth);
            RichTextRowFrame candidate = resolve(row, completedHeight, height, requiredWidth, clearance);
            if (candidate.Intervals.Count == 0) throw new InvalidOperationException("A text row must have an available interval after clearance.");
            if (frame != null && (candidate.StartsPage && !frame.StartsPage && (!empty || interval > 0) ||
                interval > 0 && !SamePreviousIntervals(frame, candidate, interval))) {
                invalidated = true;
                return Current(fragment);
            }
            frame = candidate;
            interval = Math.Min(interval, frame.Intervals.Count - 1);
            if (empty && minimumWidth > 0D)
                while (interval + 1 < frame.Intervals.Count && frame.Intervals[interval].Width + RichTextWidthTolerance < minimumWidth)
                    interval++;
            if (empty && minimumWidth > 0D && interval > 0 &&
                frame.Intervals[interval].Width + RichTextWidthTolerance < minimumWidth) {
                invalidated = true;
                return Current(fragment);
            }
            if (empty) rowMinimumWidth = requiredWidth;
            return Current(fragment);
        }

        private static bool SamePreviousIntervals(RichTextRowFrame previous, RichTextRowFrame candidate, int count) {
            if (previous.Gap != candidate.Gap || candidate.Intervals.Count < count) return false;
            for (int index = 0; index < count; index++)
                if (previous.Intervals[index] != candidate.Intervals[index]) return false;
            return true;
        }

        private (double Width, double Origin, double Gap) Current(int fragment) {
            RichTextInterval slot = frame!.Intervals[interval];
            while (placements.Count <= fragment) placements.Add(default);
            placements[fragment] = (row, slot.X, slot.Width, frame.Gap);
            return (slot.Width, slot.X, frame.Gap);
        }

        internal bool TryContinue(int nextFragment, bool forceRow) {
            if (!forceRow && HasNextInterval) {
                interval++;
                Current(nextFragment);
                return true;
            }
            row++;
            RowStart = nextFragment;
            interval = 0;
            frame = null;
            rowMinimumWidth = 0D;
            clearance = nextClearance;
            nextClearance = PdfFloatClearance.None;
            return false;
        }

        /// <summary>Collapses interval fragments into rows before pagination observes any line count.</summary>
        internal (List<List<RichSeg>> Lines, List<double> Heights) Complete(
            List<List<RichSeg>> fragments, List<double> advances, PdfStandardFont baseFont,
            double fontSize, PdfCreateOptions? options, PdfLineSpacing? spacing) {
            var rows = new List<List<RichSeg>>();
            var heights = new List<double>();
            for (int start = 0; start < fragments.Count;) {
                int end = start + 1;
                while (end < fragments.Count && placements[end].Row == placements[start].Row) end++;
                var first = (RichLine)fragments[start];
                RichLine line = first.CopyPlacement();
                line.IsFragmentContext = true;
                line.FragmentTopGap = placements[start].Gap;
                line.BarOriginOffset = 0D;
                var ranges = new List<RichLineFragment>();
                double advance = 0D;
                for (int index = start; index < end; index++) {
                    var placement = placements[index];
                    if (fragments[index].Count > 0 || end == start + 1) {
                        ranges.Add(new RichLineFragment(line.Count, fragments[index].Count, placement.Origin, placement.Width));
                        line.AddRange(fragments[index]);
                    }
                    advance += advances[index];
                }
                line.Fragments = ranges.AsReadOnly();
                line.BarLineHeight = Math.Max(0D, advance - line.FragmentTopGap);
                RefreshRichLinePlacementMetrics(line, baseFont, fontSize, options, spacing);
                rows.Add(line);
                heights.Add(advance);
                start = end;
            }
            return (rows, heights);
        }
    }

    private sealed record RichPaintRows(List<List<RichSeg>> Lines, List<double> Heights,
        List<double> Offsets, List<double> Widths, List<double> Gaps, List<int> SourceLines);

    private static IReadOnlyList<BidiParagraphLine?> MapBidiLevelsToPaintRows(IReadOnlyList<BidiParagraphLine?> levels,
        RichPaintRows? rows) {
        if (rows == null) return levels;
        var result = new BidiParagraphLine?[rows.Lines.Count];
        int scalarStart = 0;
        for (int index = 0; index < result.Length; index++) {
            int source = rows.SourceLines[index];
            if (index == 0 || rows.SourceLines[index - 1] != source) scalarStart = 0;
            BidiParagraphLine? line = levels[source];
            result[index] = line;
            if (line?.ScalarLevels is not { } full) continue;
            var scalars = new List<int>();
            foreach (RichSeg segment in rows.Lines[index]) {
                if (segment.LeadingSpace) scalars.Add(' ');
                AddRichBidiSegmentScalars(segment, scalars, stripOptionalBreaks: true);
            }
            if (scalarStart == 0 && scalars.Count == full.Length) continue;
            var slice = new byte[scalars.Count];
            Array.Copy(full, scalarStart, slice, 0, slice.Length);
            result[index] = line with { ScalarLevels = slice };
            scalarStart += slice.Length;
        }
        return result;
    }

    /// <summary>
    /// Adapts retained row plans to the ordinary painter without another layout or glyph pass.
    /// Zero advances exist only in this call-local paint view; pagination sees physical rows.
    /// </summary>
    private static RichPaintRows? ExpandRichPaintRows(List<List<RichSeg>> lines,
        IReadOnlyList<double> heights, double fallbackLeading, double origin, double width,
        double? firstX, double? firstWidth, IReadOnlyList<double>? offsets,
        IReadOnlyList<double>? widths, IReadOnlyList<double>? gaps) {
        if (!lines.Any(line => line is RichLine { Fragments: not null })) return null;
        var painted = new List<List<RichSeg>>();
        var advances = new List<double>();
        var paintedOffsets = new List<double>();
        var paintedWidths = new List<double>();
        var paintedGaps = new List<double>();
        var sourceLines = new List<int>();
        for (int index = 0; index < lines.Count; index++) {
            double advance = GetRichLineHeight(heights, index, fallbackLeading);
            if (lines[index] is RichLine { Fragments: { } fragments } row) {
                for (int part = 0; part < fragments.Count; part++) {
                    RichLineFragment fragment = fragments[part];
                    RichLine paintedLine = row.CopyPlacement();
                    paintedLine.IsFragmentContext = true;
                    paintedLine.AddRange(row.GetRange(fragment.Start, fragment.Count));
                    // Stationary paragraph rules belong to the row, not every fragment.
                    if (part != 0) paintedLine.BarTabStops = null;
                    else paintedLine.BarOriginOffset = -fragment.Origin;
                    painted.Add(paintedLine);
                    advances.Add(part == fragments.Count - 1 ? advance : 0D);
                    paintedOffsets.Add(fragment.Origin);
                    paintedWidths.Add(fragment.Width);
                    paintedGaps.Add(row.FragmentTopGap);
                    sourceLines.Add(index);
                }
            } else {
                painted.Add(lines[index]);
                advances.Add(advance);
                paintedOffsets.Add(ResolveRichLineXOrigin(origin, firstX, offsets, index) - origin);
                paintedWidths.Add(ResolveRichLineWidth(width, firstWidth, widths, index));
                paintedGaps.Add(gaps?[index] ?? 0D);
                sourceLines.Add(index);
            }
        }
        return new RichPaintRows(painted, advances, paintedOffsets, paintedWidths, paintedGaps, sourceLines);
    }
}
