using OfficeIMO.Drawing;
using System.Text;

namespace OfficeIMO.Pdf;

/// <summary>
/// Lightweight layout utilities to group text spans into lines and infer multi-column reading order.
/// Zero-dependency and heuristic by design.
/// </summary>
internal static partial class TextLayoutEngine {
    public sealed class Options {
        /// <summary>Assume page margins (points) when inferring columns. Default: 36 pt (0.5").</summary>
        public double MarginLeft { get; set; } = 36;
        public double MarginRight { get; set; } = 36;
        /// <summary>Histogram bin width for gutter detection. Default: 5 pt.</summary>
        public double BinWidth { get; set; } = 5;
        /// <summary>Minimum gutter width to consider split into two columns. Default: 24 pt.</summary>
        public double MinGutterWidth { get; set; } = 24;
        /// <summary>Maximum baseline-normal delta as a fraction of font size for ordinary clustering. Default: 0.6. A stricter value disables conservative inline-script attachment.</summary>
        public double LineMergeToleranceEm { get; set; } = 0.6;
        /// <summary>Maximum absolute baseline-normal delta for ordinary clustering. Default: 2.5 points. With both merge limits at least their defaults, adjacent smaller-font scripts may attach to a unique base line; a stricter value retains baseline-only grouping.</summary>
        public double LineMergeMaxPoints { get; set; } = 2.5;
        /// <summary>Force single column when true; skip gutter detection.</summary>
        public bool ForceSingleColumn { get; set; }
        /// <summary>Horizontal direction for line construction and column emission.</summary>
        public PdfReadingDirection ReadingDirection { get; set; }
        /// <summary>Threshold in em units to insert a space between adjacent spans on the same line. Default: 0.35.</summary>
        public double GapSpaceThresholdEm { get; set; } = 0.35;
        /// <summary>Threshold as a fraction of previous span's average glyph advance to insert a space. Default: 0.60.</summary>
        public double GapGlyphFactor { get; set; } = 0.60;
        /// <summary>When true, same-baseline spans separated by a wide gutter are emitted as separate lines.</summary>
        internal bool SplitWideSameBaselineRuns { get; set; }
    }

    public sealed class TextLine {
        public double Y { get; }
        public double XStart { get; }
        public double XEnd { get; }
        public string Text { get; }
        public IReadOnlyList<PdfTextSpan> Spans { get; }
        public int LogicalLineBreaksBefore { get; }
        internal PdfReadingDirection ReadingDirection { get; }
        internal double BaselineNormal { get; }
        internal double BaselineStart { get; }
        internal double BaselineEnd { get; }
        // Table detection derives positioned cells from a line under several strategies; the line and its
        // spans do not change, so each derivation is kept with the line (a boxed null when it has none).
        internal object? PositionedCells;
        internal object? CompactPositionedCells;
        private PdfTextSpan[]? _visibleSpansByX;

        /// <summary>The spans with visible text in X order, equal positions in source order; built once per line.</summary>
        internal PdfTextSpan[] VisibleSpansByX => _visibleSpansByX ??= CreateVisibleSpansByX();

        private PdfTextSpan[] CreateVisibleSpansByX() {
            int count = 0;
            for (int index = 0; index < Spans.Count; index++) {
                if (!string.IsNullOrWhiteSpace(Spans[index].Text)) count++;
            }
            if (count == 0) return Array.Empty<PdfTextSpan>();
            var spans = new PdfTextSpan[count];
            count = 0;
            for (int index = 0; index < Spans.Count; index++) {
                if (!string.IsNullOrWhiteSpace(Spans[index].Text)) spans[count++] = Spans[index];
            }
            PdfStableSort.Sort(spans, static (left, right) => left.X.CompareTo(right.X));
            return spans;
        }
        public TextLine(double y, double xs, double xe, string text, List<PdfTextSpan> spans, PdfReadingDirection readingDirection = PdfReadingDirection.Auto,
            double? baselineNormal = null) {
            Y = y; XStart = xs; XEnd = xe; Text = text; Spans = spans;
            ReadingDirection = readingDirection;
            if (spans.Count > 0) {
                int lineBreaks = spans[0].LogicalLineBreaksBefore;
                for (int index = 1; index < spans.Count; index++) lineBreaks = Math.Max(lineBreaks, spans[index].LogicalLineBreaksBefore);
                LogicalLineBreaksBefore = lineBreaks;
                // Compatible directions use one common basis for duplicate comparison.
                var coordinates = new PdfTextBaselineCoordinates(RotationKey(spans[0]), useLogicalLayoutBaseline: true);
                if (baselineNormal.HasValue) {
                    BaselineNormal = baselineNormal.Value;
                } else {
                    double normalSum = coordinates.Normal(spans[0]);
                    for (int index = 1; index < spans.Count; index++) normalSum += coordinates.Normal(spans[index]);
                    BaselineNormal = normalSum / spans.Count;
                }
                double baselineStart = double.PositiveInfinity;
                double baselineEnd = double.NaN;
                for (int index = 0; index < spans.Count; index++) {
                    double along = coordinates.Along(spans[index]);
                    baselineStart = MinimumKeepingNaN(baselineStart, along);
                    baselineEnd = MaximumSkippingNaN(baselineEnd, along + Math.Max(0D, spans[index].LogicalLayoutAdvance));
                }
                BaselineStart = baselineStart;
                BaselineEnd = baselineEnd;
            }
        }
    }

    public sealed class ColumnLayout {
        public (double From, double To) Left { get; }
        public (double From, double To) Right { get; }
        public bool IsTwoColumns { get; }
        public ColumnLayout((double, double) left, (double, double) right, bool two) { Left = left; Right = right; IsTwoColumns = two; }
    }

    /// <summary>
    /// Split lines into horizontal bands (blocks) based on Y gaps.
    /// Useful for de-duplicating and for column/table detection within local neighborhoods.
    /// </summary>
    public static List<List<TextLine>> BandLines(List<TextLine> lines, Options? options = null) =>
        BandLines(lines, options, consumeWork: null, cancellationCheck: null);

    internal static List<List<TextLine>> BandLines(
        List<TextLine> lines,
        Options? options,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        options ??= new Options();
        var result = new List<List<TextLine>>();
        if (lines.Count == 0) return result;
        cancellationCheck?.Invoke();
        consumeWork?.Invoke(lines.Count);
        // Work on lines sorted by Y desc
        var ordered = lines.OrderByDescending(l => l.Y).ToList();
        cancellationCheck?.Invoke();
        // Band gap: larger than intra-line tolerance to group adjacent lines sensibly
        double baseGap = Math.Max(8.0, options.LineMergeMaxPoints * 3.0);
        var current = new List<TextLine>();
        double currentY = ordered[0].Y;
        foreach (var ln in ordered) {
            cancellationCheck?.Invoke();
            if (current.Count == 0) { current.Add(ln); currentY = ln.Y; continue; }
            if (Math.Abs(ln.Y - currentY) <= baseGap) {
                current.Add(ln);
            } else {
                result.Add(current);
                current = new List<TextLine> { ln };
                currentY = ln.Y;
            }
        }
        if (current.Count > 0) result.Add(current);
        return result;
    }

    /// <summary>Builds text lines from compatible span directions using baseline-normal clustering and baseline-along ordering.</summary>
    public static List<TextLine> BuildLines(IReadOnlyList<PdfTextSpan> spans, Options? options = null) =>
        BuildLines(spans, options, consumeWork: null, cancellationCheck: null);

    internal static List<TextLine> BuildLines(
        IReadOnlyList<PdfTextSpan> spans,
        Options? options,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        options ??= new Options();
        if (spans.Count == 0) return new List<TextLine>();
        cancellationCheck?.Invoke();
        consumeWork?.Invoke(spans.Count);
        var lines = BuildBaselineLines(spans, options, consumeWork, cancellationCheck);
        // Drop obvious duplicate lines drawn twice at the same Y (e.g., shadow/overprint)
        lines = DeduplicateLines(lines, consumeWork, cancellationCheck);
        PdfReadingDirection direction = PdfTextDirectionAnalysis.ResolveInSourceOrder(options.ReadingDirection, spans);
        lines.Sort(direction == PdfReadingDirection.RightToLeft ? s_rightToLeftLineOrder : s_leftToRightLineOrder);
        cancellationCheck?.Invoke();
        return lines;
    }

    private static readonly Comparison<TextLine> s_leftToRightLineOrder = static (left, right) => {
        int baseline = right.Y.CompareTo(left.Y);
        return baseline != 0 ? baseline : left.XStart.CompareTo(right.XStart);
    };

    private static readonly Comparison<TextLine> s_rightToLeftLineOrder = static (left, right) => {
        int baseline = right.Y.CompareTo(left.Y);
        return baseline != 0 ? baseline : right.XStart.CompareTo(left.XStart);
    };

    internal static IReadOnlyList<PdfTextSpan> FilterIgnoredPageBands(
        IReadOnlyList<PdfTextSpan> spans,
        PdfReadPage page,
        PdfTextLayoutOptions options) =>
        FilterIgnoredPageBands(spans, page, options, consumeWork: null, cancellationCheck: null);

    internal static IReadOnlyList<PdfTextSpan> FilterIgnoredPageBands(
        IReadOnlyList<PdfTextSpan> spans,
        PdfReadPage page,
        PdfTextLayoutOptions options,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        if (!options.CropBoxOnly && options.IgnoreHeaderHeight.ToPoints() <= 0D && options.IgnoreFooterHeight.ToPoints() <= 0D) return spans;
        PdfPageBox? boundary = options.CropBoxOnly ? page.GetGeometry().EffectiveBox : null;
        if (options.CropBoxOnly && boundary == null) return Array.Empty<PdfTextSpan>();
        double visualHeight = page.GetVisualPageSize().Height;
        Matrix2D visualTransform = page.GetVisualPageTransform();
        double bodyTop = options.IgnoreHeaderHeight.ToPoints();
        double bodyBottom = visualHeight - options.IgnoreFooterHeight.ToPoints();
        var filtered = new List<PdfTextSpan>(spans.Count);
        for (int index = 0; index < spans.Count; index++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1);
            PdfTextSpan span = spans[index];
            if (options.CropBoxOnly && !span.IsCompletelyWithinBox(boundary)) continue;
            double visualBaselineFromBottom = visualTransform.Transform(span.X, span.Y).Y;
            double visualBaselineFromTop = visualHeight - visualBaselineFromBottom;
            if ((options.IgnoreHeaderHeight.ToPoints() <= 0D || visualBaselineFromTop > bodyTop) &&
                (options.IgnoreFooterHeight.ToPoints() <= 0D || visualBaselineFromTop < bodyBottom)) {
                filtered.Add(span);
            }
        }
        return Array.AsReadOnly(filtered.ToArray());
    }

    /// <summary>Attempts to detect a two-column layout by finding a vertical low-coverage gutter.</summary>
    public static ColumnLayout DetectColumns(List<TextLine> lines, double pageWidth, Options? options = null, double? cropLeft = null) {
        options ??= new Options();
        if (options.ForceSingleColumn || lines.Count == 0 || pageWidth <= 0) {
            return new ColumnLayout((options.MarginLeft, pageWidth - options.MarginRight), (0, 0), false);
        }
        int bins = (int)Math.Max(1, Math.Ceiling(pageWidth / options.BinWidth));
        var hist = new int[bins];
        void AddCoverage(double xs, double xe) {
            int b0 = Clamp((int)Math.Floor(xs / options.BinWidth), 0, bins - 1);
            int b1 = Clamp((int)Math.Floor(xe / options.BinWidth), 0, bins - 1);
            for (int b = b0; b <= b1; b++) hist[b]++;
        }
        foreach (var ln in lines) {
            AddCoverage(ln.XStart - cropLeft.GetValueOrDefault(), ln.XEnd - cropLeft.GetValueOrDefault());
        }
        // Identify longest low-coverage run near middle of page
        int mid = bins / 2;
        int bestStart = -1, bestEnd = -1, bestLen = 0;
        int curStart = -1;
        int maxVal = hist.Length == 0 ? 0 : hist.Max();
        // threshold: bins with less than 10% of max coverage
        double thr = maxVal * 0.1;
        for (int i = 0; i < bins; i++) {
            bool low = hist[i] <= thr;
            if (low) {
                if (curStart < 0) curStart = i;
            } else if (curStart >= 0) {
                int curEnd = i - 1;
                int curLen = curEnd - curStart + 1;
                if (curLen > bestLen && Math.Abs(((curStart + curEnd) / 2) - mid) < bins * 0.25) {
                    bestLen = curLen; bestStart = curStart; bestEnd = curEnd;
                }
                curStart = -1;
            }
        }
        if (curStart >= 0) {
            int curEnd = bins - 1;
            int curLen = curEnd - curStart + 1;
            if (curLen > bestLen && Math.Abs(((curStart + curEnd) / 2) - mid) < bins * 0.25) {
                bestLen = curLen; bestStart = curStart; bestEnd = curEnd;
            }
        }
        if (bestLen * options.BinWidth >= options.MinGutterWidth) {
            double gutterL = bestStart * options.BinWidth;
            double gutterR = (bestEnd + 1) * options.BinWidth;
            if (cropLeft is double origin) {
                // A margin is not a gutter. Assign every retained span to exactly one column,
                // including text inside the crop but outside the usual page margins.
                if (bestStart == 0 || bestEnd == bins - 1) return new ColumnLayout((origin, origin + pageWidth), (0, 0), false);
                double split = origin + (gutterL + gutterR) / 2;
                return new ColumnLayout((origin, split), (split, origin + pageWidth), true);
            }
            var left = (options.MarginLeft, Math.Max(options.MarginLeft, gutterL));
            var right = (Math.Min(pageWidth - options.MarginRight, gutterR), pageWidth - options.MarginRight);
            return new ColumnLayout(left, right, true);
        }
        return new ColumnLayout((options.MarginLeft, pageWidth - options.MarginRight), (0, 0), false);
    }

    /// <summary>
    /// Emits text in inferred reading order. For two columns: left column top→bottom, then right.
    /// For single column: top→bottom.
    /// </summary>
    public static string EmitText(List<TextLine> lines, ColumnLayout columns, PdfTextLayoutOptions? options = null) {
        var sb = new StringBuilder();
        List<TextLine> topToBottom = OrderTopToBottom(lines);
        PdfReadingDirection direction = PdfTextDirectionAnalysis.Resolve(
            options?.ReadingDirection ?? PdfReadingDirection.Auto,
            topToBottom.Select(static line => line.Text));
        if (columns.IsTwoColumns) {
            // Every line belongs to one of the columns, also beyond the usual margins or in the gap.
            double middle = (columns.Left.To + columns.Right.From) / 2D;
            var left = lines.Where(line => line.XStart < middle).OrderByDescending(static line => line.Y);
            var right = lines.Where(line => !(line.XStart < middle)).OrderByDescending(static line => line.Y);
            bool first = true;
            IEnumerable<IEnumerable<TextLine>> columnsInReadingOrder = direction == PdfReadingDirection.RightToLeft
                ? new[] { right, left }
                : new[] { left, right };
            foreach (IEnumerable<TextLine> column in columnsInReadingOrder) {
                foreach (TextLine line in column) AppendLine(sb, line, ref first);
            }
        } else {
            bool first = true;
            foreach (TextLine ln in topToBottom) {
                AppendLine(sb, ln, ref first);
            }
        }
        string text = sb.ToString();
        if (options?.JoinSoftHyphensAcrossLines == true) {
            text = JoinHyphenation(text);
        }
        return text;
    }

    // Equivalent to a stable descending sort by Y. Lines from BuildLines are already in that order.
    private static List<TextLine> OrderTopToBottom(List<TextLine> lines) {
        for (int index = 1; index < lines.Count; index++) {
            if (lines[index - 1].Y.CompareTo(lines[index].Y) < 0) {
                return lines.OrderByDescending(static line => line.Y).ToList();
            }
        }
        return lines;
    }

    private static void AppendLine(StringBuilder builder, TextLine line, ref bool first) {
        if (!first) {
            int lineBreaks = Math.Max(1, line.LogicalLineBreaksBefore);
            builder.Append('\n', lineBreaks);
        }

        builder.Append(line.Text);
        first = false;
    }

    private static string JoinHyphenation(string text) {
        // A soft hyphen is an explicit discretionary-break signal. A visible hyphen is authored
        // content and cannot be removed safely from PDF geometry or letter case alone.
        return text.Replace("\u00AD\n", string.Empty);
    }

    private static void AddBuiltLines(List<TextLine> lines, List<PdfTextSpan> spans, Options options,
        IReadOnlyList<PdfTextSpan>? baselineSpans = null) {
        // The span lists here are built for these lines alone, so each line keeps its list.
        if (!options.SplitWideSameBaselineRuns || spans.Count <= 1) {
            lines.Add(BuildLineCore(spans, options, baselineSpans, adoptSpans: true));
            return;
        }

        var original = baselineSpans is null ? null : new HashSet<PdfTextSpan>(baselineSpans);
        foreach (var run in SplitWideSameBaselineRuns(spans, options)) {
            lines.Add(BuildLineCore(run, options, original is null ? null : run.Where(original.Contains).ToList(), adoptSpans: true));
        }
    }

    private static List<List<PdfTextSpan>> SplitWideSameBaselineRuns(List<PdfTextSpan> spans, Options options) {
        var coordinates = new PdfTextBaselineCoordinates(spans[0].RotationDegrees, useLogicalLayoutBaseline: true);
        // Stable along the baseline, as OrderBy would order them.
        List<PdfTextSpan> ordered = OrderAlongBaseline(spans, coordinates);
        var runs = new List<List<PdfTextSpan>>();
        var current = new List<PdfTextSpan> { ordered[0] };
        double minimumRunGap = Math.Max(12, options.MinGutterWidth);

        for (int i = 1; i < ordered.Count; i++) {
            var previous = ordered[i - 1];
            var span = ordered[i];
            double previousEnd = coordinates.Along(previous) + Math.Max(0, previous.LogicalLayoutAdvance);
            double gap = coordinates.Along(span) - previousEnd;
            if (gap >= minimumRunGap && !IsListMarkerHangingBeforeText(runs, current, gap)) {
                runs.Add(current);
                current = new List<PdfTextSpan>();
            }

            current.Add(span);
        }

        if (current.Count > 0) {
            runs.Add(current);
        }

        return runs;
    }

    // A bullet set at a hanging indent starts its line, so the wide gap after it is the indent and not a gutter.
    private static bool IsListMarkerHangingBeforeText(List<List<PdfTextSpan>> runs, List<PdfTextSpan> current, double gap) {
        return runs.Count == 0 && ContentStructureExtractor.IsHangingListMarker(string.Concat(current.Select(static span => span.Text)), gap);
    }

    internal static TextLine BuildLine(List<PdfTextSpan> spans, Options? options,
        IReadOnlyList<PdfTextSpan>? baselineSpans = null) =>
        BuildLineCore(spans, options, baselineSpans, adoptSpans: false);

    // With adoptSpans the line keeps the list rather than a copy; the caller no longer uses it.
    private static TextLine BuildLineCore(List<PdfTextSpan> spans, Options? options,
        IReadOnlyList<PdfTextSpan>? baselineSpans, bool adoptSpans) {
        PdfReadingDirection direction = PdfTextDirectionAnalysis.ResolveInSourceOrder(
            options?.ReadingDirection ?? PdfReadingDirection.Auto, spans);
        // Keep stored geometry left-to-right for table/cell detection while emitting line text
        // in the resolved writing direction.
        var coordinates = new PdfTextBaselineCoordinates(spans[0].RotationDegrees, useLogicalLayoutBaseline: true);
        double? baseY = baselineSpans is { Count: > 0 } ? GetLeftmostLogicalLayoutY(baselineSpans) : null;
        double? baseNormal = baselineSpans is { Count: > 0 }
            ? baselineSpans.Average(new PdfTextBaselineCoordinates(RotationKey(baselineSpans[0]), useLogicalLayoutBaseline: true).Normal) : null;
        string outText = BuildLineText(spans, options, direction, coordinates);
        double xs = double.PositiveInfinity;
        double xe = double.NaN;
        for (int index = 0; index < spans.Count; index++) {
            double start = spans[index].X;
            xs = MinimumKeepingNaN(xs, start);
            xe = MaximumSkippingNaN(xe, start + Math.Max(0D, spans[index].LogicalLayoutAdvance));
        }
        return new TextLine(baseY ?? spans[0].LogicalLayoutY, xs, xe, outText, adoptSpans ? spans : new List<PdfTextSpan>(spans),
            options?.ReadingDirection ?? PdfReadingDirection.Auto, baseNormal);
    }

    /// <summary>
    /// The text <see cref="BuildLine"/> gives these spans, without the rest of the line. Like it, sorts
    /// <paramref name="spans"/> by X.
    /// </summary>
    internal static string BuildLineText(List<PdfTextSpan> spans, Options? options) {
        PdfReadingDirection direction = PdfTextDirectionAnalysis.ResolveInSourceOrder(
            options?.ReadingDirection ?? PdfReadingDirection.Auto, spans);
        var coordinates = new PdfTextBaselineCoordinates(spans[0].RotationDegrees, useLogicalLayoutBaseline: true);
        return BuildLineText(spans, options, direction, coordinates);
    }

    /// <summary>Builds line text for one span, where fragment order and spacing are already determined.</summary>
    internal static string BuildSingleSpanLineText(PdfTextSpan span) =>
        NormalizeLineText(PdfTextDirectionAnalysis.GetLogicalText(span));

    private static string BuildLineText(List<PdfTextSpan> spans, Options? options, PdfReadingDirection direction,
        PdfTextBaselineCoordinates coordinates) {
        if (spans.Count == 1) return BuildSingleSpanLineText(spans[0]);
        // An already ordered line needs no X sort. Keep the existing sort for ties as well,
        // since it can reorder spans that share an X position.
        for (int index = 1; index < spans.Count; index++) {
            if (spans[index - 1].X.CompareTo(spans[index].X) < 0) continue;
            spans.Sort(static (left, right) => left.X.CompareTo(right.X));
            break;
        }
        List<PdfTextSpan> visualOrder = KeepPaintedOrderOfOverlappingLetters(OrderAlongBaseline(spans, coordinates), coordinates);
        // Left-to-right text without right-to-left fragments keeps its visual order, so it is read in place.
        IReadOnlyList<PdfTextSpan> textSpans = options?.ReadingDirection == PdfReadingDirection.LeftToRight ||
            direction != PdfReadingDirection.RightToLeft &&
            !PdfTextDirectionAnalysis.HasRightToLeftFragment(visualOrder, static span => span.Text, default)
            ? visualOrder
            : PdfTextDirectionAnalysis.RestoreLogicalFragmentOrder(visualOrder, static span => span.Text, direction,
                areParted: (left, right) => coordinates.Along(right) - coordinates.Along(left) - Math.Max(0D, left.LogicalLayoutAdvance) > right.PageFontSize * 0.1D);
        bool readsNumbersFromRight = direction == PdfReadingDirection.RightToLeft && textSpans.Any(static span => OfficeTextElements.ContainsRightToLeft(span.Text));
        bool afterLeftToRight = false, arabic = readsNumbersFromRight && textSpans.Any(static span => OfficeBidiTextResolver.ContainsArabicLetter(span.Text));
        double minimumSpaceEm = GetMinimumSpaceEm(textSpans, coordinates);
        StringBuilder text = t_lineText ?? new StringBuilder();
        t_lineText = null;
        List<(int Start, int End)>? replaced = null;
        (int[] Visual, int[] Reading)? painted = ReferenceEquals(textSpans, visualOrder) ? null : PdfTextDirectionAnalysis.MapPaintedOrder(textSpans, visualOrder);
        StringBuilder? tabFields = null;
        for (int i = 0; i < textSpans.Count; i++) {
            var s = textSpans[i];
            // Distinguish an explicit tab in the logical text from a gap
            // inferred between words. Normalize ordinary whitespace within
            // each field, retaining a space immediately next to the tab.
            if (s.HasActualText && s.Text == " " && s.SourceActualText == "\t" && ReferenceEquals(textSpans, visualOrder)
                && direction != PdfReadingDirection.RightToLeft) {
                (tabFields ??= new StringBuilder()).Append(NormalizeLineText(text.ToString()));
                if (text.Length > 0 && textSpans[i - 1].HasSpaceOnSide(right: true)) tabFields.Append(' ');
                tabFields.Append('\t');
                text.Clear();
                replaced = null;
                continue;
            }
            string logicalText = PdfTextDirectionAnalysis.GetLogicalText(s, direction);
            if (readsNumbersFromRight && !s.HasActualText && s.VisualGlyphLengths is null) logicalText = PdfTextDirectionAnalysis.RestorePunctuation(
                PdfTextDirectionAnalysis.RestoreNumberPunctuation(logicalText, arabic && !afterLeftToRight), i > 0 ? textSpans[i - 1].Text : null, i + 1 < textSpans.Count ? textSpans[i + 1].Text : null);
            if (arabic) afterLeftToRight = PdfTextDirectionAnalysis.EndsLeftToRight(logicalText, afterLeftToRight);
            if (tabFields != null && text.Length == 0) {
                if (s.HasSpaceOnSide(right: false)) tabFields.Append(' ');
            } else if (i > 0) {
                var previous = textSpans[i - 1];
                if (painted is { } order) {
                    (int beside, int current) = PdfTextDirectionAnalysis.GetPaintedNeighbors(order.Visual, order.Reading, i);
                    previous = textSpans[beside];
                    s = textSpans[current];
                }
                double previousAlong = coordinates.Along(previous), along = coordinates.Along(s);
                double previousEnd = previousAlong + Math.Max(0D, previous.LogicalLayoutAdvance), end = along + Math.Max(0D, s.LogicalLayoutAdvance);
                bool readsFromRight = PdfTextDirectionAnalysis.ReadsFromRight(previous.Text, previousAlong + previousEnd, s.Text, along + end, direction);
                bool explicitBoundarySpace = previous.HasSpaceOnSide(right: !readsFromRight) || s.HasSpaceOnSide(right: readsFromRight);
                if (explicitBoundarySpace && text.Length > 0 && text[text.Length - 1] != ' ') {
                    text.Append(' ');
                }

                // Add a space heuristically if the gap along the baseline is large.
                var prev = previous;
                double gap = Math.Max(previousAlong - end, along - previousEnd);
                // dynamic threshold based on previous span's average glyph advance
                double prevAvg = SafeAvgAdvance(prev);
                double glyphFactor = options?.GapGlyphFactor ?? 0.6;
                double glyphThreshold = prevAvg * glyphFactor;
                // fallback to em threshold when prevAvg unavailable
                double emThreshold = (options?.GapSpaceThresholdEm ?? 0.25) * s.FontSize;
                double threshold = Math.Max(emThreshold, glyphThreshold);
                bool isLeader = IsLeaderRun(s.Text);
                double spaceEm = TouchesEastAsianText(prev.Text, s.Text) ? MaximumSpaceEm : minimumSpaceEm;
                // Tight word-join rule: letters adjacent use stricter threshold (slightly more permissive)
                if (!explicitBoundarySpace && IsWordJoin(prev.Text, s.Text)) {
                    // be less aggressive: add space whenever gap exceeds ~0.65x glyph-advance or 0.30em
                    double tight = System.Math.Max(1.0, System.Math.Min(3.0, System.Math.Min(prevAvg * 0.65, s.FontSize * 0.30)));
                    if (gap > tight) text.Append(' ');
                    else {
                        // Fallback: if both look like full words and there is a visible gap, insert a space
                        bool bothAlphaLong = AllWordish(prev.Text) && AllWordish(s.Text) &&
                            PdfUnicodeScalarAnalysis.CountScalars(prev.Text) >= 2 &&
                            PdfUnicodeScalarAnalysis.CountScalars(s.Text) >= 2;
                        if ((bothAlphaLong || ShouldRespectVisibleGap(prev.Text, s.Text)) && IsVisibleWordGap(gap, s.FontSize, spaceEm) && (text.Length > 0 && text[text.Length - 1] != ' ')) text.Append(' ');
                    }
                } else if (!explicitBoundarySpace && !isLeader) {
                    if (gap <= threshold && !JoinsSignToFigure(prev.Text, s.Text) && IsVisibleWordGap(gap, Math.Min(prev.FontSize, s.FontSize), spaceEm) && text.Length > 0 && text[text.Length - 1] != ' ') {
                        text.Append(' ');
                    }
                    if (gap > threshold) text.Append(' ');
                } else if (!explicitBoundarySpace) {
                    if (gap > 0 && text.Length > 0 && text[text.Length - 1] != ' ') text.Append(' '); // one space before leader
                }
            }
            s = textSpans[i];
            // drop duplicate shadows: if same text repeats with almost no gap
            if (text.Length > 0 && IsSameAsTail(text, logicalText) && i > 0) {
                var prev = textSpans[i - 1];
                if (IsSubstantiallyOverlapping(prev, s, coordinates)) {
                    continue;
                }
            }
            PdfTextDirectionAnalysis.AppendLineText(text, logicalText, s.HasActualText, ref replaced);
            // if leader followed by number, ensure a single space
            if (IsLeaderRun(s.Text) && i + 1 < textSpans.Count && ContainsDigit(textSpans[i + 1].Text)) {
                if (text.Length > 0 && text[text.Length - 1] != ' ') text.Append(' ');
            }
        }
        string outText = text.ToString();
        text.Clear();
        if (text.Capacity <= MaximumCachedLineTextCapacity) t_lineText = text;
        string last = NormalizeLineText(PdfTextDirectionAnalysis.RestoreBrackets(outText, replaced));
        return tabFields == null ? last : tabFields.Append(last).ToString();
    }

    // The alef of a lam-alef can start a hair to the right of the lam that it leans over, though it is painted first and read last.
    private static List<PdfTextSpan> KeepPaintedOrderOfOverlappingLetters(List<PdfTextSpan> spans, PdfTextBaselineCoordinates coordinates) {
        List<PdfTextSpan>? ordered = null;
        for (int index = 1; index < spans.Count; index++) {
            PdfTextSpan left = spans[index - 1], right = spans[index];
            bool rightPaintedFirst = right.PaintOrder == left.PaintOrder ? right.RunId < left.RunId : right.PaintOrder < left.PaintOrder;
            if (!rightPaintedFirst ||
                coordinates.Along(right) - coordinates.Along(left) > left.LogicalLayoutAdvance * 0.1D || left.LogicalLayoutAdvance <= right.LogicalLayoutAdvance ||
                !OfficeTextElements.ContainsRightToLeft(left.Text) || !OfficeTextElements.ContainsRightToLeft(right.Text)) continue;
            ordered ??= new List<PdfTextSpan>(spans);
            (ordered[index - 1], ordered[index]) = (right, left);
            index++;
        }
        return ordered ?? spans;
    }

    // Keep word boundaries in text. Geometric grouping owns gap decisions.
    private static string NormalizeLineText(string text) => IsLeaderRun(text) ? text : CollapseWhitespace(text);

    // One line builder per thread; a nested build takes a fresh one while it is in use.
    [ThreadStatic]
    private static StringBuilder? t_lineText;
    private const int MaximumCachedLineTextCapacity = 4096;

    // First span by LogicalLayoutX, keeping the earliest of equal positions.
    private static double GetLeftmostLogicalLayoutY(IReadOnlyList<PdfTextSpan> spans) {
        PdfTextSpan leftmost = spans[0];
        for (int index = 1; index < spans.Count; index++) {
            if (spans[index].LogicalLayoutX.CompareTo(leftmost.LogicalLayoutX) < 0) leftmost = spans[index];
        }
        return leftmost.LogicalLayoutY;
    }

    // Running Enumerable.Min semantics for doubles: any NaN yields NaN. Start from positive infinity.
    private static double MinimumKeepingNaN(double minimum, double value) =>
        double.IsNaN(minimum) || double.IsNaN(value) ? double.NaN : value < minimum ? value : minimum;

    // Running Enumerable.Max semantics for doubles: NaN only when every value is NaN. Start from NaN.
    private static double MaximumSkippingNaN(double maximum, double value) =>
        double.IsNaN(maximum) || value > maximum ? value : maximum;

    // Stable ascending order along the baseline; equal positions keep their list order. A list that is
    // already in that order is returned itself, so callers that change either list copy it first.
    private static List<PdfTextSpan> OrderAlongBaseline(List<PdfTextSpan> spans, PdfTextBaselineCoordinates coordinates) {
        int count = spans.Count;
        if (count <= 1) return spans;
        double previousKey = coordinates.Along(spans[0]);
        int orderedCount = 1;
        for (; orderedCount < count; orderedCount++) {
            double key = coordinates.Along(spans[orderedCount]);
            if (previousKey.CompareTo(key) > 0) break;
            previousKey = key;
        }
        // The stable key sort would keep this order, including equal positions.
        if (orderedCount == count) return spans;

        var keys = new double[count];
        for (int index = 0; index < count; index++) {
            keys[index] = coordinates.Along(spans[index]);
        }
        var order = new int[count];
        for (int index = 0; index < count; index++) order[index] = index;
        Array.Sort(order, (left, right) => {
            int comparison = keys[left].CompareTo(keys[right]);
            return comparison != 0 ? comparison : left.CompareTo(right);
        });
        var ordered = new List<PdfTextSpan>(count);
        for (int index = 0; index < count; index++) ordered.Add(spans[order[index]]);
        return ordered;
    }

    /// <summary>Collapses whitespace runs to one space and trims the ends.</summary>
    internal static string CollapseWhitespace(string value) {
        if (string.IsNullOrEmpty(value)) return value;
        int start = 0;
        int end = value.Length;
        while (start < end && char.IsWhiteSpace(value[start])) start++;
        if (start == end) return string.Empty;
        while (char.IsWhiteSpace(value[end - 1])) end--;
        int firstChange = -1;
        for (int index = start; index < end; index++) {
            char character = value[index];
            if (char.IsWhiteSpace(character) && (character != ' ' || char.IsWhiteSpace(value[index + 1]))) {
                firstChange = index;
                break;
            }
        }
        if (firstChange < 0) {
            return start == 0 && end == value.Length ? value : value.Substring(start, end - start);
        }
        var builder = new StringBuilder(end - start);
        builder.Append(value, start, firstChange - start);
        bool inWhitespace = false;
        for (int index = firstChange; index < end; index++) {
            char character = value[index];
            if (char.IsWhiteSpace(character)) {
                if (!inWhitespace) builder.Append(' ');
                inWhitespace = true;
            } else {
                builder.Append(character);
                inWhitespace = false;
            }
        }
        return builder.ToString();
    }

    private static int Clamp(int v, int min, int max) => v < min ? min : (v > max ? max : v);

    private static List<TextLine> DeduplicateLines(
        List<TextLine> lines,
        Action<long>? consumeWork,
        Action? cancellationCheck) {
        if (lines.Count <= 1) return lines;
        var result = new List<TextLine>(lines.Count);
        var used = new bool[lines.Count];
        for (int i = 0; i < lines.Count; i++) {
            cancellationCheck?.Invoke();
            if (used[i]) continue;
            var a = lines[i];
            result.Add(a);
            for (int j = i + 1; j < lines.Count; j++) {
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1);
                if (used[j]) continue;
                var b = lines[j];
                if (a.Spans.Count == 0 || b.Spans.Count == 0 || RotationKey(a.Spans[0]) != RotationKey(b.Spans[0])) continue;
                // Near-identical baseline
                if (Math.Abs(a.BaselineNormal - b.BaselineNormal) <= 0.75) {
                    // Exact text match and significant overlap along the baseline => drop b
                    if (string.Equals(a.Text, b.Text, StringComparison.Ordinal)) {
                        double overlap = Math.Min(a.BaselineEnd, b.BaselineEnd) - Math.Max(a.BaselineStart, b.BaselineStart);
                        double len = Math.Max(1.0, Math.Min(a.BaselineEnd - a.BaselineStart, b.BaselineEnd - b.BaselineStart));
                        if (overlap / len > 0.6) { used[j] = true; continue; }
                        if (Math.Abs(a.BaselineStart - b.BaselineStart) <= 1.0) { used[j] = true; continue; }
                    }
                }
            }
        }
        return result;
    }

    private static bool IsLeaderRun(string s) {
        if (string.IsNullOrEmpty(s) || s.Length < 3) return false;
        char c = s[0];
        if (c != '.' && c != '-' && c != '_') return false;
        for (int i = 1; i < s.Length; i++) if (s[i] != c) return false; return true;
    }
    private static bool IsWordJoin(string left, string right) {
        if (string.IsNullOrEmpty(left) || string.IsNullOrEmpty(right)) return false;
        int a = GetLastScalar(left);
        int b = PdfUnicodeScalarAnalysis.ScalarAt(right, 0);
        bool aWord = PdfUnicodeScalarAnalysis.IsLastLetterOrDigit(left) || a is 0x29 or 0x22 or 0x27 or 0x2019;
        bool bWord = PdfUnicodeScalarAnalysis.IsFirstLetterOrDigit(right) || b is 0x28 or 0x22 or 0x27 or 0x2018;
        return aWord && bWord;
    }
    private static bool IsSameAsTail(StringBuilder sb, string s) {
        if (string.IsNullOrEmpty(s)) return false; int len = s.Length; if (sb.Length < len) return false;
        for (int i = 0; i < len; i++) if (sb[sb.Length - len + i] != s[i]) return false; return true;
    }
    private static bool IsSubstantiallyOverlapping(PdfTextSpan previous, PdfTextSpan current, PdfTextBaselineCoordinates coordinates) {
        double previousWidth = Math.Max(0, previous.LogicalLayoutAdvance);
        double currentWidth = Math.Max(0, current.LogicalLayoutAdvance);
        double previousAlong = coordinates.Along(previous), currentAlong = coordinates.Along(current);
        if (previousWidth <= 0 || currentWidth <= 0) {
            return Math.Abs(previousAlong - currentAlong) <= 0.8;
        }

        // A shadow lies a hair beside its text. A letter further along is the next one, in a font whose stated widths are too large.
        if (Math.Abs(previousAlong - currentAlong) > Math.Max(GetPageEm(previous), GetPageEm(current)) * 0.2D) return false;
        double previousEnd = previousAlong + previousWidth;
        double currentEnd = currentAlong + currentWidth;
        double overlap = Math.Min(previousEnd, currentEnd) - Math.Max(previousAlong, currentAlong);
        double narrowerWidth = Math.Min(previousWidth, currentWidth);
        return overlap > 0 && overlap / narrowerWidth >= 0.6;
    }
    private static bool ContainsDigit(string s) {
        return !string.IsNullOrEmpty(s) && PdfUnicodeScalarAnalysis.ContainsDecimalDigit(s);
    }
    private static bool AllWordish(string s) => PdfUnicodeScalarAnalysis.IsAllWordish(s);
    private static bool IsVisibleWordGap(double gap, double fontSize, double minimumSpaceEm) =>
        gap > System.Math.Max(minimumSpaceEm < MaximumSpaceEm ? 0.6 : 0.8, System.Math.Min(2.0, fontSize * minimumSpaceEm));

    // A minus sign belongs to the figure that follows it, also when the producer placed the two a little apart.
    private static bool JoinsSignToFigure(string left, string right) =>
        left.Length > 0 && left[left.Length - 1] == '-' && right.Length > 0 && char.IsDigit(right, 0);

    private const double MaximumSpaceEm = 0.18D;

    // Chinese and Japanese typesetting puts a small gap beside figures and Latin letters that is not a space.
    internal static bool TouchesEastAsianText(string left, string right) =>
        left.Length > 0 && PdfWriter.IsEastAsianText(left[left.Length - (left.Length > 1 && char.IsLowSurrogate(left[left.Length - 1]) ? 2 : 1)]) || right.Length > 0 && PdfWriter.IsEastAsianText(right[0]);

    // Letter-spaced words come in single characters. Mathematical letters are symbols of their own, not pieces of a word;
    // the digits that follow them in Unicode make up numbers.
    internal static bool IsPieceOfSpacedWord(string text) => PdfUnicodeScalarAnalysis.CountScalars(text) <= 1 &&
        !(text.Length > 1 && PdfUnicodeScalarAnalysis.ScalarAt(text, 0) is >= 0x1D400 and <= 0x1D7CB);

    // Tight typesetting narrows a space to about an eighth of an em. Only letter-spaced text, whose pieces are single
    // characters with a gap between nearly all of them, needs more than that before a gap separates two words.
    private static double GetMinimumSpaceEm(IReadOnlyList<PdfTextSpan> spans, PdfTextBaselineCoordinates coordinates) {
        int longer = 0;
        for (int index = 0; index < spans.Count; index++) if (!IsPieceOfSpacedWord(spans[index].Text)) longer++;
        if (longer * 2 >= spans.Count) return 0.12D;
        var gaps = new double[spans.Count - 1];
        for (int index = 0; index < gaps.Length; index++) {
            PdfTextSpan first = spans[index], second = spans[index + 1];
            double firstStart = coordinates.Along(first), secondStart = coordinates.Along(second);
            double gap = Math.Max(firstStart - secondStart - Math.Max(0D, second.LogicalLayoutAdvance),
                secondStart - firstStart - Math.Max(0D, first.LogicalLayoutAdvance));
            gaps[index] = gap / Math.Max(1D, Math.Min(first.FontSize, second.FontSize));
        }
        Array.Sort(gaps);
        return Math.Min(MaximumSpaceEm, 0.12D + Math.Max(0D, gaps[gaps.Length / 4]));
    }
    private static bool ShouldRespectVisibleGap(string left, string right) {
        if (string.IsNullOrEmpty(left) || string.IsNullOrEmpty(right)) return false;
        int a = GetLastScalar(left);
        int b = PdfUnicodeScalarAnalysis.ScalarAt(right, 0);
        bool leftBoundary = PdfUnicodeScalarAnalysis.IsLastLetterOrDigit(left) || a is 0x3A or 0x3B or 0x2C or 0x2E or 0x29 or 0x22 or 0x27 or 0x2019;
        bool rightBoundary = PdfUnicodeScalarAnalysis.IsFirstLetterOrDigit(right) || b is 0x28 or 0x22 or 0x27 or 0x2018;
        return leftBoundary && rightBoundary;
    }
    private static int GetLastScalar(string value) {
        int index = value.Length - 1;
        if (index > 0 && char.IsLowSurrogate(value[index]) && char.IsHighSurrogate(value[index - 1])) index--;
        return PdfUnicodeScalarAnalysis.ScalarAt(value, index);
    }
    private static double SafeAvgAdvance(PdfTextSpan span) {
        if (span.LogicalLayoutAdvance <= 0) return span.FontSize * 0.5;
        int len = PdfUnicodeScalarAnalysis.CountScalars(span.Text ?? string.Empty); if (len <= 0) return span.FontSize * 0.5;
        return span.LogicalLayoutAdvance / len;
    }
}

/// <summary>
/// Convenience helpers for callers to get column-aware text from a PdfReadPage.
/// </summary>
internal static class PdfReadPageExtensions {
    /// <summary>
    /// Extracts text from a page with simple two-column detection when present.
    /// </summary>
    /// <param name="page">Source page.</param>
    /// <param name="options">Optional layout options controlling column detection, margins and trimming.</param>
    /// <returns>Plain text for this page in inferred reading order.</returns>
    public static string ExtractTextWithColumns(this PdfReadPage page, PdfTextLayoutOptions? options = null) {
        var spans = PdfVerticalText.Turn(PdfSeparateMarks.Attach(page.GetTextSpans()));
        if (options is not null) {
            spans = TextLayoutEngine.FilterIgnoredPageBands(spans, page, options);
        }
        var engineOpts = options?.ToEngineOptions() ?? new TextLayoutEngine.Options();
        if (!engineOpts.ForceSingleColumn) {
            engineOpts.SplitWideSameBaselineRuns = true;
        }

        var lines = TextLayoutEngine.BuildLines(spans, engineOpts);
        // Text drawn at a quarter turn finds its columns in its own frame, so it reads like the upright page.
        PdfPageGeometry geometry = page.GetGeometry();
        PdfPageBox pageBox = geometry.EffectiveBox ?? geometry.MediaBox ?? new PdfPageBox("MediaBox", 0D, 0D, 612D, 792D);
        string? rotated = TextLayoutEngine.EmitQuarterTurnText(lines, pageBox, engineOpts, options);
        if (rotated is not null) return rotated;
        if (options?.CropBoxOnly == true && lines.Count == 0) return string.Empty;
        var (w, _) = page.GetPageSizeInPoints();
        var layout = TextLayoutEngine.DetectColumns(lines, w, engineOpts, options?.CropBoxOnly == true ? pageBox.Left : null);
        return TextLayoutEngine.EmitText(lines, layout, options);
    }

    /// <summary>
    /// Extracts a simple structured model (lines, TOC entries, list items) for this page.
    /// </summary>
    /// <param name="page">Source page.</param>
    /// <param name="options">Optional layout options.</param>
    public static PdfStructuredPage ExtractStructured(this PdfReadPage page, PdfTextLayoutOptions? options = null) {
        var spans = page.GetTextSpans();
        return ExtractStructured(page, spans, options, CancellationToken.None);
    }

    internal static PdfStructuredPage ExtractStructured(
        this PdfReadPage page,
        IReadOnlyList<PdfTextSpan> spans,
        PdfTextLayoutOptions? options,
        CancellationToken cancellationToken,
        Action<long>? consumeWork = null,
        Action? cancellationCheck = null,
        IReadOnlyList<PdfStructuredTable>? precomputedTables = null) {
        cancellationToken.ThrowIfCancellationRequested();
        cancellationCheck?.Invoke();
        var (_, pageHeight) = options?.CropBoxOnly == true ? page.GetTextPageSize() : page.GetPageSizeInPoints();
        if (options is not null) {
            spans = TextLayoutEngine.FilterIgnoredPageBands(
                spans,
                page,
                options,
                consumeWork,
                cancellationCheck ?? cancellationToken.ThrowIfCancellationRequested);
        }

        var engineOpts = options?.ToEngineOptions();
        PdfStructuredPage result = ContentStructureExtractor.Extract(
            spans,
            engineOpts ?? new TextLayoutEngine.Options(),
            pageHeight,
            consumeWork,
            cancellationCheck ?? cancellationToken.ThrowIfCancellationRequested,
            precomputedTables);
        cancellationToken.ThrowIfCancellationRequested();
        cancellationCheck?.Invoke();
        return result;
    }
}
