namespace OfficeIMO.Pdf;

internal static partial class TextLayoutEngine {
    private const double MaximumInlineScriptBaselineOffsetInEm = 0.5D;

    // A run reads its spans from the baseline's ordered list and copies them only when it attaches, which happens
    // before any baseline changes.
    private sealed class InlineScriptRun {
        internal readonly int GroupIndex;
        private readonly List<PdfTextSpan> _source;
        private readonly int _first;
        private readonly int _count;
        private List<PdfTextSpan>? _spans;
        internal readonly double Start;
        internal readonly double End;
        internal readonly double NormalEm;
        internal readonly double MinimumNormal;
        internal readonly double MaximumNormal;

        internal InlineScriptRun(int groupIndex, List<PdfTextSpan> source, int first, int count, PdfTextBaselineCoordinates coordinates,
            Action<long>? consumeWork, Action? cancellationCheck) {
            GroupIndex = groupIndex;
            _source = source;
            _first = first;
            _count = count;
            Start = coordinates.Along(source[first]);
            End = Start;
            MinimumNormal = double.MaxValue;
            MaximumNormal = double.MinValue;
            for (int index = first; index < first + count; index++) {
                PdfTextSpan span = source[index];
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1L);
                End = Math.Max(End, coordinates.Along(span) + Math.Max(0D, span.LogicalLayoutAdvance));
                TryGetInlineScriptEm(span, out _, out double normalEm);
                NormalEm = Math.Max(NormalEm, normalEm);
                double normal = coordinates.Normal(span);
                MinimumNormal = Math.Min(MinimumNormal, normal);
                MaximumNormal = Math.Max(MaximumNormal, normal);
            }
        }

        internal PdfTextSpan FirstSpan => _spans?[0] ?? _source[_first];
        internal PdfTextSpan LastSpan => _spans is null ? _source[_first + _count - 1] : _spans[_spans.Count - 1];
        internal List<PdfTextSpan> Spans => _spans ??= _source.GetRange(_first, _count);
    }

    private static void AttachInlineScriptRuns(List<BaselineSpanGroup> groups,
        PdfTextBaselineCoordinates coordinates, Options options, Action<long>? consumeWork,
        Action? cancellationCheck) {
        // Explicitly tighter limits keep their baseline-only meaning. The default path
        // separately recognizes adjacent smaller text without widening ordinary clustering.
        if (groups.Count <= 1 || !(options.LineMergeToleranceEm >= 0.6D && options.LineMergeMaxPoints >= 2.5D)) return;
        double maximumNormalEm = 0D, minimumNormalEm = double.MaxValue;
        int spanCount = 0;
        foreach (BaselineSpanGroup group in groups) {
            foreach (PdfTextSpan span in group.Spans) {
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1L);
                if (!TryGetInlineScriptEm(span, out _, out double normalEm)) return;
                spanCount++;
                maximumNormalEm = Math.Max(maximumNormalEm, normalEm);
                minimumNormalEm = Math.Min(minimumNormalEm, normalEm);
            }
        }
        if (minimumNormalEm > maximumNormalEm * 0.9D) return;
        bool explicitDirection = options.ReadingDirection != PdfReadingDirection.Auto;
        PdfReadingDirection direction = options.ReadingDirection;
        if (!explicitDirection) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(2L * spanCount * Math.Max(1,
                (int)Math.Ceiling(Math.Log(Math.Max(2, spanCount), 2D))));
            // The first strong span in source order decides, which a single pass finds without sorting.
            cancellationCheck?.Invoke();
            direction = PdfTextDirectionAnalysis.ResolveInSourceOrder(groups, static group => group.Spans);
        }

        var orderedSpans = new List<PdfTextSpan>[groups.Count];
        var runs = new List<InlineScriptRun>();
        for (int index = 0; index < groups.Count; index++) {
            cancellationCheck?.Invoke();
            int count = groups[index].Spans.Count;
            consumeWork?.Invoke((long)count * Math.Max(1, (int)Math.Ceiling(Math.Log(Math.Max(2, count), 2D))));
            cancellationCheck?.Invoke();
            // An already ordered baseline is read in place: groups change only after every attaching run has
            // copied its spans.
            orderedSpans[index] = OrderAlongBaseline(groups[index].Spans, coordinates);
            AddInlineScriptRuns(runs, index, orderedSpans[index], coordinates, direction, explicitDirection,
                maximumNormalEm * 0.9D, consumeWork, cancellationCheck);
        }

        var attachments = new List<(InlineScriptRun Run, int GroupIndex, PdfTextSpan Anchor)>();
        foreach (InlineScriptRun run in runs) {
            cancellationCheck?.Invoke();
            int first = FirstBaselineAtOrBelow(groups, run.MaximumNormal + maximumNormalEm * MaximumInlineScriptBaselineOffsetInEm,
                consumeWork, cancellationCheck);
            int selected = -1;
            PdfTextSpan? selectedAnchor = null;
            for (int index = first; index < groups.Count &&
                groups[index].Normal >= run.MinimumNormal - maximumNormalEm * MaximumInlineScriptBaselineOffsetInEm; index++) {
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1L);
                if (index == run.GroupIndex) continue;
                PdfTextSpan? anchor = FindInlineScriptAnchor(run, groups[index], orderedSpans[index],
                    coordinates, direction, explicitDirection, consumeWork, cancellationCheck);
                if (anchor is null) continue;
                if (selected >= 0) { selected = -1; break; }
                selected = index;
                selectedAnchor = anchor;
            }
            if (selected >= 0 && selectedAnchor is not null) attachments.Add((run, selected, selectedAnchor));
        }

        // Do not infer a nested chain through text that is itself being classified as a script.
        var moving = new HashSet<PdfTextSpan>(attachments.SelectMany(static item => item.Run.Spans));
        var removed = new Dictionary<int, HashSet<PdfTextSpan>>();
        foreach (var attachment in attachments) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(attachment.Run.Spans.Count);
            if (moving.Contains(attachment.Anchor)) continue;
            BaselineSpanGroup target = groups[attachment.GroupIndex];
            target.OriginalSpans ??= new List<PdfTextSpan>(target.Spans);
            target.Spans.AddRange(attachment.Run.Spans);
            if (!removed.TryGetValue(attachment.Run.GroupIndex, out HashSet<PdfTextSpan>? sourceRemoved)) {
                sourceRemoved = new HashSet<PdfTextSpan>();
                removed.Add(attachment.Run.GroupIndex, sourceRemoved);
            }
            sourceRemoved.UnionWith(attachment.Run.Spans);
        }
        foreach (var source in removed) {
            cancellationCheck?.Invoke();
            bool Remove(PdfTextSpan span) {
                cancellationCheck?.Invoke();
                consumeWork?.Invoke(1L);
                return source.Value.Contains(span);
            }
            groups[source.Key].Spans.RemoveAll(Remove);
            groups[source.Key].OriginalSpans?.RemoveAll(Remove);
        }
    }

    // Only runs no taller than the script limit can attach to another baseline, so taller runs are charged but not kept.
    private static void AddInlineScriptRuns(List<InlineScriptRun> runs, int groupIndex,
        List<PdfTextSpan> spans, PdfTextBaselineCoordinates coordinates, PdfReadingDirection direction,
        bool explicitDirection, double maximumScriptNormalEm, Action<long>? consumeWork, Action? cancellationCheck) {
        int start = 0;
        for (int index = 1; index < spans.Count; index++) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1L);
            PdfTextSpan previous = spans[index - 1], span = spans[index];
            double gap = coordinates.Along(span) - coordinates.Along(previous) - Math.Max(0D, previous.LogicalLayoutAdvance);
            TryGetInlineScriptEm(previous, out double previousAlongEm, out _);
            TryGetInlineScriptEm(span, out double alongEm, out _);
            double threshold = Math.Max(0.5D, Math.Min(previousAlongEm, alongEm) * 0.25D);
            if (gap > threshold || InlineScriptBoundaryHasBreak(previous, span, direction, explicitDirection)) {
                AddRun(start, index);
                start = index;
            }
        }
        AddRun(start, spans.Count);

        void AddRun(int from, int to) {
            for (int index = from; index < to; index++) {
                TryGetInlineScriptEm(spans[index], out _, out double normalEm);
                if (normalEm > maximumScriptNormalEm) {
                    consumeWork?.Invoke(to - from);
                    return;
                }
            }
            runs.Add(new InlineScriptRun(groupIndex, spans, from, to - from, coordinates, consumeWork, cancellationCheck));
        }
    }

    private static int FirstBaselineAtOrBelow(List<BaselineSpanGroup> groups, double normal,
        Action<long>? consumeWork, Action? cancellationCheck) {
        int low = 0, high = groups.Count;
        while (low < high) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1L);
            int middle = low + (high - low) / 2;
            if (groups[middle].Normal > normal) low = middle + 1;
            else high = middle;
        }
        return low;
    }

    private static PdfTextSpan? FindInlineScriptAnchor(InlineScriptRun run, BaselineSpanGroup group,
        List<PdfTextSpan> spans, PdfTextBaselineCoordinates coordinates, PdfReadingDirection direction,
        bool explicitDirection, Action<long>? consumeWork, Action? cancellationCheck) {
        int left = FirstSpanAtOrAfter(spans, run.Start, coordinates, consumeWork, cancellationCheck) - 1;
        int right = FirstSpanAtOrAfter(spans, run.End - 0.5D, coordinates, consumeWork, cancellationCheck);
        if (left >= 0 && IsInlineScriptBoundary(run, group.Normal, spans[left], coordinates, true, direction, explicitDirection,
            consumeWork, cancellationCheck)) return spans[left];
        if (right < spans.Count && IsInlineScriptBoundary(run, group.Normal, spans[right], coordinates, false, direction, explicitDirection,
            consumeWork, cancellationCheck)) return spans[right];
        return null;
    }

    private static int FirstSpanAtOrAfter(List<PdfTextSpan> spans, double along,
        PdfTextBaselineCoordinates coordinates, Action<long>? consumeWork, Action? cancellationCheck) {
        int low = 0, high = spans.Count;
        while (low < high) {
            cancellationCheck?.Invoke();
            consumeWork?.Invoke(1L);
            int middle = low + (high - low) / 2;
            if (coordinates.Along(spans[middle]) < along) low = middle + 1;
            else high = middle;
        }
        return low;
    }

    private static bool IsInlineScriptBoundary(InlineScriptRun run, double normal, PdfTextSpan anchor,
        PdfTextBaselineCoordinates coordinates, bool anchorPrecedesRun, PdfReadingDirection direction,
        bool explicitDirection, Action<long>? consumeWork, Action? cancellationCheck) {
        cancellationCheck?.Invoke();
        consumeWork?.Invoke(1L);
        TryGetInlineScriptEm(anchor, out double anchorAlongEm, out double anchorNormalEm);
        if (run.NormalEm > anchorNormalEm * 0.9D ||
            Math.Max(Math.Abs(run.MinimumNormal - normal), Math.Abs(run.MaximumNormal - normal)) >
                anchorNormalEm * MaximumInlineScriptBaselineOffsetInEm) return false;
        double gap = anchorPrecedesRun
            ? run.Start - coordinates.Along(anchor) - Math.Max(0D, anchor.LogicalLayoutAdvance)
            : coordinates.Along(anchor) - run.End;
        if (gap < -0.5D || gap > anchorAlongEm * 0.25D) return false;
        return anchorPrecedesRun
            ? !InlineScriptBoundaryHasBreak(anchor, run.FirstSpan, direction, explicitDirection)
            : !InlineScriptBoundaryHasBreak(run.LastSpan, anchor, direction, explicitDirection);
    }

    /// <summary>The farthest another baseline can be for this span to anchor an inline script.</summary>
    internal static double GetMaximumInlineScriptBaselineOffset(PdfTextSpan span) =>
        TryGetInlineScriptEm(span, out _, out double normalEm)
            ? normalEm * MaximumInlineScriptBaselineOffsetInEm
            : double.PositiveInfinity;

    // Positions and advances are already in page space; FontSize remains the authored Tf value.
    // Project the transformed em across the baseline so anisotropic scaling and shear stay consistent.
    private static bool TryGetInlineScriptEm(PdfTextSpan span, out double alongEm, out double normalEm) {
        span.GetTextToPageScales(out double alongScale, out double normalScale);
        // The scales apply to the size in text space. Layout can already hold the size on the page, as for a font set at
        // one point under a matrix that enlarges it, and a copy for layout has no scales at all.
        double size = span.FontSize > 0D && span.TextToPageTransform is not null ? Math.Abs(span.TextSpaceFontSize) : span.FontSize;
        alongEm = size * alongScale;
        normalEm = size * normalScale;
        return alongEm > 0D && normalEm > 0D &&
            !double.IsNaN(alongEm) && !double.IsNaN(normalEm) &&
            !double.IsInfinity(alongEm) && !double.IsInfinity(normalEm);
    }

    /// <summary>The size of a span's text on the page, along its line.</summary>
    private static double GetPageEm(PdfTextSpan span) => TryGetInlineScriptEm(span, out double alongEm, out _) ? alongEm : span.FontSize;

    // A break belongs to the following logical fragment, which may be the visually left one.
    private static bool InlineScriptBoundaryHasBreak(PdfTextSpan left, PdfTextSpan right,
        PdfReadingDirection direction, bool explicitDirection) {
        if (left.LogicalLineBreaksBefore == 0 && right.LogicalLineBreaksBefore == 0) return false;
        int order = left.ContentOrderKey is not null && right.ContentOrderKey is not null
            ? left.ContentOrderKey.CompareTo(right.ContentOrderKey) : 0;
        if (order == 0) order = left.PaintOrder.CompareTo(right.PaintOrder);
        if (order != 0) return (order < 0 ? right : left).LogicalLineBreaksBefore > 0;
        if (!explicitDirection) {
            OfficeIMO.Drawing.OfficeTextDirection leftDirection = OfficeIMO.Drawing.OfficeTextElements.ResolveBaseDirection(left.Text);
            OfficeIMO.Drawing.OfficeTextDirection rightDirection = OfficeIMO.Drawing.OfficeTextElements.ResolveBaseDirection(right.Text);
            if ((leftDirection == OfficeIMO.Drawing.OfficeTextDirection.Auto && rightDirection == OfficeIMO.Drawing.OfficeTextDirection.Auto) ||
                (leftDirection != OfficeIMO.Drawing.OfficeTextDirection.Auto && rightDirection != OfficeIMO.Drawing.OfficeTextDirection.Auto &&
                leftDirection != rightDirection)) return true;
        }
        return (direction == PdfReadingDirection.RightToLeft ? left : right).LogicalLineBreaksBefore > 0;
    }
}
