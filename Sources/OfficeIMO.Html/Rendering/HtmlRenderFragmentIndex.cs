using System.Runtime.CompilerServices;

namespace OfficeIMO.Html;

/// <summary>
/// The records that decide where a page ends, found by offset. A block that spans hundreds of pages asks for them on
/// each page, so a page reads only the records near it instead of those of the whole document. The records themselves
/// are unchanged, and callers apply their exact tests to everything returned.
/// </summary>
internal sealed class HtmlRenderFragmentIndex {
    // Short lists are read directly; an index costs more than it saves there.
    private const int IndexedCount = 32;
    private const double Tolerance = 0.001D;
    private static readonly ConditionalWeakTable<HtmlRenderFlowBlock, HtmlRenderFragmentIndex> Indexes = new();
    private Spans? _avoidBreakRanges;
    private Spans? _lineBreakGroups;
    private Spans? _inlineBreakProgress;
    private Spans? _continuationGroups;
    private Spans? _trailingGroups;

    /// <summary>The ranges that touch an interval, in no particular order.</summary>
    internal static IReadOnlyList<HtmlRenderAvoidBreakRange> AvoidBreakRanges(HtmlRenderFlowBlock block, double start, double end) =>
        block.AvoidBreakRanges.Count < IndexedCount ? block.AvoidBreakRanges
            : (Of(block)._avoidBreakRanges ??= new Spans(block.AvoidBreakRanges.Count,
                index => (block.AvoidBreakRanges[index].Start, block.AvoidBreakRanges[index].End)))
                .Select(block.AvoidBreakRanges, start, end);

    /// <summary>The line groups that touch an interval, in source order.</summary>
    internal static IReadOnlyList<HtmlRenderLineBreakGroup> LineBreakGroups(HtmlRenderFlowBlock block, double start, double end) =>
        block.LineBreakGroups.Count < IndexedCount ? block.LineBreakGroups
            : (Of(block)._lineBreakGroups ??= new Spans(block.LineBreakGroups.Count, index => {
                HtmlRenderLineBreakGroup group = block.LineBreakGroups[index];
                IReadOnlyList<double> offsets = group.Offsets;
                return offsets.Count == 0 ? (group.Start, group.End)
                    : (Math.Min(group.Start, offsets[0]), Math.Max(group.End, offsets[offsets.Count - 1]));
            })).Select(block.LineBreakGroups, start, end, inSourceOrder: true);

    /// <summary>The break records at an offset or with a margin that reaches it, in source order.</summary>
    internal static IReadOnlyList<HtmlInlineBreakProgress> InlineBreakProgress(HtmlRenderFlowBlock block, double offset) =>
        block.InlineBreakProgress.Count < IndexedCount ? block.InlineBreakProgress
            : (Of(block)._inlineBreakProgress ??= new Spans(block.InlineBreakProgress.Count,
                index => (block.InlineBreakProgress[index].Offset,
                    block.InlineBreakProgress[index].Offset + Math.Max(0D, block.InlineBreakProgress[index].PageStartDiscardableMargin))))
                .Select(block.InlineBreakProgress, offset, offset, inSourceOrder: true);

    /// <summary>The repeated table headers whose rows touch an offset, in source order.</summary>
    internal static IReadOnlyList<HtmlRenderContinuationGroup> ContinuationGroups(HtmlRenderFlowBlock block, double offset) =>
        block.ContinuationGroups.Count < IndexedCount ? block.ContinuationGroups
            : (Of(block)._continuationGroups ??= new Spans(block.ContinuationGroups.Count,
                index => (block.ContinuationGroups[index].StartsAfter, block.ContinuationGroups[index].EndsAt)))
                .Select(block.ContinuationGroups, offset, offset, inSourceOrder: true);

    /// <summary>The repeated table footers whose rows touch an interval, in source order.</summary>
    internal static IReadOnlyList<HtmlRenderTrailingGroup> TrailingGroups(HtmlRenderFlowBlock block, double start, double end) =>
        block.TrailingGroups.Count < IndexedCount ? block.TrailingGroups
            : TrailingSpans(block).Select(block.TrailingGroups, start, end, inSourceOrder: true);

    /// <summary>The first start of rows with a repeated footer after an offset, or null.</summary>
    internal static double? NextTrailingStart(HtmlRenderFlowBlock block, double offset) =>
        block.TrailingGroups.Count == 0 ? null : TrailingSpans(block).NextStart(offset);

    private static Spans TrailingSpans(HtmlRenderFlowBlock block) =>
        Of(block)._trailingGroups ??= new Spans(block.TrailingGroups.Count,
            index => (block.TrailingGroups[index].StartsAt, block.TrailingGroups[index].ContentEndsAt));

    private static HtmlRenderFragmentIndex Of(HtmlRenderFlowBlock block) =>
        Indexes.GetValue(block, _ => new HtmlRenderFragmentIndex());

    /// <summary>Intervals sorted by their start, with the furthest end reached by each of them and those before it.</summary>
    internal sealed class Spans {
        private readonly int[] _order;
        private readonly double[] _starts;
        private readonly double[] _ends;
        private readonly double[] _furthestEnds;

        internal Spans(int count, Func<int, (double Start, double End)> read) {
            _order = new int[count];
            _starts = new double[count];
            _ends = new double[count];
            _furthestEnds = new double[count];
            for (int index = 0; index < count; index++) {
                _order[index] = index;
                (_starts[index], _ends[index]) = read(index);
            }
            Array.Sort(_starts, _order);
            for (int position = 0; position < count; position++) {
                double end = _ends[_order[position]];
                _furthestEnds[position] = position == 0 ? end : Math.Max(_furthestEnds[position - 1], end);
            }
        }

        internal IReadOnlyList<T> Select<T>(IReadOnlyList<T> source, double start, double end, bool inSourceOrder = false) {
            var selected = new List<int>();
            AddTouching(start, end, selected);
            if (inSourceOrder) selected.Sort();
            var items = new List<T>(selected.Count);
            foreach (int index in selected) items.Add(source[index]);
            return items;
        }

        /// <summary>Adds the positions in the source of the intervals that touch another one.</summary>
        internal void AddTouching(double start, double end, List<int> selected) {
            for (int position = CountStartsUpTo(end + Tolerance) - 1;
                position >= 0 && _furthestEnds[position] >= start - Tolerance; position--) {
                if (_ends[_order[position]] >= start - Tolerance) selected.Add(_order[position]);
            }
        }

        internal double? NextStart(double offset) {
            int position = CountStartsUpTo(offset);
            return position < _starts.Length ? _starts[position] : null;
        }

        private int CountStartsUpTo(double offset) {
            int low = 0;
            int high = _starts.Length;
            while (low < high) {
                int middle = low + ((high - low) >> 1);
                if (_starts[middle] <= offset) low = middle + 1;
                else high = middle;
            }
            return low;
        }
    }
}
