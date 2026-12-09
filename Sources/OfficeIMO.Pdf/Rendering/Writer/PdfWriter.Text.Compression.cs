using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>One native-source line's immutable admission result; authored and natural advances remain unchanged.</summary>
    private sealed class WordCompressionPlan {
        internal WordCompressionPlan(double naturalWidth, double availableWidth, double[] deltas) {
            NaturalWidth = naturalWidth;
            AvailableWidth = availableWidth;
            LeadingDeltas = Array.AsReadOnly((double[])deltas.Clone());
            Width = naturalWidth + deltas.Sum();
            HasCompression = deltas.Any(delta => delta < 0D);
        }
        internal double NaturalWidth { get; }
        internal double AvailableWidth { get; }
        internal double Width { get; }
        internal bool HasCompression { get; }
        internal System.Collections.ObjectModel.ReadOnlyCollection<double> LeadingDeltas { get; }
    }

    // A tab anchors its field independently of earlier text. Keep the existing
    // anchored-field contract: only ordinary spaces after a final left tab move.
    private static int WordCompressionStart(IReadOnlyList<RichSeg> candidate) {
        for (int index = candidate.Count - 1; index >= 0; index--) {
            if (!candidate[index].LeadingIsTab) continue;
            return candidate[index].LeadingTabAlignment == PdfTabAlignment.Left ? index + 1 : candidate.Count;
        }
        return 0;
    }

    private static double WordCompressionCapacity(RichSeg segment) =>
        segment.LeadingSpace && segment.LeadingIsOrdinarySpace && !segment.LeadingIsTab &&
        segment.LeadingSpaceIsExpandable && segment.LeadingAdvance > 0D
            ? segment.LeadingAdvance / 4D : 0D;

    /// <summary>Measures the unchanged ordinary-space allowance without consuming candidate source state.</summary>
    private static double MeasureWordCompressionCapacity(IReadOnlyList<RichSeg> candidate) {
        double capacity = 0D;
        for (int index = WordCompressionStart(candidate); index < candidate.Count; index++)
            capacity += WordCompressionCapacity(candidate[index]);
        return capacity;
    }

    /// <summary>
    /// Measures the ordinary-space allowance of a trial line (the current line, its pending separators, the probe word
    /// and its continuation) without building the trial line or consuming pending source state.
    /// </summary>
    private static double MeasureWordCompressionCandidateCapacity(IReadOnlyList<RichSeg> line,
        IReadOnlyList<PendingSpaceFragment> pending, double pendingAdvance, int pendingCount,
        bool pendingTab, bool pendingExpandable, bool pendingOrdinarySpace, PdfTabAlignment tabAlignment,
        RichSeg token, IReadOnlyList<RichSeg>? continuation) {
        var capacity = new WordCompressionCapacityAccumulator();
        for (int index = 0; index < line.Count; index++) capacity.Add(line[index]);
        if (pending.Count > 0) {
            for (int index = 0; index < pending.Count; index++) {
                PendingSpaceFragment fragment = pending[index];
                RichSeg source = fragment.Style;
                capacity.Add(leadingSpace: true, source.LeadingIsOrdinarySpace, source.LeadingIsTab,
                    source.LeadingTabAlignment, source.LeadingSpaceIsExpandable, fragment.Advance);
            }
        } else if (pendingAdvance != 0D || pendingCount > 0 || pendingTab) {
            capacity.Add(leadingSpace: true, pendingOrdinarySpace, pendingTab, tabAlignment, pendingExpandable, pendingAdvance);
        }
        capacity.Add(token);
        if (continuation != null) for (int index = 0; index < continuation.Count; index++) capacity.Add(continuation[index]);
        return capacity.Capacity;
    }

    /// <summary>
    /// Sums <see cref="WordCompressionCapacity"/> from <see cref="WordCompressionStart"/> in one forward pass: each tab
    /// restarts the sum, and a final tab that is not left-aligned leaves no allowance.
    /// </summary>
    private struct WordCompressionCapacityAccumulator {
        private double _capacity;
        private bool _blocked;

        internal readonly double Capacity => _blocked ? 0D : _capacity;

        internal void Add(RichSeg segment) => Add(segment.LeadingSpace, segment.LeadingIsOrdinarySpace,
            segment.LeadingIsTab, segment.LeadingTabAlignment, segment.LeadingSpaceIsExpandable, segment.LeadingAdvance);

        internal void Add(bool leadingSpace, bool ordinarySpace, bool tab, PdfTabAlignment alignment,
            bool expandable, double advance) {
            if (tab) {
                _capacity = 0D;
                _blocked = alignment != PdfTabAlignment.Left;
                return;
            }
            if (!_blocked && leadingSpace && ordinarySpace && expandable && advance > 0D) _capacity += advance / 4D;
        }
    }

    /// <summary>
    /// The compression a line may take. Without a fixed allowance each ordinary space gives up a quarter of its width.
    /// A fixed allowance replaces that, but only the spaces absorb it, so it is capped at nine tenths of their width
    /// (3.6 times the quarter allowance): every space keeps a tenth of its width and a word never overlaps the one before it.
    /// </summary>
    private static double EffectiveWordCompression(double spaceCapacity, double fixedCompression) =>
        fixedCompression > 0D && spaceCapacity > 0D ? Math.Min(fixedCompression, spaceCapacity * 3.6D) : spaceCapacity;

    /// <summary>Binds the final kerned natural line to its actual admission frame, including zero-demand native lines.</summary>
    private static void BindWordCompressionPlan(List<RichSeg> line, double availableWidth, double fixedCompression = 0D) {
        double naturalWidth = MeasureRichLineWidth(line);
        var deltas = new double[line.Count];
        double spaceCapacity = naturalWidth > availableWidth ? MeasureWordCompressionCapacity(line) : 0D;
        double lineCapacity = EffectiveWordCompression(spaceCapacity, fixedCompression);
        if (naturalWidth > availableWidth && naturalWidth - lineCapacity <= availableWidth + RichTextWidthTolerance) {
            var resources = new List<OfficeTextSpacingResource>();
            for (int index = WordCompressionStart(line); index < line.Count; index++) {
                double capacity = WordCompressionCapacity(line[index]);
                // A fixed allowance is shared by the line's spaces in proportion to their own allowance.
                if (capacity > 0D && lineCapacity != spaceCapacity) capacity *= lineCapacity / spaceCapacity;
                if (capacity > 0D) resources.Add(new OfficeTextSpacingResource(index, 0, capacity, 0D));
            }
            OfficeTextSpacingAllocation allocation = OfficeTextSpacingAllocator.Allocate(line.Count, resources, availableWidth - naturalWidth);
            for (int index = 0; index < deltas.Length; index++) deltas[index] = allocation.Deltas[index];
        }
        var plan = new WordCompressionPlan(naturalWidth, availableWidth, deltas);
        for (int index = 0; index < line.Count; index++) line[index] = line[index].WithCompressionPlan(plan);
    }

    /// <summary>Resolves an accepted negative plan for paint. A different frame or changed natural line must be rebound by layout.</summary>
    private static bool TryApplyWordCompressionPlan(List<RichSeg> segments, double availableWidth,
        out RichLineJustification result) {
        result = default;
        if (segments.Count == 0 || segments[0].CompressionPlan is not { HasCompression: true } plan ||
            plan.AvailableWidth != availableWidth || plan.LeadingDeltas.Count != segments.Count ||
            plan.NaturalWidth != MeasureRichLineWidth(segments) ||
            segments.Any(segment => !ReferenceEquals(segment.CompressionPlan, plan))) return false;
        var adjusted = new List<RichSeg>(segments.Count);
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            double delta = plan.LeadingDeltas[index];
            adjusted.Add(delta == 0D ? segment : segment.WithJustification(0D, segment.LeadingAdvance + delta, null));
        }
        result = new RichLineJustification(adjusted, 0D, plan.Width);
        return true;
    }
}
