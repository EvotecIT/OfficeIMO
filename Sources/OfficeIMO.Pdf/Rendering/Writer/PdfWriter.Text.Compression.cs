using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>One native-source line's immutable admission result; authored and natural advances remain unchanged.</summary>
    private sealed class WordCompressionPlan {
        internal WordCompressionPlan(double naturalWidth, double availableWidth, double[] deltas, double characterAdjustment) {
            NaturalWidth = naturalWidth;
            AvailableWidth = availableWidth;
            LeadingDeltas = Array.AsReadOnly((double[])deltas.Clone());
            CharacterAdjustment = characterAdjustment;
            WidthBeforeCharacters = naturalWidth + deltas.Sum();
            HasCompression = characterAdjustment < 0D || deltas.Any(delta => delta < 0D);
        }
        internal double NaturalWidth { get; }
        internal double AvailableWidth { get; }
        /// <summary>The line's width once its spaces are compressed.</summary>
        internal double WidthBeforeCharacters { get; }
        /// <summary>What the line's characters, its spaces among them, then give up in equal shares.</summary>
        internal double CharacterAdjustment { get; }
        internal double Width => WidthBeforeCharacters + CharacterAdjustment;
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
    /// A fixed allowance replaces that. It is capped at nine tenths of the spaces' width (3.6 times the quarter allowance),
    /// so a line with few spaces does not squeeze its letters visibly.
    /// </summary>
    private static double EffectiveWordCompression(double spaceCapacity, double fixedCompression) =>
        fixedCompression > 0D && spaceCapacity > 0D ? Math.Min(fixedCompression, spaceCapacity * 3.6D) : spaceCapacity;

    /// <summary>Binds the final kerned natural line to its actual admission frame, including zero-demand native lines.</summary>
    private static void BindWordCompressionPlan(List<RichSeg> line, double availableWidth, PdfCreateOptions? options, double fixedCompression = 0D) {
        double naturalWidth = MeasureRichLineWidth(line), characterAdjustment = 0D;
        var deltas = new double[line.Count];
        double spaceCapacity = naturalWidth > availableWidth ? MeasureWordCompressionCapacity(line) : 0D;
        double lineCapacity = EffectiveWordCompression(spaceCapacity, fixedCompression);
        if (naturalWidth > availableWidth && naturalWidth - lineCapacity <= availableWidth + RichTextWidthTolerance) {
            var resources = new List<OfficeTextSpacingResource>();
            for (int index = WordCompressionStart(line); index < line.Count; index++) {
                double capacity = WordCompressionCapacity(line[index]);
                // Under a fixed allowance the spaces of a fixed-pitch font stay as wide as its letters.
                if (fixedCompression > 0D && capacity > 0D && IsFixedPitchFont(line[index].Font, line[index].NamedFont, options)) capacity = 0D;
                if (capacity > 0D) resources.Add(new OfficeTextSpacingResource(index, 0, capacity, 0D));
            }
            OfficeTextSpacingAllocation allocation = OfficeTextSpacingAllocator.Allocate(line.Count, resources, availableWidth - naturalWidth);
            for (int index = 0; index < deltas.Length; index++) deltas[index] = allocation.Deltas[index];
            // A fixed allowance can exceed what the spaces give up on their own; all characters share the rest.
            if (fixedCompression > 0D) characterAdjustment = Math.Min(0D, availableWidth - naturalWidth - allocation.AppliedAdjustment);
        }
        var plan = new WordCompressionPlan(naturalWidth, availableWidth, deltas, characterAdjustment);
        for (int index = 0; index < line.Count; index++) line[index] = line[index].WithCompressionPlan(plan);
    }

    /// <summary>Resolves an accepted negative plan for paint. A different frame or changed natural line must be rebound by layout.</summary>
    private static bool TryApplyWordCompressionPlan(List<RichSeg> segments, double availableWidth, PdfCreateOptions options,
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
        result = plan.CharacterAdjustment < 0D
            ? PlanRichCharacterDistribution(adjusted, plan.WidthBeforeCharacters, plan.Width, options, useWordJustificationSpacing: false,
                // The text after a final left tab starts at its tab stop, so only that text gives way.
                firstSegment: Math.Max(0, WordCompressionStart(adjusted) - 1))
            : new RichLineJustification(adjusted, 0D, plan.Width);
        return true;
    }
}
