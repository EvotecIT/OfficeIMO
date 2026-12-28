using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>One native-source line's immutable admission result; authored and natural advances remain unchanged.</summary>
    private sealed class WordCompressionPlan {
        internal WordCompressionPlan(double naturalWidth, double availableWidth, double[] deltas, double characterAdjustment,
            double punctuationAdjustment = 0D, double overhang = 0D) {
            NaturalWidth = naturalWidth;
            AvailableWidth = availableWidth;
            LeadingDeltas = Array.AsReadOnly((double[])deltas.Clone());
            CharacterAdjustment = characterAdjustment;
            WidthBeforeCharacters = naturalWidth + deltas.Sum();
            PunctuationAdjustment = punctuationAdjustment;
            Overhang = overhang;
            HasCompression = characterAdjustment < 0D || punctuationAdjustment < 0D || overhang > 0D || deltas.Any(delta => delta < 0D);
        }
        internal double NaturalWidth { get; }
        internal double AvailableWidth { get; }
        /// <summary>The line's width once its spaces are compressed.</summary>
        internal double WidthBeforeCharacters { get; }
        /// <summary>What the line's characters, its spaces among them, then give up in equal shares.</summary>
        internal double CharacterAdjustment { get; }
        /// <summary>What the line's East Asian punctuation marks, and then the space around its Latin text, give up.</summary>
        internal double PunctuationAdjustment { get; }
        /// <summary>How far the mark at the end of the line stands past its edge.</summary>
        internal double Overhang { get; }
        internal double Width => WidthBeforeCharacters + CharacterAdjustment + PunctuationAdjustment - Overhang;
        internal bool HasCompression { get; }
        internal System.Collections.ObjectModel.ReadOnlyCollection<double> LeadingDeltas { get; }
    }

    private static bool IsWordCompressionContent(RichSeg segment) => segment.Text.Length > 0 || segment.InlineElement != null;

    // The spaces before the first word of a line keep their width.
    // A tab anchors its field independently of earlier text. Keep the existing
    // anchored-field contract: only ordinary spaces after a final left tab move.
    private static int WordCompressionStart(IReadOnlyList<RichSeg> candidate) {
        int first = 0;
        while (first < candidate.Count && !IsWordCompressionContent(candidate[first])) first++;
        first = Math.Min(first + 1, candidate.Count);
        for (int index = candidate.Count - 1; index >= 0; index--) {
            if (!candidate[index].LeadingIsTab) continue;
            return candidate[index].LeadingTabAlignment == PdfTabAlignment.Left ? Math.Max(first, index + 1) : candidate.Count;
        }
        return first;
    }

    private static double WordCompressionCapacity(RichSeg segment, PdfCreateOptions? options) =>
        segment.LeadingSpace && segment.LeadingIsOrdinarySpace && !segment.LeadingIsTab &&
        segment.LeadingSpaceIsExpandable && segment.LeadingAdvance > 0D
            ? SpaceCompression(segment, segment.LeadingAdvance, segment.LeadingSpaceCount, options) : 0D;

    /// <summary>
    /// What ordinary spaces can give up: a quarter of their width, or all above the least width of an older layout. A space as
    /// wide as half of an East Asian character keeps its width.
    /// </summary>
    private static double SpaceCompression(RichSeg source, double advance, int count, PdfCreateOptions? options) {
        PdfPunctuationFit punctuation = source.LineBreakRules?.Punctuation ?? PdfPunctuationFit.None;
        if (punctuation.HasFlag(PdfPunctuationFit.WideSpaces)) return 0D;
        if (!punctuation.HasFlag(PdfPunctuationFit.Spaces) || options == null) return advance / 4D;
        double? least = punctuation.HasFlag(PdfPunctuationFit.BalancedSpaces)
            ? EffectiveRichFontSize(source.FontSize, source.Baseline) / 4D : AverageCharacterWidth(source, options) / 2D;
        return Math.Max(0D, advance - Math.Max(1, count) * (least ?? advance));
    }

    /// <summary>Measures the unchanged ordinary-space allowance without consuming candidate source state.</summary>
    private static double MeasureWordCompressionCapacity(IReadOnlyList<RichSeg> candidate, PdfCreateOptions? options) {
        double capacity = 0D;
        for (int index = WordCompressionStart(candidate); index < candidate.Count; index++)
            capacity += WordCompressionCapacity(candidate[index], options);
        return capacity;
    }

    /// <summary>
    /// Measures the ordinary-space allowance of a trial line (the current line, its pending separators, the probe word
    /// and its continuation) without building the trial line or consuming pending source state.
    /// </summary>
    private static double MeasureWordCompressionCandidateCapacity(IReadOnlyList<RichSeg> line,
        IReadOnlyList<PendingSpaceFragment> pending, double pendingAdvance, int pendingCount,
        bool pendingTab, bool pendingExpandable, bool pendingOrdinarySpace, PdfTabAlignment tabAlignment,
        RichSeg token, IReadOnlyList<RichSeg>? continuation, PdfCreateOptions? options) {
        var capacity = new WordCompressionCapacityAccumulator(options);
        for (int index = 0; index < line.Count; index++) capacity.Add(line[index]);
        if (pending.Count > 0) {
            for (int index = 0; index < pending.Count; index++) {
                PendingSpaceFragment fragment = pending[index];
                RichSeg source = fragment.Style;
                capacity.Add(leadingSpace: true, source.LeadingIsOrdinarySpace, source.LeadingIsTab,
                    source.LeadingTabAlignment, source.LeadingSpaceIsExpandable, fragment.Advance, source, fragment.Count);
            }
        } else if (pendingAdvance != 0D || pendingCount > 0 || pendingTab) {
            capacity.Add(leadingSpace: true, pendingOrdinarySpace, pendingTab, tabAlignment, pendingExpandable, pendingAdvance, token, pendingCount);
        }
        capacity.Add(token);
        if (continuation != null) for (int index = 0; index < continuation.Count; index++) capacity.Add(continuation[index]);
        return capacity.Capacity;
    }

    /// <summary>
    /// Sums <see cref="WordCompressionCapacity"/> from <see cref="WordCompressionStart"/> in one forward pass: each tab
    /// restarts the sum, a final tab that is not left-aligned leaves no allowance, and spaces before the first word add none.
    /// </summary>
    private struct WordCompressionCapacityAccumulator(PdfCreateOptions? options) {
        private double _capacity;
        private bool _blocked;
        private bool _hasContent;

        internal readonly double Capacity => _blocked ? 0D : _capacity;

        internal void Add(RichSeg segment) {
            Add(segment.LeadingSpace, segment.LeadingIsOrdinarySpace,
                segment.LeadingIsTab, segment.LeadingTabAlignment, segment.LeadingSpaceIsExpandable, segment.LeadingAdvance, segment, segment.LeadingSpaceCount);
            _hasContent |= IsWordCompressionContent(segment);
        }

        internal void Add(bool leadingSpace, bool ordinarySpace, bool tab, PdfTabAlignment alignment,
            bool expandable, double advance, RichSeg source, int count) {
            if (tab) {
                _capacity = 0D;
                _blocked = alignment != PdfTabAlignment.Left;
                return;
            }
            if (!_blocked && _hasContent && leadingSpace && ordinarySpace && expandable && advance > 0D) _capacity += SpaceCompression(source, advance, count, options);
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
    private static void BindWordCompressionPlan(List<RichSeg> line, double availableWidth, PdfCreateOptions? options, double fixedCompression = 0D, bool compressSpaces = true) {
        double naturalWidth = MeasureRichLineWidth(line), characterAdjustment = 0D, punctuationAdjustment = 0D;
        var deltas = new double[line.Count];
        double spaceCapacity = compressSpaces && naturalWidth > availableWidth ? MeasureWordCompressionCapacity(line, options) : 0D;
        if (naturalWidth > availableWidth + RichTextWidthTolerance && TryPlanPunctuationFit(line, naturalWidth, availableWidth, spaceCapacity, out double overhang, out double compression)) {
            if (overhang > 0D) {
                BindPlan(new WordCompressionPlan(naturalWidth, availableWidth, deltas, 0D, 0D, overhang));
                return;
            }
            // The spaces give up their part first.
            punctuationAdjustment = -compression;
        }
        double lineCapacity = EffectiveWordCompression(spaceCapacity, fixedCompression);
        if (naturalWidth > availableWidth && naturalWidth + punctuationAdjustment - lineCapacity <= availableWidth + RichTextWidthTolerance) {
            var resources = new List<OfficeTextSpacingResource>();
            for (int index = WordCompressionStart(line); index < line.Count; index++) {
                double capacity = WordCompressionCapacity(line[index], options);
                // Under a fixed allowance the spaces of a fixed-pitch font stay as wide as its letters.
                if (fixedCompression > 0D && capacity > 0D && IsFixedPitchFont(line[index].Font, line[index].NamedFont, options)) capacity = 0D;
                if (capacity > 0D) resources.Add(new OfficeTextSpacingResource(index, 0, capacity, 0D));
            }
            OfficeTextSpacingAllocation allocation = OfficeTextSpacingAllocator.Allocate(line.Count, resources, availableWidth - naturalWidth - punctuationAdjustment);
            for (int index = 0; index < deltas.Length; index++) deltas[index] = allocation.Deltas[index];
            // A fixed allowance can exceed what the spaces give up on their own; all characters share the rest.
            if (fixedCompression > 0D) characterAdjustment = Math.Min(0D, availableWidth - naturalWidth - punctuationAdjustment - allocation.AppliedAdjustment);
        }
        BindPlan(new WordCompressionPlan(naturalWidth, availableWidth, deltas, characterAdjustment, punctuationAdjustment));

        void BindPlan(WordCompressionPlan plan) {
            for (int index = 0; index < line.Count; index++) line[index] = line[index].WithCompressionPlan(plan);
        }
    }

    // Without a lambda, which would allocate its closure for every line, planned or not.
    private static bool ShareCompressionPlan(List<RichSeg> segments, WordCompressionPlan plan) {
        for (int index = 0; index < segments.Count; index++) {
            if (!ReferenceEquals(segments[index].CompressionPlan, plan)) return false;
        }
        return true;
    }

    /// <summary>Resolves an accepted negative plan for paint. A different frame or changed natural line must be rebound by layout.</summary>
    private static bool TryApplyWordCompressionPlan(List<RichSeg> segments, double availableWidth, PdfCreateOptions options,
        bool expands, bool hangsWideSpaces, out RichLineJustification result) {
        result = default;
        if (segments.Count == 0 || segments[0].CompressionPlan is not { HasCompression: true } plan ||
            plan.AvailableWidth != availableWidth || plan.LeadingDeltas.Count != segments.Count ||
            plan.NaturalWidth != MeasureRichLineWidth(segments) ||
            !ShareCompressionPlan(segments, plan)) return false;
        int firstSegment = Math.Max(0, WordCompressionStart(segments) - 1);
        if (plan.Overhang > 0D) {
            // The rest of the line fills it up to the edge.
            result = expands && plan.Width < availableWidth
                ? PlanRichCharacterDistribution(segments, plan.Width, availableWidth, options, true, firstSegment, eastAsian: true, hangsWideSpaces)
                : new RichLineJustification(segments, 0D, plan.Width);
            return true;
        }
        var adjusted = new List<RichSeg>(segments.Count);
        for (int index = 0; index < segments.Count; index++) {
            RichSeg segment = segments[index];
            double delta = plan.LeadingDeltas[index];
            adjusted.Add(delta == 0D ? segment : segment.WithJustification(0D, segment.LeadingAdvance + delta, null));
        }
        result = plan.CharacterAdjustment < 0D
            ? PlanRichCharacterDistribution(adjusted, plan.WidthBeforeCharacters, plan.Width, options, useWordJustificationSpacing: false,
                // The text after a final left tab starts at its tab stop, so only that text gives way.
                firstSegment, hangsWideSpaces: hangsWideSpaces)
            : plan.PunctuationAdjustment < 0D
            ? PlanRichCharacterDistribution(adjusted, plan.WidthBeforeCharacters, plan.Width, options, true, firstSegment, eastAsian: true, hangsWideSpaces)
            : new RichLineJustification(adjusted, 0D, plan.Width);
        return true;
    }
}
