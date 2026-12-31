namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Chooses a source fragment and the repeated table groups that reserve space on its page.
    /// </summary>
    /// <param name="block">The retained source flow.</param>
    /// <param name="start">The source offset already consumed.</param>
    /// <param name="rawAvailable">The remaining destination height before repeat reservations.</param>
    /// <param name="fullPageHeight">The usable body height of an empty page.</param>
    /// <param name="canForceFragment">Allows repeat suppression and forced fragmentation when the caller cannot move to a page with more room.</param>
    /// <param name="consumedBoundaries">Optional cursor retaining distinct authored boundaries at the same offset.</param>
    /// <param name="includeProjectedBoundaries">Includes physical boundaries whose source projection already accounts for page-entry spacing.</param>
    /// <param name="startsPage">Whether the fragment begins at the top of a page, where cloned boxes repeat their edges.</param>
    /// <param name="repeatsEdges">Whether cloned boxes repeat their edges. A page without room for them divides the boxes without.</param>
    /// <returns>Null when no safe progress fits and the caller should start another page.</returns>
    /// <remarks>The returned end covers body source only; the caller consumes the original footer after painting its final repetition.</remarks>
    private PagedBlockFragment? PlanPagedFragment(
        HtmlRenderFlowBlock block,
        double start,
        double rawAvailable,
        double fullPageHeight,
        bool canForceFragment,
        ISet<object>? consumedBoundaries = null,
        bool includeProjectedBoundaries = false,
        bool startsPage = true,
        bool repeatsEdges = true) {
        CheckCancellation();
        ChargeLayoutOperations((long)block.ContinuationGroups.Count + block.TrailingGroups.Count,
            "page fragment repeat-group planning");
        DividedBoxes? boxes = repeatsEdges ? ResolveDividedBoxes(block) : null;
        double pageAvailable = rawAvailable;
        double edgesAbove = boxes != null && startsPage && start > 0.0001D ? boxes.Above(start) : 0D;
        rawAvailable -= edgesAbove;
        Func<double, double>? edgesBelow = boxes == null ? null : boxes.BelowContent;
        HtmlRenderContinuationGroup? continuationGroup = block.ContinuationGroups.FirstOrDefault(group => group.AppliesAt(start));
        bool repeatContinuation = start > 0.0001D && continuationGroup != null && continuationGroup.Visuals.Count > 0 && continuationGroup.Height > 0D;
        double continuationHeight = repeatContinuation ? continuationGroup!.Height : 0D;
        HtmlRenderTrailingGroup? trailingGroup = ResolveTrailingGroup(block, start, Math.Max(0D, rawAvailable - continuationHeight), fullPageHeight, out double fragmentLimit, edgesBelow);
        bool repeatTrailing = trailingGroup != null && trailingGroup.Visuals.Count > 0 && trailingGroup.Height > 0D;
        if (repeatTrailing && trailingGroup!.Tail > 0.0001D) {
            // The end of the surrounding boxes needs room only on the page with the last rows.
            HtmlRenderTrailingGroup repeated = trailingGroup.WithoutTail();
            double end = FindFragmentEnd(block, start, rawAvailable - continuationHeight - repeated.Height, fragmentLimit, fullPageHeight,
                repeated, edgesBelow: edgesBelow);
            if (end > start + 0.0001D && end < repeated.ContentEndsAt - 0.0001D) trailingGroup = repeated;
        }
        double trailingHeight = repeatTrailing ? trailingGroup!.Height : 0D;
        // The height of the last footer already includes the end of the boxes that close after it.
        Func<double, double>? edgesBelowRows = edgesBelow == null || !repeatTrailing || trailingGroup!.Tail <= 0.0001D ? edgesBelow
            : offset => boxes!.BelowContent(offset >= trailingGroup.ContentEndsAt - 0.0001D ? Math.Max(offset, trailingGroup.SourceEndsAt) : offset);
        double available = rawAvailable - continuationHeight - trailingHeight;
        bool suppressedHeader = false;
        bool suppressedFooter = false;
        bool forced = false;
        bool hasForcedBreak = TryGetNextForcedBreak(block.ForcedBreaks, start, out HtmlRenderForcedBreak? forcedBreak,
            out int inspectedBreaks, consumedBoundaries, includeProjectedBoundaries);
        // Charge the entries the cursor examined. Charging every break of a long document on each of its pages
        // counted breaks times pages and stopped legitimate long documents at the operation limit.
        if (consumedBoundaries != null)
            ChargeLayoutOperations(inspectedBreaks, "page fragment authored-boundary cursor");
        // A separate empty source boundary advances the physical page without
        // consuming table rows or repeating their header/footer on a blank page.
        if (includeProjectedBoundaries && hasForcedBreak && forcedBreak!.Offset <= start + 0.0001D)
            return new PagedBlockFragment(null, null, start, rawAvailable, false, false, false, forcedBreak) { EdgesAbove = edgesAbove };
        bool forcedBreakFits = hasForcedBreak
            && forcedBreak!.Offset <= fragmentLimit + 0.0001D
            && forcedBreak.Offset + (boxes?.Below(forcedBreak.Offset) ?? 0D) <= start + available + 0.0001D;
        // Content before an authored break that has no room for cloned edges does not make the page continue past the break.
        if (boxes != null && hasForcedBreak && !forcedBreakFits) fragmentLimit = Math.Min(fragmentLimit, forcedBreak!.Offset);
        double fragmentEnd = forcedBreakFits
            ? forcedBreak!.Offset
            : available > 0.0001D
                ? FindFragmentEnd(block, start, available, fragmentLimit, fullPageHeight, repeatTrailing ? trailingGroup : null, edgesBelow: edgesBelowRows)
                : start;
        if (fragmentEnd <= start + 0.0001D && !forcedBreakFits) {
            if (!canForceFragment) return null;

            bool originalContinuation = repeatContinuation;
            bool originalTrailing = repeatTrailing;
            bool foundFallback = false;
            if (originalContinuation) {
                double candidateAvailable = rawAvailable - trailingHeight;
                double candidateEnd = candidateAvailable > 0.0001D
                    ? FindFragmentEnd(block, start, candidateAvailable, fragmentLimit, fullPageHeight, repeatTrailing ? trailingGroup : null, edgesBelow: edgesBelowRows)
                    : start;
                if (candidateEnd > start + 0.0001D) {
                    repeatContinuation = false;
                    continuationHeight = 0D;
                    available = candidateAvailable;
                    fragmentEnd = candidateEnd;
                    foundFallback = true;
                }
            }

            if (!foundFallback && originalTrailing) {
                double candidateAvailable = rawAvailable - (originalContinuation ? continuationGroup!.Height : 0D);
                double candidateEnd = candidateAvailable > 0.0001D
                    ? FindFragmentEnd(block, start, candidateAvailable, fragmentLimit, fullPageHeight, edgesBelow: edgesBelow)
                    : start;
                if (candidateEnd > start + 0.0001D) {
                    repeatContinuation = originalContinuation;
                    continuationHeight = repeatContinuation ? continuationGroup!.Height : 0D;
                    repeatTrailing = false;
                    trailingHeight = 0D;
                    available = candidateAvailable;
                    fragmentEnd = candidateEnd;
                    foundFallback = true;
                }
            }

            if (!foundFallback && originalContinuation && originalTrailing) {
                double candidateEnd = FindFragmentEnd(block, start, rawAvailable, fragmentLimit, fullPageHeight, edgesBelow: edgesBelow);
                if (candidateEnd > start + 0.0001D) {
                    repeatContinuation = false;
                    continuationHeight = 0D;
                    repeatTrailing = false;
                    trailingHeight = 0D;
                    available = rawAvailable;
                    fragmentEnd = candidateEnd;
                    foundFallback = true;
                }
            }

            if (foundFallback) {
                suppressedHeader = originalContinuation && !repeatContinuation;
                suppressedFooter = originalTrailing && !repeatTrailing;
            } else if (boxes != null && (edgesAbove > 0D || boxes.Clones)) {
                return PlanPagedFragment(block, start, pageAvailable, fullPageHeight, canForceFragment, consumedBoundaries,
                    includeProjectedBoundaries, startsPage, repeatsEdges: false);
            } else {
                repeatContinuation = false;
                continuationHeight = 0D;
                repeatTrailing = false;
                trailingHeight = 0D;
                available = Math.Max(0D, rawAvailable);
                fragmentEnd = Math.Min(fragmentLimit, start + available);
                forced = true;
            }
        }

        forcedBreakFits |= boxes != null && hasForcedBreak && Math.Abs(forcedBreak!.Offset - fragmentEnd) <= 0.0001D;

        // Boxes around a table continue past its last footer, so the original footer stays between their edges.
        if (boxes != null && repeatTrailing && fragmentEnd >= trailingGroup!.ContentEndsAt - 0.0001D
            && !(forcedBreakFits && forcedBreak!.Offset < trailingGroup.SourceEndsAt - 0.0001D)) {
            double following = block.TrailingGroups.Where(group => group.StartsAt > trailingGroup.SourceEndsAt - 0.0001D)
                .Select(group => group.StartsAt).DefaultIfEmpty(block.Height).Min();
            if (hasForcedBreak && forcedBreak!.Offset > trailingGroup.SourceEndsAt - 0.0001D) following = Math.Min(following, forcedBreak.Offset);
            double end = FindFragmentEnd(block, start, available + trailingHeight, following, fullPageHeight, edgesBelow: edgesBelow);
            bool reachesFollowingTable = end < block.Height - 0.0001D && end >= following - 0.0001D
                && !(hasForcedBreak && Math.Abs(forcedBreak!.Offset - end) <= 0.0001D);
            if (end >= trailingGroup.SourceEndsAt - 0.0001D && !reachesFollowingTable) {
                fragmentEnd = end;
                available += trailingHeight;
                repeatTrailing = false;
                forcedBreakFits = hasForcedBreak && Math.Abs(forcedBreak!.Offset - end) <= 0.0001D;
            }
        }

        if (repeatTrailing && fragmentEnd < trailingGroup!.ContentEndsAt - 0.0001D) {
            available += trailingGroup.Tail;
            trailingGroup = trailingGroup.WithoutTail();
        }

        return new PagedBlockFragment(
            repeatContinuation ? continuationGroup : null,
            repeatTrailing ? trailingGroup : null,
            fragmentEnd,
            available,
            suppressedHeader,
            suppressedFooter,
            forced,
            forcedBreakFits ? forcedBreak : null) { EdgesAbove = edgesAbove, RepeatsEdges = boxes != null, StartsPage = startsPage };
    }

    /// <summary>Reports the fallback losses of a fragment after its page plan has been accepted.</summary>
    private void ReportPagedFragmentLoss(HtmlRenderFlowBlock block, PagedBlockFragment fragment) {
        if (fragment.SuppressedHeader) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TableHeaderRepeatSuppressed, "A repeated table header was suppressed because it left no safe body-row break on an empty page.", OfficeDiagnosticSeverity.Warning, block.Source);
        }

        if (fragment.SuppressedFooter) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.TableFooterRepeatSuppressed, "A repeated table footer was suppressed because it left no safe body-row break on an empty page.", OfficeDiagnosticSeverity.Warning, block.Source);
        }

        if (fragment.Forced) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.ForcedFragment, "A layout block had no safe break opportunity within one page and was force-fragmented.", OfficeDiagnosticSeverity.Warning, block.Source);
        }
    }

    private sealed record PagedBlockFragment(
        HtmlRenderContinuationGroup? Header,
        HtmlRenderTrailingGroup? Footer,
        double End,
        double Available,
        bool SuppressedHeader,
        bool SuppressedFooter,
        bool Forced,
        HtmlRenderForcedBreak? AuthoredBreak) {
        /// <summary>Room above the fragment for the repeated edges of cloned boxes.</summary>
        internal double EdgesAbove { get; init; }
        internal bool RepeatsEdges { get; init; }
        internal bool StartsPage { get; init; } = true;
        internal double HeaderHeight => Header?.Height ?? 0D;
        internal double FooterHeight => Footer?.Height ?? 0D;
    }
}
