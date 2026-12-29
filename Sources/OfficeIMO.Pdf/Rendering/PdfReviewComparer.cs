namespace OfficeIMO.Pdf;

/// <summary>Coordinates page alignment, retained visual proof, and supported semantic changes.</summary>
internal static class PdfReviewComparer {
    internal static PdfReviewComparisonReport Compare(
        PdfDocument expectedSource,
        PdfDocument actualSource,
        PdfReviewComparisonOptions? options,
        CancellationToken cancellationToken) {
        Guard.NotNull(expectedSource, nameof(expectedSource));
        Guard.NotNull(actualSource, nameof(actualSource));
        PdfReviewComparisonOptions effective = options ?? new PdfReviewComparisonOptions();
        effective.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        PdfReadDocument expected = expectedSource.GetReadSnapshot(cancellationToken: cancellationToken).Document;
        PdfReadDocument actual = actualSource.GetReadSnapshot(cancellationToken: cancellationToken).Document;
        PdfPageChangeReport alignment = PdfPageChangeAnalyzer.Analyze(expected, actual, effective.PageAlignment,
            effective.Visual.IgnoredRegions.ToArray(), cancellationToken);
        PdfPageChange[] pairs = alignment.Changes.Where(static change => change.ExpectedPageNumber.HasValue && change.ActualPageNumber.HasValue).ToArray();
        if (pairs.Length > effective.MaxAlignedPagePairs) {
            throw PdfReadLimit.Exceeded(nameof(effective.MaxAlignedPagePairs), effective.MaxAlignedPagePairs, pairs.Length);
        }
        int changedPairCount = pairs.Count(static pair => pair.Kind == PdfPageChangeKind.ModifiedCandidate);
        int maximumVisualPairs = Math.Min(effective.MaxChangedPagePairs, effective.Visual.MaxPages);
        if (changedPairCount > maximumVisualPairs) throw effective.Visual.MaxPages < effective.MaxChangedPagePairs
            ? PdfReadLimit.ExceededOption(nameof(PdfVisualComparisonOptions), nameof(effective.Visual.MaxPages), maximumVisualPairs, changedPairCount)
            : PdfReadLimit.Exceeded(nameof(effective.MaxChangedPagePairs), maximumVisualPairs, changedPairCount);
        if (pairs.Length == 0) return new PdfReviewComparisonReport(alignment, Array.Empty<PdfReviewPageComparison>());

        IReadOnlyDictionary<int, IReadOnlyList<PdfLogicalFormWidget>> expectedWidgets =
            PdfDocumentReadResult.IndexFormWidgetsByPageNumber(expected.FormFields);
        IReadOnlyDictionary<int, IReadOnlyList<PdfLogicalFormWidget>> actualWidgets =
            PdfDocumentReadResult.IndexFormWidgetsByPageNumber(actual.FormFields);
        long totalPixels = 0;
        long totalOutputBytes = 0;
        var pages = new List<PdfReviewPageComparison>(pairs.Length);
        foreach (PdfPageChange pair in pairs) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfReviewPageComparison page = ComparePair(expected, actual, pair, expectedWidgets, actualWidgets, effective, ref totalPixels, cancellationToken);
            if (!page.IsMatch) {
                if (page.Visual is { } visual) {
                    totalOutputBytes = checked(totalOutputBytes + visual.OutputByteLength);
                    if (totalOutputBytes > effective.Visual.MaxTotalOutputBytes) {
                        throw PdfReadLimit.RenderOutputExceeded(nameof(effective.Visual.MaxTotalOutputBytes), effective.Visual.MaxTotalOutputBytes, totalOutputBytes);
                    }
                }
                if (pair.Kind != PdfPageChangeKind.ModifiedCandidate && ++changedPairCount > effective.MaxChangedPagePairs) {
                    throw PdfReadLimit.Exceeded(nameof(effective.MaxChangedPagePairs), effective.MaxChangedPagePairs, changedPairCount);
                }
                pages.Add(page);
            }
        }
        return new PdfReviewComparisonReport(alignment, pages);
    }

    /// <summary>Reviews two pages the caller matched, such as pages the alignment left unpaired beside an insertion.</summary>
    internal static PdfReviewPageComparison ComparePages(PdfDocument expectedSource, int expectedNumber, PdfDocument actualSource, int actualNumber,
        PdfReviewComparisonOptions options, CancellationToken cancellationToken) {
        options.Validate();
        PdfReadDocument expected = expectedSource.GetReadSnapshot(cancellationToken: cancellationToken).Document;
        PdfReadDocument actual = actualSource.GetReadSnapshot(cancellationToken: cancellationToken).Document;
        long totalPixels = 0;
        return ComparePair(expected, actual, new PdfPageChange(PdfPageChangeKind.ModifiedCandidate, expectedNumber, actualNumber),
            PdfDocumentReadResult.IndexFormWidgetsByPageNumber(expected.FormFields), PdfDocumentReadResult.IndexFormWidgetsByPageNumber(actual.FormFields),
            options, ref totalPixels, cancellationToken);
    }

    private static PdfReviewPageComparison ComparePair(PdfReadDocument expected, PdfReadDocument actual, PdfPageChange pair,
        IReadOnlyDictionary<int, IReadOnlyList<PdfLogicalFormWidget>> expectedWidgets,
        IReadOnlyDictionary<int, IReadOnlyList<PdfLogicalFormWidget>> actualWidgets,
        PdfReviewComparisonOptions options, ref long totalPixels, CancellationToken cancellationToken) {
        int expectedNumber = pair.ExpectedPageNumber!.Value;
        int actualNumber = pair.ActualPageNumber!.Value;
        PdfVisualPageComparison? visual = pair.Kind == PdfPageChangeKind.ModifiedCandidate
            ? PdfVisualComparer.ComparePages(expected, expectedNumber, actual, actualNumber, options.Visual, ref totalPixels, cancellationToken)
            : null;
        // Reconstruct one aligned pair at a time. A shared image resource can otherwise
        // become a separate retained payload for every selected page on both sides.
        PdfLogicalPage expectedPage = PdfDocumentReadEngine.ReadLogicalPage(expected, expectedNumber,
            expectedWidgets, cancellationToken);
        PdfLogicalPage actualPage = PdfDocumentReadEngine.ReadLogicalPage(actual, actualNumber,
            actualWidgets, cancellationToken);
        IReadOnlyList<PdfReviewChange> changes = PdfReviewSemanticComparer.Compare(
            expectedPage, actualPage, expected.Pages[expectedNumber - 1], actual.Pages[actualNumber - 1],
            visual, pair.UsesIgnoredRegions, options, cancellationToken);
        return new PdfReviewPageComparison(pair, visual, changes);
    }
}
