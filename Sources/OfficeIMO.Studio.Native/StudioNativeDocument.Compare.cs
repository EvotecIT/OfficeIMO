using OfficeIMO.Pdf;
using OfficeIMO.Studio.Features.Comparison;
using OfficeIMO.Studio.Features.Reader;

namespace OfficeIMO.Studio.Native;

/// <summary>Comparing the document with another open one. Neither changes, and both stay usable meanwhile.</summary>
internal sealed partial class StudioNativeDocument {
    internal async Task<StudioNativeComparison> CompareAsync(StudioNativeDocument other, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(other);
        // One document at a time, so comparing two documents with each other from both sides can't wait forever.
        (PdfDocument document, long revision) = await SnapshotForComparisonAsync(cancellationToken).ConfigureAwait(false);
        (PdfDocument compared, long otherRevision) = await other.SnapshotForComparisonAsync(cancellationToken).ConfigureAwait(false);
        PdfComparisonResult result = await Task.Run(() => PdfDocumentComparison.Compare(document, compared, cancellationToken), cancellationToken)
            .ConfigureAwait(false);
        return new StudioNativeComparison(StudioNativeAbi.Version, revision, otherRevision, result.IsTextComplete,
            result.Differences.Select(static difference => new StudioNativeDifference(Name(difference.Kind), difference.Page, difference.OtherPage,
                Rectangles(difference.Areas), Rectangles(difference.OtherAreas), difference.Text, difference.OtherText)).ToArray());
    }

    private async Task<(PdfDocument Document, long Revision)> SnapshotForComparisonAsync(CancellationToken cancellationToken) {
        await EnterAsync(cancellationToken).ConfigureAwait(false);
        try {
            if (!_workspace.ViewInfo.CanExtractText) throw new NotSupportedException("This document doesn't allow its text to be read.");
            return (_workspace.CreateDocumentSnapshot(cancellationToken), _workspace.Revision);
        } finally { _gate.Release(); }
    }

    private static StudioNativeRectangle[] Rectangles(IReadOnlyList<StudioRectangle> areas) => areas.Select(StudioNativeRectangle.From).ToArray();

    private static string Name(PdfDifferenceKind kind) => char.ToLowerInvariant(kind.ToString()[0]) + kind.ToString()[1..];
}

internal sealed record StudioNativeComparison(int AbiVersion, long Revision, long OtherRevision, bool IsTextComplete,
    IReadOnlyList<StudioNativeDifference> Differences);

internal sealed record StudioNativeDifference(string Kind, int? Page, int? OtherPage, IReadOnlyList<StudioNativeRectangle> Areas,
    IReadOnlyList<StudioNativeRectangle> OtherAreas, string? Text, string? OtherText);
