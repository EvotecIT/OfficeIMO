using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed class PdfTextClippingBudget {
    private readonly long _maximumIntersectionWork;
    private int _pathCount;
    private long _intersectionWork;
    private readonly string _limitName;

    /// <summary>Creates a budget with the strict untrusted-input work limit, for callers without read limits.</summary>
    internal PdfTextClippingBudget() : this(PdfPageClipPath.MaximumClippingIntersectionWork, "ClippingIntersectionWork") { }

    internal PdfTextClippingBudget(PdfReadLimits limits)
        : this(limits.MaxClippingIntersectionWorkPerPage, nameof(limits.MaxClippingIntersectionWorkPerPage)) { }

    private PdfTextClippingBudget(long maximumIntersectionWork, string limitName) {
        _maximumIntersectionWork = maximumIntersectionWork;
        _limitName = limitName;
    }

    /// <summary>
    /// Whether the drawing pass clips paint to the outlines of clipping text. Parsers then leave the
    /// approximate text frames out of their clip paths, because a frame can cut into the glyphs.
    /// </summary>
    internal bool ClipsToGlyphOutlines { get; init; }

    internal void ChargePath() {
        PdfPageClipPath.ThrowIfTextClippingPathBudgetExceeded(_pathCount);
        _pathCount++;
    }

    internal PdfPageClipPath ResolveActiveClip(PdfPageClipPath? activeClipPath, PdfPageClipPath clipPath) =>
        PdfPageClipPath.ResolveActiveClip(activeClipPath, clipPath, this);

    internal void ChargeFlattenedPathWork(
        IReadOnlyList<OfficePathCommand> subjectCommands,
        IReadOnlyList<OfficePathCommand> clipCommands) {
        long subjectVertices = PdfPageClipPath.CountFlattenedPathVertices(subjectCommands);
        long clipVertices = PdfPageClipPath.CountFlattenedPathVertices(clipCommands);
        ChargeIntersectionWork(SaturatingAdd(subjectVertices, clipVertices));
    }

    internal void ChargeContourBoundsWork(IReadOnlyList<List<OfficePoint>> contours) {
        ChargeIntersectionWork(CountVertices(contours));
    }

    internal void ChargeContourIntersectionWork(IReadOnlyList<List<OfficePoint>> contours) {
        ChargeIntersectionWork(CountVertices(contours));
    }

    internal void ChargeLinearIntersectionWork(int pathCommandCount) {
        ChargeIntersectionWork(pathCommandCount);
    }

    internal void ChargeLinearIntersectionWork(long work) {
        ChargeIntersectionWork(work);
    }

    private void ChargeIntersectionWork(long addedWork) {
        long nextWork = SaturatingAdd(_intersectionWork, Math.Max(0L, addedWork));
        if (nextWork > _maximumIntersectionWork) {
            throw PdfReadLimit.Exceeded(
                _limitName,
                _maximumIntersectionWork,
                nextWork);
        }
        _intersectionWork = nextWork;
    }

    private static long CountVertices(IReadOnlyList<List<OfficePoint>> contours) {
        long vertices = 0L;
        for (int index = 0; index < contours.Count; index++) {
            vertices = SaturatingAdd(vertices, contours[index].Count);
        }
        return vertices;
    }

    private static long SaturatingAdd(long left, long right) =>
        right > long.MaxValue - left ? long.MaxValue : left + right;

}
