#pragma warning disable RS0026, RS0027 // Existing optional-parameter overload families keep their shape.

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentPages {
    private static PdfPageRange[] CaptureSplitRanges(IEnumerable<PdfPageRange> pageRanges, CancellationToken cancellationToken) {
        Guard.NotNull(pageRanges, nameof(pageRanges));
        var ranges = new List<PdfPageRange>();
        foreach (PdfPageRange range in pageRanges) {
            cancellationToken.ThrowIfCancellationRequested();
            ranges.Add(range);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return ranges.ToArray();
    }
}
