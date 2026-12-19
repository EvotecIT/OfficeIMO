using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Saves evaluated Access report pages as PDF, HTML and images.</summary>
/// <remarks>The pages come from <see cref="AccessReportPlan"/>. Exporting them opens no database, query, printer or event.
/// Every format accepts up to 100,000 controls and four million text characters across the supplied pages.
/// PDF and HTML accept up to 64 MiB of embedded PNG data, counting each placement.</remarks>
public static partial class AccessReportExtensions {
    private const int MaxImageBytes = 64 * 1024 * 1024;
    private const int MaxControls = 100_000;
    private const int MaxCharacters = 4_000_000;
    private static readonly string[] ReportFonts = { "Arial", "Liberation Sans", "Arimo" };

    internal static void ValidateOutput(OfficeOutputOptions options, string format, int? maxPages) {
        if (options.Culture != null)
            throw new ArgumentException("Report values are formatted when the pages are created. Set the culture in AccessPreviewOptions.", nameof(options.Culture));
        if (options.Progress != null)
            throw new ArgumentException(format + " reports no progress, so Progress must stay null.", nameof(options.Progress));
        if (maxPages <= 0) throw new ArgumentOutOfRangeException("MaxPages", "The page limit must be positive.");
    }

    // The report text uses Arial metrics. Liberation Sans and Arimo have the same widths.
    private static PdfEmbeddedFontFamily InstalledFont(string? family) {
        foreach (string name in family == null ? ReportFonts : new[] { family })
            if (PdfEmbeddedFontFamily.TryFromSystem(name, out var font)) return font!;
        throw new InvalidOperationException(family == null
            ? "Arial, Liberation Sans and Arimo are not installed. Set the report font in the export options."
            : $"The font '{family}' is neither registered in the export options nor installed.");
    }

    private static IEnumerable<OfficeDrawing> Drawings(IEnumerable<AccessReportPage> pages, string? family,
        int? maxPages, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(pages);
        cancellationToken.ThrowIfCancellationRequested();
        int count = 0;
        int remaining = MaxImageBytes;
        var content = new ContentLimit();
        foreach (var page in pages) {
            cancellationToken.ThrowIfCancellationRequested();
            if (page == null) throw new ArgumentException("Supply non-null report pages.", nameof(pages));
            if (count == maxPages) throw new OfficeLimitExceededException("workflow", "MaxPages", maxPages, message: $"The Access report has more than {maxPages} pages. Raise MaxPages to export it.");
            count++;
            content.Add(page, cancellationToken);
            var drawing = page.CreateDrawing(family == null ? null : page.DefaultFont.WithFamilyName(family), cancellationToken);
            foreach (var image in drawing.Images) {
                remaining -= image.EncodedBytes.Length;
                if (remaining < 0) throw new InvalidOperationException("The Access report exceeds 64 MiB of embedded PNG data.");
            }
            yield return drawing;
            cancellationToken.ThrowIfCancellationRequested();
        }
        cancellationToken.ThrowIfCancellationRequested();
        if (count == 0) throw new ArgumentException("Supply at least one report page.", nameof(pages));
    }

    // Counts the content of every page before it is drawn, so a small database cannot produce unbounded output.
    private sealed class ContentLimit {
        private int _controls = MaxControls;
        private int _characters = MaxCharacters;

        internal void Add(AccessReportPage page, CancellationToken cancellationToken) {
            foreach (var section in page.Sections) {
                cancellationToken.ThrowIfCancellationRequested();
                _controls -= section.Content.Layout.Children.Count;
                if (_controls < 0) throw new InvalidOperationException("The Access report exceeds 100,000 controls.");
                foreach (object? value in section.Content.Values.Values) {
                    if (value is string text) _characters -= text.Length;
                    if (_characters < 0) throw new InvalidOperationException("The Access report exceeds four million text characters.");
                }
            }
        }
    }
}
