using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting;

namespace OfficeIMO.Workflows;

public static partial class AccessReportWorkflow {
    /// <summary>Snapshots evaluated Access pages once for Reporting PDF, PNG and fixed HTML exports.</summary>
    /// <remarks>Pass the regular TrueType face for the report. HTML uses the installed family.
    /// The result retains up to 100,000 controls and four million characters in string values across all pages.
    /// No database, query, record source or event is opened during export.</remarks>
    public static ReportResult Prepare(IEnumerable<AccessReportPage> pages, PdfEmbeddedFontFamily font,
        int maxPages = 1_000, CancellationToken cancellationToken = default) {
        if (pages == null) throw new ArgumentNullException(nameof(pages));
        if (font == null) throw new ArgumentNullException(nameof(font));
        if (maxPages <= 0) throw new ArgumentOutOfRangeException(nameof(maxPages));
        cancellationToken.ThrowIfCancellationRequested();
        var face = new OfficeFontFaceCollection().Add(font.FamilyName, font.Regular).Faces.Single();
        return ReportResult.FromFixedPages(Drawings(), face, cancellationToken);

        IEnumerable<OfficeDrawing> Drawings() {
            int controls = 100_000, characters = 4_000_000;
            foreach (var page in CheckedPages(pages, maxPages, cancellationToken)) {
                foreach (var section in page.Sections) {
                    cancellationToken.ThrowIfCancellationRequested();
                    controls -= section.Content.Layout.Children.Count;
                    if (controls < 0) throw new InvalidOperationException("The prepared report exceeds 100,000 controls.");
                    foreach (var value in section.Content.Values.Values) {
                        if (value is string text) characters -= text.Length;
                        if (characters < 0) throw new InvalidOperationException("The prepared report exceeds four million text characters.");
                    }
                }
                yield return page.CreateDrawing(page.DefaultFont.WithFamilyName(font.FamilyName), cancellationToken);
            }
        }
    }
}
