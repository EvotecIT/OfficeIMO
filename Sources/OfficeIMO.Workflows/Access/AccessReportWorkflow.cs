using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Composes explicitly evaluated Access report pages with document output engines.</summary>
public static class AccessReportWorkflow {
    /// <summary>Creates a PDF with one fixed canvas per supplied Access page, in enumeration order.</summary>
    /// <remarks>Supply the regular TrueType face for the report. The caller owns the returned document.
    /// No database, printer, query or event handler is opened during composition.</remarks>
    public static PdfDocument CreatePdf(IEnumerable<AccessReportPage> pages, PdfEmbeddedFontFamily font,
        int? maxPages = null, CancellationToken cancellationToken = default) {
        if (pages == null) throw new ArgumentNullException(nameof(pages));
        if (font == null) throw new ArgumentNullException(nameof(font));
        if (maxPages <= 0) throw new ArgumentOutOfRangeException(nameof(maxPages));
        cancellationToken.ThrowIfCancellationRequested();

        // The PDF drawing renderer uses the document font mapping and kerning policy.
        // Match the nominal advances used by AccessReportPage.CreateDrawing.
        var options = new PdfCreateOptions { TextKerning = false, MaxGeneratedPages = maxPages }
            .RegisterFontFamily(PdfStandardFont.Helvetica, font);
        var face = new OfficeFontInfo(font.FamilyName, 8);
        var zero = OfficeLength.Points(0);
        var document = PdfDocument.Create(options);
        try {
            document.Compose(pdf => {
                int count = 0;
                foreach (var page in pages) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (page == null) throw new ArgumentException("Supply non-null report pages.", nameof(pages));
                    if (count == maxPages) throw new InvalidOperationException("The Access report exceeds the PDF page limit.");
                    var drawing = page.CreateDrawing(face, cancellationToken);
                    var width = OfficeLength.Points(drawing.Width);
                    var height = OfficeLength.Points(drawing.Height);
                    pdf.Page(sheet => sheet.Size(width, height).Margin(zero)
                        .Canvas(canvas => canvas.Drawing(drawing, zero, zero, width, height)));
                    count++;
                }
                cancellationToken.ThrowIfCancellationRequested();
                if (count == 0) throw new ArgumentException("Supply at least one report page.", nameof(pages));
            });
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }
}
