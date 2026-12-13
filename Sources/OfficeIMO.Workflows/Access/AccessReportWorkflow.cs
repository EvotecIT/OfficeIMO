using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Composes explicitly evaluated Access report pages with document output engines.</summary>
public static partial class AccessReportWorkflow {
    /// <summary>Creates a PDF with one fixed canvas per supplied Access page, in enumeration order.</summary>
    /// <remarks>Supply the regular TrueType face for the report. The caller owns the returned document.
    /// Counts up to 64 MiB of embedded PNG data across all image placements.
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
        var zero = OfficeLength.Points(0);
        var document = PdfDocument.Create(options);
        try {
            document.Compose(pdf => {
                foreach (var drawing in CheckedDrawings(pages, font.FamilyName, maxPages, cancellationToken)) {
                    var width = OfficeLength.Points(drawing.Width);
                    var height = OfficeLength.Points(drawing.Height);
                    pdf.Page(sheet => sheet.Size(width, height).Margin(zero)
                        .Canvas(canvas => canvas.Drawing(drawing, zero, zero, width, height)));
                }
            });
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    /// <summary>Returns a self-contained HTML document with one fixed-size inline SVG per report page.</summary>
    /// <remarks>Each image placement counts toward a 64 MiB embedded PNG limit. Text uses the viewer's installed Arial face. Printing requires support for named CSS pages.</remarks>
    public static string ToFixedHtml(IEnumerable<AccessReportPage> pages, int? maxPages = null,
        CancellationToken cancellationToken = default) {
        if (pages == null) throw new ArgumentNullException(nameof(pages));
        if (maxPages <= 0) throw new ArgumentOutOfRangeException(nameof(maxPages));
        cancellationToken.ThrowIfCancellationRequested();

        bool hasImages = false;
        var styles = new StringBuilder("body{margin:0}svg{display:block}section{overflow:hidden}section+section{break-before:page}");
        var body = new StringBuilder();
        int index = 0;
        foreach (var drawing in CheckedDrawings(pages, null, maxPages, cancellationToken)) {
            string name = "access-" + (++index).ToString(CultureInfo.InvariantCulture);
            string width = drawing.Width.ToString(CultureInfo.InvariantCulture) + "pt";
            string height = drawing.Height.ToString(CultureInfo.InvariantCulture) + "pt";
            hasImages |= drawing.Images.Count != 0;
            styles.Append("@page ").Append(name).Append("{margin:0;size:").Append(width).Append(' ').Append(height)
                .Append("}#").Append(name).Append("{page:").Append(name).Append(";width:").Append(width)
                .Append(";height:").Append(height).Append('}');
            body.Append("<section id=\"").Append(name).Append("\">")
                .Append(ToSvg(drawing, index, name + "-", cancellationToken))
                .Append("</section>");
        }
        var html = new StringBuilder("<!doctype html><html><head><meta charset=\"utf-8\">" +
            "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'");
        if (hasImages) html.Append("; img-src data:");
        return html.Append("\"><title>Access report</title><style>").Append(styles.ToString())
            .Append("</style></head><body>").Append(body.ToString()).Append("</body></html>").ToString();
    }

    private static IEnumerable<OfficeDrawing> CheckedDrawings(IEnumerable<AccessReportPage> pages, string? family,
        int? maxPages, CancellationToken cancellationToken) {
        int count = 0;
        int remaining = 64 * 1024 * 1024;
        foreach (var page in pages) {
            cancellationToken.ThrowIfCancellationRequested();
            if (page == null) throw new ArgumentException("Supply non-null report pages.", nameof(pages));
            if (count == maxPages) throw new InvalidOperationException("The Access report exceeds the page limit.");
            count++;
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

    private static string ToSvg(OfficeDrawing drawing, int pageNumber, string prefix, CancellationToken token) {
        ValidateText(drawing, "Page " + pageNumber.ToString(CultureInfo.InvariantCulture), token);
        return OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point, null, prefix, token);
    }

    // Report text sits inside clipped child drawings. Check it before the SVG encoder drops characters XML cannot represent.
    private static void ValidateText(OfficeDrawing drawing, string location, CancellationToken token) {
        foreach (var element in drawing.Elements) {
            token.ThrowIfCancellationRequested();
            if (element is OfficeDrawingGroup group) {
                ValidateText(group.InnerDrawing, location, token);
            } else if (element is OfficeDrawingText text) {
                try {
                    XmlConvert.VerifyXmlChars(text.Text);
                    XmlConvert.VerifyXmlChars(text.Font.FamilyName);
                } catch (XmlException error) {
                    throw new InvalidOperationException(location + " contains text that cannot be represented in HTML.", error);
                }
            }
        }
    }
}
