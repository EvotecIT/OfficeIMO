using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Pdf;

public static partial class ReportPdfExtensions {
    /// <summary>Renders all prepared report pages as separate PNG images in page order.</summary>
    /// <remarks>Standard-metrics reports use an installed metric-compatible Helvetica substitute.</remarks>
    public static IReadOnlyList<OfficeImageExportResult> ToPagePngs(this ReportResult report, double dpi = 96d,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        report.Require(ReportOutputs.Png);
        return RenderPages(report, report.Pages, dpi, "Report", cancellationToken);
    }

    /// <summary>Writes the specified one-based prepared page as a PNG to a caller-owned stream.</summary>
    public static void SavePageAsPng(this ReportResult report, int pageNumber, Stream destination, double dpi = 96d,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.Png);
        if (pageNumber < 1 || pageNumber > report.PageCount) {
            throw new ArgumentOutOfRangeException(nameof(pageNumber), "The page number must identify a prepared page.");
        }
        string location = "Page " + pageNumber.ToString(CultureInfo.InvariantCulture);
        var image = RenderPages(report, new[] { report.Pages[pageNumber - 1] }, dpi, location, cancellationToken).Single();
        cancellationToken.ThrowIfCancellationRequested();
        image.Save(destination);
    }

    /// <summary>Writes the specified one-based prepared page as a PNG and replaces the destination after a successful export.</summary>
    public static void SavePageAsPng(this ReportResult report, int pageNumber, string path, double dpi = 96d,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        report.WriteFile(path, ReportOutputs.Png,
            stream => report.SavePageAsPng(pageNumber, stream, dpi, cancellationToken), cancellationToken);
    }

    internal static IReadOnlyList<OfficeImageExportResult> RenderFixedHtmlPages(ReportResult report, double dpi, CancellationToken token) {
        report.Require(ReportOutputs.FixedHtml);
        return RenderPages(report, report.Pages, dpi, "Report", token);
    }

    private static IReadOnlyList<OfficeImageExportResult> RenderPages(ReportResult report, IReadOnlyList<ReportPage> pages,
        double dpi, string location, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (double.IsNaN(dpi) || double.IsInfinity(dpi) || dpi <= 0) throw new ArgumentOutOfRangeException(nameof(dpi));
        if (pages.Count == 0) return Array.Empty<OfficeImageExportResult>();

        var options = new PdfImageExportOptions {
            Format = OfficeImageExportFormat.Png,
            TargetDpi = dpi,
            Policy = new OfficeImageExportPolicy { FailOnLoss = true },
            RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw,
            MaximumOutputCount = OfficeImageExportOptions.DefaultMaximumOutputCount
        };
        bool useStandardFonts = UsesStandardFonts(report);
        if (useStandardFonts && pages.Any(page => page.Items.Any(item => item is PlacedReportText { Value.Length: > 0 }))) {
            ConfigureStandardSans(options, report.Pages, location, token);
        }
        using var pdf = CreateDocument(pages, Array.Empty<PdfEmbeddedFontFamily>(), useStandardFonts, token);
        try {
            return pdf.ToImages(options, token);
        } catch (OfficeImageExportPolicyException ex) {
            var first = ex.Diagnostics[0];
            throw new ReportException("REPORT_PAGE_RENDER", pages.Count == 1 ? location : first.Source ?? location,
                first.Code + ": " + first.Message, ex);
        }
    }

    private static void ConfigureStandardSans(PdfImageExportOptions options, IReadOnlyList<ReportPage> pages,
        string location, CancellationToken token) {
        var text = pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Where(item => item.Value.Length > 0).ToArray();
        bool needsBold = text.Any(item => item.Bold && !item.Appearance.Italic);
        bool needsItalic = text.Any(item => !item.Bold && item.Appearance.Italic);
        bool needsBoldItalic = text.Any(item => item.Bold && item.Appearance.Italic);

        foreach (string name in new[] { "Arial", "Liberation Sans", "Arimo" }) {
            token.ThrowIfCancellationRequested();
            if (!PdfEmbeddedFontFamily.TryFromSystem(name, out var family) || family is null) continue;
            if ((needsBold && family.BoldSnapshot is null) || (needsItalic && family.ItalicSnapshot is null)
                || (needsBoldItalic && family.BoldItalicSnapshot is null)) continue;

            // Supply the drawing aliases after PDF positioning, so widths and fixed-field clipping stay identical.
            const string pdfFamily = "Helvetica";
            options.Fonts.Add(pdfFamily, family.RegularSnapshot);
            if (family.BoldSnapshot is { } bold) options.Fonts.Add(pdfFamily, bold, OfficeFontStyle.Bold);
            if (family.ItalicSnapshot is { } italic) options.Fonts.Add(pdfFamily, italic, OfficeFontStyle.Italic);
            if (family.BoldItalicSnapshot is { } boldItalic) {
                options.Fonts.Add(pdfFamily, boldItalic, OfficeFontStyle.Bold | OfficeFontStyle.Italic);
            }
            options.StandardFontMapping = (PdfStandardFont.Helvetica, name);
            return;
        }
        throw new ReportException("REPORT_PAGE_RENDER_FONT", location,
            "Rendering this page requires Arial, Liberation Sans or Arimo with the styles used in the report.");
    }
}
