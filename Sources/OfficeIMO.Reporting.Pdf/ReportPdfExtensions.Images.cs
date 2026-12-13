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
    public static OfficeConversionReport SavePageAsPng(this ReportResult report, int pageNumber, Stream destination, double dpi = 96d,
        CancellationToken cancellationToken = default) =>
        WritePagePng(report, pageNumber, destination, dpi, null, cancellationToken);

    private static OfficeConversionReport WritePagePng(ReportResult report, int pageNumber, Stream destination, double dpi, string? path,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.Png);
        if (pageNumber < 1 || pageNumber > report.PageCount) {
            throw new ArgumentOutOfRangeException(nameof(pageNumber), "The page number must identify a prepared page.");
        }
        string location = "Page " + pageNumber.ToString(CultureInfo.InvariantCulture);
        var image = RenderPages(report, new[] { report.Pages[pageNumber - 1] }, dpi, location, cancellationToken).Single();
        cancellationToken.ThrowIfCancellationRequested();
        var timer = System.Diagnostics.Stopwatch.StartNew();
        image.Save(destination);
        return new OfficeConversionReport("Prepared report", "PNG", path, 1, timer.Elapsed);
    }

    /// <summary>Writes the specified one-based prepared page as a PNG and replaces the destination after a successful export.</summary>
    public static OfficeConversionReport SavePageAsPng(this ReportResult report, int pageNumber, string path, double dpi = 96d,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        OfficeConversionReport? conversion = null;
        report.WriteFile(destination, ReportOutputs.Png,
            stream => conversion = WritePagePng(report, pageNumber, stream, dpi, destination, cancellationToken), cancellationToken);
        return conversion!;
    }

    private static IReadOnlyList<OfficeImageExportResult> RenderPages(ReportResult report, IReadOnlyList<ReportPage> pages,
        double dpi, string location, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (double.IsNaN(dpi) || double.IsInfinity(dpi) || dpi <= 0) throw new ArgumentOutOfRangeException(nameof(dpi));
        if (pages.Count == 0) return Array.Empty<OfficeImageExportResult>();

        var options = new PdfImageExportOptions {
            Format = OfficeImageExportFormat.Png,
            Scale = dpi / 96d,
            LossPolicy = OfficeLossPolicy.Fail,
            RasterOverflowBehavior = OfficeRasterOverflowBehavior.Throw,
            MaxOutputs = OfficeImageExportOptions.DefaultMaxOutputs
        };
        bool useStandardFonts = UsesStandardFonts(report, token);
        if (useStandardFonts && pages.Any(page => page.Items.Any(item => item is PlacedReportText { Value.Length: > 0 }))
            && !TryConfigureStandardSans(options, pages, token)) {
            if (pages.Any(page => !page.UseRdlTextMetrics)) {
                throw new ReportException("REPORT_PAGE_RENDER_FONT", location,
                    "Rendering this page requires Arial, Liberation Sans or Arimo with the styles used in the report.");
            }
            // RDL can still render through the document font on a host without a standard face.
            useStandardFonts = false;
        }
        try {
            if (report.FixedFont is { } font) {
                if (pages.Count > options.MaxOutputs)
                    throw new ReportException("REPORT_PAGE_RENDER", location, "The report exceeds the image output limit.");
                options.Fonts.Add(font.FamilyName, font.Data);
                var images = new OfficeImageExportResult[pages.Count];
                for (int i = 0; i < pages.Count; i++) {
                    token.ThrowIfCancellationRequested();
                    images[i] = pages[i].FixedDrawing!.ToImage(options, token);
                }
                return images;
            }
            using var pdf = CreateDocument(pages, useStandardFonts, token);
            return pdf.ToImages(options, token);
        } catch (OfficeImageExportPolicyException ex) {
            var first = ex.Diagnostics[0];
            throw new ReportException("REPORT_PAGE_RENDER", pages.Count == 1 ? location : first.Source ?? location,
                first.Code + ": " + first.Message, ex);
        } catch (OfficeConversionException ex) when (ex.Report?.Diagnostics.FirstOrDefault(diagnostic =>
                     diagnostic.LossKind != OfficeConversionLossKind.None) is { } first) {
            throw new ReportException("REPORT_PAGE_RENDER", pages.Count == 1 ? location : first.Location ?? location,
                first.Code + ": " + first.Message, ex);
        }
    }

    private static bool TryConfigureStandardSans(PdfImageExportOptions options, IReadOnlyList<ReportPage> pages,
        CancellationToken token) {
        var text = pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Where(item => item.Value.Length > 0).ToArray();
        bool needsBold = text.Any(item => item.Bold && !item.Appearance.Italic);
        bool needsItalic = text.Any(item => !item.Bold && item.Appearance.Italic);
        bool needsBoldItalic = text.Any(item => item.Bold && item.Appearance.Italic);

        foreach (string name in new[] { "Arial", "Liberation Sans", "Arimo" }) {
            token.ThrowIfCancellationRequested();
            if (!PdfEmbeddedFontFamily.TryFromSystem(name, out var family) || family is null) continue;
            if ((needsBold && family.Bold is null) || (needsItalic && family.Italic is null)
                || (needsBoldItalic && family.BoldItalic is null)) continue;

            // Draw with the substitute faces after PDF positioning, so widths and fixed-field clipping stay identical.
            options.UseStandardFontFaces(PdfStandardFont.Helvetica, family);
            return true;
        }
        return false;
    }
}
