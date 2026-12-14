#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Access;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public static partial class AccessReportExtensions {
    /// <summary>Converts report pages to a PDF document with the same page sizes. The caller disposes it.</summary>
    public static PdfDocument ToPdf(this IEnumerable<AccessReportPage> pages, AccessPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => pages.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts report pages to a PDF document and returns the conversion report.</summary>
    internal static PdfDocument ToPdf(this IEnumerable<AccessReportPage> pages, AccessPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        var settings = Effective(options);
        return PdfConversionEvidence.CompleteModel(ComposePdf(pages, settings, cancellationToken), "Access", settings,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts report pages to PDF on the thread pool.</summary>
    public static Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this IEnumerable<AccessReportPage> pages,
        AccessPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = options?.Clone();
        return Task.Run(() => new OfficeConversionResult<PdfDocument>(
            pages.ToPdf(options, out var report, cancellationToken), report), cancellationToken);
    }

    /// <summary>Saves report pages as a PDF file.</summary>
    public static OfficeConversionReport SaveAsPdf(this IEnumerable<AccessReportPage> pages, string path,
        AccessPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        var timer = Stopwatch.StartNew();
        var settings = Effective(options);
        return PdfConversionEvidence.SaveReport(ComposePdf(pages, settings, cancellationToken), "Access", path,
            settings, timer, cancellationToken);
    }

    /// <summary>Saves report pages as PDF to a stream, which stays open.</summary>
    public static OfficeConversionReport SaveAsPdf(this IEnumerable<AccessReportPage> pages, Stream stream,
        AccessPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        var timer = Stopwatch.StartNew();
        var settings = Effective(options);
        return PdfConversionEvidence.SaveReport(ComposePdf(pages, settings, cancellationToken), "Access", stream,
            settings, timer, cancellationToken);
    }

    /// <summary>Asynchronously saves report pages as a PDF file.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this IEnumerable<AccessReportPage> pages, string path,
        AccessPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        var timer = Stopwatch.StartNew();
        var settings = Effective(options);
        var converted = await Task.Run(() => ComposePdf(pages, settings, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, "Access", path, settings, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously saves report pages as PDF to a stream, which stays open.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this IEnumerable<AccessReportPage> pages, Stream stream,
        AccessPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        var timer = Stopwatch.StartNew();
        var settings = Effective(options);
        var converted = await Task.Run(() => ComposePdf(pages, settings, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, "Access", stream, settings, timer, cancellationToken).ConfigureAwait(false);
    }

    private static AccessPdfExportOptions Effective(AccessPdfExportOptions? options) {
        var settings = options?.Clone() ?? new AccessPdfExportOptions();
        settings.Validate();
        return settings;
    }

    private static PdfDocumentConversionResult ComposePdf(IEnumerable<AccessReportPage> pages, AccessPdfExportOptions settings,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(pages);
        var font = settings.Font ?? InstalledFont(null);
        // The PDF drawing renderer uses the document font mapping and kerning policy.
        // Match the nominal advances used by AccessReportPage.CreateDrawing.
        var create = new PdfCreateOptions {
            TextKerning = false, MaxGeneratedPages = settings.MaxPages, MaxGeneratedOutputBytes = settings.MaxOutputBytes
        }.RegisterFontFamily(PdfStandardFont.Helvetica, font);
        // As in every export to PDF, a character the font lacks becomes a visible mark and a finding.
        create.SubstituteUncoveredText = true;
        var report = new PdfConversionReport();
        create.ReportDiagnosticsTo(report, "Access");
        var zero = OfficeLength.Zero;
        var document = PdfDocument.Create(create);
        try {
            document.Compose(pdf => {
                foreach (var drawing in Drawings(pages, font.FamilyName, settings.MaxPages, cancellationToken)) {
                    var width = OfficeLength.Points(drawing.Width);
                    var height = OfficeLength.Points(drawing.Height);
                    pdf.Page(sheet => sheet.Size(width, height).Margin(zero)
                        .Canvas(canvas => canvas.Drawing(drawing, zero, zero, width, height)));
                }
            });
            return new PdfDocumentConversionResult(document, report);
        } catch {
            document.Dispose();
            throw;
        }
    }
}
