using OfficeIMO.Core.Internal;
using System.Diagnostics;
using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Pdf;

public static partial class ReportPdfExtensions {
    /// <summary>Renders the report pages as images, in page order.</summary>
    /// <remarks>
    /// Differences known from the layout, such as links an image cannot hold, go to <see cref="OfficeOutputOptions.OnReport"/>
    /// with the images' own; <see cref="OfficeLossPolicy.Fail"/> stops this method on them.
    /// </remarks>
    public static IReadOnlyList<OfficeImageExportResult> ToImages(this ReportDocument report,
        ReportImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport conversion) => ToImages(report, options, out conversion, cancellationToken));
    }

    /// <summary>Asynchronously renders the report pages as images, in page order, and returns them with the report.</summary>
    /// <remarks>The report is returned rather than passed to <see cref="OfficeOutputOptions.OnReport"/>.</remarks>
    public static Task<OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>> ToImagesAsync(this ReportDocument report,
        ReportImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        return Task.Run(() => {
            IReadOnlyList<OfficeImageExportResult> images = ToImages(report, options, out OfficeConversionReport conversion, cancellationToken);
            return new OfficeConversionResult<IReadOnlyList<OfficeImageExportResult>>(images, conversion);
        }, cancellationToken);
    }

    private static IReadOnlyList<OfficeImageExportResult> ToImages(ReportDocument report, ReportImageExportOptions? options,
        out OfficeConversionReport conversion, CancellationToken cancellationToken) {
        var effective = ReportImageExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        var result = ReportExporter.Evaluate(report, effective, ReportOutputs.Images, "Images", cancellationToken);
        var images = RenderPages(result, effective, (pdf, pdfOptions) => pdf.ToImages(pdfOptions, cancellationToken), out var fitted, cancellationToken);
        conversion = new OfficeConversionReport("Report", effective.Format.ToString().ToUpperInvariant(), null, images.Count, timer.Elapsed,
            ReportExporter.Merge(result, ReportOutputs.Images, fitted.Concat(images.SelectMany(image => image.Diagnostics))));
        return images;
    }

    /// <summary>Saves one image per page in a folder, which is created when missing.</summary>
    /// <returns>The folder, the number of images and every difference from the report's layout.</returns>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static OfficeConversionReport SaveAsImages(this ReportDocument report, string folderPath,
        ReportImageExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentException.ThrowIfNullOrWhiteSpace(folderPath);
        var effective = ReportImageExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        var result = ReportExporter.Evaluate(report, effective, ReportOutputs.Images, "Images", cancellationToken);
        var saved = RenderPages(result, effective, (pdf, pdfOptions) => pdf.SaveAsImages(folderPath, pdfOptions, cancellationToken),
            out var fitted, cancellationToken);
        return new OfficeConversionReport("Report", effective.Format.ToString().ToUpperInvariant(), Path.GetFullPath(folderPath), saved.ItemsWritten,
            timer.Elapsed, ReportExporter.Merge(result, ReportOutputs.Images, fitted.Concat(saved.Diagnostics))).WithOutputFiles(saved.OutputFiles);
    }

    /// <summary>Asynchronously saves one image per page in a folder, which is created when missing.</summary>
    /// <remarks>Images are written one at a time. When the save fails or is canceled, the images already written stay and the exception names them; <see cref="OfficeConversionReport.OutputFiles"/> lists every image of a completed save.</remarks>
    public static Task<OfficeConversionReport> SaveAsImagesAsync(this ReportDocument report, string folderPath,
        ReportImageExportOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => report.SaveAsImages(folderPath, options, cancellationToken), cancellationToken);

    internal static T RenderPages<T>(ReportResult report, ReportImageExportOptions source, Func<PdfDocument, PdfImageExportOptions, T> render,
        out List<OfficeDiagnostic> fitted, CancellationToken token) {
        report.Require(ReportOutputs.Images);
        token.ThrowIfCancellationRequested();
        var options = source.ToPdfOptions();
        var pages = report.Pages;
        if (source.PageSelector is { } selector) {
            // Pages that are not exported stay in place but empty, so the selected ones keep their numbers.
            var selected = new HashSet<int>(selector.ResolveOutputs(pages.Count, source.MaxOutputs));
            pages = pages.Select((page, index) => selected.Contains(index + 1) ? page
                : page with { Items = Array.Empty<PlacedReportItem>() }).ToArray();
        }
        bool useStandardFonts = UsesStandardFonts(report, token);
        if (useStandardFonts && pages.Any(page => page.Items.Any(item => item is PlacedReportText { Value.Length: > 0 }))
            && !TryConfigureStandardSans(options, pages, token)) {
            if (pages.Any(page => !page.UseRdlTextMetrics)) {
                throw new ReportException("REPORT_PAGE_RENDER_FONT", "Report",
                    "Rendering this page requires Arial, Liberation Sans or Arimo with the styles used in the report.");
            }
            // RDL can still render through the document font on a host without a standard face.
            useStandardFonts = false;
        }
        fitted = new List<OfficeDiagnostic>();
        using var pdf = CreateDocument(pages, useStandardFonts, token, fitted, report.WorkLimit);
        if (source.LossPolicy == OfficeLossPolicy.Fail) {
            new OfficeConversionReport("Report", "Images", diagnostics: fitted).ThrowIfLoss();
        }
        return render(pdf, options);
    }

    private static bool TryConfigureStandardSans(PdfImageExportOptions options, IReadOnlyList<ReportPage> pages,
        CancellationToken token) {
        var text = pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Where(item => item.Value.Length > 0).ToArray();
        bool needsBold = text.Any(item => item.Bold && !item.Appearance.Italic);
        bool needsItalic = text.Any(item => !item.Bold && item.Appearance.Italic);
        bool needsBoldItalic = text.Any(item => item.Bold && item.Appearance.Italic);

        // Faces the caller registered for this family win over the installed ones.
        if (options.Fonts.Faces.Any(face => string.Equals(face.FamilyName, "Helvetica", StringComparison.OrdinalIgnoreCase))) return true;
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
