using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Project.Pdf;

/// <summary>Writes Project reports as vector PDF pages.</summary>
public static class ProjectPdfConverterExtensions {
    private const string Source = "Project";

    /// <summary>Creates a PDF with one vector page per report page.</summary>
    public static PdfDocument ToPdf(this ProjectView view, ProjectPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => view.ToPdf(options, out report, cancellationToken));

    /// <summary>Creates a PDF and returns the conversion report.</summary>
    internal static PdfDocument ToPdf(this ProjectView view, ProjectPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        ProjectPdfExportOptions effective = ProjectPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(view, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Creates a PDF and returns it together with the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this ProjectView view,
        ProjectPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        ProjectPdfExportOptions effective = ProjectPdfExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            var timer = Stopwatch.StartNew();
            PdfDocumentConversionResult converted = Convert(view, effective, cancellationToken);
            PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out OfficeConversionReport report);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<PdfDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes the report to a PDF file and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this ProjectView view, string path,
        ProjectPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        ProjectPdfExportOptions effective = ProjectPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(view, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes the PDF to a stream, which stays open, and returns the conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this ProjectView view, Stream stream,
        ProjectPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        ProjectPdfExportOptions effective = ProjectPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(view, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes the report to a PDF file and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this ProjectView view, string path,
        ProjectPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        ProjectPdfExportOptions effective = ProjectPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => Convert(view, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the PDF to a stream, which stays open, and returns the conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this ProjectView view, Stream stream,
        ProjectPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        ProjectPdfExportOptions effective = ProjectPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => Convert(view, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    private static PdfDocumentConversionResult Convert(ProjectView view, ProjectPdfExportOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(view);
        IReadOnlyList<ProjectViewPage> pages = view.WithCulture(options.Culture).Render(options.Typography ?? OfficeRenderingProfile.Managed, cancellationToken);
        var findings = new PdfConversionReport();
        PdfCreateOptions pdfOptions = options.CreateWriterOptions();
        pdfOptions.ReportDiagnosticsTo(findings, "OfficeIMO.Project.Pdf");
        // The built-in fonts cover Western text. Other names need installed fonts, which the PDF then embeds.
        OfficeDrawing[] drawings = pages.Select(page => page.Drawing).ToArray();
        if (options.Typography == null && pdfOptions.ResourcePolicy.AllowSystemFontEmbedding
            && pdfOptions.HasUncoveredDrawingText(drawings, cancellationToken)) {
            pdfOptions.UseDrawingTextFonts(drawings, cancellationToken);
        }
        PdfDocument document = PdfDocument.Create(pdfOptions);
        document.Compose(builder => {
            if (options.Typography != null) builder.Typography(options.Typography);
            foreach (ProjectViewPage page in pages) {
                cancellationToken.ThrowIfCancellationRequested();
                OfficeDrawing drawing = page.Drawing;
                OfficeLength width = OfficeLength.Points(drawing.Width), height = OfficeLength.Points(drawing.Height);
                builder.Page(target => target.Size(width, height).Margin(OfficeLength.Zero)
                    .Canvas(canvas => canvas.Drawing(drawing, OfficeLength.Zero, OfficeLength.Zero, width, height)));
            }
        });
        return new PdfDocumentConversionResult(document, findings).WithSourceConversionReport(view.Report);
    }
}
