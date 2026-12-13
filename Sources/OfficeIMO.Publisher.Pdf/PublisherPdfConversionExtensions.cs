using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;
using OfficeIMO.Drawing;

namespace OfficeIMO.Publisher.Pdf;

/// <summary>Page-preserving PDF conversion of recovered Publisher publications. Source recovery losses are carried into the report.</summary>
public static class PublisherPdfConversionExtensions {
    private const string Source = "Publisher";

    /// <summary>Converts a Publisher document to a PDF model.</summary>
    public static PdfDocument ToPdf(this PublisherDocument document, PublisherPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts a Publisher document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this PublisherDocument document, PublisherPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        PublisherPdfExportOptions effective = PublisherPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts a Publisher document, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this PublisherDocument document,
        PublisherPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PublisherPdfExportOptions effective = PublisherPdfExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            var timer = Stopwatch.StartNew();
            PdfDocumentConversionResult converted = Convert(document, effective, cancellationToken);
            PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out OfficeConversionReport report);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<PdfDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this PublisherDocument document, string path,
        PublisherPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        PublisherPdfExportOptions effective = PublisherPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this PublisherDocument document, Stream stream,
        PublisherPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        PublisherPdfExportOptions effective = PublisherPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this PublisherDocument document, string path,
        PublisherPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        PublisherPdfExportOptions effective = PublisherPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this PublisherDocument document, Stream stream,
        PublisherPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        PublisherPdfExportOptions effective = PublisherPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    internal static PdfDocumentConversionResult ConvertToPdfWithEvidence(this PublisherDocument document,
        PublisherPdfExportOptions? options, CancellationToken cancellationToken) =>
        Convert(document, PublisherPdfExportOptions.CreateEffective(options), cancellationToken);

    private static PdfDocumentConversionResult Convert(PublisherDocument document,
        PublisherPdfExportOptions effective, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        var report = new PdfConversionReport();
        PdfCreateOptions operation = effective.CreatePdfSnapshot();
        var drawings = new List<OfficeDrawing>(document.Pages.Count);
        var fonts = new OfficeFontFaceCollection();
        foreach (PublisherPage page in document.Pages) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeDrawing drawing = page.CreateDrawing();
            drawings.Add(drawing);
            fonts.AddRange(drawing.Fonts);
        }
        if (fonts.Faces.Count != 0)
            operation.RenderingProfile(new OfficeRenderingProfile("Publisher", fonts), OfficeRenderingProfileApplyMode.Overlay);
        operation.ReportDiagnosticsTo(report, "OfficeIMO.Publisher.Pdf");
        PdfDocument pdf = PdfDocument.CreateForImportedLayout(operation);
        foreach (OfficeDrawing drawing in drawings) {
            cancellationToken.ThrowIfCancellationRequested();
            OfficeLength width = OfficeLength.Points(drawing.Width);
            OfficeLength height = OfficeLength.Points(drawing.Height);
            pdf.Compose(builder => builder.Page(surface => surface.Size(width, height).Margin(OfficeLength.Zero)
                .Canvas(canvas => canvas.Drawing(drawing, OfficeLength.Zero, OfficeLength.Zero, width, height))));
        }
        return new PdfDocumentConversionResult(pdf, report).WithSourceConversionReport(document.ReadReport);
    }
}
