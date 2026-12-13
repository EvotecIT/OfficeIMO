using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.Markdown.Pdf;

public static partial class MarkdownPdfConverterExtensions {
    private const string Source = "Markdown";

    /// <summary>Converts the source document to a PDF model.</summary>
    public static PdfDocument ToPdf(this MarkdownDocument document, MarkdownPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the source document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this MarkdownDocument document, MarkdownPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        MarkdownPdfExportOptions effective = MarkdownPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertSnapshot(document, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the source document, returning the model and report together.</summary>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this MarkdownDocument document,
        MarkdownPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        MarkdownPdfExportOptions effective = MarkdownPdfExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            var timer = Stopwatch.StartNew();
            PdfDocumentConversionResult converted = ConvertSnapshot(document, effective, cancellationToken);
            PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
                timer, cancellationToken, out OfficeConversionReport report);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<PdfDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this MarkdownDocument document, string path,
        MarkdownPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        MarkdownPdfExportOptions effective = MarkdownPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertSnapshot(document, effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToPath(converted, Source, path, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this MarkdownDocument document, Stream stream,
        MarkdownPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        MarkdownPdfExportOptions effective = MarkdownPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertSnapshot(document, effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToStream(converted, Source, stream, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes a PDF file and returns the complete conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this MarkdownDocument document, string path,
        MarkdownPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        MarkdownPdfExportOptions effective = MarkdownPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertSnapshot(document, effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToPathAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes PDF to a caller-owned stream and returns its conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this MarkdownDocument document, Stream stream,
        MarkdownPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        MarkdownPdfExportOptions effective = MarkdownPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertSnapshot(document, effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToStreamAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
