using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;
using OfficeIMO.AsciiDoc;

namespace OfficeIMO.AsciiDoc.Pdf;

/// <summary>Converts native AsciiDoc documents through the loss-aware Markdown projection to first-party PDFs.</summary>
public static class AsciiDocPdfConverterExtensions {
    private const string Source = "AsciiDoc";

    internal static PdfDocumentConversionResult ConvertToPdfWithEvidence(this AsciiDocDocument document, AsciiDocPdfExportOptions? options,
        CancellationToken cancellationToken) =>
        AsciiDocPdfConversionEngine.Convert(document, AsciiDocPdfExportOptions.CreateEffective(options), cancellationToken);

    private static PdfDocumentConversionResult ConvertToPdfWithEvidenceSnapshot(this AsciiDocDocument document, AsciiDocPdfExportOptions effective,
        CancellationToken cancellationToken) =>
        AsciiDocPdfConversionEngine.Convert(document, effective, cancellationToken);

    /// <summary>Converts the AsciiDoc document to a PDF model.</summary>
    public static PdfDocument ToPdf(this AsciiDocDocument document, AsciiDocPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the AsciiDoc document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this AsciiDocDocument document, AsciiDocPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        AsciiDocPdfExportOptions effective = AsciiDocPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the AsciiDoc document, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this AsciiDocDocument document,
        AsciiDocPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        AsciiDocPdfExportOptions effective = AsciiDocPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => document.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the AsciiDoc document as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this AsciiDocDocument document, string path,
        AsciiDocPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        AsciiDocPdfExportOptions effective = AsciiDocPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToPath(converted, Source, path, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes the AsciiDoc document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this AsciiDocDocument document, Stream stream,
        AsciiDocPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        AsciiDocPdfExportOptions effective = AsciiDocPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToStream(converted, Source, stream, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the AsciiDoc document as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this AsciiDocDocument document, string path,
        AsciiDocPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        AsciiDocPdfExportOptions effective = AsciiDocPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => document.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToPathAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the AsciiDoc document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this AsciiDocDocument document, Stream stream,
        AsciiDocPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        AsciiDocPdfExportOptions effective = AsciiDocPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => document.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToStreamAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
