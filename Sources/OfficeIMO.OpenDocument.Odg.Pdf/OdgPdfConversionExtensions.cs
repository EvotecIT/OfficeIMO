using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.OpenDocument.Odg.Pdf;

/// <summary>Converts loaded Draw documents through the Draw-owned Drawing projection and PDF engine.</summary>
public static class OdgPdfConversionExtensions {
    private const string Source = "Odg";

    internal static PdfDocumentConversionResult ConvertToPdfWithEvidence(this OdgDocument document, OdgPdfExportOptions? options,
        CancellationToken cancellationToken) =>
        OdgPdfConversionEngine.Convert(document, OdgPdfExportOptions.CreateEffective(options), cancellationToken);

    /// <summary>Converts the Draw document to a PDF model.</summary>
    public static PdfDocument ToPdf(this OdgDocument document, OdgPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the Draw document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this OdgDocument document, OdgPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdgPdfExportOptions effective = OdgPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = OdgPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts the Draw document, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this OdgDocument document,
        OdgPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OdgPdfExportOptions effective = OdgPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => OdgPdfConversionEngine.Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the Draw document as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdgDocument document, string path,
        OdgPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        OdgPdfExportOptions effective = OdgPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = OdgPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes the Draw document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OdgDocument document, Stream stream,
        OdgPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        OdgPdfExportOptions effective = OdgPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = OdgPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes the Draw document as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdgDocument document, string path,
        OdgPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        OdgPdfExportOptions effective = OdgPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => OdgPdfConversionEngine.Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the Draw document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OdgDocument document, Stream stream,
        OdgPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        OdgPdfExportOptions effective = OdgPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => OdgPdfConversionEngine.Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }
}
