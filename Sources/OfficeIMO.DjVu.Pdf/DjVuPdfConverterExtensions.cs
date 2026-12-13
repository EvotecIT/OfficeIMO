using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.DjVu.Pdf;

/// <summary>Scanned-page PDFs with physical source geometry and a searchable stored or explicit OCR text layer.</summary>
public static class DjVuPdfConverterExtensions {
    private const string Source = "DjVu";

    internal static PdfDocumentConversionResult ConvertToPdfWithEvidence(this DjVuDocument document, DjVuPdfExportOptions? options,
        CancellationToken cancellationToken) =>
        DjVuPdfConversionEngine.Convert(document, DjVuPdfExportOptions.CreateEffective(options), cancellationToken);

    internal static Task<PdfDocumentConversionResult> ConvertToPdfWithEvidenceAsync(this DjVuDocument document, DjVuPdfExportOptions? options,
        CancellationToken cancellationToken) =>
        DjVuPdfConversionEngine.ConvertAsync(document, DjVuPdfExportOptions.CreateEffective(options), cancellationToken);

    /// <summary>Converts the DjVu document to a PDF model.</summary>
    public static PdfDocument ToPdf(this DjVuDocument document, DjVuPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the DjVu document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this DjVuDocument document, DjVuPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        DjVuPdfExportOptions effective = DjVuPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = DjVuPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts the DjVu document, returning the model and report together.</summary>
    /// <remarks>The source pipeline runs asynchronously; PDF serialization completes on the continuation.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this DjVuDocument document,
        DjVuPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        DjVuPdfExportOptions effective = DjVuPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await DjVuPdfConversionEngine.ConvertAsync(document, effective, cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the DjVu document as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this DjVuDocument document, string path,
        DjVuPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        DjVuPdfExportOptions effective = DjVuPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = DjVuPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes the DjVu document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this DjVuDocument document, Stream stream,
        DjVuPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        DjVuPdfExportOptions effective = DjVuPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = DjVuPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes the DjVu document as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>The source pipeline runs asynchronously; PDF serialization completes on the continuation. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this DjVuDocument document, string path,
        DjVuPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        DjVuPdfExportOptions effective = DjVuPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await DjVuPdfConversionEngine.ConvertAsync(document, effective, cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the DjVu document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>The source pipeline runs asynchronously; PDF serialization completes on the continuation. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this DjVuDocument document, Stream stream,
        DjVuPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        DjVuPdfExportOptions effective = DjVuPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await DjVuPdfConversionEngine.ConvertAsync(document, effective, cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }
}
