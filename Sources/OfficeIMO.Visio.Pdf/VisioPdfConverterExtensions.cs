using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.Visio.Pdf;

/// <summary>Converts loaded Visio documents through the Visio-owned neutral projection and PDF engine.</summary>
public static class VisioPdfConverterExtensions {
    private const string Source = "Visio";

    /// <summary>Converts a Visio document to a PDF model.</summary>
    public static PdfDocument ToPdf(this VisioDocument document, VisioPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts a Visio document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this VisioDocument document, VisioPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        VisioPdfExportOptions effective = VisioPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = VisioPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts a Visio document, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this VisioDocument document,
        VisioPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        VisioPdfExportOptions effective = VisioPdfExportOptions.CreateEffective(options);
        return await Task.Run(() => {
            var timer = Stopwatch.StartNew();
            PdfDocumentConversionResult converted = VisioPdfConversionEngine.Convert(document, effective, cancellationToken);
            PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out OfficeConversionReport report);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<PdfDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this VisioDocument document, string path,
        VisioPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        VisioPdfExportOptions effective = VisioPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = VisioPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this VisioDocument document, Stream stream,
        VisioPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        VisioPdfExportOptions effective = VisioPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = VisioPdfConversionEngine.Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this VisioDocument document, string path,
        VisioPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        VisioPdfExportOptions effective = VisioPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => VisioPdfConversionEngine.Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this VisioDocument document, Stream stream,
        VisioPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        VisioPdfExportOptions effective = VisioPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => VisioPdfConversionEngine.Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    internal static PdfDocumentConversionResult ConvertToPdfWithEvidence(this VisioDocument document,
        VisioPdfExportOptions? options, CancellationToken cancellationToken) =>
        VisioPdfConversionEngine.Convert(document, VisioPdfExportOptions.CreateEffective(options), cancellationToken);
}
