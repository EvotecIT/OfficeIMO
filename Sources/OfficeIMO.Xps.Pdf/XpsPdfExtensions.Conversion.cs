using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.Xps;

public static partial class XpsPdfExtensions {
    private const string Source = "Xps";

    /// <summary>Converts the XPS document to a PDF model.</summary>
    public static PdfDocument ToPdf(this XpsDocument document, XpsPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the XPS document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this XpsDocument document, XpsPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        XpsPdfExportOptions effective = XpsPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out report);
    }

    /// <summary>Converts the XPS document, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this XpsDocument document,
        XpsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        XpsPdfExportOptions effective = XpsPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective, timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the XPS document as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this XpsDocument document, string path,
        XpsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        XpsPdfExportOptions effective = XpsPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, path, effective, timer, cancellationToken);
    }

    /// <summary>Writes the XPS document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this XpsDocument document, Stream stream,
        XpsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        XpsPdfExportOptions effective = XpsPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = Convert(document, effective, cancellationToken);
        return PdfConversionEvidence.SaveReport(converted, Source, stream, effective, timer, cancellationToken);
    }

    /// <summary>Asynchronously writes the XPS document as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this XpsDocument document, string path,
        XpsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        XpsPdfExportOptions effective = XpsPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the XPS document as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this XpsDocument document, Stream stream,
        XpsPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        XpsPdfExportOptions effective = XpsPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => Convert(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        return await PdfConversionEvidence.SaveReportAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
    }
}
