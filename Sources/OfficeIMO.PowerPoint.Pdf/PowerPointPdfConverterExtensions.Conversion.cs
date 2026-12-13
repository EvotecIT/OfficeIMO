using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    /// <summary>Converts the source document to a PDF model.</summary>
    public static PdfDocument ToPdf(this PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => presentation.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the source document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        PowerPointPdfExportOptions effective = PowerPointPdfExportOptions.CreateEffective(options);
        PdfDocumentConversionResult converted = ConvertEffective(presentation, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, "PowerPoint", effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the source document, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this PptCore.PowerPointDocument presentation,
        PowerPointPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new PowerPointPdfExportOptions()).Clone();
        return await Task.Run(() => {
            PdfDocument value = presentation.ToPdf(options, out OfficeConversionReport report, cancellationToken);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<PdfDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this PptCore.PowerPointDocument presentation, string path,
        PowerPointPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        PowerPointPdfExportOptions effective = PowerPointPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertEffective(presentation, effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToPath(converted, "PowerPoint", path, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport("PowerPoint", saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this PptCore.PowerPointDocument presentation, Stream stream,
        PowerPointPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        PowerPointPdfExportOptions effective = PowerPointPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertEffective(presentation, effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToStream(converted, "PowerPoint", stream, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport("PowerPoint", saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this PptCore.PowerPointDocument presentation, string path,
        PowerPointPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        PowerPointPdfExportOptions effective = PowerPointPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => ConvertEffective(presentation, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToPathAsync(converted, "PowerPoint", path, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport("PowerPoint", saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes PDF to a caller-owned stream and returns its conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this PptCore.PowerPointDocument presentation, Stream stream,
        PowerPointPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        PowerPointPdfExportOptions effective = PowerPointPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => ConvertEffective(presentation, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToStreamAsync(converted, "PowerPoint", stream, effective,
            timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport("PowerPoint", saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
