using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.Jupyter.Pdf;

/// <summary>Converts offline Jupyter notebooks to semantic PDF documents.</summary>
public static class JupyterPdfConverterExtensions {
    private const string Source = "Jupyter";

    internal static PdfDocumentConversionResult ConvertToPdfWithEvidence(this JupyterDocument notebook, JupyterPdfExportOptions? options,
        CancellationToken cancellationToken) =>
        JupyterPdfConversionEngine.Convert(notebook, JupyterPdfExportOptions.CreateEffective(options), cancellationToken);

    private static PdfDocumentConversionResult ConvertToPdfWithEvidenceSnapshot(this JupyterDocument notebook, JupyterPdfExportOptions effective,
        CancellationToken cancellationToken) =>
        JupyterPdfConversionEngine.Convert(notebook, effective, cancellationToken);

    /// <summary>Converts the Jupyter notebook to a PDF model.</summary>
    public static PdfDocument ToPdf(this JupyterDocument notebook, JupyterPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => notebook.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the Jupyter notebook and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this JupyterDocument notebook, JupyterPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        JupyterPdfExportOptions effective = JupyterPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = notebook.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the Jupyter notebook, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this JupyterDocument notebook,
        JupyterPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        JupyterPdfExportOptions effective = JupyterPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => notebook.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the Jupyter notebook as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this JupyterDocument notebook, string path,
        JupyterPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        JupyterPdfExportOptions effective = JupyterPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = notebook.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToPath(converted, Source, path, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes the Jupyter notebook as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this JupyterDocument notebook, Stream stream,
        JupyterPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        JupyterPdfExportOptions effective = JupyterPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = notebook.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToStream(converted, Source, stream, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the Jupyter notebook as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this JupyterDocument notebook, string path,
        JupyterPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        JupyterPdfExportOptions effective = JupyterPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => notebook.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToPathAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the Jupyter notebook as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this JupyterDocument notebook, Stream stream,
        JupyterPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        JupyterPdfExportOptions effective = JupyterPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => notebook.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToStreamAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
