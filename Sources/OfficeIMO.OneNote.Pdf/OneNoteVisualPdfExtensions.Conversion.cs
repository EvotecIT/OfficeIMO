using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Pdf;

public static partial class OneNoteVisualPdfExtensions {
    private const string Source = "OneNote";

    internal static PdfDocumentConversionResult ConvertToVisualPdfWithEvidence(this OneNoteSection section, OneNoteVisualPdfExportOptions? options,
        CancellationToken cancellationToken) =>
        RenderVisualPdf(section, OneNoteVisualPdfExportOptions.CreateEffective(options), cancellationToken);

    private static PdfDocumentConversionResult ConvertToVisualPdfWithEvidenceSnapshot(this OneNoteSection section, OneNoteVisualPdfExportOptions effective,
        CancellationToken cancellationToken) =>
        RenderVisualPdf(section, effective, cancellationToken);

    /// <summary>Converts the OneNote section as page images to a PDF model.</summary>
    public static PdfDocument ToVisualPdf(this OneNoteSection section, OneNoteVisualPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => section.ToVisualPdf(options, out report, cancellationToken));

    /// <summary>Converts the OneNote section as page images and returns its completed conversion findings.</summary>
    internal static PdfDocument ToVisualPdf(this OneNoteSection section, OneNoteVisualPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = section.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the OneNote section as page images, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToVisualPdfAsync(this OneNoteSection section,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => section.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the OneNote section as page images as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsVisualPdf(this OneNoteSection section, string path,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = section.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToPath(converted, Source, path, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes the OneNote section as page images as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsVisualPdf(this OneNoteSection section, Stream stream,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = section.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToStream(converted, Source, stream, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the OneNote section as page images as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsVisualPdfAsync(this OneNoteSection section, string path,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => section.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToPathAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the OneNote section as page images as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsVisualPdfAsync(this OneNoteSection section, Stream stream,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => section.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToStreamAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    internal static PdfDocumentConversionResult ConvertToVisualPdfWithEvidence(this OneNoteNotebook notebook, OneNoteVisualPdfExportOptions? options,
        CancellationToken cancellationToken) =>
        RenderVisualPdf(notebook, OneNoteVisualPdfExportOptions.CreateEffective(options), cancellationToken);

    private static PdfDocumentConversionResult ConvertToVisualPdfWithEvidenceSnapshot(this OneNoteNotebook notebook, OneNoteVisualPdfExportOptions effective,
        CancellationToken cancellationToken) =>
        RenderVisualPdf(notebook, effective, cancellationToken);

    /// <summary>Converts the OneNote notebook as page images to a PDF model.</summary>
    public static PdfDocument ToVisualPdf(this OneNoteNotebook notebook, OneNoteVisualPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => notebook.ToVisualPdf(options, out report, cancellationToken));

    /// <summary>Converts the OneNote notebook as page images and returns its completed conversion findings.</summary>
    internal static PdfDocument ToVisualPdf(this OneNoteNotebook notebook, OneNoteVisualPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = notebook.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the OneNote notebook as page images, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToVisualPdfAsync(this OneNoteNotebook notebook,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => notebook.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the OneNote notebook as page images as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsVisualPdf(this OneNoteNotebook notebook, string path,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = notebook.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToPath(converted, Source, path, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes the OneNote notebook as page images as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsVisualPdf(this OneNoteNotebook notebook, Stream stream,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = notebook.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToStream(converted, Source, stream, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the OneNote notebook as page images as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsVisualPdfAsync(this OneNoteNotebook notebook, string path,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => notebook.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToPathAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the OneNote notebook as page images as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsVisualPdfAsync(this OneNoteNotebook notebook, Stream stream,
        OneNoteVisualPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        OneNoteVisualPdfExportOptions effective = OneNoteVisualPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => notebook.ConvertToVisualPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToStreamAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
