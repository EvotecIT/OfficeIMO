using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Pdf;

/// <summary>Converts offline OneNote sections to PDF documents, as a reading-order document or as drawn pages.</summary>
public static class OneNoteSectionPdfConverterExtensions {
    private const string Source = "OneNote";

    internal static PdfDocumentConversionResult ConvertToPdfWithEvidence(this OneNoteSection section, OneNotePdfExportOptions? options,
        CancellationToken cancellationToken) =>
        OneNotePdfConversionEngine.Convert(section, OneNotePdfExportOptions.CreateEffective(options), cancellationToken);

    private static PdfDocumentConversionResult ConvertToPdfWithEvidenceSnapshot(this OneNoteSection section, OneNotePdfExportOptions effective,
        CancellationToken cancellationToken) =>
        OneNotePdfConversionEngine.Convert(section, effective, cancellationToken);

    /// <summary>Converts the OneNote section to a PDF model.</summary>
    public static PdfDocument ToPdf(this OneNoteSection section, OneNotePdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => section.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the OneNote section and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this OneNoteSection section, OneNotePdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OneNotePdfExportOptions effective = OneNotePdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = section.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the OneNote section, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this OneNoteSection section,
        OneNotePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        OneNotePdfExportOptions effective = OneNotePdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => section.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the OneNote section as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OneNoteSection section, string path,
        OneNotePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        OneNotePdfExportOptions effective = OneNotePdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = section.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToPath(converted, Source, path, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes the OneNote section as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this OneNoteSection section, Stream stream,
        OneNotePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        OneNotePdfExportOptions effective = OneNotePdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = section.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToStream(converted, Source, stream, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the OneNote section as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OneNoteSection section, string path,
        OneNotePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(path);
        OneNotePdfExportOptions effective = OneNotePdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => section.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToPathAsync(converted, Source, path, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the OneNote section as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this OneNoteSection section, Stream stream,
        OneNotePdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        OneNotePdfExportOptions effective = OneNotePdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => section.ConvertToPdfWithEvidenceSnapshot(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToStreamAsync(converted, Source, stream, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
