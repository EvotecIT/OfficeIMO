using System.Diagnostics;
using OfficeIMO.Pdf;
using OfficeIMO.Html.Pdf;

namespace OfficeIMO.Mhtml;

public static partial class MhtmlPdfConverterExtensions {
    private const string Source = "Mhtml";

    /// <summary>Converts the MHTML archive to a PDF model.</summary>
    public static PdfDocument ToPdf(this MhtmlDocument document, HtmlPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        document.ToPdf(options, out _, cancellationToken);

    /// <summary>Converts the MHTML archive and returns its completed conversion findings.</summary>
    public static PdfDocument ToPdf(this MhtmlDocument document, HtmlPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        HtmlPdfExportOptions effective = HtmlPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertToPdfWithEvidence(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the MHTML archive, returning the model and report together.</summary>
    /// <remarks>The source pipeline runs asynchronously; PDF serialization completes on the continuation.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this MhtmlDocument document,
        HtmlPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        HtmlPdfExportOptions effective = HtmlPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await document.ConvertToPdfWithEvidenceAsync(effective, cancellationToken).ConfigureAwait(false);
        PdfDocument value = PdfConversionEvidence.CompleteModel(converted, Source, effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out OfficeConversionReport report);
        return new OfficeConversionResult<PdfDocument>(value, report);
    }

    /// <summary>Writes the MHTML archive as a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this MhtmlDocument document, string path,
        HtmlPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        HtmlPdfExportOptions effective = HtmlPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertToPdfWithEvidence(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = effective.LossPolicy == OfficeLossPolicy.Fail
            ? PdfConversionEvidence.SaveLossless(converted, Source, path, timer, cancellationToken)
            : PdfConversionEvidence.RunOutput(converted, Source, () => converted.Save(path, cancellationToken));
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes the MHTML archive as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this MhtmlDocument document, Stream stream,
        HtmlPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        HtmlPdfExportOptions effective = HtmlPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertToPdfWithEvidence(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = effective.LossPolicy == OfficeLossPolicy.Fail
            ? PdfConversionEvidence.SaveLossless(converted, Source, stream, timer, cancellationToken)
            : PdfConversionEvidence.RunOutput(converted, Source, () => converted.Save(stream, cancellationToken));
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the MHTML archive as a PDF file and returns the complete conversion report.</summary>
    /// <remarks>The source pipeline runs asynchronously; PDF serialization completes on the continuation. The file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this MhtmlDocument document, string path,
        HtmlPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        HtmlPdfExportOptions effective = HtmlPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await document.ConvertToPdfWithEvidenceAsync(effective, cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = effective.LossPolicy == OfficeLossPolicy.Fail
            ? await PdfConversionEvidence.SaveLosslessAsync(converted, Source, path, timer, cancellationToken).ConfigureAwait(false)
            : await PdfConversionEvidence.RunOutputAsync(converted, Source, () => converted.SaveAsync(path, cancellationToken)).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes the MHTML archive as PDF to a caller-owned stream and returns the complete conversion report.</summary>
    /// <remarks>The source pipeline runs asynchronously; PDF serialization completes on the continuation. The stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this MhtmlDocument document, Stream stream,
        HtmlPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfConversionEvidence.ValidateDestination(stream);
        HtmlPdfExportOptions effective = HtmlPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await document.ConvertToPdfWithEvidenceAsync(effective, cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = effective.LossPolicy == OfficeLossPolicy.Fail
            ? await PdfConversionEvidence.SaveLosslessAsync(converted, Source, stream, timer, cancellationToken).ConfigureAwait(false)
            : await PdfConversionEvidence.RunOutputAsync(converted, Source, () => converted.SaveAsync(stream, cancellationToken)).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(Source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
