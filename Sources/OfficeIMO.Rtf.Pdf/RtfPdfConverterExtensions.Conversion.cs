using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.Rtf.Pdf;

public static partial class RtfPdfConverterExtensions {
    /// <summary>Converts the source document to a PDF model.</summary>
    public static PdfDocument ToPdf(this RtfDocument document, RtfPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        document.ToPdf(options, out _, cancellationToken);

    /// <summary>Converts the source document and returns its completed conversion findings.</summary>
    public static PdfDocument ToPdf(this RtfDocument document, RtfPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        RtfPdfExportOptions effective = RtfPdfExportOptions.CreateEffective(options);
        PdfDocumentConversionResult converted = document.ConvertEffective(effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, "Rtf", effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the source document, returning the model and report together.</summary>
    public static Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this RtfDocument document,
        RtfPdfExportOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => {
            PdfDocument value = document.ToPdf(options, out OfficeConversionReport report, cancellationToken);
            return new OfficeConversionResult<PdfDocument>(value, report);
        }, cancellationToken);

    /// <summary>Writes a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this RtfDocument document, string path,
        RtfPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        RtfPdfExportOptions effective = RtfPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertEffective(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = effective.LossPolicy == OfficeLossPolicy.Fail
            ? PdfConversionEvidence.SaveLossless(converted, "Rtf", path, timer, cancellationToken) : PdfConversionEvidence.RunOutput(converted, "Rtf", () => converted.Save(path, cancellationToken));
        return PdfConversionEvidence.CreateReport("Rtf", saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this RtfDocument document, Stream stream,
        RtfPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        RtfPdfExportOptions effective = RtfPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertEffective(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = effective.LossPolicy == OfficeLossPolicy.Fail
            ? PdfConversionEvidence.SaveLossless(converted, "Rtf", stream, timer, cancellationToken) : PdfConversionEvidence.RunOutput(converted, "Rtf", () => converted.Save(stream, cancellationToken));
        return PdfConversionEvidence.CreateReport("Rtf", saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes a PDF file and returns the complete conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this RtfDocument document, string path,
        RtfPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        RtfPdfExportOptions effective = RtfPdfExportOptions.CreateEffective(options);
        PdfConversionEvidence.ValidateDestination(path, effective.FileConflict);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertEffective(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = effective.LossPolicy == OfficeLossPolicy.Fail
            ? await PdfConversionEvidence.SaveLosslessAsync(converted, "Rtf", path, timer, cancellationToken).ConfigureAwait(false)
            : await PdfConversionEvidence.RunOutputAsync(converted, "Rtf", () => converted.SaveAsync(path, cancellationToken)).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport("Rtf", saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes PDF to a caller-owned stream and returns its conversion report.</summary>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this RtfDocument document, Stream stream,
        RtfPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        RtfPdfExportOptions effective = RtfPdfExportOptions.CreateEffective(options);
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = document.ConvertEffective(effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = effective.LossPolicy == OfficeLossPolicy.Fail
            ? await PdfConversionEvidence.SaveLosslessAsync(converted, "Rtf", stream, timer, cancellationToken).ConfigureAwait(false)
            : await PdfConversionEvidence.RunOutputAsync(converted, "Rtf", () => converted.SaveAsync(stream, cancellationToken)).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport("Rtf", saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
