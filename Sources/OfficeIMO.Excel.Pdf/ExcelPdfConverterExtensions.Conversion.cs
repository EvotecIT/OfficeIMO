using OfficeIMO.Core.Internal;
using System.Diagnostics;
using OfficeIMO.Pdf;

namespace OfficeIMO.Excel.Pdf;

public static partial class ExcelPdfConverterExtensions {
    /// <summary>Converts the source document to a PDF model.</summary>
    public static PdfDocument ToPdf(this ExcelDocument document, ExcelPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => document.ToPdf(options, out report, cancellationToken));

    /// <summary>Converts the source document and returns its completed conversion findings.</summary>
    internal static PdfDocument ToPdf(this ExcelDocument document, ExcelPdfExportOptions? options,
        out OfficeConversionReport report, CancellationToken cancellationToken = default) {
        var timer = Stopwatch.StartNew();
        ExcelPdfExportOptions effective = ExcelPdfExportOptions.CreateEffective(options);
        PdfDocumentConversionResult converted = ConvertEffective(document, effective, cancellationToken);
        return PdfConversionEvidence.CompleteModel(converted, "Excel", effective.LossPolicy == OfficeLossPolicy.Fail,
            timer, cancellationToken, out report);
    }

    /// <summary>Converts the source document, returning the model and report together.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool so the caller is not blocked.</remarks>
    public static async Task<OfficeConversionResult<PdfDocument>> ToPdfAsync(this ExcelDocument document,
        ExcelPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        options = (options ?? new ExcelPdfExportOptions()).Clone();
        return await Task.Run(() => {
            PdfDocument value = document.ToPdf(options, out OfficeConversionReport report, cancellationToken);
            try { cancellationToken.ThrowIfCancellationRequested(); }
            catch { value.Dispose(); throw; }
            return new OfficeConversionResult<PdfDocument>(value, report);
        }, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Writes a PDF file and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this ExcelDocument document, string path,
        ExcelPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        ExcelPdfExportOptions effective = ExcelPdfExportOptions.CreateEffective(options);
        effective.SavesModelOnce = true;
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertEffective(document, effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToPath(converted, "Excel", path, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport("Excel", saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Writes PDF to a caller-owned stream and returns the complete conversion report.</summary>
    public static OfficeConversionReport SaveAsPdf(this ExcelDocument document, Stream stream,
        ExcelPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        ExcelPdfExportOptions effective = ExcelPdfExportOptions.CreateEffective(options);
        effective.SavesModelOnce = true;
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = ConvertEffective(document, effective, cancellationToken);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = PdfConversionEvidence.SaveToStream(converted, "Excel", stream, effective, timer, cancellationToken);
        return PdfConversionEvidence.CreateReport("Excel", saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes a PDF file and returns the complete conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the file is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this ExcelDocument document, string path,
        ExcelPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path);
        ExcelPdfExportOptions effective = ExcelPdfExportOptions.CreateEffective(options);
        effective.SavesModelOnce = true;
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => ConvertEffective(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToPathAsync(converted, "Excel", path, effective, timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport("Excel", saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    /// <summary>Asynchronously writes PDF to a caller-owned stream and returns its conversion report.</summary>
    /// <remarks>Conversion is CPU-bound and runs on the thread pool; the stream is written asynchronously.</remarks>
    public static async Task<OfficeConversionReport> SaveAsPdfAsync(this ExcelDocument document, Stream stream,
        ExcelPdfExportOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        ExcelPdfExportOptions effective = ExcelPdfExportOptions.CreateEffective(options);
        effective.SavesModelOnce = true;
        var timer = Stopwatch.StartNew();
        PdfDocumentConversionResult converted = await Task.Run(
            () => ConvertEffective(document, effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        using PdfDocument model = converted.Value;
        PdfSaveResult saved = await PdfConversionEvidence.SaveToStreamAsync(converted, "Excel", stream, effective,
            timer, cancellationToken).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport("Excel", saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }
}
