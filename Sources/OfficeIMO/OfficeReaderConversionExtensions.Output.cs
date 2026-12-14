using System.Diagnostics;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;

namespace OfficeIMO;

public static partial class OfficeReaderConversionExtensions {
    /// <summary>Writes normalized Reader content as PDF and returns completed fidelity findings.</summary>
    public static OfficeConversionReport SaveAsPdf(this OfficeDocumentReadResult source, string path,
        PdfProjectionOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path, options?.FileConflict ?? OfficeFileConflictPolicy.Replace);
        return SaveProjection(source, options, (conversion, settings, timer) =>
            PdfConversionEvidence.SaveToPath(conversion, source.Kind.ToString(), path, settings, timer, cancellationToken), cancellationToken);
    }

    /// <summary>Writes normalized Reader content to a caller-owned stream.</summary>
    public static OfficeConversionReport SaveAsPdf(this OfficeDocumentReadResult source, Stream stream,
        PdfProjectionOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        return SaveProjection(source, options, (conversion, settings, timer) =>
            PdfConversionEvidence.SaveToStream(conversion, source.Kind.ToString(), stream, settings, timer, cancellationToken), cancellationToken);
    }

    /// <summary>Writes normalized Reader content as PDF asynchronously.</summary>
    public static Task<OfficeConversionReport> SaveAsPdfAsync(this OfficeDocumentReadResult source, string path,
        PdfProjectionOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(path, options?.FileConflict ?? OfficeFileConflictPolicy.Replace);
        return SaveProjectionAsync(source, options, (conversion, settings, timer) =>
            PdfConversionEvidence.SaveToPathAsync(conversion, source.Kind.ToString(), path, settings, timer, cancellationToken), cancellationToken);
    }

    /// <summary>Writes normalized Reader content to a caller-owned stream asynchronously.</summary>
    public static Task<OfficeConversionReport> SaveAsPdfAsync(this OfficeDocumentReadResult source, Stream stream,
        PdfProjectionOptions? options = null, CancellationToken cancellationToken = default) {
        PdfConversionEvidence.ValidateDestination(stream);
        return SaveProjectionAsync(source, options, (conversion, settings, timer) =>
            PdfConversionEvidence.SaveToStreamAsync(conversion, source.Kind.ToString(), stream, settings, timer, cancellationToken), cancellationToken);
    }

    private static OfficeConversionReport SaveProjection(OfficeDocumentReadResult source, PdfProjectionOptions? options,
        Func<PdfDocumentConversionResult, PdfProjectionOptions, Stopwatch, PdfSaveResult> save, CancellationToken token) {
        var timer = Stopwatch.StartNew();
        PdfProjectionOptions settings = PdfProjectionOptions.CreateEffective(options);
        PdfDocumentConversionResult conversion = source.ToPdfDocumentResult(settings, token);
        using PdfDocument model = conversion.Value;
        PdfSaveResult saved = PdfConversionEvidence.RunOutput(conversion, source.Kind.ToString(), () => save(conversion, settings, timer));
        return PdfConversionEvidence.CreateReport(source.Kind.ToString(), saved.ConversionReports, saved.OutputPath,
            timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    private static async Task<OfficeConversionReport> SaveProjectionAsync(OfficeDocumentReadResult source, PdfProjectionOptions? options,
        Func<PdfDocumentConversionResult, PdfProjectionOptions, Stopwatch, Task<PdfSaveResult>> save, CancellationToken token) {
        var timer = Stopwatch.StartNew();
        PdfProjectionOptions settings = PdfProjectionOptions.CreateEffective(options);
        PdfDocumentConversionResult conversion = await Task.Run(() => source.ToPdfDocumentResult(settings, token), token).ConfigureAwait(false);
        using PdfDocument model = conversion.Value;
        PdfSaveResult saved = await PdfConversionEvidence.RunOutputAsync(conversion, source.Kind.ToString(), () => save(conversion, settings, timer)).ConfigureAwait(false);
        return PdfConversionEvidence.CreateReport(source.Kind.ToString(), saved.ConversionReports, saved.OutputPath,
            timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }
}
