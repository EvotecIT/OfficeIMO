using System.Diagnostics;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

// Saves for converters whose options derive from OfficeOutputOptions: the options' LossPolicy decides whether loss
// fails the save, and FileConflict decides what a path save does with an existing file.
internal static partial class PdfConversionEvidence {
    internal static PdfSaveResult SaveToPath(PdfDocumentConversionResult conversion, string source, string path,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        bool failOnLoss = options.LossPolicy == OfficeLossPolicy.Fail;
        if (options.FileConflict == OfficeFileConflictPolicy.Replace) {
            return failOnLoss
                ? SaveLossless(conversion, source, path, timer, token)
                : RunOutput(conversion, source, () => conversion.Save(path, token));
        }

        string fullPath = PdfDocument.ValidateOutputPath(path);
        var staged = failOnLoss
            ? Stage(conversion, source, saved => AcceptLossless(conversion, source, saved, timer, fullPath), token)
            : StageReporting(conversion, source, token);
        token.ThrowIfCancellationRequested();
        string written = fullPath;
        OfficeConversionFailures.Run(CreateReport(source, staged.Result.ConversionReports),
            () => written = OfficeImageExportPath.CommitAllBytes(fullPath, staged.Bytes, options.FileConflict));
        return staged.Result.WithOutputPath(written);
    }

    internal static async Task<PdfSaveResult> SaveToPathAsync(PdfDocumentConversionResult conversion, string source, string path,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        bool failOnLoss = options.LossPolicy == OfficeLossPolicy.Fail;
        if (options.FileConflict == OfficeFileConflictPolicy.Replace) {
            return failOnLoss
                ? await SaveLosslessAsync(conversion, source, path, timer, token).ConfigureAwait(false)
                : await RunOutputAsync(conversion, source, () => conversion.SaveAsync(path, token)).ConfigureAwait(false);
        }

        string fullPath = PdfDocument.ValidateOutputPath(path);
        var staged = failOnLoss
            ? await StageAsync(conversion, source, saved => AcceptLossless(conversion, source, saved, timer, fullPath), token).ConfigureAwait(false)
            : StageReporting(conversion, source, token);
        string written = fullPath;
        await OfficeConversionFailures.RunAsync(CreateReport(source, staged.Result.ConversionReports), async () =>
            written = await OfficeImageExportPath.CommitAllBytesAsync(fullPath, staged.Bytes, options.FileConflict, token).ConfigureAwait(false))
            .ConfigureAwait(false);
        return staged.Result.WithOutputPath(written);
    }

    internal static PdfSaveResult SaveToStream(PdfDocumentConversionResult conversion, string source, Stream stream,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) =>
        options.LossPolicy == OfficeLossPolicy.Fail
            ? SaveLossless(conversion, source, stream, timer, token)
            : RunOutput(conversion, source, () => conversion.Save(stream, token));

    internal static async Task<PdfSaveResult> SaveToStreamAsync(PdfDocumentConversionResult conversion, string source, Stream stream,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) =>
        options.LossPolicy == OfficeLossPolicy.Fail
            ? await SaveLosslessAsync(conversion, source, stream, timer, token).ConfigureAwait(false)
            : await RunOutputAsync(conversion, source, () => conversion.SaveAsync(stream, token)).ConfigureAwait(false);

    private static (byte[] Bytes, PdfSaveResult Result) StageReporting(PdfDocumentConversionResult conversion, string source,
        CancellationToken token) {
        try {
            using var staging = new MemoryStream();
            PdfSaveResult result = conversion.Save(staging, token);
            return (staging.ToArray(), result);
        } catch (Exception error) when (error is not OperationCanceledException and not OfficeConversionException and not OutOfMemoryException and not StackOverflowException) {
            throw OutputFailure(conversion, source, error);
        }
    }

    internal static PdfDocument CompleteModel(PdfDocumentConversionResult conversion, string source, OfficeOutputOptions options,
        Stopwatch timer, CancellationToken token, out OfficeConversionReport report) =>
        CompleteModel(conversion, source, options.LossPolicy == OfficeLossPolicy.Fail, timer, token, out report);

    // The report-returning saves of converters whose public result is an OfficeConversionReport.
    internal static OfficeConversionReport SaveReport(PdfDocumentConversionResult conversion, string source, string path,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        using PdfDocument model = conversion.Value;
        return ToReport(source, SaveToPath(conversion, source, path, options, timer, token), timer);
    }

    internal static async Task<OfficeConversionReport> SaveReportAsync(PdfDocumentConversionResult conversion, string source, string path,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        using PdfDocument model = conversion.Value;
        return ToReport(source, await SaveToPathAsync(conversion, source, path, options, timer, token).ConfigureAwait(false), timer);
    }

    internal static OfficeConversionReport SaveReport(PdfDocumentConversionResult conversion, string source, Stream stream,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        using PdfDocument model = conversion.Value;
        return ToReport(source, SaveToStream(conversion, source, stream, options, timer, token), timer);
    }

    internal static async Task<OfficeConversionReport> SaveReportAsync(PdfDocumentConversionResult conversion, string source, Stream stream,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        using PdfDocument model = conversion.Value;
        return ToReport(source, await SaveToStreamAsync(conversion, source, stream, options, timer, token).ConfigureAwait(false), timer);
    }

    private static OfficeConversionReport ToReport(string source, PdfSaveResult saved, Stopwatch timer) =>
        CreateReport(source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
}
