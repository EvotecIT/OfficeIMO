using System.Diagnostics;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

// Saves driven by a converter's shared output settings: the loss policy decides whether bytes are staged and checked
// before they are written, and the file conflict policy decides whether a path save may replace an existing file.
internal static partial class PdfConversionEvidence {
    internal static PdfDocument CompleteModel(PdfDocumentConversionResult conversion, string source, OfficeOutputOptions options,
        Stopwatch timer, CancellationToken token, out OfficeConversionReport report) =>
        CompleteModel(conversion, source, options.LossPolicy == OfficeLossPolicy.Fail, timer, token, out report);

    internal static OfficeConversionReport SaveReport(PdfDocumentConversionResult conversion, string source, string path,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        using PdfDocument model = conversion.Value;
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(options.FileConflict, nameof(options));
        bool failOnLoss = options.LossPolicy == OfficeLossPolicy.Fail;
        PdfSaveResult saved;
        if (conflict == OfficeFileCommit.ConflictPolicy.Replace) {
            saved = failOnLoss
                ? SaveLossless(conversion, source, path, timer, token)
                : RunOutput(conversion, source, () => conversion.Save(path, token));
        } else {
            string fullPath = PdfDocument.ValidateOutputPath(path);
            (byte[] Bytes, PdfSaveResult Result) staged = failOnLoss
                ? Stage(conversion, source, result => AcceptLossless(conversion, source, result, timer, fullPath), token)
                : StageReported(conversion, source, token);
            token.ThrowIfCancellationRequested();
            OfficeConversionFailures.Run(CreateReport(source, staged.Result.ConversionReports),
                () => OfficeFileCommit.WriteAllBytes(fullPath, staged.Bytes, conflict));
            saved = staged.Result.WithOutputPath(fullPath);
        }
        return CreateReport(source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    internal static async Task<OfficeConversionReport> SaveReportAsync(PdfDocumentConversionResult conversion, string source, string path,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        using PdfDocument model = conversion.Value;
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(options.FileConflict, nameof(options));
        bool failOnLoss = options.LossPolicy == OfficeLossPolicy.Fail;
        PdfSaveResult saved;
        if (conflict == OfficeFileCommit.ConflictPolicy.Replace) {
            saved = failOnLoss
                ? await SaveLosslessAsync(conversion, source, path, timer, token).ConfigureAwait(false)
                : await RunOutputAsync(conversion, source, () => conversion.SaveAsync(path, token)).ConfigureAwait(false);
        } else {
            string fullPath = PdfDocument.ValidateOutputPath(path);
            (byte[] Bytes, PdfSaveResult Result) staged = failOnLoss
                ? await StageAsync(conversion, source, result => AcceptLossless(conversion, source, result, timer, fullPath), token).ConfigureAwait(false)
                : await StageReportedAsync(conversion, source, token).ConfigureAwait(false);
            await OfficeConversionFailures.RunAsync(CreateReport(source, staged.Result.ConversionReports),
                () => OfficeFileCommit.WriteAllBytesAsync(fullPath, staged.Bytes, conflict, token)).ConfigureAwait(false);
            saved = staged.Result.WithOutputPath(fullPath);
        }
        return CreateReport(source, saved.ConversionReports, saved.OutputPath, timer.Elapsed, saved.Pipeline.Output?.PageCount ?? 0);
    }

    internal static OfficeConversionReport SaveReport(PdfDocumentConversionResult conversion, string source, Stream stream,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        using PdfDocument model = conversion.Value;
        PdfSaveResult saved = options.LossPolicy == OfficeLossPolicy.Fail
            ? SaveLossless(conversion, source, stream, timer, token)
            : RunOutput(conversion, source, () => conversion.Save(stream, token));
        return CreateReport(source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    internal static async Task<OfficeConversionReport> SaveReportAsync(PdfDocumentConversionResult conversion, string source, Stream stream,
        OfficeOutputOptions options, Stopwatch timer, CancellationToken token) {
        using PdfDocument model = conversion.Value;
        PdfSaveResult saved = options.LossPolicy == OfficeLossPolicy.Fail
            ? await SaveLosslessAsync(conversion, source, stream, timer, token).ConfigureAwait(false)
            : await RunOutputAsync(conversion, source, () => conversion.SaveAsync(stream, token)).ConfigureAwait(false);
        return CreateReport(source, saved.ConversionReports, elapsed: timer.Elapsed, itemsWritten: saved.Pipeline.Output?.PageCount ?? 0);
    }

    private static (byte[] Bytes, PdfSaveResult Result) StageReported(PdfDocumentConversionResult conversion, string source,
        CancellationToken token) {
        using var staging = new MemoryStream();
        PdfSaveResult result = RunOutput(conversion, source, () => conversion.Save(staging, token));
        return (staging.ToArray(), result);
    }

    private static async Task<(byte[] Bytes, PdfSaveResult Result)> StageReportedAsync(PdfDocumentConversionResult conversion, string source,
        CancellationToken token) {
        using var staging = new MemoryStream();
        PdfSaveResult result = await RunOutputAsync(conversion, source, () => conversion.SaveAsync(staging, token)).ConfigureAwait(false);
        return (staging.ToArray(), result);
    }
}
