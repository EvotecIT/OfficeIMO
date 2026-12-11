using System.Diagnostics;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

// The save step for converters whose options derive from OfficeOutputOptions: the call's LossPolicy decides between a
// staged lossless write and a direct one, and FileConflict decides what happens to an existing file.
internal static partial class PdfConversionEvidence {
    internal static PdfSaveResult SaveToPath(PdfDocumentConversionResult conversion, string source, string path,
        OfficeLossPolicy lossPolicy, OfficeFileConflictPolicy fileConflict, Stopwatch timer, CancellationToken token) {
        string fullPath = PdfDocument.ValidateOutputPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(fileConflict, "options");
        if (lossPolicy == OfficeLossPolicy.Fail) {
            var staged = Stage(conversion, source, saved => AcceptLossless(conversion, source, saved, timer, fullPath), token);
            token.ThrowIfCancellationRequested();
            OfficeConversionFailures.Run(CreateReport(source, staged.Result.ConversionReports),
                () => OfficeFileCommit.WriteAllBytes(fullPath, staged.Bytes, conflict));
            return staged.Result.WithOutputPath(fullPath);
        }
        if (conflict == OfficeFileCommit.ConflictPolicy.Replace) return RunOutput(conversion, source, () => conversion.Save(fullPath, token));
        return RunOutput(conversion, source, () => {
            PdfSaveResult? saved = null;
            OfficeFileCommit.Write(fullPath, stream => saved = conversion.Save(stream, token), token, conflict);
            return saved!.WithOutputPath(fullPath);
        });
    }

    internal static PdfSaveResult SaveToStream(PdfDocumentConversionResult conversion, string source, Stream stream,
        OfficeLossPolicy lossPolicy, Stopwatch timer, CancellationToken token) =>
        lossPolicy == OfficeLossPolicy.Fail
            ? SaveLossless(conversion, source, stream, timer, token)
            : RunOutput(conversion, source, () => conversion.Save(stream, token));

    internal static async Task<PdfSaveResult> SaveToPathAsync(PdfDocumentConversionResult conversion, string source, string path,
        OfficeLossPolicy lossPolicy, OfficeFileConflictPolicy fileConflict, Stopwatch timer, CancellationToken token) {
        string fullPath = PdfDocument.ValidateOutputPath(path);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(fileConflict, "options");
        if (lossPolicy == OfficeLossPolicy.Fail) {
            var staged = await StageAsync(conversion, source,
                saved => AcceptLossless(conversion, source, saved, timer, fullPath), token).ConfigureAwait(false);
            await OfficeConversionFailures.RunAsync(CreateReport(source, staged.Result.ConversionReports),
                () => OfficeFileCommit.WriteAllBytesAsync(fullPath, staged.Bytes, conflict, token)).ConfigureAwait(false);
            return staged.Result.WithOutputPath(fullPath);
        }
        if (conflict == OfficeFileCommit.ConflictPolicy.Replace) {
            return await RunOutputAsync(conversion, source, () => conversion.SaveAsync(fullPath, token)).ConfigureAwait(false);
        }
        return await RunOutputAsync(conversion, source, async () => {
            PdfSaveResult? saved = null;
            await OfficeFileCommit.WriteAsync(fullPath, async (stream, cancellation) =>
                saved = await conversion.SaveAsync(stream, cancellation).ConfigureAwait(false), conflict, token).ConfigureAwait(false);
            return saved!.WithOutputPath(fullPath);
        }).ConfigureAwait(false);
    }

    internal static Task<PdfSaveResult> SaveToStreamAsync(PdfDocumentConversionResult conversion, string source, Stream stream,
        OfficeLossPolicy lossPolicy, Stopwatch timer, CancellationToken token) =>
        lossPolicy == OfficeLossPolicy.Fail
            ? SaveLosslessAsync(conversion, source, stream, timer, token)
            : RunOutputAsync(conversion, source, () => conversion.SaveAsync(stream, token));
}
