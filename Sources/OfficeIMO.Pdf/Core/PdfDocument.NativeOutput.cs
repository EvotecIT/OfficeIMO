using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    // Writes to a seekable staging or temporary file, so the output limit is checked on its length before anything is committed.
    private OfficeConversionReport WriteNativeWithLossCheck(Stream destination, PdfSaveOptions options, CancellationToken token) {
        var timer = System.Diagnostics.Stopwatch.StartNew();
        PdfConversionReport? diagnostics = WriteNativeWithLossCheckCore(destination, options, token, out int? pageCount);
        if (destination.CanSeek) options.EnsureWithinOutputLimit(destination.Length);
        return NativeReport(diagnostics, pageCount, timer);
    }

    private static OfficeConversionReport NativeReport(PdfConversionReport? diagnostics, int? pageCount, System.Diagnostics.Stopwatch timer) =>
        PdfConversionEvidence.CreateReport("Pdf", diagnostics == null ? Array.Empty<OfficeConversionReport>() : new OfficeConversionReport[] { diagnostics },
            elapsed: timer.Elapsed, itemsWritten: pageCount ?? 0);

    private PdfConversionReport? WriteNativeWithLossCheckCore(Stream destination, PdfSaveOptions options, CancellationToken token, out int? pageCount) {
        token.ThrowIfCancellationRequested();
        if (TryPublishCompletedOutput(options, out byte[] completed, out PdfConversionReport? diagnostics, out pageCount)) {
            options.EnsureWithinOutputLimit(completed.Length);
            destination.Write(completed, 0, completed.Length);
            return diagnostics;
        }
        ThrowIfTextEncodingPreflightFails(token);
        if (options.Encryption != null) {
            byte[] bytes = ToBytesCore(options, collect: true, token, out diagnostics, out pageCount);
            options.EnsureWithinOutputLimit(bytes.Length);
            token.ThrowIfCancellationRequested();
            destination.Write(bytes, 0, bytes.Length);
            token.ThrowIfCancellationRequested();
            return diagnostics;
        }
        using var scope = new PdfOutputDiagnosticScope();
        pageCount = WritePdfCore(destination, token).PageCount;
        if (!options.AcceptsLoss) PdfConversionEvidence.CreateReport("Pdf", new[] { scope.Report }).ThrowIfLoss();
        return scope.Report;
    }

    private OfficeConversionReport SaveNativeStream(Stream destination, PdfSaveOptions options, CancellationToken token) {
        if (options.Encryption == null && (_source != null || options.AcceptsLoss)) {
            var timer = System.Diagnostics.Stopwatch.StartNew();
            PdfSaveResult? saved = null;
            using var scope = new PdfOutputDiagnosticScope();
            if (destination.CanSeek) {
                OfficeStreamWriter.Write(destination, output => {
                    using var bounded = new PdfBoundedWriteStream(output, options.MaxOutputBytes, "The PDF output is larger than MaxOutputBytes allows.");
                    saved = SaveWithEvidence(bounded, token);
                }, token);
            } else {
                using var bounded = new PdfBoundedWriteStream(destination, options.MaxOutputBytes, "The PDF output is larger than MaxOutputBytes allows.");
                saved = SaveWithEvidence(bounded, token);
            }
            return NativeReport(scope.Report, saved!.Serialization?.PageCount, timer);
        }
        token.ThrowIfCancellationRequested();
        string directory = OfficeTemporaryDirectory.Create("officeimo-pdf-output-");
        try {
            using var staged = new FileStream(System.IO.Path.Combine(directory, "document.pdf"), FileMode.CreateNew,
                FileAccess.ReadWrite, FileShare.None, 81920, FileOptions.SequentialScan);
            OfficeConversionReport report = WriteNativeWithLossCheck(staged, options, token);
            staged.Position = 0;
            OfficeStreamWriter.WriteAll(destination, staged, token);
            return report;
        } finally { Directory.Delete(directory, recursive: true); }
    }

    private async Task<OfficeConversionReport> SaveNativeStreamAsync(Stream destination, PdfSaveOptions options, CancellationToken token) {
        if (options.Encryption == null && (_source != null || options.AcceptsLoss)) {
            var timer = System.Diagnostics.Stopwatch.StartNew();
            PdfSaveResult? saved = null;
            using var scope = new PdfOutputDiagnosticScope();
            if (destination.CanSeek) {
                await OfficeStreamWriter.WriteAsync(destination, async (output, cancellation) => {
                    using var bounded = new PdfBoundedWriteStream(output, options.MaxOutputBytes, "The PDF output is larger than MaxOutputBytes allows.");
                    saved = await SaveWithEvidenceAsync(bounded, cancellation).ConfigureAwait(false);
                }, token).ConfigureAwait(false);
            } else {
                using var bounded = new PdfBoundedWriteStream(destination, options.MaxOutputBytes, "The PDF output is larger than MaxOutputBytes allows.");
                saved = await SaveWithEvidenceAsync(bounded, token).ConfigureAwait(false);
            }
            return NativeReport(scope.Report, saved!.Serialization?.PageCount, timer);
        }
        token.ThrowIfCancellationRequested();
        string directory = OfficeTemporaryDirectory.Create("officeimo-pdf-output-");
        try {
            using var staged = new FileStream(System.IO.Path.Combine(directory, "document.pdf"), FileMode.CreateNew,
                FileAccess.ReadWrite, FileShare.None, 81920, FileOptions.Asynchronous | FileOptions.SequentialScan);
            OfficeConversionReport report = WriteNativeWithLossCheck(staged, options, token);
            staged.Position = 0;
            // A compliant file is valid only as a whole, so it is always finished.
            token.ThrowIfCancellationRequested();
            await OfficeStreamWriter.WriteAllAsync(destination, staged,
                PdfComplianceValidator.RequiresExactArtifactValidation(_options) ? CancellationToken.None : token).ConfigureAwait(false);
            return report;
        } finally { Directory.Delete(directory, recursive: true); }
    }
}
