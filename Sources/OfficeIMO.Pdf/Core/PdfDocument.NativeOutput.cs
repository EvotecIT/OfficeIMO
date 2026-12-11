using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    // Writes to a seekable staging or temporary file, so the output limit is checked on its length before anything is committed.
    private void WriteNativeWithLossCheck(Stream destination, PdfSaveOptions options, CancellationToken token) {
        WriteNativeWithLossCheckCore(destination, options, token);
        if (destination.CanSeek) options.EnsureWithinOutputLimit(destination.Length);
    }

    private void WriteNativeWithLossCheckCore(Stream destination, PdfSaveOptions options, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (TryPublishCompletedOutput(options, out byte[] completed)) {
            options.EnsureWithinOutputLimit(completed.Length);
            destination.Write(completed, 0, completed.Length);
            return;
        }
        ThrowIfTextEncodingPreflightFails(token);
        if (options.Encryption != null) {
            byte[] bytes = ToBytes(options, token);
            token.ThrowIfCancellationRequested();
            destination.Write(bytes, 0, bytes.Length);
            token.ThrowIfCancellationRequested();
            return;
        }
        using var scope = new PdfOutputDiagnosticScope();
        WritePdfCore(destination, token);
        if (!options.AcceptsLoss) PdfConversionEvidence.CreateReport("Pdf", new[] { scope.Report }).ThrowIfLoss();
    }

    private void SaveNativeStream(Stream destination, PdfSaveOptions options, CancellationToken token) {
        if (options.Encryption == null && (_source != null || options.AcceptsLoss)) {
            long start = destination.CanSeek ? destination.Position : 0L;
            if (destination.CanSeek) {
                _ = SaveWithEvidence(destination, token);
                options.EnsureWithinOutputLimit(destination.Position - start);
            } else {
                using var bounded = new PdfBoundedWriteStream(destination, options.MaxOutputBytes, "The PDF output is larger than MaxOutputBytes allows.");
                _ = SaveWithEvidence(bounded, token);
            }
            return;
        }
        token.ThrowIfCancellationRequested();
        string directory = OfficeTemporaryDirectory.Create("officeimo-pdf-output-");
        try {
            using var staged = new FileStream(System.IO.Path.Combine(directory, "document.pdf"), FileMode.CreateNew,
                FileAccess.ReadWrite, FileShare.None, 81920, FileOptions.SequentialScan);
            WriteNativeWithLossCheck(staged, options, token);
            staged.Position = 0;
            OfficeStreamWriter.Write(destination, output => CopyValidatedOutput(staged, output, token));
        } finally { Directory.Delete(directory, recursive: true); }
    }

    private async Task SaveNativeStreamAsync(Stream destination, PdfSaveOptions options, CancellationToken token) {
        if (options.Encryption == null && (_source != null || options.AcceptsLoss)) {
            long start = destination.CanSeek ? destination.Position : 0L;
            if (destination.CanSeek) {
                _ = await SaveWithEvidenceAsync(destination, token).ConfigureAwait(false);
                options.EnsureWithinOutputLimit(destination.Position - start);
            } else {
                using var bounded = new PdfBoundedWriteStream(destination, options.MaxOutputBytes, "The PDF output is larger than MaxOutputBytes allows.");
                _ = await SaveWithEvidenceAsync(bounded, token).ConfigureAwait(false);
            }
            return;
        }
        token.ThrowIfCancellationRequested();
        string directory = OfficeTemporaryDirectory.Create("officeimo-pdf-output-");
        try {
            using var staged = new FileStream(System.IO.Path.Combine(directory, "document.pdf"), FileMode.CreateNew,
                FileAccess.ReadWrite, FileShare.None, 81920, FileOptions.Asynchronous | FileOptions.SequentialScan);
            WriteNativeWithLossCheck(staged, options, token);
            staged.Position = 0;
            if (PdfComplianceValidator.RequiresExactArtifactValidation(_options)) {
                await OfficeStreamWriter.WriteAsync(destination,
                    output => CopyValidatedOutput(staged, output, CancellationToken.None), token,
                    commitIsNonCancellable: true).ConfigureAwait(false);
            } else {
                await OfficeStreamWriter.WriteAsync(destination,
                    (output, cancellation) => staged.CopyToAsync(output, 81920, cancellation), token).ConfigureAwait(false);
            }
        } finally { Directory.Delete(directory, recursive: true); }
    }

    private static void CopyValidatedOutput(Stream source, Stream destination, CancellationToken token) {
        byte[] buffer = new byte[81920];
        int count;
        while ((count = source.Read(buffer, 0, buffer.Length)) != 0) {
            token.ThrowIfCancellationRequested();
            destination.Write(buffer, 0, count);
            token.ThrowIfCancellationRequested();
        }
    }
}
