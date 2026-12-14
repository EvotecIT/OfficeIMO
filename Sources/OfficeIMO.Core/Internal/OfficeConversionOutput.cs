using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal;

/// <summary>Completes a converted value and writes converted output with the common report contract.</summary>
internal static class OfficeConversionOutput {
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(false);

    /// <summary>Applies the loss policy and returns the value; a rejected disposable value is disposed.</summary>
    internal static T Complete<T>(T value, OfficeConversionReport source, bool failOnLoss, out OfficeConversionReport report) {
        report = source;
        if (failOnLoss) {
            try { source.ThrowIfLoss(); }
            catch { (value as IDisposable)?.Dispose(); throw; }
        }
        return value;
    }

    /// <summary>Applies the call's loss policy and returns the value; a rejected disposable value is disposed.</summary>
    internal static T Complete<T>(T value, OfficeConversionReport source, OfficeOutputOptions options, out OfficeConversionReport report) =>
        Complete(value, source, options.LossPolicy == OfficeLossPolicy.Fail, out report);

    /// <summary>Applies the loss policy and the output limit to converted text.</summary>
    internal static string CompleteText(string value, OfficeConversionReport source, OfficeOutputOptions options, Encoding? encoding,
        out OfficeConversionReport report) {
        report = source;
        if (options.LossPolicy == OfficeLossPolicy.Fail) source.ThrowIfLoss();
        OfficeConversionFailures.Run(source, () => OfficeOutputBytes.Check(value, encoding, options));
        return value;
    }

    /// <summary>Encodes a converted value; when the writer refuses it, the exception keeps the conversion's own report.</summary>
    internal static byte[] Encode(OfficeConversionReport report, Func<byte[]> encode) {
        byte[] bytes = Array.Empty<byte>();
        OfficeConversionFailures.Run(report, () => bytes = encode());
        return bytes;
    }

    /// <summary>
    /// Encodes a converted value and adds what the writer itself dropped, such as characters the encoding cannot represent,
    /// to the conversion's report.
    /// </summary>
    internal static byte[] Encode(ref OfficeConversionReport report, Func<(byte[] Bytes, OfficeConversionReport Written)> encode) {
        byte[] bytes = Array.Empty<byte>();
        IReadOnlyList<OfficeDiagnostic> added = Array.Empty<OfficeDiagnostic>();
        OfficeConversionFailures.Run(report, () => {
            (bytes, OfficeConversionReport written) = encode();
            added = written.Diagnostics;
        });
        report = report.WithAddedDiagnostics(added);
        return bytes;
    }

    /// <summary>
    /// Encodes a converted value under the conversion's own loss policy and size limit, and adds what the file type cannot hold to the
    /// conversion's report. The encoder delivers its findings through the settings it receives.
    /// </summary>
    internal static byte[] Encode<TSave>(ref OfficeConversionReport report, OfficeOutputOptions conversion, Func<TSave, byte[]> encode)
        where TSave : OfficeOutputOptions, new() {
        byte[] bytes = Array.Empty<byte>();
        IReadOnlyList<OfficeDiagnostic> added = Array.Empty<OfficeDiagnostic>();
        var save = new TSave {
            LossPolicy = conversion.LossPolicy,
            MaxOutputBytes = conversion.MaxOutputBytes,
            OnReport = written => added = written.Diagnostics
        };
        OfficeConversionFailures.Run(report, () => bytes = encode(save));
        report = report.WithAddedDiagnostics(added);
        return bytes;
    }

    /// <summary>Lowers a save's output limit to the conversion's own, for a conversion whose result is saved by its format.</summary>
    internal static T WithinLimit<T>(T save, OfficeOutputOptions conversion) where T : OfficeOutputOptions {
        save.MaxOutputBytes = Math.Min(save.MaxOutputBytes, conversion.MaxOutputBytes);
        return save;
    }

    internal static byte[] Text(string text, Encoding? encoding = null) => (encoding ?? Utf8NoBom).GetBytes(text);

    internal static OfficeConversionReport Save(OfficeConversionReport report, string path, byte[] bytes,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        OfficeConversionFailures.Run(report, () => OfficeFileCommit.Write(fullPath,
            stream => OfficeStreamWriter.CopyBytes(stream, bytes, cancellationToken), cancellationToken));
        return WithPath(report, fullPath);
    }

    internal static OfficeConversionReport Save(OfficeConversionReport report, Stream stream, byte[] bytes,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        OfficeConversionFailures.Run(report, () => OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken));
        return report;
    }

    internal static async Task<OfficeConversionReport> SaveAsync(OfficeConversionReport report, string path, byte[] bytes,
        CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        await OfficeConversionFailures.RunAsync(report, () => OfficeFileCommit.WriteAllBytesAsync(fullPath, bytes,
            cancellationToken: cancellationToken)).ConfigureAwait(false);
        return WithPath(report, fullPath);
    }

    internal static async Task<OfficeConversionReport> SaveAsync(OfficeConversionReport report, Stream stream, byte[] bytes,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        await OfficeConversionFailures.RunAsync(report, () => OfficeStreamWriter.WriteAllBytesAsync(stream, bytes,
            cancellationToken)).ConfigureAwait(false);
        return report;
    }

    /// <summary>
    /// Saves to a path within the call's output limit and file conflict policy. The report names the written file, which under
    /// <see cref="OfficeFileConflictPolicy.Rename"/> can be a numbered name.
    /// </summary>
    internal static OfficeConversionReport Save(OfficeConversionReport report, string path, byte[] bytes, OfficeOutputOptions options,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        OfficeConversionFailures.Run(report, () => {
            if (options.FileConflict != OfficeFileConflictPolicy.Rename) {
                OfficeOutputBytes.ToPath(fullPath, bytes, options, cancellationToken);
                return;
            }
            OfficeOutputBytes.Check(bytes, options);
            fullPath = OfficeImageExportPath.CommitAllBytes(fullPath, bytes, options.FileConflict, cancellationToken);
        });
        return WithPath(report, fullPath);
    }

    /// <summary>Saves to a caller-owned stream within the call's output limit.</summary>
    internal static OfficeConversionReport Save(OfficeConversionReport report, Stream stream, byte[] bytes, OfficeOutputOptions options,
        CancellationToken cancellationToken = default) {
        OfficeConversionFailures.Run(report, () => OfficeOutputBytes.Check(bytes, options));
        return Save(report, stream, bytes, cancellationToken);
    }

    /// <inheritdoc cref="Save(OfficeConversionReport, string, byte[], OfficeOutputOptions, CancellationToken)"/>
    internal static async Task<OfficeConversionReport> SaveAsync(OfficeConversionReport report, string path, byte[] bytes, OfficeOutputOptions options,
        CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        await OfficeConversionFailures.RunAsync(report, async () => {
            if (options.FileConflict != OfficeFileConflictPolicy.Rename) {
                await OfficeOutputBytes.ToPathAsync(fullPath, bytes, options, cancellationToken).ConfigureAwait(false);
                return;
            }
            OfficeOutputBytes.Check(bytes, options);
            fullPath = await OfficeImageExportPath.CommitAllBytesAsync(fullPath, bytes, options.FileConflict, cancellationToken).ConfigureAwait(false);
        }).ConfigureAwait(false);
        return WithPath(report, fullPath);
    }

    /// <inheritdoc cref="Save(OfficeConversionReport, Stream, byte[], OfficeOutputOptions, CancellationToken)"/>
    internal static Task<OfficeConversionReport> SaveAsync(OfficeConversionReport report, Stream stream, byte[] bytes, OfficeOutputOptions options,
        CancellationToken cancellationToken) {
        OfficeConversionFailures.Run(report, () => OfficeOutputBytes.Check(bytes, options));
        return SaveAsync(report, stream, bytes, cancellationToken);
    }

    /// <summary>Saves HTML to a path, with the stylesheet file the conversion prepared for it.</summary>
    internal static OfficeConversionReport SaveHtml(OfficeConversionReport report, string path, byte[] bytes, OfficeHtmlDocumentOptions document,
        OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeDestinationFormat.RequireFormat(path, "HTML");
        using var companions = new OfficeCompanionFiles();
        OfficeConversionFailures.Run(report, () => OfficeHtmlStylesheetFile.Write(companions, document, path, bytes, options, cancellationToken));
        OfficeConversionReport saved = Save(report, path, bytes, options, cancellationToken);
        companions.Keep();
        return saved;
    }

    /// <inheritdoc cref="SaveHtml"/>
    internal static async Task<OfficeConversionReport> SaveHtmlAsync(OfficeConversionReport report, string path, byte[] bytes,
        OfficeHtmlDocumentOptions document, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeDestinationFormat.RequireFormat(path, "HTML");
        using var companions = new OfficeCompanionFiles();
        await OfficeConversionFailures.RunAsync(report,
            () => OfficeHtmlStylesheetFile.WriteAsync(companions, document, path, bytes, options, cancellationToken)).ConfigureAwait(false);
        OfficeConversionReport saved = await SaveAsync(report, path, bytes, options, cancellationToken).ConfigureAwait(false);
        companions.Keep();
        return saved;
    }

    /// <summary>
    /// Writes HTML whose options were bound to a destination file to <paramref name="stream"/>. The stylesheet prepared for that
    /// destination joins the current conversion sidecars, so it is published only with the HTML file, and the route's own output
    /// limit applies to both.
    /// </summary>
    internal static async Task<OfficeConversionReport> SaveHtmlForDestinationAsync(OfficeConversionReport report, Stream stream, byte[] bytes,
        OfficeHtmlDocumentOptions document, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        using var assets = new OfficeConversionAssets(cancellationToken);
        OfficeConversionFailures.Run(report, () => {
            OfficeHtmlStylesheetFile.Stage(document);
            assets.Check(options, () => bytes.LongLength);
            assets.Publish(options.FileConflict);
        });
        OfficeConversionReport saved = await SaveAsync(report, stream, bytes, options, cancellationToken).ConfigureAwait(false);
        assets.Accept();
        return saved;
    }

    /// <summary>
    /// Saves a conversion that streams its output: the file appears only when <paramref name="write"/> completes, under the call's
    /// file conflict policy. The writer applies the output limit. The report names the written file.
    /// </summary>
    internal static OfficeConversionReport SaveStreamed(string path, OfficeOutputOptions options, Func<Stream, OfficeConversionReport> write,
        CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        OfficeConversionReport? report = null;
        if (options.FileConflict != OfficeFileConflictPolicy.Rename) {
            OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict), fullPath);
            OfficeFileCommit.Write(fullPath, stream => report = write(stream), cancellationToken, conflict);
            return WithPath(report!, fullPath);
        }
        cancellationToken.ThrowIfCancellationRequested();
        OfficeFileCommit.EnsureTargetDirectory(fullPath);
        string staged = string.Empty;
        try {
            using FileStream stream = OfficeFileCommit.CreateTemporaryFile(fullPath, FileOptions.None, out staged);
            report = write(stream);
        } catch {
            OfficeFileCommit.DeleteIfExists(staged);
            throw;
        }
        return WithPath(report, OfficeImageExportPath.CommitRenamed(fullPath, staged, cancellationToken));
    }

    /// <summary>Runs CPU-bound conversion work on the thread pool and pairs the value with its report.</summary>
    internal static Task<OfficeConversionResult<T>> RunAsync<T>(Func<(T Value, OfficeConversionReport Report)> convert,
        CancellationToken cancellationToken) =>
        Task.Run(() => {
            var converted = convert();
            return new OfficeConversionResult<T>(converted.Value, converted.Report);
        }, cancellationToken);

    internal static OfficeConversionReport WithPath(OfficeConversionReport report, string path) => report.WithOutputPath(path);
}
