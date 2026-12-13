using System.Text;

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
        OfficeConversionFailures.Run(report, () => OfficeStreamWriter.WriteAllBytesWithCancellation(stream, bytes, cancellationToken));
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

    /// <summary>Saves to a path within the call's output limit and file conflict policy.</summary>
    internal static OfficeConversionReport Save(OfficeConversionReport report, string path, byte[] bytes, OfficeOutputOptions options,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        OfficeConversionFailures.Run(report, () => OfficeOutputBytes.ToPath(fullPath, bytes, options, cancellationToken));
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
        await OfficeConversionFailures.RunAsync(report, () => OfficeOutputBytes.ToPathAsync(fullPath, bytes, options, cancellationToken)).ConfigureAwait(false);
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
        OfficeConversionReport saved = Save(report, path, bytes, options, cancellationToken);
        OfficeConversionFailures.Run(saved, () => OfficeHtmlStylesheetFile.Write(document, options, cancellationToken));
        return saved;
    }

    /// <inheritdoc cref="SaveHtml"/>
    internal static async Task<OfficeConversionReport> SaveHtmlAsync(OfficeConversionReport report, string path, byte[] bytes,
        OfficeHtmlDocumentOptions document, OfficeOutputOptions options, CancellationToken cancellationToken) {
        OfficeConversionReport saved = await SaveAsync(report, path, bytes, options, cancellationToken).ConfigureAwait(false);
        await OfficeConversionFailures.RunAsync(saved, () => OfficeHtmlStylesheetFile.WriteAsync(document, options, cancellationToken)).ConfigureAwait(false);
        return saved;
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
