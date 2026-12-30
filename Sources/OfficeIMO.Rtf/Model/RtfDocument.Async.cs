using OfficeIMO.Core.Internal;
namespace OfficeIMO.Rtf;

/// <content>
/// Provides asynchronous RTF document read and save APIs.
/// </content>
public sealed partial class RtfDocument {
    /// <summary>Asynchronously loads RTF from a file, keeping its lossless syntax, original bytes and diagnostics on the document.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Reader settings, limits and input encoding, or null for the defaults. Use <see cref="RtfLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<RtfDocument> LoadAsync(string path, RtfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadAsync(options?.OnReport, async () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            string fullPath = Path.GetFullPath(path);
            using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read, bufferSize: 4096, useAsync: true);
            RtfDocument document = await LoadCoreAsync(stream, options ?? new RtfLoadOptions(), cancellationToken).ConfigureAwait(false);
            document.FilePath = fullPath;
            return document;
        }, (document, elapsed) => CreateReadReport(document, document.FilePath!, elapsed), static _ => { });

    /// <summary>Asynchronously loads RTF from a stream, keeping its lossless syntax, original bytes and diagnostics on the document.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Reader settings, limits and input encoding, or null for the defaults. Use <see cref="RtfLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<RtfDocument> LoadAsync(Stream stream, RtfLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadAsync(options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(stream);
            return LoadCoreAsync(stream, options ?? new RtfLoadOptions(), cancellationToken);
        }, (document, elapsed) => CreateReadReport(document, "RTF", elapsed), static _ => { });

    private static async Task<RtfDocument> LoadCoreAsync(Stream stream, RtfLoadOptions options, CancellationToken cancellationToken) {
        byte[] bytes = await RtfBytePreservingEncoding.ReadBytesToEndAsync(stream, options.MaxInputBytes, cancellationToken).ConfigureAwait(false);
        return LoadBytes(bytes, options, cancellationToken);
    }
}
