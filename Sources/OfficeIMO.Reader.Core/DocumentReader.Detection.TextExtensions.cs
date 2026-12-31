namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    // The longest of the signatures below is the checksum of a TAR header.
    private const int BinarySignatureProbeBytes = 1024;

    private static bool HasTextExtension(ReaderDetectionResult detection) => detection.ExtensionKind is
        ReaderInputKind.Text or ReaderInputKind.Markdown or ReaderInputKind.Csv or ReaderInputKind.Json or ReaderInputKind.Xml or
        ReaderInputKind.Yaml or ReaderInputKind.Toml or ReaderInputKind.Html or ReaderInputKind.AsciiDoc or ReaderInputKind.Latex;

    /// <summary>
    /// The detection policy of a read. When the name promises text but the first bytes belong to a binary format, such as a DOCX
    /// file named .txt, the bytes give no useful text, so the content decides even when extensions normally do.
    /// </summary>
    private static ReaderDetectionOptions CreateReadDetectionOptions(string path, ReaderOptions options) {
        if (!MayContradictTextExtension(path, options)) return CreateDetectionOptions(options);
        using FileStream stream = OpenPathForContentDetection(path);
        return CreateReadDetectionOptions(stream, path, options);
    }

    private static ReaderDetectionOptions CreateReadDetectionOptions(Stream stream, string? sourceName, ReaderOptions options) {
        ReaderDetectionOptions detection = CreateDetectionOptions(options);
        if (!stream.CanSeek || !MayContradictTextExtension(sourceName, options)) return detection;
        long position = stream.Position;
        try {
            if (HasBinarySignature(ReadDetectionPrefix(stream, BinarySignatureProbeBytes))) detection.Mode = ReaderDetectionMode.PreferContent;
            return detection;
        } finally {
            stream.Position = position;
        }
    }

    private static async Task<ReaderDetectionOptions> CreateReadDetectionOptionsAsync(string path, ReaderOptions options, CancellationToken cancellationToken) {
        if (!MayContradictTextExtension(path, options)) return CreateDetectionOptions(options);
        using FileStream stream = OpenPathForContentDetection(path);
        return await CreateReadDetectionOptionsAsync(stream, path, options, cancellationToken).ConfigureAwait(false);
    }

    private static async Task<ReaderDetectionOptions> CreateReadDetectionOptionsAsync(Stream stream, string? sourceName, ReaderOptions options,
        CancellationToken cancellationToken) {
        ReaderDetectionOptions detection = CreateDetectionOptions(options);
        if (!stream.CanSeek || !MayContradictTextExtension(sourceName, options)) return detection;
        long position = stream.Position;
        try {
            byte[] prefix = await ReadDetectionPrefixAsync(stream, BinarySignatureProbeBytes, cancellationToken).ConfigureAwait(false);
            if (HasBinarySignature(prefix)) detection.Mode = ReaderDetectionMode.PreferContent;
            return detection;
        } finally {
            stream.Position = position;
        }
    }

    private static bool MayContradictTextExtension(string? sourceName, ReaderOptions options) =>
        options.DetectionMode == ReaderDetectionMode.ContentWhenUnknown && !string.IsNullOrEmpty(sourceName) &&
        HasTextExtension(BuildExtensionDetection(sourceName!));

    private static bool HasBinarySignature(byte[] prefix) =>
        IsOleCompound(prefix) || prefix.AsSpan().StartsWith("PK\u0003\u0004"u8) || HasPdfVersion(prefix) ||
        // Some of the other signatures are words that a text can start with.
        MatchSignature(prefix) != null && DecodeTextPrefix(prefix) == null;

    // A text about PDF files can start with the signature, but hardly with a version after it.
    private static bool HasPdfVersion(byte[] prefix) => prefix.Length > 7 && prefix.AsSpan().StartsWith("%PDF-"u8) &&
        prefix[5] is >= (byte)'0' and <= (byte)'9' && prefix[6] == (byte)'.' && prefix[7] is >= (byte)'0' and <= (byte)'9';

    private static bool ContentOverridesExtension(ReaderOptions options, ReaderDetectionResult detection, bool hasExtensionHandler, bool pathInput) {
        if (!detection.IsMismatch) return false;
        if (options.DetectionMode == ReaderDetectionMode.PreferContent) return true;
        // Without a handler for the content, the handler of the extension still reads it.
        return HasTextExtension(detection) && (!hasExtensionHandler || TryResolveDetectedHandler(detection, pathInput, out _));
    }
}
