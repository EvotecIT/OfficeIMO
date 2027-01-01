namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    // The longest of the signatures below is the checksum of a TAR header.
    private const int BinarySignatureProbeBytes = 1024;

    private static bool HasTextExtension(ReaderDetectionResult detection) => detection.ExtensionKind is
        ReaderInputKind.Text or ReaderInputKind.Markdown or ReaderInputKind.Csv or ReaderInputKind.Json or ReaderInputKind.Xml or
        ReaderInputKind.Yaml or ReaderInputKind.Toml or ReaderInputKind.Html or ReaderInputKind.AsciiDoc or ReaderInputKind.Latex;

    // Web applications and mail programs often name RTF, HTML, web archives and delimited text .doc or .xls.
    private static bool HasOfficeExtension(ReaderDetectionResult detection) =>
        detection.ExtensionKind is ReaderInputKind.Word or ReaderInputKind.Excel or ReaderInputKind.PowerPoint &&
        (IsOfficePackageExtension(detection.Extension) || detection.Extension is ".doc" or ".dot" or ".xls" or ".xlt" or ".ppt" or ".pot" or ".pps");

    private static bool IsOfficePackageExtension(string? extension) => extension is ".docx" or ".docm" or ".dotx" or ".dotm" or
        ".xlsx" or ".xlsm" or ".xltx" or ".xltm" or ".xlsb" or ".pptx" or ".pptm" or ".potx" or ".potm" or ".ppsx" or ".ppsm";

    /// <summary>
    /// The detection policy of a read. When the name promises text but the first bytes belong to a binary format, such as a DOCX
    /// file named .txt, or the name promises an Office file but the first bytes cannot start one, the handler of the extension
    /// finds nothing useful, so the content decides even when extensions normally do.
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
            if (ContradictsName(ReadDetectionPrefix(stream, BinarySignatureProbeBytes), sourceName)) detection.Mode = ReaderDetectionMode.PreferContent;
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
            if (ContradictsName(prefix, sourceName)) detection.Mode = ReaderDetectionMode.PreferContent;
            return detection;
        } finally {
            stream.Position = position;
        }
    }

    private static bool MayContradictTextExtension(string? sourceName, ReaderOptions options) =>
        options.DetectionMode == ReaderDetectionMode.ContentWhenUnknown && !string.IsNullOrEmpty(sourceName) &&
        BuildExtensionDetection(sourceName!) is var detection && (HasTextExtension(detection) || HasOfficeExtension(detection));

    private static bool ContradictsName(byte[] prefix, string? sourceName) {
        ReaderDetectionResult name = BuildExtensionDetection(sourceName!);
        if (!HasOfficeExtension(name)) return HasBinarySignature(prefix);
        // Encrypted packages and renamed binary files are compound files too, and the Office handlers open either container.
        if (prefix.Length == 0 || IsOleCompound(prefix) || prefix.AsSpan().StartsWith("PK"u8)) return false;
        // Old Excel, Word and PowerPoint files without a container, and damaged ones, stay with the handler that explains them.
        if (MatchSignature(prefix) != null || HasPdfVersion(prefix)) return true;
        // Nothing writes plain text under the name of a package, so there it is what is left of a damaged file.
        return DecodeTextPrefix(prefix) != null && !(IsOfficePackageExtension(name.Extension) && IsPlainText(DetectContent(prefix, cutOff: true).Kind));
    }

    /// <summary>Text named like an Office file is read as what it is. Without a structure of its own it is a delimited table
    /// under an Excel name and plain text otherwise. Plain text under the name of a package stays the damaged file that it is.</summary>
    private static DetectionCandidate ResolveOfficeNamedText(DetectionCandidate content, ReaderDetectionResult name, byte[] prefix) {
        if (!HasOfficeExtension(name) || content.Kind is not (ReaderInputKind.Text or ReaderInputKind.Markdown or ReaderInputKind.Xml) ||
            content.Confidence >= ReaderDetectionConfidence.Medium && content.Kind != ReaderInputKind.Markdown ||
            IsOfficePackageExtension(name.Extension) && IsPlainText(content.Kind)) return content;
        if (content.Kind != ReaderInputKind.Xml && name.ExtensionKind == ReaderInputKind.Excel && LooksDelimited(DecodeTextPrefix(prefix)!)) {
            return DetectionCandidate.Medium(ReaderInputKind.Csv, "text/csv", "text:delimited");
        }
        return new DetectionCandidate(content.Kind, ReaderDetectionConfidence.Medium, content.MediaType, content.Evidence);
    }

    private static bool IsPlainText(ReaderInputKind kind) => kind is ReaderInputKind.Unknown or ReaderInputKind.Text or ReaderInputKind.Markdown or ReaderInputKind.Csv;

    private static bool LooksDelimited(string text) {
        string[] lines = text.TrimStart('\uFEFF').Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries);
        foreach (char delimiter in new[] { '\t', ';', ',', '|' }) {
            int expected = lines.Length == 0 ? 0 : CountDelimiters(lines[0], delimiter);
            if (expected > 0 && (lines.Length < 3 || CountDelimiters(lines[1], delimiter) == expected)) return true;
        }
        return false;
    }

    private static int CountDelimiters(string line, char delimiter) {
        int count = 0;
        bool quoted = false;
        foreach (char character in line) {
            if (character == '"') quoted = !quoted;
            else if (character == delimiter && !quoted) count++;
        }
        return count;
    }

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
        // A package without the parts of a known format is a damaged Office file rather than an archive to unpack.
        if (HasOfficeExtension(detection)) {
            return !(detection.ContentKind == ReaderInputKind.Zip && detection.ContentExtension == null) &&
                TryResolveDetectedHandler(detection, pathInput, out _);
        }
        // Without a handler for the content, the handler of the extension still reads it.
        return HasTextExtension(detection) && (!hasExtensionHandler || TryResolveDetectedHandler(detection, pathInput, out _));
    }
}
