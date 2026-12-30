namespace OfficeIMO.Html;

public sealed partial class HtmlConversionDocument {
    /// <summary>Loads and parses an HTML file.</summary>
    /// <param name="path">HTML file to read.</param>
    /// <param name="options">Parsing, trust and input encoding options. <see langword="null"/> uses the default options; pass <see cref="HtmlLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Token that cancels reading and parsing.</param>
    public static HtmlConversionDocument Load(string path, HtmlLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return Load(stream, WithPathBaseUri(path, options), cancellationToken);
    }

    /// <summary>Loads and parses HTML from a caller-owned stream.</summary>
    /// <param name="stream">Readable stream with the HTML bytes. It is left open.</param>
    /// <param name="options">Parsing, trust and input encoding options. <see langword="null"/> uses the default options; pass <see cref="HtmlLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Token that cancels reading and parsing.</param>
    public static HtmlConversionDocument Load(Stream stream, HtmlLoadOptions? options = null, CancellationToken cancellationToken = default) {
        HtmlLoadOptions resolved = (options ?? new HtmlLoadOptions()).Clone();
        resolved.Validate();
        cancellationToken.ThrowIfCancellationRequested();
        string html = ReadText(stream, resolved.Encoding, resolved.Limits, resolved.EncodingProvider);
        return Parse(html, resolved, cancellationToken);
    }

    /// <summary>Asynchronously loads and parses an HTML file.</summary>
    /// <param name="path">HTML file to read.</param>
    /// <param name="options">Parsing, trust and input encoding options. <see langword="null"/> uses the default options; pass <see cref="HtmlLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Token that cancels reading and parsing.</param>
    public static async Task<HtmlConversionDocument> LoadAsync(
        string path,
        HtmlLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, true);
        return await LoadAsync(stream, WithPathBaseUri(path, options), cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously loads and parses HTML from a caller-owned stream.</summary>
    /// <param name="stream">Readable stream with the HTML bytes. It is left open.</param>
    /// <param name="options">Parsing, trust and input encoding options. <see langword="null"/> uses the default options; pass <see cref="HtmlLoadOptions.UntrustedDefaults"/> for uploaded files.</param>
    /// <param name="cancellationToken">Token that cancels reading and parsing.</param>
    public static async Task<HtmlConversionDocument> LoadAsync(
        Stream stream,
        HtmlLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        HtmlLoadOptions resolved = (options ?? new HtmlLoadOptions()).Clone();
        resolved.Validate();
        string html = await ReadTextAsync(stream, resolved.Encoding, resolved.Limits, resolved.EncodingProvider, cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        return Parse(html, resolved, cancellationToken);
    }

    private static string ReadText(Stream stream, Encoding? encoding, HtmlConversionLimits limits, Dom.IHtmlEncodingProvider encodingProvider) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
        long position = stream.CanSeek ? stream.Position : 0;
        try {
            if (stream.CanSeek) stream.Position = 0;
            Stream input = new HtmlTextEncodingResolver(encodingProvider, limits.MaxInputCharacters).PrepareHtmlStream(stream, encoding, out Encoding resolvedEncoding);
            if (stream.CanSeek) stream.Position = 0;
            using var reader = new StreamReader(input, resolvedEncoding, encoding == null, 1024, true);
            var builder = new StringBuilder();
            var buffer = new char[4096];
            int read;
            while ((read = reader.Read(buffer, 0, buffer.Length)) > 0) {
                ReserveSourceCharacters(builder.Length, read, limits);
                builder.Append(buffer, 0, read);
            }

            return builder.ToString();
        } finally {
            if (stream.CanSeek) stream.Position = position;
        }
    }

    private static async Task<string> ReadTextAsync(Stream stream, Encoding? encoding, HtmlConversionLimits limits, Dom.IHtmlEncodingProvider encodingProvider, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
        long position = stream.CanSeek ? stream.Position : 0;
        try {
            if (stream.CanSeek) stream.Position = 0;
            (Stream input, Encoding resolvedEncoding) = await new HtmlTextEncodingResolver(encodingProvider, limits.MaxInputCharacters)
                .PrepareHtmlStreamAsync(stream, encoding, cancellationToken)
                .ConfigureAwait(false);
            if (stream.CanSeek) stream.Position = 0;
            using var reader = new StreamReader(input, resolvedEncoding, encoding == null, 1024, true);
            var builder = new StringBuilder();
            var buffer = new char[4096];
            while (true) {
#if NET8_0_OR_GREATER
                int read = await reader.ReadAsync(buffer.AsMemory(0, buffer.Length), cancellationToken).ConfigureAwait(false);
#else
                int read = await reader.ReadAsync(buffer, 0, buffer.Length).ConfigureAwait(false);
#endif
                cancellationToken.ThrowIfCancellationRequested();
                if (read == 0) return builder.ToString();
                ReserveSourceCharacters(builder.Length, read, limits);
                builder.Append(buffer, 0, read);
            }
        } finally {
            if (stream.CanSeek) stream.Position = position;
        }
    }

    private static void ReserveSourceCharacters(int current, int additional, HtmlConversionLimits limits) {
        if (!limits.MaxInputCharacters.HasValue || additional <= limits.MaxInputCharacters.Value - current) return;
        throw HtmlDomLimit.Exceeded(
            HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded,
            "HTML source length exceeded the configured conversion limit while reading the input stream.",
            nameof(HtmlConversionLimits.MaxInputCharacters),
            (long)current + additional,
            limits.MaxInputCharacters.Value);
    }

    private static HtmlLoadOptions WithPathBaseUri(string path, HtmlLoadOptions? options) {
        HtmlLoadOptions resolved = options?.Clone() ?? new HtmlLoadOptions();
        Uri source = CreateFileUri(Path.GetFullPath(path));
        resolved.BaseUri ??= source;
        resolved.SourceFileUri = source;
        return resolved;
    }

    // A file URI made directly from a path decodes %XX sequences in it, so a folder named "report%41" would
    // become "reportA". Escaping the percent sign keeps the path exactly as it is on disk.
    internal static Uri CreateFileUri(string fullPath) {
        // A Windows extended-length or device path (\\?\C:\..., \\?\UNC\server\share\...) names the same file as
        // its plain form, which is the only form a file URI can hold.
        if (Path.DirectorySeparatorChar == '\\' && (fullPath.StartsWith(@"\\?\", StringComparison.Ordinal) || fullPath.StartsWith(@"\\.\", StringComparison.Ordinal))) {
            string rest = fullPath.Substring(4);
            if (rest.StartsWith(@"UNC\", StringComparison.OrdinalIgnoreCase)) fullPath = @"\\" + rest.Substring(4);
            else if (rest.Length >= 2 && rest[1] == ':') fullPath = rest;
        }
        if (fullPath.IndexOf('%') < 0) return new Uri(fullPath);
        string path = Path.DirectorySeparatorChar == '\\' ? fullPath.Replace('\\', '/') : fullPath;
        var builder = new UriBuilder(Uri.UriSchemeFile, string.Empty);
        if (path.StartsWith("//", StringComparison.Ordinal)) {
            int shareStart = path.IndexOf('/', 2);
            builder.Host = shareStart < 0 ? path.Substring(2) : path.Substring(2, shareStart - 2);
            path = shareStart < 0 ? "/" : path.Substring(shareStart);
        }
        builder.Path = path.Replace("%", "%25").Replace("#", "%23").Replace("?", "%3F");
        return builder.Uri;
    }
}
