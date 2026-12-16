using OfficeIMO.Core.Internal;
namespace OfficeIMO.Yaml;

public sealed partial class YamlDocument {
    private const int FileBufferSize = 81920;

    /// <summary>
    /// Loads a YAML file. The encoding (UTF-8, UTF-16 or UTF-32, either byte order) is detected from a byte-order mark or
    /// the first bytes as the YAML specification requires, and recorded so <see cref="Save(string, YamlSaveOptions?, System.Threading.CancellationToken)"/> reproduces it.
    /// </summary>
    /// <param name="path">The file to read.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <exception cref="YamlException">The input is malformed, not valid in its encoding, or exceeds a limit.</exception>
    /// <param name="cancellationToken">Observed while reading and, at bounded intervals, while parsing.</param>
    public static YamlDocument Load(string path, YamlLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, FileBufferSize, FileOptions.SequentialScan);
        YamlDocument document = Load(stream, options, cancellationToken);
        document._path = Path.GetFullPath(path);
        return document;
    }

    /// <summary>
    /// Loads YAML from a caller-owned stream, reading from its current position to the end. The encoding is detected as
    /// for <see cref="Load(string, YamlLoadOptions?, CancellationToken)"/>. The stream is not disposed.
    /// </summary>
    /// <param name="stream">A readable stream.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <exception cref="YamlException">The input is malformed, not valid in its encoding, or exceeds a limit.</exception>
    /// <param name="cancellationToken">Observed between reads and, at bounded intervals, while parsing.</param>
    public static YamlDocument Load(Stream stream, YamlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Yaml", options?.OnReport, () => {
        RequireReadable(stream);
        options ??= YamlLoadOptions.Default;
        byte[]? buffer = ArrayPool<byte>.Shared.Rent(InitialCapacity(stream, options.MaxInputBytes));
        try {
            int count = 0;
            while (true) {
                if (count == buffer.Length) buffer = Grow(buffer, count);
                cancellationToken.ThrowIfCancellationRequested();
                int read = stream.Read(buffer, count, StructuredInputWindow.ReadSize(buffer.Length - count, count, options.MaxInputBytes));
                if (read <= 0) break;
                count += read;
                CheckInputSize(count, options);
            }
            YamlDocument document = FromBytes(buffer, count, options, cancellationToken);
            if (document._utf8 == buffer) buffer = null;
            return document;
        } finally {
            if (buffer is not null) ArrayPool<byte>.Shared.Return(buffer);
        }
    }, static document => document.Diagnostics);

    /// <summary>Loads a YAML file asynchronously; see <see cref="Load(string, YamlLoadOptions?, CancellationToken)"/>.</summary>
    /// <param name="path">The file to read.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed while reading and, at bounded intervals, while parsing.</param>
    /// <exception cref="YamlException">The input is malformed, not valid in its encoding, or exceeds a limit.</exception>
    public static async Task<YamlDocument> LoadAsync(string path, YamlLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, FileBufferSize, FileOptions.Asynchronous | FileOptions.SequentialScan);
        YamlDocument document = await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        document._path = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Loads YAML from a caller-owned stream asynchronously; see <see cref="Load(Stream, YamlLoadOptions?, CancellationToken)"/>.</summary>
    /// <param name="stream">A readable stream. It is not disposed.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed while reading and, at bounded intervals, while parsing.</param>
    /// <exception cref="YamlException">The input is malformed, not valid in its encoding, or exceeds a limit.</exception>
    public static Task<YamlDocument> LoadAsync(Stream stream, YamlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValueAsync("Yaml", options?.OnReport, async () => {
        RequireReadable(stream);
        options ??= YamlLoadOptions.Default;
        byte[]? buffer = ArrayPool<byte>.Shared.Rent(InitialCapacity(stream, options.MaxInputBytes));
        try {
            int count = 0;
            while (true) {
                if (count == buffer.Length) buffer = Grow(buffer, count);
                cancellationToken.ThrowIfCancellationRequested();
                int read = await stream.ReadAsync(buffer, count, StructuredInputWindow.ReadSize(buffer.Length - count, count, options.MaxInputBytes), cancellationToken).ConfigureAwait(false);
                if (read <= 0) break;
                count += read;
                CheckInputSize(count, options);
            }
            YamlDocument document = FromBytes(buffer, count, options, cancellationToken);
            if (document._utf8 == buffer) buffer = null;
            return document;
        } finally {
            if (buffer is not null) ArrayPool<byte>.Shared.Return(buffer);
        }
    }, static document => document.Diagnostics);

    /// <summary>
    /// Parses YAML text. The text is retained as is, so <see cref="ToString()"/> returns it unchanged and
    /// <see cref="Save(Stream, YamlSaveOptions?, System.Threading.CancellationToken)"/> writes it as UTF-8 without adding a byte-order mark.
    /// </summary>
    /// <param name="text">The YAML text.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <exception cref="YamlException">The input is malformed or exceeds a limit.</exception>
    /// <param name="cancellationToken">Checked at bounded intervals while parsing.</param>
    public static YamlDocument Parse(string text, YamlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Yaml", options?.OnReport, () => {
        if (text is null) throw new ArgumentNullException(nameof(text));
        return Build(text, YamlTextEncoding.Utf8, byteOrderMark: false, options ?? YamlLoadOptions.Default, cancellationToken);
    }, static document => document.Diagnostics);

    /// <summary>
    /// Decodes and loads a pooled byte buffer. A UTF-8 document keeps the buffer, which <see cref="Dispose"/> returns,
    /// so an unchanged save writes the input bytes as they are and an edited save of ASCII text copies its untouched
    /// ranges instead of encoding them again.
    /// </summary>
    private static YamlDocument FromBytes(byte[] buffer, int count, YamlLoadOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string text = YamlEncodingDetector.Decode(buffer, count, out YamlTextEncoding encoding, out bool byteOrderMark);
        YamlDocument document = Build(text, encoding, byteOrderMark, options, cancellationToken);
        if (encoding == YamlTextEncoding.Utf8) {
            document._utf8 = buffer;
            document._utf8Length = count;
        }
        return document;
    }

    private static YamlDocument Build(string text, YamlTextEncoding encoding, bool byteOrderMark, YamlLoadOptions options, CancellationToken cancellationToken, IReadOnlyList<YamlSchema>? partSchemas = null) {
        var document = new YamlDocument(text, encoding, byteOrderMark, options.EffectiveDuplicateKeys, options.Strict) { Dialect = options.Dialect };
        document._loadSchema = options.Schema;
        var table = new YamlNodeTable(text);
        document._table = table;
        bool built = false;
        try {
            YamlReader.ReadDocument(document, options, table, partSchemas, cancellationToken);
            built = true;
        } catch (YamlException exception) when (exception.AttachSource(text)) {
            throw;
        } catch (OfficeLimitExceededException exception) when (YamlLimit.AttachSource(exception, text)) {
            throw;
        } finally {
            if (!built) table.Release();
        }
        return document;
    }

    /// <summary>
    /// Loads a second document from this one's saved text, each part read under the schema of this one's part (a part
    /// added in code reads as core even in a document loaded under YAML 1.1), for an edit that must succeed as a whole:
    /// the edit runs on the copy first, so a failure leaves this document unchanged. Limits do not apply, since the text
    /// already loaded once.
    /// </summary>
    internal YamlDocument LoadCopy() {
        var options = new YamlLoadOptions {
            Schema = _loadSchema,
            Dialect = Dialect,
            Strict = Strict,
            DuplicateKeys = DuplicateKeys,
            MaxDepth = int.MaxValue,
            MaxNodes = int.MaxValue,
            MaxAliasExpansion = int.MaxValue,
            MaxScalarLength = int.MaxValue
        };
        var schemas = new YamlSchema[_parts.Count];
        for (int i = 0; i < schemas.Length; i++) schemas[i] = _parts[i].Schema;
        return Build(ToString(), YamlTextEncoding.Utf8, byteOrderMark: false, options, CancellationToken.None, schemas);
    }

    private static void RequireReadable(Stream stream) {
        if (stream is null) throw new ArgumentNullException(nameof(stream));
        if (!stream.CanRead) throw new ArgumentException("The stream must be readable.", nameof(stream));
    }

    private static int InitialCapacity(Stream stream, long? limit) {
        long remaining = stream.CanSeek ? stream.Length - stream.Position : FileBufferSize - 1;
        int capacity = remaining <= 0 ? 256 : remaining >= int.MaxValue - 64 ? FileBufferSize : (int)remaining + 1;
        return StructuredInputWindow.ReadSize(capacity, 0, limit);
    }

    private static byte[] Grow(byte[] buffer, int count) {
        if (count >= int.MaxValue - 64) throw YamlLimit.Exceeded("MaxInputLength", int.MaxValue - 64, new OfficeTextPosition(count, 0, 0));
        byte[] larger = ArrayPool<byte>.Shared.Rent((int)Math.Min((long)buffer.Length * 2, int.MaxValue - 64));
        Buffer.BlockCopy(buffer, 0, larger, 0, count);
        ArrayPool<byte>.Shared.Return(buffer);
        return larger;
    }

    private static void CheckInputSize(int count, YamlLoadOptions options) {
        if (options.MaxInputBytes is long max && count > max) {
            throw YamlLimit.Exceeded(nameof(YamlLoadOptions.MaxInputBytes), max, new OfficeTextPosition(max, 0, 0));
        }
    }
}
