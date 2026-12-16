using OfficeIMO.Core.Internal;
namespace OfficeIMO.Toml;

public sealed partial class TomlDocument {
    private const int FileBufferSize = 81920;
    private static readonly UTF8Encoding StrictUtf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);

    /// <summary>
    /// Loads a TOML file. TOML is UTF-8; a UTF-8 byte-order mark is accepted and recorded so <see cref="Save(TomlSaveOptions?, System.Threading.CancellationToken)"/> writes
    /// it back. The path is remembered for <see cref="Save(TomlSaveOptions?, System.Threading.CancellationToken)"/>.
    /// </summary>
    /// <param name="path">The file to read.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed while reading and, at bounded intervals, while parsing.</param>
    /// <exception cref="TomlException">The input is not valid UTF-8 or TOML, or exceeds a limit.</exception>
#pragma warning disable RS0026 // Each overload takes a different required input, so calls stay unambiguous.
    public static TomlDocument Load(string path, TomlLoadOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, FileBufferSize, FileOptions.SequentialScan);
        TomlDocument document = Load(stream, options, cancellationToken);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Loads TOML from a caller-owned stream, reading from its current position to the end. The stream is not disposed.</summary>
    /// <param name="stream">A readable stream.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed while reading and, at bounded intervals, while parsing.</param>
    /// <exception cref="TomlException">The input is not valid UTF-8 or TOML, or exceeds a limit.</exception>
#pragma warning disable RS0026 // Each overload takes a different required input, so calls stay unambiguous.
    public static TomlDocument Load(Stream stream, TomlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Toml", options?.OnReport, () => {
#pragma warning restore RS0026
        options ??= TomlLoadOptions.Default;
        return ReadStream(stream, options, (bytes, settings) => FromBytes(bytes, settings, cancellationToken), cancellationToken);
    }, static document => document.Diagnostics);

    /// <summary>Reads a stream to its end and decodes it as <see cref="Load(Stream, TomlLoadOptions?, CancellationToken)"/> does, without parsing it.</summary>
    internal static string ReadText(Stream stream, TomlLoadOptions options, out bool byteOrderMark) {
        var result = ReadStream(stream, options, static (bytes, _) => (Text: Decode(bytes, out bool bom), Bom: bom));
        byteOrderMark = result.Bom;
        return result.Text;
    }

    private static T ReadStream<T>(Stream stream, TomlLoadOptions options, Func<ReadOnlyMemory<byte>, TomlLoadOptions, T> consume,
        CancellationToken cancellationToken = default) {
        RequireReadable(stream);
        byte[] buffer = ArrayPool<byte>.Shared.Rent(InitialCapacity(stream, options.MaxInputBytes));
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
            return consume(buffer.AsMemory(0, count), options);
        } finally {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    /// <summary>Loads a TOML file asynchronously; see <see cref="Load(string, TomlLoadOptions?, CancellationToken)"/>.</summary>
    /// <param name="path">The file to read.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed while reading and, at bounded intervals, while parsing.</param>
    /// <exception cref="TomlException">The input is not valid UTF-8 or TOML, or exceeds a limit.</exception>
    public static async Task<TomlDocument> LoadAsync(string path, TomlLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, FileBufferSize, FileOptions.Asynchronous | FileOptions.SequentialScan);
        TomlDocument document = await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Loads TOML from a caller-owned stream asynchronously; see <see cref="Load(Stream, TomlLoadOptions?, CancellationToken)"/>.</summary>
    /// <param name="stream">A readable stream. It is not disposed.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed while reading and, at bounded intervals, while parsing.</param>
    /// <exception cref="TomlException">The input is not valid UTF-8 or TOML, or exceeds a limit.</exception>
    public static Task<TomlDocument> LoadAsync(Stream stream, TomlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValueAsync("Toml", options?.OnReport, async () => {
        RequireReadable(stream);
        options ??= TomlLoadOptions.Default;
        byte[] buffer = ArrayPool<byte>.Shared.Rent(InitialCapacity(stream, options.MaxInputBytes));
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
            return FromBytes(buffer.AsMemory(0, count), options, cancellationToken);
        } finally {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }, static document => document.Diagnostics);

    /// <summary>
    /// Parses TOML text. The text is retained as is, so <see cref="ToString"/> returns it unchanged and
    /// <see cref="Save(Stream, TomlSaveOptions?, System.Threading.CancellationToken)"/> writes it as UTF-8 without a byte-order mark.
    /// </summary>
    /// <param name="text">The TOML text.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed at bounded intervals while parsing.</param>
    /// <exception cref="TomlException">The input is not valid TOML or exceeds a limit.</exception>
    public static TomlDocument Parse(string text, TomlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Toml", options?.OnReport, () => {
        if (text is null) throw new ArgumentNullException(nameof(text));
        options ??= TomlLoadOptions.Default;
        if (options.MaxInputBytes is long max && text.Length > max) {
            throw TomlLimit.Exceeded(nameof(TomlLoadOptions.MaxInputBytes), max, default);
        }
        return Build(text, byteOrderMark: false, options, cancellationToken);
    }, static document => document.Diagnostics);

    /// <summary>Loads UTF-8 bytes and preserves an optional byte-order mark when saving. The input memory is not retained.</summary>
    /// <param name="bytes">The bytes of one TOML document.</param>
    /// <param name="options">Load settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Observed at bounded intervals while parsing.</param>
    /// <exception cref="TomlException">The input is not valid UTF-8 or TOML, or exceeds a limit.</exception>
#pragma warning disable RS0026 // Each overload takes a different required input, so calls stay unambiguous.
    public static TomlDocument Load(ReadOnlyMemory<byte> bytes, TomlLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadValue("Toml", options?.OnReport, () => {
#pragma warning restore RS0026
        options ??= TomlLoadOptions.Default;
        CheckInputSize(bytes.Length, options);
        return FromBytes(bytes, options, cancellationToken);
    }, static document => document.Diagnostics);

    private static TomlDocument FromBytes(ReadOnlyMemory<byte> utf8, TomlLoadOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
#if NET8_0_OR_GREATER
        if (utf8.Length >= ChunkedInputThreshold && utf8.Length <= MaxChunkedInput) {
            return BuildChunked(utf8.Span, options, cancellationToken);
        }
#endif
        string text = Decode(utf8, out bool bom);
        return Build(text, bom, options, cancellationToken);
    }

    private static string Decode(ReadOnlyMemory<byte> utf8, out bool byteOrderMark) {
        ReadOnlySpan<byte> buffer = utf8.Span;
        int count = buffer.Length;
        byteOrderMark = count >= 3 && buffer[0] == 0xEF && buffer[1] == 0xBB && buffer[2] == 0xBF;
        int offset = byteOrderMark ? 3 : 0;
        try {
#if NET8_0_OR_GREATER
            return StrictUtf8.GetString(buffer.Slice(offset));
#else
            if (count == offset) return string.Empty;
            if (System.Runtime.InteropServices.MemoryMarshal.TryGetArray(utf8, out ArraySegment<byte> segment)) {
                return StrictUtf8.GetString(segment.Array!, segment.Offset + offset, count - offset);
            }
            return StrictUtf8.GetString(buffer.Slice(offset).ToArray());
#endif
        } catch (DecoderFallbackException ex) {
            throw InvalidUtf8(buffer, offset, ex);
        }
    }

    private static TomlException InvalidUtf8(ReadOnlySpan<byte> buffer, int offset, DecoderFallbackException ex) {
        // DecoderFallbackException.Index is not comparable across runtimes.
        int index = FirstInvalidUtf8(buffer, offset, buffer.Length);
        return new TomlException(TomlErrorCodes.InvalidEncoding, "The input is not valid UTF-8.", BytePosition(buffer, offset, index), ex);
    }

    /// <summary>Returns the index of the first byte that starts an invalid or truncated UTF-8 sequence.</summary>
    private static int FirstInvalidUtf8(ReadOnlySpan<byte> buffer, int start, int end) {
        int i = start;
        while (i < end) {
            byte lead = buffer[i];
            if (lead < 0x80) {
                i++;
                continue;
            }
            int need;
            byte low = 0x80, high = 0xBF;
            if (lead >= 0xC2 && lead <= 0xDF) {
                need = 1;
            } else if (lead >= 0xE0 && lead <= 0xEF) {
                need = 2;
                if (lead == 0xE0) low = 0xA0;
                else if (lead == 0xED) high = 0x9F;
            } else if (lead >= 0xF0 && lead <= 0xF4) {
                need = 3;
                if (lead == 0xF0) low = 0x90;
                else if (lead == 0xF4) high = 0x8F;
            } else {
                return i;
            }
            if (i + need >= end) return i;
            for (int j = 1; j <= need; j++) {
                byte next = buffer[i + j];
                if (j == 1 ? next < low || next > high : (next & 0xC0) != 0x80) return i;
            }
            i += need + 1;
        }
        return end;
    }

    /// <summary>Finds the line and column of an invalid byte, counting the UTF-16 code units decoded before it.</summary>
    private static OfficeTextPosition BytePosition(ReadOnlySpan<byte> buffer, int start, int index) {
        int line = 1, column = 1, offset = 0;
        for (int i = start; i < index && i < buffer.Length; i++) {
            byte b = buffer[i];
            if ((b & 0xC0) == 0x80) continue; // continuation byte
            int units = b >= 0xF0 ? 2 : 1; // four-byte sequences decode to a surrogate pair
            offset += units;
            if (b == (byte)'\n') {
                line++;
                column = 1;
            } else {
                column += units;
            }
        }
        return new OfficeTextPosition(offset, line, column);
    }

    private static TomlDocument Build(string text, bool byteOrderMark, TomlLoadOptions options, CancellationToken cancellationToken) {
        var document = new TomlDocument(text, byteOrderMark, filePath: null);
        return Populate(document, text.AsMemory(), options, cancellationToken);
    }

    private static TomlDocument Populate(TomlDocument document, ReadOnlyMemory<char> text, TomlLoadOptions options, CancellationToken cancellationToken) {
        var reader = new TomlReader(text, options.ReaderOptions, cancellationToken);
        new TomlTreeBuilder(document, options).Run(reader, text.Span);
        return document;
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
        if (count >= int.MaxValue - 64) throw TomlLimit.Exceeded("MaxInputLength", int.MaxValue - 64, new OfficeTextPosition(count, 0, 0));
        byte[] larger = ArrayPool<byte>.Shared.Rent((int)Math.Min((long)buffer.Length * 2, int.MaxValue - 64));
        Buffer.BlockCopy(buffer, 0, larger, 0, count);
        ArrayPool<byte>.Shared.Return(buffer);
        return larger;
    }

    private static void CheckInputSize(int count, TomlLoadOptions options) {
        if (options.MaxInputBytes is long max && count > max) {
            throw TomlLimit.Exceeded(nameof(TomlLoadOptions.MaxInputBytes), max, new OfficeTextPosition(max, 0, 0));
        }
    }
}
