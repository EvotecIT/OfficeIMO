#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Toml;

public sealed partial class TomlDocument {
    private System.IO.Stream? _destinationStream;

    private const int EncodeChunk = 8192;
    private static readonly byte[] Utf8Bom = { 0xEF, 0xBB, 0xBF };

    /// <summary>Saves the document to the file it was loaded from or created for.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A TOML save drops nothing.</returns>
    /// <exception cref="InvalidOperationException">The document was parsed from text or a stream and has no file path.</exception>
    public OfficeConversionReport Save(TomlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The document has no file path; pass a path or a stream."), options, cancellationToken);

    /// <summary>
    /// Saves the document to a file as UTF-8, with a byte-order mark when the input had one, and makes the file its
    /// <see cref="FilePath"/>. The file is replaced atomically, so a failed save leaves the old contents. An unchanged
    /// document reproduces the loaded bytes exactly.
    /// </summary>
    /// <param name="path">The file to create or overwrite.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A TOML save drops nothing.</returns>
    public OfficeConversionReport Save(string path, TomlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "TOML", new[] { ".toml" }, FilePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("TOML");
        TomlSaveOptions effective = TomlSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        string fullPath = Path.GetFullPath(path);
        List<TomlTextSegment> segments = TomlRendering.Collect(this);
        OfficeFileCommit.Write(fullPath, stream => {
            using var limited = new OfficeLimitedWriteStream(stream, effective.MaxOutputBytes, leaveOpen: true);
            Write(limited, segments);
        }, cancellationToken, conflict);
        FilePath = fullPath;
        _destinationStream = null;
        return saved.ToPath(fullPath, 1);
    }

    /// <summary>Saves the document to a stream as UTF-8, with a byte-order mark when the input had one. The stream stays open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A TOML save drops nothing.</returns>
    public OfficeConversionReport Save(Stream stream, TomlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RequireWritable(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("TOML");
        TomlSaveOptions effective = TomlSaveOptions.Snapshot(options);
        var content = TomlRendering.Collect(this);
        OfficeStreamWriter.Write(stream, output => {
            using var limited = new OfficeLimitedWriteStream(output, effective.MaxOutputBytes, leaveOpen: true);
            Write(limited, content);
        }, cancellationToken);
        return saved.ToStream("TOML", 1);
    }

    /// <summary>Asynchronously saves the document to the file it was loaded from or created for.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A TOML save drops nothing.</returns>
    /// <exception cref="InvalidOperationException">The document was parsed from text or a stream and has no file path.</exception>
    public Task<OfficeConversionReport> SaveAsync(TomlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no file path; pass a path or a stream."), options, cancellationToken);

    /// <summary>
    /// Asynchronously saves the document to a file as UTF-8, with a byte-order mark when the input had one, and makes the file its
    /// <see cref="FilePath"/>. The file is replaced atomically, so a failed save leaves the old contents. An unchanged
    /// document reproduces the loaded bytes exactly.
    /// </summary>
    /// <param name="path">The file to create or overwrite.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A TOML save drops nothing.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, TomlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "TOML", new[] { ".toml" }, FilePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("TOML");
        TomlSaveOptions effective = TomlSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        string fullPath = Path.GetFullPath(path);
        List<TomlTextSegment> segments = TomlRendering.Collect(this);
        await OfficeFileCommit.WriteAsync(fullPath, async (stream, token) => {
            using var limited = new OfficeLimitedWriteStream(stream, effective.MaxOutputBytes, leaveOpen: true);
            await WriteAsync(limited, segments, token).ConfigureAwait(false);
        }, conflict, cancellationToken).ConfigureAwait(false);
        FilePath = fullPath;
        _destinationStream = null;
        return saved.ToPath(fullPath, 1);
    }

    /// <summary>Asynchronously saves the document to a stream as UTF-8, with a byte-order mark when the input had one. The stream stays open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A TOML save drops nothing.</returns>
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, TomlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RequireWritable(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("TOML");
        TomlSaveOptions effective = TomlSaveOptions.Snapshot(options);
        var content = TomlRendering.Collect(this);
        await OfficeStreamWriter.WriteAsync(stream, async (output, token) => {
            using var limited = new OfficeLimitedWriteStream(output, effective.MaxOutputBytes, leaveOpen: true);
            await WriteAsync(limited, content, token).ConfigureAwait(false);
        }, cancellationToken).ConfigureAwait(false);
        return saved.ToStream("TOML", 1);
    }

    /// <summary>Returns the document as UTF-8 bytes, with a byte-order mark when the input had one.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(TomlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        using var stream = new MemoryStream();
        Save(stream, options, cancellationToken);
        return stream.ToArray();
    }

    /// <summary>
    /// Returns the document as TOML text. An unchanged document returns its source text: the string passed to
    /// <see cref="Parse"/>, or the decoded file or stream without its byte-order mark.
    /// </summary>
    public override string ToString() {
        if ((_root._state & TomlNodeState.Changed) == 0) return _source;
        List<TomlTextSegment> segments = TomlRendering.Collect(this);
        if (segments.Count == 1 && segments[0].Start == 0 && segments[0].Length == segments[0].Text.Length) return segments[0].Text;
        var text = new StringBuilder(_source.Length + 64);
        for (int i = 0; i < segments.Count; i++) text.Append(segments[i].Text, segments[i].Start, segments[i].Length);
        return text.ToString();
    }

    /// <summary>Returns the document as TOML text with save settings; see <see cref="ToString()"/>.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    public string ToToml(TomlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options is null) return ToString();
        TomlSaveOptions effective = TomlSaveOptions.Snapshot(options);
        return OfficeReportDelivery.Complete(options, "TOML", () => OfficeOutputBytes.Check(ToString(), null, effective));
    }

    private void Write(Stream stream, List<TomlTextSegment> segments) {
        Encoder encoder = StrictUtf8.GetEncoder();
        char[] chars = ArrayPool<char>.Shared.Rent(EncodeChunk);
        byte[] bytes = ArrayPool<byte>.Shared.Rent(EncodeChunk * 3 + 8);
        try {
            if (_byteOrderMark) stream.Write(Utf8Bom, 0, Utf8Bom.Length);
            for (int s = 0; s < segments.Count; s++) {
                TomlTextSegment segment = segments[s];
                for (int offset = 0; offset < segment.Length; offset += EncodeChunk) {
                    int written = Encode(encoder, segment, offset, chars, bytes);
                    stream.Write(bytes, 0, written);
                }
            }
            int tail = encoder.GetBytes(chars, 0, 0, bytes, 0, flush: true);
            if (tail > 0) stream.Write(bytes, 0, tail);
        } finally {
            ArrayPool<char>.Shared.Return(chars);
            ArrayPool<byte>.Shared.Return(bytes);
        }
    }

    private async Task WriteAsync(Stream stream, List<TomlTextSegment> segments, CancellationToken cancellationToken) {
        Encoder encoder = StrictUtf8.GetEncoder();
        char[] chars = ArrayPool<char>.Shared.Rent(EncodeChunk);
        byte[] bytes = ArrayPool<byte>.Shared.Rent(EncodeChunk * 3 + 8);
        try {
            if (_byteOrderMark) await stream.WriteAsync(Utf8Bom, 0, Utf8Bom.Length, cancellationToken).ConfigureAwait(false);
            for (int s = 0; s < segments.Count; s++) {
                TomlTextSegment segment = segments[s];
                for (int offset = 0; offset < segment.Length; offset += EncodeChunk) {
                    int written = Encode(encoder, segment, offset, chars, bytes);
                    await stream.WriteAsync(bytes, 0, written, cancellationToken).ConfigureAwait(false);
                }
            }
            int tail = encoder.GetBytes(chars, 0, 0, bytes, 0, flush: true);
            if (tail > 0) await stream.WriteAsync(bytes, 0, tail, cancellationToken).ConfigureAwait(false);
        } finally {
            ArrayPool<char>.Shared.Return(chars);
            ArrayPool<byte>.Shared.Return(bytes);
        }
    }

    private static int Encode(Encoder encoder, TomlTextSegment segment, int offset, char[] chars, byte[] bytes) {
        int count = Math.Min(EncodeChunk, segment.Length - offset);
        if (segment.Ascii != null) {
            Buffer.BlockCopy(segment.Ascii, offset, bytes, 0, count);
            return count;
        }
        segment.Text.CopyTo(segment.Start + offset, chars, 0, count);
        return encoder.GetBytes(chars, 0, count, bytes, 0, flush: false);
    }

    private static void RequireWritable(Stream stream) {
        if (stream is null) throw new ArgumentNullException(nameof(stream));
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
    }
}
