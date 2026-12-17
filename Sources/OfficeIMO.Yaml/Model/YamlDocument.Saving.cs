using OfficeIMO.Core.Internal;

namespace OfficeIMO.Yaml;

/// <summary>A run of output text: a range of a string, usually of the retained source.</summary>
internal readonly struct YamlTextSegment {
    public YamlTextSegment(string text, int start, int length) {
        Text = text;
        Start = start;
        Length = length;
    }

    public string Text { get; }
    public int Start { get; }
    public int Length { get; }
}

public sealed partial class YamlDocument {
    private System.IO.Stream? _destinationStream;

    private const int EncodeChunk = 8192;

    /// <summary>Saves the document to its <see cref="FilePath"/>, in the encoding it was loaded with. Untouched text is copied exactly.</summary>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and the comments a reformat dropped.</returns>
    public OfficeConversionReport Save(YamlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(AssociatedPath(), options, cancellationToken);

    /// <summary>
    /// Saves the document to a file in the encoding it was loaded with, and makes the file its <see cref="FilePath"/>.
    /// The file is replaced atomically, so a failed save leaves the old contents.
    /// </summary>
    /// <param name="path">The file to create or overwrite.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and the comments a reformat dropped.</returns>
    public OfficeConversionReport Save(string path, YamlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "YAML", new[] { ".yaml", ".yml" }, _path);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("YAML");
        string fullPath = Path.GetFullPath(path);
        YamlSaveOptions effective = YamlSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        List<YamlTextSegment> segments = CollectSegments(effective, saved);
        OfficeFileCommit.Write(fullPath, stream => {
            using var limited = new OfficeLimitedWriteStream(stream, effective.MaxOutputBytes, leaveOpen: true);
            Write(limited, segments);
        }, cancellationToken, conflict);
        _path = fullPath;
        _destinationStream = null;
        return saved.ToPath(fullPath, _parts.Count);
    }

    /// <summary>Saves the document to a stream in the encoding it was loaded with. The stream stays open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and the comments a reformat dropped.</returns>
    public OfficeConversionReport Save(Stream stream, YamlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RequireWritable(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("YAML");
        YamlSaveOptions effective = YamlSaveOptions.Snapshot(options);
        if (!_partsDirty && !effective.Reformat && _utf8 is { } input) {
            OfficeBoundedDocumentSave.EnsureWithinLimit(_utf8Length, effective);
            OfficeStreamWriter.WriteAllBytes(stream, new ArraySegment<byte>(input, 0, _utf8Length), cancellationToken);
        } else {
            List<YamlTextSegment> segments = CollectSegments(effective, saved);
            cancellationToken.ThrowIfCancellationRequested();
            OfficeStreamWriter.Write(stream, output => {
                using var limited = new OfficeLimitedWriteStream(output, effective.MaxOutputBytes, leaveOpen: true);
                Write(limited, segments);
            }, cancellationToken);
        }
        return saved.ToStream("YAML", _parts.Count);
    }

    /// <summary>Asynchronously saves the document to its <see cref="FilePath"/>, in the encoding it was loaded with. Untouched text is copied exactly.</summary>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and the comments a reformat dropped.</returns>
    public Task<OfficeConversionReport> SaveAsync(YamlSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(AssociatedPath(), options, cancellationToken);

    /// <summary>
    /// Asynchronously saves the document to a file in the encoding it was loaded with, and makes the file its <see cref="FilePath"/>.
    /// The file is replaced atomically, so a failed save leaves the old contents.
    /// </summary>
    /// <param name="path">The file to create or overwrite.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and the comments a reformat dropped.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, YamlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "YAML", new[] { ".yaml", ".yml" }, _path);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("YAML");
        string fullPath = Path.GetFullPath(path);
        YamlSaveOptions effective = YamlSaveOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(effective.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        List<YamlTextSegment> segments = CollectSegments(effective, saved);
        await OfficeFileCommit.WriteAsync(fullPath, async (stream, token) => {
            using var limited = new OfficeLimitedWriteStream(stream, effective.MaxOutputBytes, leaveOpen: true);
            await WriteAsync(limited, segments, token).ConfigureAwait(false);
        }, conflict, cancellationToken).ConfigureAwait(false);
        _path = fullPath;
        _destinationStream = null;
        return saved.ToPath(fullPath, _parts.Count);
    }

    /// <summary>Asynchronously saves the document to a stream in the encoding it was loaded with. The stream stays open.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and the comments a reformat dropped.</returns>
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, YamlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        RequireWritable(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("YAML");
        YamlSaveOptions effective = YamlSaveOptions.Snapshot(options);
        if (!_partsDirty && !effective.Reformat && _utf8 is { } input) {
            OfficeBoundedDocumentSave.EnsureWithinLimit(_utf8Length, effective);
            await OfficeStreamWriter.WriteAllAsync(stream, new MemoryStream(input, 0, _utf8Length, writable: false), cancellationToken).ConfigureAwait(false);
        } else {
            List<YamlTextSegment> segments = CollectSegments(effective, saved);
            cancellationToken.ThrowIfCancellationRequested();
            await OfficeStreamWriter.WriteAsync(stream, async (output, token) => {
                using var limited = new OfficeLimitedWriteStream(output, effective.MaxOutputBytes, leaveOpen: true);
                await WriteAsync(limited, segments, token).ConfigureAwait(false);
            }, cancellationToken).ConfigureAwait(false);
        }
        return saved.ToStream("YAML", _parts.Count);
    }

    /// <summary>Returns the document as bytes in the encoding it was loaded with.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(YamlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        using var stream = new MemoryStream();
        Save(stream, options, cancellationToken);
        return stream.ToArray();
    }

    private string AssociatedPath() =>
        _path ?? throw new InvalidOperationException("The document has no associated path; use Save(path) or Save(stream), or create it with Create(path).");

    /// <summary>
    /// Returns the document as YAML text, as <see cref="Save(Stream, YamlSaveOptions?, System.Threading.CancellationToken)"/> would write it. An unchanged
    /// document returns its source text: the string passed to <see cref="Parse"/>, or the decoded file or stream without
    /// its byte-order mark.
    /// </summary>
    public override string ToString() => PreservedText();

    /// <summary>Returns the document as YAML text with save settings; see <see cref="ToString()"/>.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    public string ToYaml(YamlSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options is null) return PreservedText();
        YamlSaveOptions effective = YamlSaveOptions.Snapshot(options);
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            // Finding the comments a reformat drops takes another read, so it happens only when a callback receives them.
            OfficeSaveReport? saved = options.OnReport == null ? null : new OfficeSaveReport("YAML");
            string text = OfficeOutputBytes.Check(effective.Reformat ? JoinSegments(CollectSegments(effective, saved)) : PreservedText(), null, effective);
            report = saved?.ToStream("YAML", _parts.Count)!;
            return text;
        });
    }

    private string PreservedText() {
        if (!_partsDirty) return _source;
        // The segments are consumed synchronously. Keep one small list per
        // thread, clearing all source references before making it available again.
        List<YamlTextSegment> segments = t_segments ?? new List<YamlTextSegment>();
        t_segments = null;
        try {
            return JoinSegments(new YamlSaveWalk(this, segments).Run());
        } finally {
            if (segments.Capacity <= 32 && t_segments is null) {
                segments.Clear();
                t_segments = segments;
            }
        }
    }

    [ThreadStatic] private static List<YamlTextSegment>? t_segments;

    private static string JoinSegments(List<YamlTextSegment> segments) {
        if (segments.Count == 1 && segments[0].Start == 0 && segments[0].Length == segments[0].Text.Length) return segments[0].Text;
        int length = 0;
        for (int i = 0; i < segments.Count; i++) length += segments[i].Length;
#if NET8_0_OR_GREATER
        // One allocation and one copy: a large edited document otherwise allocates its text twice on the large object heap.
        return string.Create(length, segments, static (span, parts) => {
            int offset = 0;
            for (int i = 0; i < parts.Count; i++) {
                YamlTextSegment segment = parts[i];
                segment.Text.AsSpan(segment.Start, segment.Length).CopyTo(span.Slice(offset));
                offset += segment.Length;
            }
        });
#else
        var text = new StringBuilder(length);
        for (int i = 0; i < segments.Count; i++) text.Append(segments[i].Text, segments[i].Start, segments[i].Length);
        return text.ToString();
#endif
    }

    /// <summary>
    /// Lists the output text: source ranges for everything clean, and emitted text for edits. An unchanged document is
    /// one range covering the whole source; a reformat writes everything through the emitter.
    /// </summary>
    internal List<YamlTextSegment> CollectSegments(YamlSaveOptions? options, OfficeSaveReport? saved = null) {
        if (options?.Reformat == true) {
            YamlWriterOptions layout = options.ResolveLayout(WriterOptions);
            layout.Validate();
            List<YamlTextSegment> reformatted = Reformat(layout, options.QuoteStyle, options.FinalNewline);
            if (options.LossPolicy == OfficeLossPolicy.Fail || saved != null) {
                saved ??= new OfficeSaveReport("YAML");
                AddLostComments(reformatted, saved);
                saved.ThrowIfRefused(options.LossPolicy, "Reformatting would drop comments, so nothing was written. Set YamlSaveOptions.LossPolicy to Report to accept that.");
            }
            return reformatted;
        }
        if (!_partsDirty) {
            var whole = new List<YamlTextSegment>(1);
            if (_source.Length > 0) whole.Add(new YamlTextSegment(_source, 0, _source.Length));
            return whole;
        }
        return new YamlSaveWalk(this).Run();
    }

    private List<YamlTextSegment> Reformat(YamlWriterOptions options, YamlStyle quoteStyle, bool finalNewline = true) {
        if (Dialect == YamlDialect.Unity) {
            throw new NotSupportedException("A Unity file cannot be reformatted: Unity reads only its own layout. Save it without YamlSaveOptions.Reformat to keep that layout and change only edited lines.");
        }
        var text = new StringWriter(CultureInfo.InvariantCulture);
        var emitter = new YamlEmitter(text, options) { QuoteOverride = quoteStyle, ExplicitEmptyKeys = true };
        for (int i = 0; i < _parts.Count; i++) YamlModelWriter.WritePart(emitter, _parts[i], marker: _parts[i].HasStartMarker || i > 0);
        if (_parts.Count > 0) emitter.Finish();
        emitter.Release();
        string output = text.ToString();
        if (!finalNewline) output = TrimFinalBreak(output);
        return new List<YamlTextSegment>(1) { new YamlTextSegment(output, 0, output.Length) };
    }

    /// <summary>Leaves out the final line break unless a block scalar at the end keeps it in its value.</summary>
    private static string TrimFinalBreak(string text) {
        string trimmed = YamlModelWriter.TrimFinalBreak(text);
        if (trimmed.Length == text.Length) return text;
        return YamlValueEquivalence.SameValues(text, trimmed, null) ? trimmed : text;
    }

    /// <summary>Blocks a reformat that writes fewer comments than a save that keeps the layout would.</summary>
    private void AddLostComments(List<YamlTextSegment> reformatted, OfficeSaveReport saved) {
        int lost = CommentCount(JoinSegments(CollectSegments(null))) - CommentCount(JoinSegments(reformatted));
        if (lost <= 0) return;
        saved.Add(new OfficeDiagnostic(OfficeDiagnosticCodes.ContentOmitted, OfficeDiagnosticSeverity.Warning,
            "Reformatting drops " + lost.ToString(CultureInfo.InvariantCulture) + " comment(s) it has no place for, such as those inside flow collections.",
            "Comments", "YAML", OfficeConversionLossKind.Omission));
    }

    private int CommentCount(string text) {
        if (text.IndexOf('#') < 0) return 0;
        // The text comes from a document that is already loaded, so its size was accepted then.
        using var reader = new YamlReader(text, new YamlReaderOptions {
            IncludeComments = true, Dialect = Dialect, Strict = Strict,
            MaxDepth = int.MaxValue, MaxNodes = int.MaxValue, MaxAliasExpansion = int.MaxValue, MaxScalarLength = int.MaxValue
        });
        int count = 0;
        while (reader.Read()) {
            if (reader.TokenType == YamlTokenType.Comment) count++;
        }
        return count;
    }

    /// <summary>Returns the input bytes when the output is the unchanged source of a document loaded from UTF-8 bytes.</summary>
    private byte[]? UnchangedInput(List<YamlTextSegment> segments) {
        byte[]? input = _utf8;
        if (input is null) return null;
        bool whole = segments.Count == 0
            ? _source.Length == 0
            : segments.Count == 1 && ReferenceEquals(segments[0].Text, _source) && segments[0].Start == 0 && segments[0].Length == _source.Length;
        return whole ? input : null;
    }

    private void Write(Stream stream, List<YamlTextSegment> segments) {
        if (UnchangedInput(segments) is { } input) {
            stream.Write(input, 0, _utf8Length);
            return;
        }
#if NET8_0_OR_GREATER
        byte[] output = Encode(segments, out int length);
        try {
            stream.Write(output, 0, length);
        } finally {
            ArrayPool<byte>.Shared.Return(output);
        }
#else
        Encoder encoder = YamlEncodingDetector.CreateEncoding(_encoding).GetEncoder();
        char[] chars = ArrayPool<char>.Shared.Rent(EncodeChunk);
        byte[] bytes = ArrayPool<byte>.Shared.Rent(EncodeChunk * 4 + 8);
        try {
            if (_byteOrderMark) {
                byte[] mark = YamlEncodingDetector.GetByteOrderMark(_encoding);
                stream.Write(mark, 0, mark.Length);
            }
            for (int s = 0; s < segments.Count; s++) {
                YamlTextSegment segment = segments[s];
                for (int offset = 0; offset < segment.Length; offset += EncodeChunk) {
                    int written = Encode(encoder, segment, offset, chars, bytes, flush: false);
                    stream.Write(bytes, 0, written);
                }
            }
            int tail = encoder.GetBytes(chars, 0, 0, bytes, 0, flush: true);
            if (tail > 0) stream.Write(bytes, 0, tail);
        } finally {
            ArrayPool<char>.Shared.Return(chars);
            ArrayPool<byte>.Shared.Return(bytes);
        }
#endif
    }

    private async Task WriteAsync(Stream stream, List<YamlTextSegment> segments, CancellationToken cancellationToken) {
        if (UnchangedInput(segments) is { } input) {
            await stream.WriteAsync(input, 0, _utf8Length, cancellationToken).ConfigureAwait(false);
            return;
        }
#if NET8_0_OR_GREATER
        byte[] output = Encode(segments, out int length);
        try {
            await stream.WriteAsync(output.AsMemory(0, length), cancellationToken).ConfigureAwait(false);
        } finally {
            ArrayPool<byte>.Shared.Return(output);
        }
#else
        Encoder encoder = YamlEncodingDetector.CreateEncoding(_encoding).GetEncoder();
        char[] chars = ArrayPool<char>.Shared.Rent(EncodeChunk);
        byte[] bytes = ArrayPool<byte>.Shared.Rent(EncodeChunk * 4 + 8);
        try {
            if (_byteOrderMark) {
                byte[] mark = YamlEncodingDetector.GetByteOrderMark(_encoding);
                await stream.WriteAsync(mark, 0, mark.Length, cancellationToken).ConfigureAwait(false);
            }
            for (int s = 0; s < segments.Count; s++) {
                YamlTextSegment segment = segments[s];
                for (int offset = 0; offset < segment.Length; offset += EncodeChunk) {
                    int written = Encode(encoder, segment, offset, chars, bytes, flush: false);
                    await stream.WriteAsync(bytes, 0, written, cancellationToken).ConfigureAwait(false);
                }
            }
            int tail = encoder.GetBytes(chars, 0, 0, bytes, 0, flush: true);
            if (tail > 0) await stream.WriteAsync(bytes, 0, tail, cancellationToken).ConfigureAwait(false);
        } finally {
            ArrayPool<char>.Shared.Return(chars);
            ArrayPool<byte>.Shared.Return(bytes);
        }
#endif
    }

#if NET8_0_OR_GREATER
    /// <summary>
    /// Encodes the whole output, byte-order mark included, into one pooled buffer, so the stream receives one write of
    /// the exact length: a <see cref="MemoryStream"/> then allocates its buffer once instead of doubling it. Segments
    /// end at node boundaries, never inside a surrogate pair, so each encodes on its own.
    /// </summary>
    private byte[] Encode(List<YamlTextSegment> segments, out int length) {
        Encoding encoding = YamlEncodingDetector.CreateEncoding(_encoding);
        byte[]? mark = _byteOrderMark ? YamlEncodingDetector.GetByteOrderMark(_encoding) : null;
        int markLength = mark?.Length ?? 0;
        // ASCII input: each character of the source is its byte, so untouched ranges are copied from the input.
        byte[]? ascii = _utf8 is { } input && _utf8Length - markLength == _source.Length ? input : null;
        long total = markLength;
        for (int i = 0; i < segments.Count; i++) {
            YamlTextSegment segment = segments[i];
            total += ascii is not null && ReferenceEquals(segment.Text, _source) ? segment.Length : encoding.GetByteCount(segment.Text.AsSpan(segment.Start, segment.Length));
        }
        if (total > Array.MaxLength) throw new InvalidOperationException("The document is too large to encode.");
        byte[] output = ArrayPool<byte>.Shared.Rent((int)Math.Max(total, 1));
        try {
            int offset = 0;
            if (mark is not null) {
                mark.CopyTo(output, 0);
                offset = mark.Length;
            }
            for (int i = 0; i < segments.Count; i++) {
                YamlTextSegment segment = segments[i];
                if (ascii is not null && ReferenceEquals(segment.Text, _source)) {
                    Buffer.BlockCopy(ascii, markLength + segment.Start, output, offset, segment.Length);
                    offset += segment.Length;
                } else {
                    offset += encoding.GetBytes(segment.Text.AsSpan(segment.Start, segment.Length), output.AsSpan(offset));
                }
            }
            length = offset;
            return output;
        } catch {
            ArrayPool<byte>.Shared.Return(output);
            throw;
        }
    }
#endif

#if !NET8_0_OR_GREATER
    private static int Encode(Encoder encoder, YamlTextSegment segment, int offset, char[] chars, byte[] bytes, bool flush) {
        int count = Math.Min(EncodeChunk, segment.Length - offset);
        segment.Text.CopyTo(segment.Start + offset, chars, 0, count);
        return encoder.GetBytes(chars, 0, count, bytes, 0, flush);
    }
#endif

    private static void RequireWritable(Stream stream) {
        if (stream is null) throw new ArgumentNullException(nameof(stream));
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
    }
}
