namespace OfficeIMO.Toml;

public sealed partial class TomlDocument {
    // A string for text input. Byte input keeps immutable chunks, each a byte[] when it is all ASCII and a
    // string otherwise, until an operation needs the entire text for layout or editing.
    private object _sourceStorage;
    internal string _source {
        get {
            object storage = _sourceStorage;
            if (storage is string text) return text;
            string joined = Join((object[])storage);
            _sourceStorage = joined;
            return joined;
        }
    }

    // 32K UTF-16 code units fit below the large object heap threshold. The bound limits the temporary rental.
    private const int SourceChunk = 32 * 1024;
    private const int MaxChunkedInput = 4 * 1024 * 1024;

    // Holds the scalars worth decoding on the stack. Longer strings are created directly.
    internal const int SourceScratch = 64;

    /// <summary>Returns source text without a scratch buffer; joins the source when the range is not held as UTF-16 text.</summary>
    internal ReadOnlySpan<char> SourceSlice(int start, int length) {
        if (_sourceStorage is object[] chunks && start / SourceChunk < chunks.Length && chunks[start / SourceChunk] is string chunk) {
            int offset = start % SourceChunk;
            if (length <= chunk.Length - offset) return chunk.AsSpan(offset, length);
        }
        return _source.AsSpan(start, length);
    }

    /// <summary>Returns source text, decoding a short range into <paramref name="scratch"/> when it is held as bytes.</summary>
    internal ReadOnlySpan<char> SourceSlice(int start, int length, Span<char> scratch) {
        // An empty string has nothing to decode and must not join the source.
        if (length == 0) return default;
        if (_sourceStorage is object[] chunks) {
            int index = start / SourceChunk, offset = start % SourceChunk;
            bool crosses = offset + length > SourceChunk;
            if (crosses || chunks[index] is byte[]) {
                if (length > scratch.Length) return SourceString(start, length).AsSpan();
                scratch = scratch.Slice(0, length);
                if (crosses) CopyTo(chunks, start, scratch);
                else Widen(((byte[])chunks[index]).AsSpan(offset, length), scratch);
                return scratch;
            }
        }
        return SourceSlice(start, length);
    }

    /// <summary>Creates a string from source text without joining the source.</summary>
    internal string SourceString(int start, int length) {
        object storage = _sourceStorage;
        return storage is string text ? text.Substring(start, length) : CreateString((object[])storage, start, length);
    }

    private static string Join(object[] chunks) {
        if (chunks.Length == 0) return string.Empty;
        object last = chunks[chunks.Length - 1];
        int lastLength = last is byte[] ascii ? ascii.Length : ((string)last).Length;
        return CreateString(chunks, 0, (chunks.Length - 1) * SourceChunk + lastLength);
    }

    private static string CreateString(object[] chunks, int start, int length) {
#if NET8_0_OR_GREATER
        return string.Create(length, (chunks, start), static (target, source) => CopyTo(source.chunks, source.start, target));
#else
        var target = new char[length];
        CopyTo(chunks, start, target);
        return new string(target);
#endif
    }

    private static void CopyTo(object[] chunks, int start, Span<char> target) {
        while (target.Length != 0) {
            object chunk = chunks[start / SourceChunk];
            int offset = start % SourceChunk;
            int count = Math.Min(target.Length, SourceChunk - offset);
            if (chunk is byte[] ascii) Widen(ascii.AsSpan(offset, count), target);
            else ((string)chunk).AsSpan(offset, count).CopyTo(target);
            start += count;
            target = target.Slice(count);
        }
    }

    private static void Widen(ReadOnlySpan<byte> ascii, Span<char> target) {
#if NET8_0_OR_GREATER
        System.Text.Ascii.ToUtf16(ascii, target, out _);
#else
        for (int i = 0; i < ascii.Length; i++) target[i] = (char)ascii[i];
#endif
    }

    internal List<TomlTextSegment> SourceSegments() {
        object storage = _sourceStorage;
        if (storage is string text) {
            var single = new List<TomlTextSegment>(1);
            if (text.Length != 0) single.Add(new TomlTextSegment(text, 0, text.Length));
            return single;
        }
        var chunks = (object[])storage;
        var segments = new List<TomlTextSegment>(chunks.Length);
        foreach (object chunk in chunks) {
            segments.Add(chunk is byte[] ascii ? new TomlTextSegment(ascii) : new TomlTextSegment((string)chunk, 0, ((string)chunk).Length));
        }
        return segments;
    }

#if NET8_0_OR_GREATER
    private static TomlDocument BuildChunked(ReadOnlySpan<byte> bytes, TomlLoadOptions options, CancellationToken cancellationToken) {
        bool bom = bytes.StartsWith(Utf8Bom);
        int offset = bom ? Utf8Bom.Length : 0;
        ReadOnlySpan<byte> content = bytes.Slice(offset);
        // Each UTF-8 byte yields at most one UTF-16 code unit. The reader borrows
        // this buffer during Populate only. Nodes keep offsets into the owned chunks.
        char[] chars = ArrayPool<char>.Shared.Rent(bytes.Length);
        try {
            int length;
            try {
                length = StrictUtf8.GetChars(content, chars);
            } catch (DecoderFallbackException ex) {
                throw InvalidUtf8(bytes, offset, ex);
            }
            cancellationToken.ThrowIfCancellationRequested();
            // Every character came from one byte, so chunks can be copied from the input at the same offsets.
            bool ascii = length == content.Length;
            var chunks = new object[(length + SourceChunk - 1) / SourceChunk];
            for (int i = 0; i < chunks.Length; i++) {
                int start = i * SourceChunk;
                ReadOnlySpan<char> text = chars.AsSpan(start, Math.Min(SourceChunk, length - start));
                if (ascii) {
                    chunks[i] = content.Slice(start, text.Length).ToArray();
                } else if (System.Text.Ascii.IsValid(text)) {
                    var chunk = new byte[text.Length];
                    Encoding.ASCII.GetBytes(text, chunk);
                    chunks[i] = chunk;
                } else {
                    chunks[i] = new string(text);
                }
            }
            var document = new TomlDocument(string.Empty, bom, filePath: null) { _sourceStorage = chunks };
            return Populate(document, chars.AsMemory(0, length), options, cancellationToken);
        } finally {
            // Leave no document text in the shared pool.
            chars.AsSpan(0, bytes.Length).Clear();
            ArrayPool<char>.Shared.Return(chars);
        }
    }
#endif
}
