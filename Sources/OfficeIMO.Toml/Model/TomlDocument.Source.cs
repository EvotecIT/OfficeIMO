namespace OfficeIMO.Toml;

public sealed partial class TomlDocument {
    // Contiguous for text input and small files. Large byte inputs keep immutable
    // chunks until an operation needs the entire string for layout or editing.
    private object _sourceStorage;
    internal string _source {
        get {
            object storage = _sourceStorage;
            if (storage is string text) return text;
            string joined = string.Concat((string[])storage);
            _sourceStorage = joined;
            return joined;
        }
    }

    // 32K UTF-16 code units fit below the large object heap threshold. Keep
    // short inputs on the direct GetString path and bound the temporary rental.
    private const int SourceChunk = 32 * 1024;
    private const int ChunkedInputThreshold = 42_500;
    private const int MaxChunkedInput = 4 * 1024 * 1024;

    internal ReadOnlySpan<char> SourceSlice(int start, int length) {
        object storage = _sourceStorage;
        if (storage is string text) return text.AsSpan(start, length);
        return ChunkSlice((string[])storage, start, length);
    }

    private ReadOnlySpan<char> ChunkSlice(string[] chunks, int start, int length) {
        int index = start / SourceChunk;
        int offset = start % SourceChunk;
        string first = chunks[index];
        if (length <= first.Length - offset) return first.AsSpan(offset, length);
        int remainder = length - (first.Length - offset);
        // A scalar spanning three or more chunks needs contiguous text anyway.
        if (remainder > SourceChunk) return _source.AsSpan(start, length);
#if NET8_0_OR_GREATER
        return string.Concat(first.AsSpan(offset), chunks[index + 1].AsSpan(0, remainder)).AsSpan();
#else
        return _source.AsSpan(start, length);
#endif
    }

    internal List<TomlTextSegment> SourceSegments() {
        object storage = _sourceStorage;
        if (storage is string text) {
            var single = new List<TomlTextSegment>(1);
            if (text.Length != 0) single.Add(new TomlTextSegment(text, 0, text.Length));
            return single;
        }
        var chunks = (string[])storage;
        var segments = new List<TomlTextSegment>(chunks.Length);
        foreach (string chunk in chunks) segments.Add(new TomlTextSegment(chunk, 0, chunk.Length));
        return segments;
    }

#if NET8_0_OR_GREATER
    private static TomlDocument BuildChunked(ReadOnlySpan<byte> bytes, TomlLoadOptions options, CancellationToken cancellationToken) {
        bool bom = bytes.StartsWith(Utf8Bom);
        int offset = bom ? Utf8Bom.Length : 0;
        // Each UTF-8 byte yields at most one UTF-16 code unit. The reader borrows
        // this buffer during Populate only. Nodes keep offsets into the owned chunks.
        char[] chars = ArrayPool<char>.Shared.Rent(bytes.Length);
        try {
            int length;
            try {
                length = StrictUtf8.GetChars(bytes.Slice(offset), chars);
            } catch (DecoderFallbackException ex) {
                throw InvalidUtf8(bytes, offset, ex);
            }
            cancellationToken.ThrowIfCancellationRequested();
            // The save encoder spans segments, including a split surrogate pair.
            var chunks = new string[(length + SourceChunk - 1) / SourceChunk];
            for (int i = 0; i < chunks.Length; i++) {
                int start = i * SourceChunk;
                chunks[i] = new string(chars, start, Math.Min(SourceChunk, length - start));
            }
            var document = new TomlDocument(string.Empty, bom, filePath: null) { _sourceStorage = chunks };
            return Populate(document, chars.AsMemory(0, length), options, cancellationToken);
        } finally {
            ArrayPool<char>.Shared.Return(chars, clearArray: true);
        }
    }
#endif
}
