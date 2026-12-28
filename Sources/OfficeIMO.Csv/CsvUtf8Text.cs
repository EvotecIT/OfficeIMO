#if NET8_0_OR_GREATER
using System.Buffers;
using System.Text;
using System.Text.Unicode;

namespace OfficeIMO.Csv;

/// <summary>Text read from a <see cref="TextReader"/>, buffered as UTF-8 for the UTF-8 record reader.</summary>
internal sealed class CsvUtf8Text
{
    private const int CharacterCount = 16 * 1024;
    // Below the large object heap threshold, with room for the longest encoding of one read.
    private const int ChunkSize = 80 * 1024;
    private readonly List<ArraySegment<byte>> _chunks = new();

    /// <summary>
    /// Buffers the reader's remaining text. Returns null when the text has an unpaired surrogate, which UTF-8 cannot
    /// represent; the text read so far is then in <paramref name="text"/> and the reader is after it.
    /// </summary>
    internal static CsvUtf8Text? Read(TextReader reader, CsvLoadOptions options, StringBuilder text)
    {
        var content = new CsvUtf8Text();
        char[] characters = ArrayPool<char>.Shared.Rent(CharacterCount);
        try
        {
            byte[] chunk = Array.Empty<byte>();
            int used = 0;
            int kept = 0;
            long length = 0;
            while (true)
            {
                options.CancellationToken.ThrowIfCancellationRequested();
                int count = reader.Read(characters, kept, CharacterCount - kept);
                int available = kept + count;
                if (chunk.Length - used < available * 3)
                {
                    content.Add(chunk, used);
                    chunk = new byte[content._chunks.Count == 0 && available < CharacterCount / 4 ? CharacterCount : ChunkSize];
                    used = 0;
                }

                // A surrogate pair can continue in the next read.
                OperationStatus status = Utf8.FromUtf16(characters.AsSpan(0, available), chunk.AsSpan(used),
                    out int read, out int written, replaceInvalidSequences: false, isFinalBlock: count == 0);
                used += written;
                length += written;
                if (length > options.MaxInputBytes) throw CsvFile.SizeLimit(nameof(options.MaxInputBytes), options.MaxInputBytes);
                if (status == OperationStatus.InvalidData)
                {
                    content.Add(chunk, used);
                    text.Append(content).Append(characters, read, available - read);
                    return null;
                }

                kept = available - read;
                if (count == 0)
                {
                    content.Add(chunk, used);
                    return content;
                }

                characters.AsSpan(read, kept).CopyTo(characters);
            }
        }
        finally
        {
            ArrayPool<char>.Shared.Return(characters);
        }
    }

    private void Add(byte[] chunk, int length)
    {
        if (length > 0) _chunks.Add(new ArraySegment<byte>(chunk, 0, length));
    }

    /// <summary>Opens the text from its start.</summary>
    internal Stream OpenRead() => new ChunkStream(_chunks);

    public override string ToString()
    {
        // Every chunk ends with a complete character.
        var text = new StringBuilder();
        foreach (ArraySegment<byte> chunk in _chunks) text.Append(Encoding.UTF8.GetString(chunk));
        return text.ToString();
    }

    private sealed class ChunkStream(List<ArraySegment<byte>> chunks) : Stream
    {
        private int _chunk;
        private int _offset;

        public override int Read(Span<byte> buffer)
        {
            while (_chunk < chunks.Count)
            {
                ReadOnlySpan<byte> remaining = chunks[_chunk].AsSpan(_offset);
                if (remaining.IsEmpty)
                {
                    _chunk++;
                    _offset = 0;
                    continue;
                }

                int count = Math.Min(remaining.Length, buffer.Length);
                remaining.Slice(0, count).CopyTo(buffer);
                _offset += count;
                return count;
            }

            return 0;
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
#endif
