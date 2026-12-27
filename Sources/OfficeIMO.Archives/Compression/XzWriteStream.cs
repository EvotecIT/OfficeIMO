using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one CRC-32 checked XZ stream without seeking or spooling: one LZMA2 block, or one block per part when
/// the input is encoded in independent parts.</summary>
internal sealed class XzWriteStream : CompressionWriteStream {
    // A part's Block Header is at most 24 bytes; the part's output starts with this much room for it.
    private const int HeaderRoom = 24;
    // Magic, stream flags (Check ID 1), and CRC-32 of the flags.
    private static readonly byte[] StreamHeader = { 0xfd, 0x37, 0x7a, 0x58, 0x5a, 0x00, 0x00, 0x01, 0x69, 0x22, 0xde, 0x36 };
    private readonly CancellationToken _token;
    private readonly ArchiveCompressionLevel _level;
    private readonly byte[]? _input;
    private readonly ArchiveEncoderCache? _encoders;
    private readonly byte[]? _blockHeader;
    private readonly byte[] _fields = new byte[24];
    // Unpadded and uncompressed size of each Block, for the Index.
    private readonly List<(long Unpadded, long Plain)> _records = new();
    private readonly ArchivePartPipeline<PartEncoder>? _parts;
    private LzmaArchiveEncoder? _encoder;
    private int _buffered;
    private long _packedBytes;
    private long _plainBytes;
    private uint _blockCrc = OfficeCrc32.Begin();

    internal XzWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level, CancellationToken token = default,
        ArchivePartEncoding parts = default, long expectedBytes = long.MaxValue, ArchiveEncoderCache? encoders = null)
        : base("XZ", destination, leaveOpen) {
        _token = token;
        _level = level;
        _token.ThrowIfCancellationRequested();
        if (parts.Enabled) {
            _parts = new ArchivePartPipeline<PartEncoder>(parts.PartSize, parts.MaxDegreeOfParallelism,
                () => new PartEncoder(_level), EncodePart, EmitPart, token);
        } else {
            _encoders = encoders;
            byte[]? input = null;
            _encoder = encoders?.TakeLzma(out input);
            if (_encoder == null) _encoder = new LzmaArchiveEncoder(level, expectedBytes: expectedBytes);
            else _encoder.Restart(expectedBytes);
            _input = input ?? new byte[_encoder.ChunkBytes];
            _blockHeader = CreateBlockHeader(_encoder.DictionaryProperty, null, null);
        }
        Destination.Write(StreamHeader, 0, StreamHeader.Length);
    }

    protected override void WriteCore(byte[] buffer, int offset, int count) {
        if (_parts != null) {
            _parts.Write(buffer, offset, count);
            return;
        }
        while (count > 0) {
            _token.ThrowIfCancellationRequested();
            int take = Math.Min(count, _input!.Length - _buffered);
            Buffer.BlockCopy(buffer, offset, _input, _buffered, take);
            _buffered += take;
            offset += take;
            count -= take;
            if (_buffered == _input.Length) WriteChunk();
        }
    }

    protected override void FinishCore() {
        _token.ThrowIfCancellationRequested();
        if (_parts != null) _parts.Finish();
        if (_buffered != 0) WriteChunk();
        _token.ThrowIfCancellationRequested();
        if (_plainBytes != 0) WriteBlockTrailer();
        _token.ThrowIfCancellationRequested();
        WriteIndexAndFooter();
    }

    protected override void Release(bool completed) {
        if (completed && _encoder != null && _encoders != null) _encoders.Return(_encoder, _input!);
        else _encoder?.Dispose();
        _encoder = null;
        _parts?.Dispose();
    }

    /// <summary>A Block Header with one LZMA2 filter and, when given, the Compressed and Uncompressed Size fields.</summary>
    private static byte[] CreateBlockHeader(byte dictionaryProperty, long? packed, long? plain) {
        var header = new byte[HeaderRoom];
        int cursor = 2;
        if (packed.HasValue) {
            header[1] |= 0x40;
            cursor = WriteVli(header, cursor, packed.Value);
        }
        if (plain.HasValue) {
            header[1] |= 0x80;
            cursor = WriteVli(header, cursor, plain.Value);
        }
        header[cursor++] = 0x21;
        header[cursor++] = 1;
        header[cursor++] = dictionaryProperty;
        cursor += Padding(cursor);
        header[0] = (byte)(cursor / 4);
        ArchiveLittleEndian.Write32(header, cursor, OfficeCrc32.Compute(header, 0, cursor));
        Array.Resize(ref header, cursor + 4);
        return header;
    }

    private void WriteChunk() {
        if (_plainBytes == 0) Destination.Write(_blockHeader!, 0, _blockHeader!.Length);
        _plainBytes = checked(_plainBytes + _buffered);
        _packedBytes = checked(_packedBytes + _encoder!.WriteChunk(Destination, _input!, _buffered, _token));
        _blockCrc = OfficeCrc32.Append(_blockCrc, _input!, 0, _buffered);
        _buffered = 0;
    }

    private void WriteBlockTrailer() {
        _packedBytes = checked(_packedBytes + 1);
        Destination.WriteByte(0); // LZMA2 end marker is part of Compressed Data.
        int padding = Padding(_packedBytes); // The Block Header is already aligned.
        Array.Clear(_fields, 0, padding);
        ArchiveLittleEndian.Write32(_fields, padding, OfficeCrc32.Complete(_blockCrc));
        Destination.Write(_fields, 0, padding + 4);
        _records.Add((checked(_blockHeader!.Length + _packedBytes + 4), _plainBytes));
    }

    /// <summary>Encodes one part as a complete Block: header with both sizes, LZMA2 data with its end marker, padding and
    /// the CRC-32 of the part. Returns where the Block starts in <paramref name="output"/> and its unpadded size.</summary>
    private static long EncodePart(PartEncoder part, byte[] input, int count, MemoryStream output, CancellationToken token) {
        LzmaArchiveEncoder encoder = part.Encoder;
        output.Write(part.Chunk, 0, HeaderRoom);
        for (int offset = 0; offset < count;) {
            token.ThrowIfCancellationRequested();
            int take = Math.Min(part.Chunk.Length, count - offset);
            Buffer.BlockCopy(input, offset, part.Chunk, 0, take);
            encoder.WriteChunk(output, part.Chunk, take, token);
            offset += take;
        }
        encoder.Finish(output);
        long packed = output.Length - HeaderRoom;
        byte[] header = CreateBlockHeader(DictionaryProperty(encoder.DictionaryBytes, count), packed, count);
        int start = HeaderRoom - header.Length;
        Buffer.BlockCopy(header, 0, output.GetBuffer(), start, header.Length);
        for (int padding = Padding(packed); padding > 0; padding--) output.WriteByte(0);
        var check = new byte[4];
        ArchiveLittleEndian.Write32(check, 0, OfficeCrc32.Compute(input, 0, count));
        output.Write(check, 0, 4);
        long unpadded = header.Length + packed + 4;
        return unpadded << 8 | (uint)start;
    }

    private void EmitPart(MemoryStream output, byte[] input, int count, long result) {
        int start = (int)(result & 0xFF);
        Destination.Write(output.GetBuffer(), start, (int)output.Length - start);
        _records.Add((result >> 8, count));
    }

    /// <summary>The level's dictionary, or the smallest power of two from 4 KiB that holds a shorter part, since no match
    /// reaches farther back than the part's start.</summary>
    private static byte DictionaryProperty(int dictionary, int count) {
        while (dictionary > 4096 && dictionary / 2 >= count) dictionary /= 2;
        int log = 0;
        for (int bytes = dictionary; bytes > 1; bytes >>= 1) log++;
        return (byte)(2 * (log - 12));
    }

    private void WriteIndexAndFooter() {
        using var index = new MemoryStream();
        var vli = new byte[10];
        index.WriteByte(0);
        index.Write(vli, 0, WriteVli(vli, 0, _records.Count));
        foreach ((long unpadded, long plain) in _records) {
            index.Write(vli, 0, WriteVli(vli, 0, unpadded));
            index.Write(vli, 0, WriteVli(vli, 0, plain));
        }
        for (int padding = Padding(index.Length); padding > 0; padding--) index.WriteByte(0);
        ArchiveLittleEndian.Write32(vli, 0, OfficeCrc32.Compute(index.GetBuffer(), 0, (int)index.Length));
        index.Write(vli, 0, 4);
        int indexSize = (int)index.Length;
        Destination.Write(index.GetBuffer(), 0, indexSize);

        _token.ThrowIfCancellationRequested();
        ArchiveLittleEndian.Write32(_fields, 4, (uint)(indexSize / 4 - 1));
        _fields[8] = StreamHeader[6];
        _fields[9] = StreamHeader[7];
        _fields[10] = (byte)'Y';
        _fields[11] = (byte)'Z';
        ArchiveLittleEndian.Write32(_fields, 0, OfficeCrc32.Compute(_fields, 4, 6));
        Destination.Write(_fields, 0, 12);
    }

    private static int WriteVli(byte[] target, int offset, long value) {
        while (value >= 0x80) {
            target[offset++] = (byte)(0x80 | (value & 0x7f));
            value >>= 7;
        }
        target[offset++] = (byte)value;
        return offset;
    }

    private static int Padding(long size) => (int)((4 - size % 4) % 4);

    /// <summary>One thread's LZMA2 encoder and the chunk buffer it reads a part through.</summary>
    private sealed class PartEncoder : IDisposable {
        internal PartEncoder(ArchiveCompressionLevel level) {
            Encoder = new LzmaArchiveEncoder(level);
            Chunk = new byte[Encoder.ChunkBytes];
        }

        internal LzmaArchiveEncoder Encoder { get; }
        internal byte[] Chunk { get; }

        public void Dispose() => Encoder.Dispose();
    }
}
