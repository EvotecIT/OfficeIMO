namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one checksummed streaming frame, with block boundaries independent of the caller's write sizes.</summary>
/// <remarks>
/// Until the first block is complete the bytes wait in a small buffer, so a frame that is one short block sizes its
/// encoder to it. After that, writes go straight into the encoder's history. When the input is encoded in independent
/// parts, each part is a run of blocks that refers to nothing before it, and an empty raw block ends the frame. With a
/// seek table each part is instead a whole frame that declares its size, and the table follows the last frame.
/// </remarks>
internal sealed class ZstandardWriteStream : Stream, IAbortableWriteStream {
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly XxHash64 _checksum = new();
    private readonly ArchiveCompressionLevel _level;
    private readonly int _window;
    private readonly int _blockSize;
    private readonly byte[] _header = new byte[4];
    private readonly ArchivePartPipeline<PartEncoder>? _parts;
    // One entry per frame when the output carries a seek table: compressed size, decompressed size and checksum.
    private readonly List<(uint Compressed, uint Plain, uint Checksum)>? _frames;
    private readonly byte _windowDescriptor;
    private readonly ZstandardDictionaryData? _dictionary;
    // The first block, before the encoder exists, grown as it fills so a small frame costs no full block.
    private byte[]? _first;
    private ZstandardBlockEncoder? _encoder;
    private readonly ArchiveEncoderCache? _encoders;
    private const int MinimumFirstBlock = 4096;
    private int _count;
    private bool _faulted;
    private bool _disposed;

    internal ZstandardWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level,
        ArchivePartEncoding parts = default, CancellationToken token = default, ZstandardDictionaryData? dictionary = null,
        ArchiveEncoderCache? encoders = null) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination;
        _leaveOpen = leaveOpen;
        _level = ArchiveCompressionLevels.Validate(level);
        // A dictionary is history before the frame, which a part after the first could not reach.
        if (dictionary != null && parts.Enabled) throw new ArgumentException("A Zstandard dictionary can't be combined with PartSize.", nameof(parts));
        _dictionary = dictionary;
        _encoders = encoders;
        int windowLog = _level switch {
            ArchiveCompressionLevel.Fastest => 16,
            ArchiveCompressionLevel.Fast => 18,
            ArchiveCompressionLevel.Best => 22,
            ArchiveCompressionLevel.Smallest => 23,
            _ => 21
        };
        // No match in a part reaches back past its start, so the window can be no larger than a part; the encoder keeps
        // its matches inside the smaller window.
        while (parts.Enabled && windowLog > 16 && 1 << windowLog > parts.PartSize) windowLog--;
        _window = 1 << windowLog;
        _blockSize = Math.Min(_window, ZstandardBlockEncoder.MaximumBlockCapacity);
        if (parts.Enabled) {
            _parts = new ArchivePartPipeline<PartEncoder>(parts.PartSize, parts.MaxDegreeOfParallelism,
                () => new PartEncoder(new ZstandardBlockEncoder(_window, _blockSize, _level)), EncodePart, EmitPart, token);
        }
        _windowDescriptor = (byte)((windowLog - 10) << 3);
        if (parts.Enabled && parts.SeekTable) {
            _frames = new List<(uint, uint, uint)>();
            return;
        }
        // RFC 8878 frame header without a declared source length, with a content checksum and, for a dictionary that has
        // one, the dictionary ID in as few bytes as hold it.
        uint id = dictionary?.Id ?? 0;
        int idBytes = id == 0 ? 0 : id <= byte.MaxValue ? 1 : id <= ushort.MaxValue ? 2 : 4;
        var header = new byte[6 + idBytes];
        header[0] = 0x28; header[1] = 0xB5; header[2] = 0x2F; header[3] = 0xFD;
        header[4] = (byte)(0x04 | (idBytes == 4 ? 3 : idBytes));
        header[5] = _windowDescriptor;
        for (int index = 0; index < idBytes; index++) header[6 + index] = (byte)(id >> (8 * index));
        _destination.Write(header, 0, header.Length);
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_disposed && !_faulted;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();

    public override void Flush() {
        EnsureWritable();
        try {
            _destination.Flush();
        } catch {
            _faulted = true;
            throw;
        }
    }

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        if (count > buffer.Length - offset) throw new ArgumentException("The offset and count exceed the source buffer.");
        try {
            if (_parts != null) {
                _parts.Write(buffer, offset, count);
                return;
            }
            while (count > 0) {
                ArraySegment<byte> target = Target(count);
                int take = Math.Min(count, _blockSize - _count);
                Buffer.BlockCopy(buffer, offset, target.Array!, target.Offset + _count, take);
                _count += take;
                offset += take;
                count -= take;
                if (_count == _blockSize) EmitBlock(final: false);
            }
        } catch {
            _faulted = true;
            throw;
        }
    }

    /// <summary>Reads <paramref name="source"/> to its end straight into the block buffer.</summary>
    internal void WriteFrom(Stream source, CancellationToken cancellationToken) {
        EnsureWritable();
        try {
            if (_parts != null) {
                _parts.WriteFrom(source);
                return;
            }
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                // A source that knows its length needs no more room than that; one byte shows its end.
                ArraySegment<byte> target = Target(source.CanSeek ? (int)Math.Max(1, Math.Min(_blockSize, source.Length - source.Position)) : _blockSize);
                int read = source.Read(target.Array!, target.Offset + _count, Math.Min(_blockSize, target.Count) - _count);
                // A cancellation requested during the read stops before the block it filled is written.
                cancellationToken.ThrowIfCancellationRequested();
                if (read == 0) return;
                _count += read;
                if (_count == _blockSize) EmitBlock(final: false);
            }
        } catch {
            _faulted = true;
            throw;
        }
    }

    public void Abort() {
        _faulted = true;
        _parts?.Dispose();
    }

    protected override void Dispose(bool disposing) {
        if (!disposing || _disposed) return;
        _disposed = true;
        ZstandardBlockEncoder? finished = null;
        try {
            if (!_faulted) {
                if (_frames != null) {
                    _parts!.Finish();
                    FinishSeekable();
                } else if (_parts != null) {
                    _parts.Finish();
                    WriteBlockHeader(0, 0, final: true);
                } else {
                    EmitBlock(final: true);
                }
                if (_frames == null) {
                    StoreHeader(_header, unchecked((uint)_checksum.Complete()));
                    _destination.Write(_header, 0, 4);
                }
                finished = _encoder;
            }
        } finally {
            _encoder?.ReleaseHistory();
            if (finished != null) _encoders?.Return(finished);
            _parts?.Dispose();
            if (!_leaveOpen) _destination.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>Encodes one part as blocks that never refer to an earlier part. Without a seek table none of them ends
    /// the frame; with one the part is a whole frame, and the result is its content checksum.</summary>
    private long EncodePart(PartEncoder part, byte[] input, int count, MemoryStream output, CancellationToken token) {
        ZstandardBlockEncoder encoder = part.Encoder;
        encoder.StartIndependentPart();
        bool frame = _frames != null;
        if (frame) WriteFrameHeader(output, count);
        for (int offset = 0; offset < count;) {
            token.ThrowIfCancellationRequested();
            int length = Math.Min(_blockSize, count - offset);
            ArraySegment<byte> target = encoder.Input;
            Buffer.BlockCopy(input, offset, target.Array!, target.Offset, length);
            bool uniform = length > 1 && IsUniform(target.Array!, target.Offset, length);
            int encoded = length >= 4 ? encoder.Encode(length, uniform) : 0;
            bool final = frame && offset + length == count;
            if (uniform) {
                WriteBlockHeader(output, 1, length, final);
                output.WriteByte(input[offset]);
            } else if (encoded > 0) {
                WriteBlockHeader(output, 2, encoded, final);
                output.Write(encoder.Payload, 0, encoded);
            } else {
                WriteBlockHeader(output, 0, length, final);
                output.Write(input, offset, length);
            }
            offset += length;
        }
        if (!frame) return 0;
        uint checksum = unchecked((uint)XxHash64.Compute(input, 0, count));
        WriteUInt32(output, checksum);
        return checksum;
    }

    private void EmitPart(MemoryStream output, byte[] input, int count, long result) {
        if (_frames != null) {
            AddFrame(output.Length, count, (uint)result);
        } else {
            _checksum.Append(input, 0, count);
        }
        _destination.Write(output.GetBuffer(), 0, (int)output.Length);
    }

    /// <summary>RFC 8878 frame header that declares the frame's content size in 4 bytes, with a window descriptor and a
    /// content checksum.</summary>
    private void WriteFrameHeader(MemoryStream output, int contentSize) {
        WriteUInt32(output, 0xFD2FB528);
        output.WriteByte(0x84);
        output.WriteByte(_windowDescriptor);
        WriteUInt32(output, (uint)contentSize);
    }

    private void AddFrame(long compressed, int plain, uint checksum) {
        // Frame_Size is 4 bytes: 12 bytes per entry plus the 9-byte footer.
        if (_frames!.Count >= (uint.MaxValue - 9) / 12) throw new InvalidOperationException("A Zstandard seek table holds at most "
            + (uint.MaxValue - 9) / 12 + " frames; use a larger PartSize.");
        _frames.Add(((uint)compressed, (uint)plain, checksum));
    }

    /// <summary>Writes an empty frame when the input was empty, then the seek table: a skippable frame with one entry per
    /// frame and a footer that ends with the seekable magic number.</summary>
    private void FinishSeekable() {
        var table = new MemoryStream();
        if (_frames!.Count == 0) {
            WriteFrameHeader(table, 0);
            WriteBlockHeader(table, 0, 0, final: true);
            uint empty = unchecked((uint)XxHash64.Compute(Array.Empty<byte>(), 0, 0));
            WriteUInt32(table, empty);
            AddFrame(table.Length, 0, empty);
        }
        WriteUInt32(table, ZstandardSeekTable.SkippableMagic);
        WriteUInt32(table, (uint)(_frames.Count * 12 + ZstandardSeekTable.FooterSize));
        foreach (var (compressed, plain, checksum) in _frames) {
            WriteUInt32(table, compressed);
            WriteUInt32(table, plain);
            WriteUInt32(table, checksum);
        }
        WriteUInt32(table, (uint)_frames.Count);
        table.WriteByte(ZstandardSeekTable.ChecksumFlag);
        WriteUInt32(table, ZstandardSeekTable.SeekableMagic);
        _destination.Write(table.GetBuffer(), 0, (int)table.Length);
    }

    private static void WriteUInt32(MemoryStream output, uint value) {
        output.WriteByte((byte)value);
        output.WriteByte((byte)(value >> 8));
        output.WriteByte((byte)(value >> 16));
        output.WriteByte((byte)(value >> 24));
    }

    /// <summary>The block being filled, with room for the next <paramref name="count"/> bytes as far as the block has it.</summary>
    private ArraySegment<byte> Target(int count) {
        if (_encoder != null) return _encoder.Input;
        int needed = count > _blockSize - _count ? _blockSize : _count + count;
        if (_first == null || _first.Length < needed)
            Array.Resize(ref _first, Math.Min(_blockSize, Math.Max(needed, Math.Max(MinimumFirstBlock, 2 * _count))));
        return new ArraySegment<byte>(_first!);
    }

    private void EmitBlock(bool final) {
        ArraySegment<byte> block = Target(0);
        byte[] data = block.Array!;
        int start = block.Offset;
        _checksum.Append(data, start, _count);
        bool uniform = _count > 1 && IsUniform(data, start, _count);
        int encoded = 0;
        if (_count >= 4 && !(uniform && final)) {
            if (_encoder == null) {
                int capacity = _blockSize;
                if (final) {
                    capacity = 4;
                    while (capacity < _count) capacity <<= 1;
                }
                _encoder = _encoders?.TakeZstandard();
                if (_encoder == null) _encoder = new ZstandardBlockEncoder(_window, capacity, _level, _dictionary) { PoolHistory = _level == ArchiveCompressionLevel.Default };
                else _encoder.Restart(capacity);
                ArraySegment<byte> input = _encoder.Input;
                Buffer.BlockCopy(data, start, input.Array!, input.Offset, _count);
                _first = null;
                data = input.Array!;
                start = input.Offset;
            }
            encoded = _encoder.Encode(_count, uniform);
        }
        if (uniform) {
            WriteBlockHeader(1, _count, final);
            _destination.Write(data, start, 1);
        } else if (encoded > 0) {
            WriteBlockHeader(2, encoded, final);
            _destination.Write(_encoder!.Payload, 0, encoded);
        } else {
            WriteBlockHeader(0, _count, final);
            _destination.Write(data, start, _count);
        }
        _count = 0;
    }

    /// <summary>Whether every byte equals the first, compared as overlapping runs so the check is vectorized.</summary>
    private static bool IsUniform(byte[] data, int start, int count) {
        // Most blocks differ at the ends or the middle, which settles it without reading the block.
        byte first = data[start];
        if (data[start + count - 1] != first || data[start + count / 2] != first) return false;
        return data.AsSpan(start, count - 1).SequenceEqual(data.AsSpan(start + 1, count - 1));
    }

    private void WriteBlockHeader(int type, int count, bool final) {
        StoreHeader(_header, (uint)((count << 3) | (type << 1) | (final ? 1 : 0)));
        _destination.Write(_header, 0, 3);
    }

    private static void WriteBlockHeader(MemoryStream output, int type, int count, bool final) {
        uint word = (uint)((count << 3) | (type << 1) | (final ? 1 : 0));
        output.WriteByte((byte)word);
        output.WriteByte((byte)(word >> 8));
        output.WriteByte((byte)(word >> 16));
    }

    private static void StoreHeader(byte[] header, uint word) {
        header[0] = (byte)word;
        header[1] = (byte)(word >> 8);
        header[2] = (byte)(word >> 16);
        header[3] = (byte)(word >> 24);
    }

    private void EnsureWritable() {
        if (_disposed) throw new ObjectDisposedException(nameof(ZstandardWriteStream));
        if (_faulted) throw new InvalidOperationException("A previous write failed; the Zstandard frame is incomplete.");
    }

    /// <summary>One thread's block encoder, restarted for each part.</summary>
    private sealed class PartEncoder : IDisposable {
        internal PartEncoder(ZstandardBlockEncoder encoder) => Encoder = encoder;

        internal ZstandardBlockEncoder Encoder { get; }

        public void Dispose() { }
    }
}
