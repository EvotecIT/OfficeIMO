using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Compression;

/// <summary>Decodes Zstandard frames (RFC 8878) from a stream into a destination stream.</summary>
/// <remarks>History starts at the dictionary plus two maximum-size blocks and grows only as output is produced, towards the
/// dictionary plus the window plus spare room of half of both (at least two blocks), so a slide happens at most once per
/// half window. While it grows, the old and new buffers briefly coexist. Every structure is validated before it is used and errors name the input offset.</remarks>
internal sealed partial class ZstandardDecoder {
    internal const string FormatName = "Zstandard";
    internal const uint FrameMagic = 0xFD2FB528;
    internal const uint SkippableMagicMask = 0xFFFFFFF0;
    internal const uint SkippableMagic = 0x184D2A50;
    private const int MaxBlockSize = 128 * 1024;
    private const long MaxHistoryBytes = int.MaxValue - 64;
    private const int LiteralLengthMaxSymbol = 35;
    private const int MatchLengthMaxSymbol = 52;
    private const int OffsetMaxSymbol = 31;

    private readonly Stream _source;
    private readonly Stream _destination;
    private readonly ZstandardDecoderSettings _settings;
    // Copies read and write whole words, so they touch up to 31 bytes past the end of the content.
    private const int Slack = 32;
    private const int LargestPooledHistory = 4 * 1024 * 1024;
    // Sized by the blocks seen, so a small frame costs no full block.
    private byte[] _block = Array.Empty<byte>();
    private byte[] _literals = Array.Empty<byte>();
    private readonly byte[] _small = new byte[8];
    private readonly byte[] _one = new byte[1];
    private readonly int[] _repeats = new int[3];
    private readonly ZstandardBackwardBits _bits = new();
    private readonly XxHash64 _checksum = new();
    // The first history comes from the shared pool and can be longer than the size this decoder uses of it.
    private byte[] _history = Array.Empty<byte>();
    private int _historySize;
    private int _historyUsed;
    private bool _historyRented;
    private long _offset;
    private long _total;

    // Frame state.
    private ZstandardHuffmanTable? _huffman;
    private ZstandardFseTable? _literalLengths;
    private ZstandardFseTable? _offsets;
    private ZstandardFseTable? _matchLengths;
    private long _window;
    private long _capacity;
    private int _blockMaximum;
    private int _dictionaryLength;
    private int _position;
    private long _frameProduced;
    private long _contentSize;
    private bool _hasChecksum;
    private long _blockOffset;
    // Where the block being decoded starts in the history.
    private int _blockStart;
    // Whether the history is the destination's own buffer, which then takes exactly the declared content.
    private bool _direct;
    // TAR content of up to this many bytes stays in the history, as one array that needn't be copied into the destination.
    private int _keepLimit;
    private bool _keeping;
    // How much of the destination's own buffer holds complete blocks.
    private int _published;

    private ZstandardDecoder(Stream source, Stream destination, ZstandardDecoderSettings settings) {
        _source = source;
        _destination = destination;
        _settings = settings;
    }

    internal static ZstandardDecodeResult Decode(Stream source, Stream destination, ZstandardDecoderSettings settings) =>
        new ZstandardDecoder(source, destination, settings).DecodeAndRelease();

    /// <summary>Decodes a stream that is expected to hold a TAR. When it is one frame of at most <paramref name="keepLimit"/>
    /// bytes that starts with a TAR header, it is returned in <paramref name="kept"/> and nothing is written to
    /// <paramref name="destination"/>; <paramref name="kept"/> has no array otherwise.</summary>
    internal static ZstandardDecodeResult DecodeTar(Stream source, Stream destination, ZstandardDecoderSettings settings,
        int keepLimit, out ArraySegment<byte> kept) {
        var decoder = new ZstandardDecoder(source, destination, settings) { _keepLimit = keepLimit };
        kept = default;
        ZstandardDecodeResult result = decoder.DecodeAndRelease();
        if (decoder._keeping) kept = new ArraySegment<byte>(decoder._history, 0, decoder._position);
        return result;
    }

    private ZstandardDecodeResult DecodeAndRelease() {
        bool completed = false;
        try {
            ZstandardDecodeResult result = DecodeAll();
            completed = true;
            return result;
        } finally {
            // A failed block can have been decoded in full without being published.
            if (_direct) ClearBehindContent(completed ? Slack : _blockMaximum + Slack);
            // Members share the array, so it holds little more than the content.
            if (completed && _keeping && (_historyRented || _position < _history.Length / 4 * 3)) {
                byte[] content = ArchiveBuffers.Allocate(_position);
                Buffer.BlockCopy(_history, 0, content, 0, _position);
                ReleaseHistory(_position + Slack);
                _history = content;
            } else if (!completed || !_keeping) {
                // A failed block can have written past the last complete one, so then everything is cleared.
                ReleaseHistory(completed ? Math.Max(_historyUsed, _position) + Slack : int.MaxValue);
            }
            ReleaseSequenceEntries();
        }
    }

    /// <summary>Clears what decoding left behind the content in the destination's own buffer. Copies run up to
    /// <see cref="Slack"/> bytes past the end of a block.</summary>
    private void ClearBehindContent(int count) => Array.Clear(_history, _published, Math.Min(_history.Length - _published, count));

    private static byte[] AllocateHistory(int size, out bool rented) {
        rented = size <= LargestPooledHistory;
        return rented ? System.Buffers.ArrayPool<byte>.Shared.Rent(size) : ArchiveBuffers.Allocate(size);
    }

    /// <summary>Returns a pooled history without the decoded content it held.</summary>
    private void ReleaseHistory(int used) {
        byte[] history = _history;
        _history = Array.Empty<byte>();
        if (!_historyRented) return;
        _historyRented = false;
        Array.Clear(history, 0, Math.Min(history.Length, used));
        System.Buffers.ArrayPool<byte>.Shared.Return(history);
    }

    private static void Hold(ref byte[] buffer, int size) {
        if (buffer.Length < size + Slack) buffer = ArchiveBuffers.Allocate(Math.Max(size, Math.Min(2 * buffer.Length, MaxBlockSize)) + Slack);
    }

    internal static OfficeInvalidFileException Corrupt(long offset, string expected) => ArchiveCorruption.Create(FormatName, offset, expected);

    internal static int HighBit(uint value) {
#if NET8_0_OR_GREATER
        return System.Numerics.BitOperations.Log2(value);
#else
        int bit = 0;
        while ((value >>= 1) != 0) bit++;
        return bit;
#endif
    }

    private ZstandardDecodeResult DecodeAll() {
        long frames = 0, skippable = 0;
        bool checksummed = true;
        while (true) {
            _settings.CancellationToken.ThrowIfCancellationRequested();
            long frameOffset = _offset;
            int read = ReadUpTo(_small, 4);
            if (read == 0) {
                if (frames + skippable == 0) throw Corrupt(0, "a Zstandard frame");
                // A source that shrinks while it is read must not pass for one that ended after its last frame.
                if (_source.Position < _source.Length) throw Corrupt(frameOffset, $"the remaining {_source.Length - _source.Position} bytes of input");
                break;
            }
            if (read < 4) throw Corrupt(frameOffset, "a 4-byte frame magic number");
            uint magic = ArchiveLittleEndian.Read32(_small, 0);
            if ((magic & SkippableMagicMask) == SkippableMagic) {
                SkipFrame(frameOffset);
                skippable++;
                continue;
            }
            if (magic != FrameMagic) throw Corrupt(frameOffset, "the Zstandard or skippable frame magic number");
            long decoded = DecodeFrame();
            if (decoded != 0 && !_hasChecksum) checksummed = false;
            _total += decoded;
            frames++;
        }
        return new ZstandardDecodeResult(frames, skippable, _total, _total != 0 && checksummed);
    }

    private void SkipFrame(long frameOffset) {
        ReadExact(_small, 0, 4, frameOffset + 4, "the skippable frame size");
        long size = ArchiveLittleEndian.Read32(_small, 0);
        long available = _source.Length - _source.Position;
        if (size > available) throw Corrupt(frameOffset + 8, $"{size} bytes of skippable frame data");
        Charge(0, Math.Max(4096, size + 8));
        // The payload is not read, but its last byte is, so a source that shrank since admission is still caught.
        if (size > 0) {
            if (_source.CanSeek) _source.Position += size - 1;
            else Discard(size - 1);
            _offset += size - 1;
            ReadExact(_small, 0, 1, _offset, "the last byte of the skippable frame data");
        }
    }

    // Decrypted data can only be read forward.
    private void Discard(long count) {
        var buffer = new byte[(int)Math.Min(count, 8192)];
        while (count > 0) {
            int read = _source.Read(buffer, 0, (int)Math.Min(count, buffer.Length));
            _settings.CancellationToken.ThrowIfCancellationRequested();
            if (read <= 0) throw Corrupt(_offset, $"{count} more bytes of skippable frame data");
            count -= read;
        }
    }

    private long DecodeFrame() {
        long headerOffset = _offset;
        int descriptor = ReadByte("the frame header descriptor");
        int contentSizeFlag = descriptor >> 6;
        bool singleSegment = (descriptor & 0x20) != 0;
        bool hasChecksum = (descriptor & 0x04) != 0;
        int dictionaryFlag = descriptor & 0x03;
        if ((descriptor & 0x08) != 0) throw Corrupt(headerOffset, "the reserved frame header bit to be zero");

        long window = 0;
        if (!singleSegment) {
            long descriptorOffset = _offset;
            int windowDescriptor = ReadByte("the window descriptor");
            int windowLog = 10 + (windowDescriptor >> 3);
            if (windowLog > 41) throw Corrupt(descriptorOffset, "a window of at most 2^41 bytes");
            long windowBase = 1L << windowLog;
            window = windowBase + (windowBase >> 3) * (windowDescriptor & 7);
        }

        uint dictionaryId = 0;
        int dictionaryBytes = dictionaryFlag == 3 ? 4 : dictionaryFlag;
        if (dictionaryBytes > 0) {
            ReadExact(_small, 0, dictionaryBytes, _offset, "the dictionary ID");
            for (int index = 0; index < dictionaryBytes; index++) dictionaryId |= (uint)_small[index] << (8 * index);
        }

        long contentSize = -1;
        bool contentSizeBeyondInt64 = false;
        int contentSizeBytes = contentSizeFlag switch { 0 => singleSegment ? 1 : 0, 1 => 2, 2 => 4, _ => 8 };
        if (contentSizeBytes > 0) {
            long contentOffset = _offset;
            ReadExact(_small, 0, contentSizeBytes, contentOffset, "the frame content size");
            ulong value = 0;
            for (int index = 0; index < contentSizeBytes; index++) value |= (ulong)_small[index] << (8 * index);
            if (contentSizeBytes == 2) value += 256;
            // Sizes up to 2^64 - 1 are valid; anything past long.MaxValue is beyond every output allowance.
            if (value > long.MaxValue) contentSizeBeyondInt64 = true;
            else contentSize = (long)value;
        }

        // The header is complete; a cancellation that arrived with it wins over any limit the header would break.
        _settings.CancellationToken.ThrowIfCancellationRequested();
        if (contentSizeBeyondInt64) throw ArchiveLimits.Exceeded(_settings.OutputLimitName, _settings.MaximumOutput);
        long remainingOutput = _settings.MaximumOutput - _total;
        if (contentSize > remainingOutput) throw ArchiveLimits.Exceeded(_settings.OutputLimitName, _settings.MaximumOutput);
        // A single-segment frame's window is its whole content (RFC 8878 section 3.1.1.1.2), held to the same limit as a
        // window descriptor, as the reference decoder does.
        if (singleSegment) window = contentSize;
        if (window > _settings.MaximumWindow)
            throw ArchiveLimits.Exceeded(nameof(ArchiveDecompressionOptions.MaxWindowBytes), _settings.MaximumWindow);

        ZstandardDictionaryData? dictionary = _settings.Dictionary;
        if (dictionaryId != 0) {
            if (dictionary == null) throw Corrupt(headerOffset, $"dictionary {dictionaryId}, which was not supplied");
            // A raw-content dictionary has ID zero, so it never matches a frame that names a dictionary.
            if (dictionary.Id != dictionaryId)
                throw Corrupt(headerOffset, $"dictionary {dictionaryId}, not the supplied dictionary {dictionary.Id}");
        }
        StartFrame(window, contentSize, dictionary);
        _hasChecksum = hasChecksum;

        bool last;
        do {
            _settings.CancellationToken.ThrowIfCancellationRequested();
            long blockOffset = _offset;
            ReadExact(_small, 0, 3, blockOffset, "a 3-byte block header");
            int header = _small[0] | _small[1] << 8 | _small[2] << 16;
            last = (header & 1) != 0;
            int type = (header >> 1) & 3;
            int size = header >> 3;
            _blockOffset = blockOffset;
            if (type == 3) throw Corrupt(blockOffset, "a block type other than the reserved type 3");
            CheckBlockSize(size, blockOffset);
            // Work is charged before the block is decoded, so a block that fails part way still counts. A compressed
            // block is charged its largest possible output, since its real output is known only after decoding.
            int input = type == 1 ? 1 : size;
            Charge(0, Math.Max(4096, (long)input + (type == 2 ? _blockMaximum : size)));
            // Raw and RLE blocks know their output size; only a compressed block needs room for the block maximum.
            if (_direct) {
                if (type != 2 && size > _historySize - _position) throw TooMuchContent();
            } else {
                EnsureRoom(type == 2 ? _blockMaximum : size);
            }
            int start = _position;
            switch (type) {
                case 0:
                    ReadExact(_history, _position, size, blockOffset + 3, "the raw block content");
                    _position += size;
                    break;
                case 1:
                    byte value = (byte)ReadByte("the RLE block byte");
                    new Span<byte>(_history, _position, size).Fill(value);
                    _position += size;
                    break;
                default:
                    Hold(ref _block, size);
                    ReadExact(_block, 0, size, blockOffset + 3, "the compressed block content");
                    DecodeCompressedBlock(size, blockOffset + 3);
                    break;
            }
            Publish(start);
        } while (!last);

        if (contentSize >= 0 && _frameProduced != contentSize)
            throw Corrupt(_offset, $"{contentSize} bytes of frame content as declared, not {_frameProduced}");
        if (hasChecksum) {
            long checksumOffset = _offset;
            ReadExact(_small, 0, 4, checksumOffset, "the 4-byte content checksum");
            if (ArchiveLittleEndian.Read32(_small, 0) != unchecked((uint)_checksum.Complete()))
                throw Corrupt(checksumOffset, "a content checksum that matches the decoded frame");
        }
        return _frameProduced;
    }

    private void StartFrame(long window, long contentSize, ZstandardDictionaryData? dictionary) {
        // Cancellation can arrive with the last header byte; check before charging or copying the dictionary.
        _settings.CancellationToken.ThrowIfCancellationRequested();
        byte[] content = dictionary?.Content ?? Array.Empty<byte>();
        _dictionaryLength = content.Length;
        _window = window;
        _blockMaximum = (int)Math.Min(window, MaxBlockSize);
        // A frame never needs more history than its window or, when declared, its whole content.
        // Without a declared size, the remaining output allowance bounds what can ever be referenced.
        long history = Math.Min(window, contentSize >= 0 ? contentSize : Math.Max(0, _settings.MaximumOutput - _total));
        // Spare room of at least half the window means a slide, which copies one window, happens at most once per half
        // window of output, so history copies stay below twice the output.
        // Near the managed array ceiling the spare room shrinks towards one block; slides are charged as work either way.
        // Compared without adding first, so a huge declared content size cannot overflow past the check.
        if (history > MaxHistoryBytes - content.Length - _blockMaximum) throw ArchiveLimits.Exceeded("Zstandard history buffer", MaxHistoryBytes);
        _capacity = Math.Min(MaxHistoryBytes,
            content.Length + history + Math.Max(2L * MaxBlockSize, (content.Length + history) / 2));
        // Every frame starts from a fresh copy of the dictionary, so the copy is decode work like any block. It is
        // charged before the history is allocated, so a refused frame allocates nothing.
        if (content.Length > 0) Charge(0, content.Length);
        int initial = (int)Math.Min(_capacity, content.Length + 2L * MaxBlockSize);
        if (_keeping) StopKeeping();
        if (_direct) {
            ClearBehindContent(Slack);
            _direct = false;
            _history = Array.Empty<byte>();
            _historySize = _position = 0;
        }
        _historyUsed = Math.Max(_historyUsed, _position);
        if (contentSize > 0 && content.Length == 0 && DestinationBuffer(contentSize) is { } own) {
            ReleaseHistory(_historyUsed + Slack);
            _direct = true;
            _history = own;
            _historySize = (int)contentSize;
            _historyUsed = _published = 0;
        } else if (_historySize < initial) {
            ReleaseHistory(_historyUsed + Slack);
            _history = AllocateHistory(initial, out _historyRented);
            _historySize = initial;
            _historyUsed = 0;
        }
        Buffer.BlockCopy(content, 0, _history, 0, content.Length);
        _position = content.Length;
        _frameProduced = 0;
        _contentSize = contentSize;
        _checksum.Reset();
        _huffman = dictionary?.Huffman;
        _literalLengths = dictionary?.LiteralLengths;
        _offsets = dictionary?.Offsets;
        _matchLengths = dictionary?.MatchLengths;
        if (dictionary != null) {
            Array.Copy(dictionary.Repeats, _repeats, 3);
        } else {
            _repeats[0] = 1;
            _repeats[1] = 4;
            _repeats[2] = 8;
        }
    }

    /// <summary>The destination's own buffer when it is empty memory that already has room for <paramref name="count"/> bytes.
    /// Decoding into it saves a second copy of the content. A buffer that the source is still read from doesn't qualify.</summary>
    private byte[]? DestinationBuffer(long count) =>
        _destination.GetType() == typeof(MemoryStream) && _destination is MemoryStream { CanWrite: true, Length: 0, Position: 0 } memory
            && count <= memory.Capacity && memory.TryGetBuffer(out ArraySegment<byte> buffer) && buffer.Array!.Length == memory.Capacity
            && !ArchiveBuffers.IsReadBy(_source, buffer.Array) ? buffer.Array : null;

    private OfficeInvalidFileException TooMuchContent() =>
        Corrupt(_blockOffset, $"no more than the declared {_contentSize} bytes of frame content");

    private void CheckBlockSize(int size, long blockOffset) {
        if (size > _blockMaximum) throw Corrupt(blockOffset, $"a block of at most {_blockMaximum} bytes");
    }

    /// <summary>Makes room for one more block, growing the history towards its capacity and then sliding it so the
    /// last window of output stays addressable.</summary>
    private void EnsureRoom(int needed) {
        if (_historySize - _position >= needed) return;
        if (_keeping) {
            // Input that was admitted already bounds how much is likely to come, unlike a declared size alone.
            long expected = Math.Min(_contentSize >= 0 ? _contentSize : LargestContent(), 16 * _source.Length);
            long room = Math.Min(Math.Max(2L * _historySize, expected), _keepLimit) + needed;
            Charge(0, _position);
            byte[] larger = ArchiveBuffers.Allocate((int)room);
            Buffer.BlockCopy(_history, 0, larger, 0, _position);
            ReleaseHistory(_position + Slack);
            _history = larger;
            _historySize = larger.Length;
            _historyUsed = 0;
            return;
        }
        if (_historySize < _capacity) {
            long grown = Math.Min(_capacity, Math.Max(4L * _historySize, (long)_position + needed));
            // Growing copies the whole buffer, so the copy is charged as work first. Growing fourfold keeps the copies well below the output.
            Charge(0, _historySize);
            byte[] history = AllocateHistory((int)grown, out bool rented);
            Buffer.BlockCopy(_history, 0, history, 0, _position);
            ReleaseHistory(Math.Max(_historyUsed, _position) + Slack);
            _history = history;
            _historyRented = rented;
            _historySize = (int)grown;
            _historyUsed = 0;
            if (_historySize - _position >= needed) return;
        }
        int keep = (int)Math.Min(_position, _window);
        Charge(0, keep);
        Buffer.BlockCopy(_history, _position - keep, _history, 0, keep);
        _historyUsed = Math.Max(_historyUsed, _position);
        _position = keep;
        // Only a frame that outgrows its declared content can run out of history capacity.
        if (_historySize - _position < needed) throw TooMuchContent();
    }

    /// <summary>The most content that the frame can have, from the headers of the block being decoded and of those that follow.
    /// Encoders fill their blocks, so this is close to the size of a frame that doesn't declare one.</summary>
    private long LargestContent() {
        long start = _source.Position, next = start, content = _position;
        var header = new byte[3];
        Buffer.BlockCopy(_small, 0, header, 0, 3);
        try {
            for (int blocks = 0; blocks < 4096 && content < _keepLimit; blocks++) {
                int value = header[0] | header[1] << 8 | header[2] << 16;
                int type = (value >> 1) & 3, size = value >> 3;
                content += type == 2 ? _blockMaximum : size;
                next += type == 1 ? 1 : size;
                if ((value & 1) != 0 || next > _source.Length - 3) break;
                _source.Position = next;
                if (_source.Read(header, 0, 3) != 3) break;
                next += 3;
            }
        } finally { _source.Position = start; }
        return content;
    }

    /// <summary>Charges work and output, observing cancellation first, so a cancelled decode never spends budget or
    /// reports a limit in place of the cancellation.</summary>
    private void Charge(long expanded, long work) {
        _settings.CancellationToken.ThrowIfCancellationRequested();
        _settings.Budget.Charge(_settings.ChargeExpansion ? expanded : 0, work);
    }

    private void Publish(int start) {
        // A read can request cancellation while delivering the last bytes of a block, so check before anything is written.
        _settings.CancellationToken.ThrowIfCancellationRequested();
        int produced = _position - start;
        if (produced > _settings.MaximumOutput - _total - _frameProduced)
            throw ArchiveLimits.Exceeded(_settings.OutputLimitName, _settings.MaximumOutput);
        if (_contentSize >= 0 && produced > _contentSize - _frameProduced) throw TooMuchContent();
        Charge(produced, 0);
        _settings.CancellationToken.ThrowIfCancellationRequested();
        _settings.Select?.Invoke(produced);
        // Selecting can wait on a shared budget; a cancellation that arrived meanwhile stops the block before it is written.
        _settings.CancellationToken.ThrowIfCancellationRequested();
        if (produced > 0) {
            if (_keepLimit > 0 && _total + _frameProduced == 0)
                _keeping = start == 0 && _contentSize <= _keepLimit && produced >= OfficeTarFormat.Block && OfficeTarFormat.IsHeader(_history, produced);
            if (!_keeping) _destination.Write(_history, start, produced);
            else if (_position > _keepLimit) StopKeeping();
            _published = _position;
            // Only frames that carry a content checksum need the digest.
            if (_hasChecksum) _checksum.Append(_history, start, produced);
            // The destination can request cancellation as it writes; report that before any frame-level check.
            _settings.CancellationToken.ThrowIfCancellationRequested();
        }
        _frameProduced += produced;
    }

    /// <summary>Writes the kept content to the destination, which then receives every later block as usual.</summary>
    private void StopKeeping() {
        _keeping = false;
        _destination.Write(_history, 0, _position);
    }

    /// <summary>What is wrong with a block that has more content than fits.</summary>
    private OfficeInvalidFileException TooMuchInBlock(long offset, int limit) => limit - _blockStart < _blockMaximum
        ? TooMuchContent() : Corrupt(offset, $"a block that expands to at most {_blockMaximum} bytes");

    private void DecodeCompressedBlock(int size, long offset) {
        int literalCount = DecodeLiterals(size, offset, out int position);
        _blockStart = _position;
        int limit = _position + _blockMaximum;
        if (_direct) limit = Math.Min(limit, _historySize);
        if (position >= size) throw Corrupt(offset + position, "the sequences section header");
        int sequenceCount = _block[position++];
        if (sequenceCount >= 128) {
            if (sequenceCount < 255) {
                if (position >= size) throw Corrupt(offset + position, "the sequence count");
                sequenceCount = ((sequenceCount - 128) << 8) + _block[position++];
            } else {
                if (position + 2 > size) throw Corrupt(offset + position, "the sequence count");
                sequenceCount = _block[position] + (_block[position + 1] << 8) + 0x7F00;
                position += 2;
            }
        }
        // Zero can also be written in two bytes (0x80 0x00); either way the block is its literals alone.
        if (sequenceCount == 0) {
            if (position != size) throw Corrupt(offset + position, "the end of a block without sequences");
            if (literalCount > limit - _position) throw TooMuchInBlock(offset, limit);
            Buffer.BlockCopy(_literals, 0, _history, _position, literalCount);
            _position += literalCount;
            return;
        }
        if (position >= size) throw Corrupt(offset + position, "the symbol compression modes");
        int modes = _block[position++];
        if ((modes & 3) != 0) throw Corrupt(offset + position - 1, "the reserved compression mode bits to be zero");
        _literalLengths = SelectTable(modes >> 6, ref position, size, offset, ZstandardSequenceTables.DefaultLiteralLengths, LiteralLengthMaxSymbol, 9,
            _literalLengths, "literal lengths table");
        _offsets = SelectTable((modes >> 4) & 3, ref position, size, offset, ZstandardSequenceTables.DefaultOffsets, OffsetMaxSymbol, 8,
            _offsets, "offsets table");
        _matchLengths = SelectTable((modes >> 2) & 3, ref position, size, offset, ZstandardSequenceTables.DefaultMatchLengths, MatchLengthMaxSymbol, 9,
            _matchLengths, "match lengths table");
        ExecuteSequences(sequenceCount, position, size, offset, literalCount, limit);
    }

    private ZstandardFseTable SelectTable(int mode, ref int position, int size, long offset, ZstandardFseTable predefined,
        int maxSymbol, int maxAccuracyLog, ZstandardFseTable? previous, string structure) {
        switch (mode) {
            case 0:
                return predefined;
            case 1:
                if (position >= size) throw Corrupt(offset + position, "the RLE symbol of the " + structure);
                int symbol = _block[position];
                if (symbol > maxSymbol) throw Corrupt(offset + position, $"an RLE symbol of at most {maxSymbol} for the {structure}");
                position++;
                return ZstandardFseTable.Rle((byte)symbol);
            case 2:
                position += ZstandardFseTable.Read(_block, position, size, maxSymbol, maxAccuracyLog, offset + position,
                    structure, out ZstandardFseTable table);
                return table;
            default:
                return previous ?? throw Corrupt(offset + position, "a previous " + structure + " to repeat");
        }
    }

    private int DecodeLiterals(int size, long offset, out int position) {
        int first = _block[0];
        int type = first & 3;
        int sizeFormat = (first >> 2) & 3;
        int headerBytes, regenerated, compressed = 0, streams = 1;
        if (type < 2) {
            switch (sizeFormat) {
                case 1:
                    headerBytes = 2;
                    break;
                case 3:
                    headerBytes = 3;
                    break;
                default:
                    headerBytes = 1;
                    break;
            }
            if (headerBytes > size) throw Corrupt(offset, "a complete literals section header");
            regenerated = headerBytes switch {
                1 => first >> 3,
                2 => (first >> 4) + (_block[1] << 4),
                _ => (first >> 4) + (_block[1] << 4) + (_block[2] << 12)
            };
        } else {
            headerBytes = sizeFormat < 2 ? 3 : sizeFormat + 2;
            if (sizeFormat != 0) streams = 4;
            if (headerBytes > size) throw Corrupt(offset, "a complete literals section header");
            long value = 0;
            for (int index = 0; index < headerBytes; index++) value |= (long)_block[index] << (8 * index);
            switch (headerBytes) {
                case 3:
                    regenerated = (int)((value >> 4) & 0x3FF);
                    compressed = (int)((value >> 14) & 0x3FF);
                    break;
                case 4:
                    regenerated = (int)((value >> 4) & 0x3FFF);
                    compressed = (int)((value >> 18) & 0x3FFF);
                    break;
                default:
                    regenerated = (int)((value >> 4) & 0x3FFFF);
                    compressed = (int)((value >> 22) & 0x3FFFF);
                    break;
            }
        }
        if (regenerated > _blockMaximum) throw Corrupt(offset, $"at most {_blockMaximum} literals in a block");
        // RFC 8878 erratum 7297: four Huffman streams carry at least six literals, as the reference decoder requires.
        if (streams == 4 && regenerated < 6) throw Corrupt(offset, "at least 6 literals in four Huffman streams");
        Hold(ref _literals, regenerated);
        switch (type) {
            case 0:
                if (regenerated > size - headerBytes) throw Corrupt(offset + headerBytes, $"{regenerated} raw literals");
                Buffer.BlockCopy(_block, headerBytes, _literals, 0, regenerated);
                position = headerBytes + regenerated;
                return regenerated;
            case 1:
                if (headerBytes >= size) throw Corrupt(offset + headerBytes, "the RLE literal byte");
                byte value = _block[headerBytes];
                new Span<byte>(_literals, 0, regenerated).Fill(value);
                position = headerBytes + 1;
                return regenerated;
        }
        if (compressed > size - headerBytes) throw Corrupt(offset + headerBytes, $"{compressed} bytes of compressed literals");
        int start = headerBytes;
        int end = headerBytes + compressed;
        if (type == 2) {
            start += ZstandardHuffmanTable.Read(_block, start, end, offset + start, _bits, out ZstandardHuffmanTable table);
            _huffman = table;
        } else if (_huffman == null) {
            throw Corrupt(offset, "a previous Huffman table for treeless literals");
        }
        if (streams == 1) {
            DecodeLiteralStream(start, end - start, 0, regenerated, offset + start);
        } else {
            if (end - start < 6) throw Corrupt(offset + start, "the 6-byte literal jump table");
            int size1 = _block[start] | _block[start + 1] << 8;
            int size2 = _block[start + 2] | _block[start + 3] << 8;
            int size3 = _block[start + 4] | _block[start + 5] << 8;
            int size4 = end - start - 6 - size1 - size2 - size3;
            int segment = (regenerated + 3) / 4;
            int lastSegment = regenerated - 3 * segment;
            if (size4 <= 0 || lastSegment < 0) throw Corrupt(offset + start, "a literal jump table within the literals section");
            int stream = start + 6;
            Span<int> starts = stackalloc int[5] { stream, stream + size1, stream + size1 + size2, stream + size1 + size2 + size3, end };
            Span<int> unread = stackalloc int[4];
            int decoded = _huffman!.DecodeFourStreams(_block, starts, unread, _literals, segment, lastSegment);
            for (int index = 0; index < 4; index++) {
                DecodeLiteralStream(starts[index], starts[index + 1] - starts[index], index * segment, index < 3 ? segment : lastSegment,
                    offset + starts[index], decoded, unread[index]);
            }
        }
        position = end;
        return regenerated;
    }

    /// <summary>Decodes a literal stream, of which <paramref name="decoded"/> literals can be done already with
    /// <paramref name="unread"/> bits left.</summary>
    private void DecodeLiteralStream(int start, int length, int outputStart, int count, long offset, int decoded = 0, int unread = 0) {
        ZstandardHuffmanTable table = _huffman!;
        _bits.Reset(_block, start, length, offset, "literal stream");
        if (decoded > 0) _bits.Remaining = unread;
        _bits.DecodeHuffman(table.Entries, table.MaxBits, _literals, outputStart + decoded, outputStart + count);
        if (_bits.Remaining != 0) throw Corrupt(offset, $"a literal stream holding exactly {count} literals");
    }

    private void ExecuteSequences(int count, int position, int size, long offset, int literalCount, int limit) {
        ZstandardFseTable literalLengths = _literalLengths!, offsets = _offsets!, matchLengths = _matchLengths!;
        ZstandardBackwardBits bits = _bits;
        bits.Reset(_block, position, size - position, offset + position, "sequence stream");
        int literalState = (int)bits.Read(literalLengths.AccuracyLog);
        int offsetState = (int)bits.Read(offsets.AccuracyLog);
        int matchState = (int)bits.Read(matchLengths.AccuracyLog);
        byte[] history = _history;
        int blockStart = _position;
        int literal = 0;
        int sequence = ExecutePlainSequences(count, position, literalCount, limit, ref literalState, ref offsetState, ref matchState, ref literal);
        for (; sequence < count; sequence++) {
            int offsetCode = offsets.Symbols[offsetState];
            int matchCode = matchLengths.Symbols[matchState];
            int literalCode = literalLengths.Symbols[literalState];
            long offsetValue = (1L << offsetCode) + bits.Read(offsetCode);
            int matchLength = ZstandardSequenceTables.MatchLengthBaselines[matchCode] + (int)bits.Read(ZstandardSequenceTables.MatchLengthExtraBits[matchCode]);
            int literalLength = ZstandardSequenceTables.LiteralLengthBaselines[literalCode] + (int)bits.Read(ZstandardSequenceTables.LiteralLengthExtraBits[literalCode]);
            if (sequence != count - 1) {
                literalState = literalLengths.Baselines[literalState] + (int)bits.Read(literalLengths.Bits[literalState]);
                matchState = matchLengths.Baselines[matchState] + (int)bits.Read(matchLengths.Bits[matchState]);
                offsetState = offsets.Baselines[offsetState] + (int)bits.Read(offsets.Bits[offsetState]);
            }
            if (bits.Overflowed) throw Corrupt(offset + position, $"a sequence stream holding {count} sequences");

            long matchOffset = ResolveOffset(offsetValue, literalLength);
            if (literalLength > literalCount - literal)
                throw Corrupt(offset + position, "literal lengths within the block's literals");
            if ((long)literalLength + matchLength > limit - _position) throw TooMuchInBlock(offset, limit);
            Buffer.BlockCopy(_literals, literal, history, _position, literalLength);
            literal += literalLength;
            _position += literalLength;

            long produced = _frameProduced + (_position - blockStart);
            long reach = produced <= _window ? produced + _dictionaryLength : _window;
            if (matchOffset <= 0 || matchOffset > reach) throw Corrupt(offset + position, $"a match offset between 1 and {reach}");
            ArchiveBuffers.CopyMatch(history, _position, (int)matchOffset, matchLength);
            _position += matchLength;
        }
        if (bits.Remaining != 0) throw Corrupt(offset + position, $"a sequence stream holding exactly {count} sequences");
        int rest = literalCount - literal;
        if (rest > limit - _position) throw TooMuchInBlock(offset, limit);
        Buffer.BlockCopy(_literals, literal, history, _position, rest);
        _position += rest;
    }

    private long ResolveOffset(long offsetValue, int literalLength) {
        int[] repeats = _repeats;
        if (offsetValue > 3) {
            long value = offsetValue - 3;
            repeats[2] = repeats[1];
            repeats[1] = repeats[0];
            repeats[0] = (int)Math.Min(value, int.MaxValue);
            return value;
        }
        int index = (int)offsetValue - 1 + (literalLength == 0 ? 1 : 0);
        if (index == 0) return repeats[0];
        int selected = index == 3 ? repeats[0] - 1 : repeats[index];
        if (index != 1) repeats[2] = repeats[1];
        repeats[1] = repeats[0];
        repeats[0] = selected;
        return selected;
    }

    private int ReadByte(string structure) {
        // Read into the scratch buffer: Stream.ReadByte allocates on every call for streams that don't override it.
        int read = _source.Read(_one, 0, 1);
        // A read can request cancellation as it returns, so cancellation wins over anything the bytes would fail.
        _settings.CancellationToken.ThrowIfCancellationRequested();
        if (read <= 0) throw Corrupt(_offset, structure);
        _offset++;
        return _one[0];
    }

    private void ReadExact(byte[] buffer, int offset, int count, long inputOffset, string structure) {
        int total = 0;
        while (total < count) {
            int read = _source.Read(buffer, offset + total, count - total);
            _settings.CancellationToken.ThrowIfCancellationRequested();
            if (read <= 0) throw Corrupt(inputOffset, $"{count} bytes of {structure}, found {total}");
            total += read;
        }
        _offset += count;
    }

    private int ReadUpTo(byte[] buffer, int count) {
        int total = 0;
        while (total < count) {
            int read = _source.Read(buffer, total, count - total);
            _settings.CancellationToken.ThrowIfCancellationRequested();
            if (read <= 0) break;
            total += read;
        }
        _offset += total;
        return total;
    }
}

internal sealed class ZstandardDecoderSettings {
    internal ZstandardDecoderSettings(long maximumOutput, string outputLimitName, long maximumWindow, ArchiveBlockBudget budget,
        Action<long>? select, ZstandardDictionaryData? dictionary, CancellationToken cancellationToken, bool chargeExpansion = true) {
        ChargeExpansion = chargeExpansion;
        MaximumOutput = maximumOutput;
        OutputLimitName = outputLimitName;
        MaximumWindow = maximumWindow;
        Budget = budget;
        Select = select;
        Dictionary = dictionary;
        CancellationToken = cancellationToken;
    }

    /// <summary>False when the caller has already charged the declared output.</summary>
    internal bool ChargeExpansion { get; }
    internal long MaximumOutput { get; }
    internal string OutputLimitName { get; }
    internal long MaximumWindow { get; }
    internal ArchiveBlockBudget Budget { get; }
    internal Action<long>? Select { get; }
    internal ZstandardDictionaryData? Dictionary { get; }
    internal CancellationToken CancellationToken { get; }
}

internal readonly struct ZstandardDecodeResult {
    internal ZstandardDecodeResult(long frames, long skippableFrames, long length, bool checksummed) {
        Frames = frames;
        SkippableFrames = skippableFrames;
        Length = length;
        Checksummed = checksummed;
    }

    internal long Frames { get; }
    internal long SkippableFrames { get; }
    internal long Length { get; }
    internal bool Checksummed { get; }
}

/// <summary>A parsed Zstandard dictionary (RFC 8878, section 5): raw content, or content with entropy tables and
/// repeat offsets.</summary>
internal sealed class ZstandardDictionaryData {
    private const uint DictionaryMagic = 0xEC30A437;
    private const string FormatName = "Zstandard dictionary";

    private ZstandardDictionaryData(uint id, byte[] content, int[] repeats, ZstandardHuffmanTable? huffman,
        ZstandardFseTable? literalLengths, ZstandardFseTable? offsets, ZstandardFseTable? matchLengths) {
        Id = id;
        Content = content;
        Repeats = repeats;
        Huffman = huffman;
        LiteralLengths = literalLengths;
        Offsets = offsets;
        MatchLengths = matchLengths;
    }

    internal uint Id { get; }
    internal byte[] Content { get; }
    internal int[] Repeats { get; }
    internal ZstandardHuffmanTable? Huffman { get; }
    internal ZstandardFseTable? LiteralLengths { get; }
    internal ZstandardFseTable? Offsets { get; }
    internal ZstandardFseTable? MatchLengths { get; }
    internal bool HasEntropyTables => Huffman != null;

    internal static ZstandardDictionaryData Raw(byte[] bytes, long maxContent) {
        // RFC 8878 section 5: raw-content dictionaries must be at least 8 bytes.
        CheckContent(bytes.Length, maxContent);
        if (bytes.Length < 8) throw ArchiveCorruption.Create(FormatName, bytes.Length, "at least 8 bytes of raw dictionary content");
        return new ZstandardDictionaryData(0, (byte[])bytes.Clone(), new[] { 1, 4, 8 }, null, null, null, null);
    }

    /// <summary>Dictionary content becomes history in every frame, so it is held to the window limit before it is copied.</summary>
    private static void CheckContent(long length, long maxContent) {
        if (length > maxContent) throw ArchiveLimits.Exceeded(nameof(ArchiveDecompressionOptions.MaxWindowBytes), maxContent);
    }

    internal static ZstandardDictionaryData Parse(byte[] bytes, long maxContent) {
        if (bytes.Length >= 4 && ArchiveLittleEndian.Read32(bytes, 0) == DictionaryMagic && bytes.Length < 8)
            throw ArchiveCorruption.Create(FormatName, 4, "a 4-byte dictionary ID after the dictionary magic");
        if (bytes.Length < 8 || ArchiveLittleEndian.Read32(bytes, 0) != DictionaryMagic) return Raw(bytes, maxContent);
        uint id = ArchiveLittleEndian.Read32(bytes, 4);
        if (id == 0) throw ArchiveCorruption.Create(FormatName, 4, "a non-zero dictionary ID");
        int position = 8;
        try {
            position += ZstandardHuffmanTable.Read(bytes, position, bytes.Length, position, new ZstandardBackwardBits(), out ZstandardHuffmanTable huffman);
            position += ZstandardFseTable.Read(bytes, position, bytes.Length, 31, 8, position, "offsets table", out ZstandardFseTable offsets);
            position += ZstandardFseTable.Read(bytes, position, bytes.Length, 52, 9, position, "match lengths table", out ZstandardFseTable matchLengths);
            position += ZstandardFseTable.Read(bytes, position, bytes.Length, 35, 9, position, "literal lengths table", out ZstandardFseTable literalLengths);
            if (bytes.Length - position < 12) throw ArchiveCorruption.Create(FormatName, position, "three 4-byte repeat offsets");
            var repeats = new int[3];
            int contentLength = bytes.Length - position - 12;
            for (int index = 0; index < 3; index++) {
                uint value = ArchiveLittleEndian.Read32(bytes, position + 4 * index);
                if (value == 0 || value > contentLength)
                    throw ArchiveCorruption.Create(FormatName, position + 4 * index, $"a repeat offset between 1 and the content length {contentLength}");
                repeats[index] = (int)value;
            }
            position += 12;
            CheckContent(contentLength, maxContent);
            var content = new byte[contentLength];
            Buffer.BlockCopy(bytes, position, content, 0, contentLength);
            return new ZstandardDictionaryData(id, content, repeats, huffman, literalLengths, offsets, matchLengths);
        } catch (OfficeInvalidFileException error) when (!error.Message.StartsWith(FormatName, StringComparison.Ordinal)) {
            throw ArchiveCorruption.At(error.Offset ?? 0, $"{FormatName} dictionary: {error.Message}", error);
        }
    }
}
