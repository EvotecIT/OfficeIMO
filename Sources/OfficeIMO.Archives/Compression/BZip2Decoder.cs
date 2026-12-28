namespace OfficeIMO.Archives.Compression;

/// <summary>Decodes bounded bzip2 blocks and verifies the stream through the last member's end marker.</summary>
internal sealed partial class BZip2Decoder {
    internal const string FormatName = "bzip2";
    private const ulong BlockMarker = 0x314159265359UL;
    private const ulong FooterMarker = 0x177245385090UL;

    private readonly BitInput _input;
    private readonly Action<byte[], int, int> _emit;
    private readonly long _maximumOutput;
    private readonly string _limitName;
    private readonly ArchiveBlockBudget _budget;
    private readonly CancellationToken _token;
    private readonly bool _chargeExpansion;
    private readonly byte[] _output = new byte[8192];
    private int _outputCount;
    private long _total;
    private uint _blockCrc;
    // How many equal literals came last, at most four, and their value.
    private int _repeats;
    private byte _previous;
    private bool _columnUncharged;
    private long _chargedRuns;

    private BZip2Decoder(Stream source, Action<byte[], int, int> emit, long maximumOutput, string limitName,
        ArchiveBlockBudget budget, CancellationToken token, bool chargeExpansion) {
        _input = new BitInput(source, budget, token);
        _emit = emit;
        _maximumOutput = maximumOutput;
        _limitName = limitName;
        _budget = budget;
        _token = token;
        _chargeExpansion = chargeExpansion;
    }

    /// <summary>Consumes the exact supplied extent and returns the expanded size. The sink runs synchronously
    /// and receives bytes before all checksums are known, so a caller that publishes output must stage it.</summary>
    internal static long Decode(Stream source, Action<byte[], int, int> emit, long maximumOutput, string limitName,
        ArchiveBlockBudget budget, CancellationToken token, bool allowConcatenated, bool chargeExpansion = true) {
        if (maximumOutput < 0) throw new ArgumentOutOfRangeException(nameof(maximumOutput));
        var decoder = new BZip2Decoder(source, emit, maximumOutput, limitName, budget, token, chargeExpansion);
        try {
            return decoder.DecodeMembers(allowConcatenated);
        } catch {
            decoder.SpendUncharged();
            throw;
        }
    }

    // Input, column and output are charged in pieces, so a failure leaves some of the work that was done uncharged.
    private void SpendUncharged() {
        long work = _input.Uncharged + _outputCount;
        if (_columnUncharged) work += _occurrences.Sum(count => (long)count) - _chargedRuns;
        _budget.Spend(work);
    }

    private long DecodeMembers(bool allowConcatenated) {
        int first = _input.ReadByte();
        if (first < 0) throw Corrupt(0, "a bzip2 member header");

        do {
            long headerOffset = _input.Offset - 1;
            if (first != 'B' || _input.Read(16, "the bzip2 member signature BZh") != 0x5A68)
                throw Corrupt(headerOffset, "the bzip2 member signature BZh");
            int level = (int)_input.Read(8, "the bzip2 block size digit") - '0';
            if (level < 1 || level > 9) throw Corrupt(headerOffset + 3, "a bzip2 block size digit from 1 through 9");

            int blockCapacity = level * 100_000;
            ArchiveLimits.Check(blockCapacity, _budget.MaximumWindow, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
            DecodeMember(blockCapacity);
            long end = _input.Offset;
            first = _input.ReadByte();
            if (first >= 0 && !allowConcatenated) throw Corrupt(end, "the end of the packed extent after one bzip2 member");
        } while (first >= 0);

        _input.ChargeConsumed();
        return _total;
    }

    private void DecodeMember(int blockCapacity) {
        uint combinedCrc = 0;
        while (true) {
            long markerOffset = _input.Offset;
            const string markerField = "a bzip2 block marker or member end marker";
            ulong marker = ((ulong)_input.Read(24, markerField) << 24) | _input.Read(24, markerField);
            if (marker == FooterMarker) {
                long crcOffset = _input.Offset;
                if (_input.Read(32, "the combined member checksum") != combinedCrc)
                    throw Corrupt(crcOffset, "the combined member checksum");
                _input.AlignToByte();
                return;
            }
            if (marker != BlockMarker) throw Corrupt(markerOffset, markerField);
            uint blockCrc = DecodeBlock(blockCapacity);
            combinedCrc = BZip2Crc.Combine(combinedCrc, blockCrc);
        }
    }

    private void AppendRun(byte value, int count) {
        CheckOutput(count);
        while (count > 0) {
            int take = Math.Min(count, _output.Length - _outputCount);
            new Span<byte>(_output, _outputCount, take).Fill(value);
            _outputCount += take;
            count -= take;
            if (_outputCount == _output.Length) FlushOutput();
        }
    }

    private void CheckOutput(int count) {
        if (count > _maximumOutput - _total - _outputCount)
            throw ArchiveLimits.Exceeded(_limitName, _maximumOutput);
    }

    private void FlushOutput() {
        if (_outputCount == 0) return;
        _input.ChargeConsumed();
        int count = _outputCount;
        Charge(_chargeExpansion ? count : 0, 2L * count);
        _outputCount = 0;
        _total += count;
        _blockCrc = BZip2Crc.Append(_blockCrc, _output, 0, count);
        _token.ThrowIfCancellationRequested();
        _emit(_output, 0, count);
    }

    private void Charge(long expanded, long work) {
        _token.ThrowIfCancellationRequested();
        _budget.Charge(expanded, work);
    }

    private static OfficeInvalidFileException Corrupt(long offset, string expected) => ArchiveCorruption.Create(FormatName, offset, expected);

    private sealed class BitInput(Stream source, ArchiveBlockBudget budget, CancellationToken token) {
        private readonly byte[] _buffer = new byte[8192];
        private int _index;
        private int _length;
        private int _charged;
        private long _bytesConsumed;
        private ulong _bits;
        private int _available;

        // The offset of the byte holding the next unread bit. A peek can leave more than one byte in the register.
        internal long Offset => _bytesConsumed - (_available + 7) / 8;

        /// <summary>Parsed bytes that <see cref="ChargeConsumed"/> has not charged yet.</summary>
        internal int Uncharged => _index - _charged;

        internal byte[] Buffer => _buffer;

        /// <summary>Unused bytes in the buffer, or none while bits from the buffer before it are left.</summary>
        internal int Buffered => 8 * _index >= _available ? _length - _index : 0;

        /// <summary>The place of the next unread bit in the buffer. It can only be moved forward, within the bytes in the
        /// buffer.</summary>
        internal long BufferedBit {
            get => 8L * _index - _available;
            set {
                // Whole bytes stay in the buffer, so that only parsed ones are charged.
                int index = (int)((value + 7) >> 3);
                if (index < _index) {
                    // The last byte read ahead can still be unused.
                    _available = (int)(8L * _index - value);
                    return;
                }
                _bytesConsumed += index - _index;
                _index = index;
                _available = (int)(8L * index - value);
                if (_available > 0) _bits = _buffer[index - 1];
            }
        }

        internal uint Read(int width, string expected) {
            while (_available < width) {
                int next = ReadByte();
                if (next < 0) throw Corrupt(_bytesConsumed, expected);
                _bits = (_bits << 8) | (uint)next;
                _available += 8;
            }

            _available -= width;
            return (uint)((_bits >> _available) & ((1UL << width) - 1));
        }

        /// <summary>Returns the next <paramref name="width"/> bits without consuming them, or false at the end of input.</summary>
        internal bool TryPeek(int width, out int value) {
            while (_available < width) {
                int next = ReadByte();
                if (next < 0) {
                    value = 0;
                    return false;
                }
                _bits = (_bits << 8) | (uint)next;
                _available += 8;
            }
            value = (int)((_bits >> (_available - width)) & ((1UL << width) - 1));
            return true;
        }

        internal void Skip(int width) => _available -= width;

        internal void AlignToByte() {
            _bits = 0;
            _available = 0;
        }

        internal int ReadByte() {
            token.ThrowIfCancellationRequested();
            if (_index == _length) {
                ChargeConsumed();
                _index = 0;
                _charged = 0;
                _length = source.Read(_buffer, 0, _buffer.Length);
                token.ThrowIfCancellationRequested();
                if (_length == 0) {
                    if (source.CanSeek && source.Position < source.Length)
                        throw Corrupt(_bytesConsumed, "the remaining bytes of the admitted bzip2 extent");
                    return -1;
                }
            }

            _bytesConsumed++;
            return _buffer[_index++];
        }

        /// <summary>Charges the bytes parsed since the last charge, including selector and length metadata, but not
        /// bytes only read ahead. Called as each buffer is used up, before output is published and at the end.</summary>
        internal void ChargeConsumed() {
            if (_index == _charged) return;
            budget.Charge(0, _index - _charged);
            _charged = _index;
        }
    }
}