namespace OfficeIMO.Archives.Compression;

/// <summary>Reads one headered Unix compress stream using its width-grouped LZW codewords.</summary>
internal static class UnixCompressDecoder {
    internal const string FormatName = "Unix compress";
    private const int LiteralCount = 256;
    private const int InitialWidth = 9;
    private const int MaximumWidth = 16;

    internal static long Decode(Stream source, Stream destination, CompressedStreamSettings settings) {
        CancellationToken token = settings.CancellationToken;
        token.ThrowIfCancellationRequested();
        if (ReadHeaderByte(source, token) != 0x1f || ReadHeaderByte(source, token) != 0x9d)
            throw Corrupt(0, "the Unix compress signature");
        int header = ReadHeaderByte(source, token);
        if (header < 0) throw Corrupt(2, "the Unix compress width and flags");
        int maximumWidth = header & 31;
        if ((header & 0x60) != 0 || maximumWidth is < InitialWidth or > MaximumWidth)
            throw new NotSupportedException("Unix compress requires a code width from 9 to 16 and zero reserved flags.");

        int capacity = 1 << maximumWidth;
        // A two-byte prefix, byte suffix, four-byte length and one expansion byte per slot.
        ArchiveLimits.Check(capacity * 8L, settings.MaximumWindow, nameof(ArchiveDecompressionOptions.MaxWindowBytes));
        var prefixes = new ushort[capacity];
        var suffixes = new byte[capacity];
        var lengths = new int[capacity];
        var output = new byte[capacity];

        bool blockMode = (header & 0x80) != 0;
        int firstSlot = blockMode ? LiteralCount + 1 : LiteralCount;
        int nextSlot = firstSlot;
        int width = InitialWidth;
        int previous = -1;
        byte previousFirst = 0;
        bool seenData = false;
        long total = 0;
        var reader = new CodeReader(source, settings);
        settings.Budget.Charge(0, 3);

        while (true) {
            token.ThrowIfCancellationRequested();
            if (nextSlot == 1 << width && width < maximumWidth) {
                reader.EndGroup(width, requireFullGroup: false);
                width++;
            }
            if (!reader.TryRead(width, out int code, out long offset)) break;
            settings.Budget.Charge(0, 1);
            if (maximumWidth == InitialWidth && nextSlot == capacity)
                throw new NotSupportedException("Unix compress width-nine streams are ambiguous after the dictionary fills.");

            if (blockMode && code == LiteralCount) {
                if (!seenData) throw Corrupt(offset, "a literal before the first CLEAR code");
                reader.EndGroup(width, requireFullGroup: true);
                width = InitialWidth;
                nextSlot = firstSlot;
                previous = -1;
                continue;
            }

            if (previous < 0 && code >= LiteralCount)
                throw Corrupt(offset, "a literal at the start of the dictionary interval");
            if (code > nextSlot || (code == nextSlot && nextSlot == capacity))
                throw Corrupt(offset, "a defined dictionary code or the next available slot");

            bool missingPhrase = code == nextSlot;
            int phraseCode = missingPhrase ? previous : code;
            int length = (phraseCode < LiteralCount ? 1 : lengths[phraseCode]) + (missingPhrase ? 1 : 0);
            ArchiveLimits.Add(ref total, length, settings.MaximumOutput, settings.OutputLimitName);
            settings.Budget.Charge(length, length);

            int start = output.Length;
            if (missingPhrase) output[--start] = previousFirst;
            while (phraseCode >= LiteralCount) {
                output[--start] = suffixes[phraseCode];
                phraseCode = prefixes[phraseCode];
            }
            byte first = (byte)phraseCode;
            output[--start] = first;

            if (previous >= 0 && nextSlot < capacity) {
                prefixes[nextSlot] = (ushort)previous;
                suffixes[nextSlot] = first;
                lengths[nextSlot] = (previous < LiteralCount ? 1 : lengths[previous]) + 1;
                nextSlot++;
            }
            previous = code;
            previousFirst = first;
            seenData = true;

            token.ThrowIfCancellationRequested();
            settings.Select?.Invoke(length);
            destination.Write(output, start, length);
        }
        token.ThrowIfCancellationRequested();
        return total;
    }

    private static int ReadHeaderByte(Stream source, CancellationToken token) {
        int value = source.ReadByte();
        token.ThrowIfCancellationRequested();
        return value;
    }

    private static OfficeInvalidFileException Corrupt(long offset, string expected) => ArchiveCorruption.Create(FormatName, offset, expected);

    private sealed class CodeReader {
        private readonly Stream _source;
        private readonly CompressedStreamSettings _settings;
        private readonly byte[] _group = new byte[MaximumWidth];
        private long _groupOffset = 3;
        private int _bytes;
        private int _bit;
        private bool _end;

        internal CodeReader(Stream source, CompressedStreamSettings settings) {
            _source = source;
            _settings = settings;
        }

        internal bool TryRead(int width, out int code, out long offset) {
            if (_bytes * 8 - _bit < width) {
                EndGroup(width, requireFullGroup: false);
                ReadGroup(width);
            }
            offset = _groupOffset + _bit / 8;
            if (_bytes * 8 - _bit < width) {
                EndGroup(width, requireFullGroup: false);
                code = 0;
                return false;
            }

            int index = _bit / 8;
            int shift = _bit & 7;
            int bits = _group[index] | (_group[index + 1] << 8);
            if (shift + width > 16) bits |= _group[index + 2] << 16;
            code = (bits >> shift) & ((1 << width) - 1);
            _bit += width;
            return true;
        }

        internal void EndGroup(int width, bool requireFullGroup) {
            if (requireFullGroup && _bytes != width)
                throw Corrupt(_groupOffset + _bytes, "the complete old-width group after CLEAR");
            if (_end && _bytes * 8 - _bit >= 8)
                throw Corrupt(_groupOffset + _bit / 8, "a complete terminal code or at most seven padding bits");
            _bit = _bytes * 8;
        }

        private void ReadGroup(int width) {
            _groupOffset += _bytes;
            _bit = 0;
            _bytes = 0;
            if (_end) return;
            while (_bytes < width) {
                _settings.CancellationToken.ThrowIfCancellationRequested();
                int read = _source.Read(_group, _bytes, width - _bytes);
                if (read == 0) {
                    _settings.CancellationToken.ThrowIfCancellationRequested();
                    if (_source.CanSeek && _source.Position != _source.Length)
                        throw Corrupt(_groupOffset + _bytes, "the remaining admitted input bytes");
                    _end = true;
                    break;
                }
                _bytes += read;
            }
            _settings.CancellationToken.ThrowIfCancellationRequested();
            _settings.Budget.ChargeDone(0, _bytes);
        }
    }
}
