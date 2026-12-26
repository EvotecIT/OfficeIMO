#if NET8_0_OR_GREATER
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Archives.Compression;

/// <summary>Decodes version-one LZ4 frames using the published frame and block specifications.</summary>
internal sealed class Lz4FrameDecoder {
    internal const string FormatName = "LZ4";
    internal const uint Magic = 0x184D2204;
    internal const uint LegacyMagic = 0x184C2102;
    internal const int WindowSize = 64 * 1024;
    private const uint RawBlock = 0x80000000;
    private const int WorkUnit = 64;
    // Room after the packed and decoded bytes for whole-word copies; see CopyLiterals.
    private const int WordSlack = 64;

    private readonly Stream _source;
    private readonly Stream _destination;
    private readonly CompressedStreamSettings _settings;
    private readonly CancellationToken _token;
    private readonly long _start;
    private readonly byte[] _header = new byte[14];
    private byte[] _packed = Array.Empty<byte>();
    private byte[] _decoded = Array.Empty<byte>();
    private byte[]? _skipBuffer;
    private long _total;
    private long Offset => _source.Position - _start;

    private Lz4FrameDecoder(Stream source, Stream destination, CompressedStreamSettings settings) {
        _source = source;
        _destination = destination;
        _settings = settings;
        _token = settings.CancellationToken;
        _start = source.Position;
    }

    internal static Lz4ReadResult Decode(Stream source, Stream destination, CompressedStreamSettings settings) =>
        new Lz4FrameDecoder(source, destination, settings).DecodeFrames();

    internal static bool IsSkippable(uint marker) => (marker & 0xFFFFFFF0) == 0x184D2A50;

    private Lz4ReadResult DecodeFrames() {
        long frames = 0, skipped = 0;
        bool checksummed = true;
        while (_source.Position < _source.Length) {
            _token.ThrowIfCancellationRequested();
            long offset = Offset;
            Charge(0, WorkUnit);
            uint magic = ReadUInt32("the frame signature");
            if (IsSkippable(magic)) {
                SkipFrame();
                skipped++;
                continue;
            }
            if (magic == LegacyMagic) throw new NotSupportedException("Legacy LZ4 frames are unsupported.");
            if (magic != Magic) throw Corrupt(offset, "an LZ4 or skippable frame signature");
            long before = _total;
            bool frameChecksummed = DecodeFrame();
            if (_total != before && !frameChecksummed) checksummed = false;
            frames++;
        }
        _token.ThrowIfCancellationRequested();
        if (frames == 0) throw Corrupt(Offset, "at least one LZ4 data frame");
        return new Lz4ReadResult(frames, skipped, _total, _total != 0 && checksummed);
    }

    private void SkipFrame() {
        long remaining = ReadUInt32("the skippable frame size");
        if (remaining > _source.Length - _source.Position) throw Corrupt(Offset, "the complete skippable frame");
        Charge(0, remaining);
        if (remaining == 0) return;
        var buffer = _skipBuffer ??= new byte[WindowSize];
        while (remaining > 0) {
            int count = (int)Math.Min(buffer.Length, remaining);
            Read(buffer, 0, count, "the complete skippable frame");
            remaining -= count;
        }
    }

    private bool DecodeFrame() {
        Frame frame = ReadDescriptor();
        long initial = _total;
        var contentHash = frame.ContentChecksum ? new XxHash32() : null;
        var blockHash = frame.BlockChecksum ? new XxHash32() : null;
        int history = 0;

        while (true) {
            long sizeOffset = Offset;
            Charge(0, WorkUnit);
            uint block = ReadUInt32("the block size or end mark");
            if (block == 0) break;

            bool raw = (block & RawBlock) != 0;
            int packedLength = (int)(block & ~RawBlock);
            if (packedLength > frame.BlockSize) throw Corrupt(sizeOffset, "a block within the descriptor's maximum size");
            long packedOffset = Offset;
            if (packedLength + (frame.BlockChecksum ? 4L : 0) > _source.Length - _source.Position)
                throw Corrupt(packedOffset, "the complete block and any checksum");

            // Charge reading, validation and scanning before consuming the packed bytes.
            Charge(0, packedLength * (frame.BlockChecksum ? 2L : 1L));
            int produced;
            if (raw) {
                CheckOutput(0, packedLength, frame, initial, sizeOffset);
                EnsureDecodedBuffer(packedLength, history);
                Read(_decoded, WindowSize, packedLength, "the complete uncompressed block");
                VerifyBlock(blockHash, _decoded, WindowSize, packedLength);
                produced = packedLength;
            } else {
                if (_packed.Length < packedLength) _packed = new byte[packedLength + WordSlack];
                Read(_packed, 0, packedLength, "the complete compressed block");
                VerifyBlock(blockHash, _packed, 0, packedLength);
                long remaining = _settings.MaximumOutput - _total;
                if (frame.ContentSize is long size) remaining = Math.Min(remaining, size - (_total - initial));
                int capacity = (int)Math.Max(0, Math.Min(frame.BlockSize, remaining));
                EnsureDecodedBuffer(capacity, history);
                // Each literal and match byte counts as work, also when the block turns out to be damaged or too long.
                int decoded = 0;
                try {
                    produced = DecodeBlock(_packed, packedLength, packedOffset, _decoded, WindowSize, history, capacity,
                        (offset, count, input) => CheckOutput(offset, count, frame, initial, input), ref decoded, _token);
                    Charge(0, produced);
                } catch {
                    _settings.Budget.Spend(decoded);
                    throw;
                }
            }

            int keep = frame.Independent ? 0 : Math.Min(WindowSize, history + produced);
            Charge(produced, keep + (frame.ContentChecksum ? 2L : 1L) * produced);
            _settings.Select?.Invoke(produced);
            contentHash?.Append(_decoded, WindowSize, produced);
            _token.ThrowIfCancellationRequested();
            _destination.Write(_decoded, WindowSize, produced);
            _total += produced;
            if (keep > 0) Buffer.BlockCopy(_decoded, WindowSize + produced - keep, _decoded, WindowSize - keep, keep);
            history = keep;
        }

        if (frame.ContentSize is long declared && _total - initial != declared)
            throw Corrupt(Offset - 4, "the declared frame content size");
        if (contentHash != null) VerifyChecksum(contentHash.GetCurrentHash(), "the frame content checksum");
        return frame.BlockChecksum || frame.ContentChecksum;
    }

    private Frame ReadDescriptor() {
        long start = Offset;
        Read(_header, 0, 2, "the frame descriptor");
        byte flags = _header[0], block = _header[1];
        if ((flags >> 6) != 1) throw new NotSupportedException("Only version-one LZ4 frame descriptors are supported.");
        if ((flags & 2) != 0 || (block & 0x8F) != 0)
            throw Corrupt(start, "zero reserved descriptor bits");
        int blockSizeCode = (block >> 4) & 7;
        if (blockSizeCode < 4) throw Corrupt(start + 1, "a defined block size code");
        int blockSize = 1 << (16 + 2 * (blockSizeCode - 4));
        bool hasSize = (flags & 8) != 0, hasDictionaryId = (flags & 1) != 0;
        int descriptorLength = 2 + (hasSize ? 8 : 0) + (hasDictionaryId ? 4 : 0);
        Read(_header, 2, descriptorLength - 2, "the optional frame descriptor fields");
        byte expected = (byte)(XxHash32.Compute(_header, 0, descriptorLength) >> 8);
        long checksumOffset = Offset;
        int actual = _source.ReadByte();
        if (actual != expected) throw Corrupt(checksumOffset, "the frame descriptor checksum");
        if (hasDictionaryId) throw new NotSupportedException("LZ4 frames with a preset dictionary ID are unsupported.");
        ArchiveLimits.Check(WindowSize, _settings.MaximumWindow, nameof(ArchiveDecompressionOptions.MaxWindowBytes));

        long? contentSize = null;
        if (hasSize) {
            ulong size = ArchiveLittleEndian.Read64(_header, 2);
            if (size > (ulong)(_settings.MaximumOutput - _total)) ThrowOutputLimit();
            contentSize = (long)size;
        }
        return new Frame(blockSize, (flags & 32) != 0, (flags & 16) != 0, (flags & 4) != 0, contentSize);
    }

    internal static byte[] DecodeRaw(byte[] packed, int expectedSize, CancellationToken token) {
        var decoded = new byte[expectedSize];
        int reached = 0;
        int produced = DecodeBlock(packed, packed.Length, 0, decoded, 0, 0, expectedSize,
            static (_, _, input) => throw Corrupt(input, "output within the declared block size"), ref reached, token);
        if (produced != expectedSize) throw Corrupt(packed.Length, "the declared block size");
        return decoded;
    }

    /// <summary>
    /// Decodes one block into <paramref name="decoded"/> at <paramref name="destination"/>. Output past
    /// <paramref name="capacity"/> goes to <paramref name="overflow"/>, which throws the limit the caller exceeded.
    /// <paramref name="reached"/> is how much was decoded, also when it throws.
    /// </summary>
    private static int DecodeBlock(byte[] packed, int packedLength, long packedOffset, byte[] decoded, int destination,
        int history, int capacity, Action<int, int, long> overflow, ref int reached, CancellationToken token) {
        int input = 0, produced = 0;
        int lastMatchStart = -1, sequences = 0;
        while (input < packedLength) {
            if ((++sequences & 1023) == 0) token.ThrowIfCancellationRequested();
            int sequenceStart = input;
            int tag = packed[input++];
            int literals = ReadLength(tag >> 4, ref input, packedLength, packedOffset, packed, token);
            if (literals > packedLength - input) throw Corrupt(packedOffset + input, "the sequence's literal bytes");
            if (literals > capacity - produced) Overflow(overflow, produced, literals, packedOffset + sequenceStart);
            CopyLiterals(packed, input, decoded, destination + produced, literals);
            input += literals;
            produced += literals;
            reached = produced;

            if (input == packedLength) {
                if (lastMatchStart >= 0 && (literals < 5 || produced - lastMatchStart < 12))
                    throw Corrupt(packedOffset + sequenceStart, "the required final literals and last-match spacing");
                return produced;
            }

            if (packedLength - input < 2) throw Corrupt(packedOffset + input, "a two-byte match distance");
            int distance = packed[input] | packed[input + 1] << 8;
            if (distance == 0 || distance > history + produced)
                throw Corrupt(packedOffset + input, "a nonzero match distance within the available history");
            input += 2;
            int match = 4 + ReadLength(tag & 15, ref input, packedLength, packedOffset, packed, token);
            if (match > capacity - produced) Overflow(overflow, produced, match, packedOffset + sequenceStart);
            int target = destination + produced;
            if (!TryCopyShortMatch(decoded, target, distance, match)) CopyMatch(decoded, target, distance, match, token);
            lastMatchStart = produced;
            produced += match;
            reached = produced;
        }
        throw Corrupt(packedOffset + input, "a final literal-only sequence");
    }

    // Short copies write whole 16- or 8-byte words when the arrays have room. Bytes written past the copy's end lie
    // beyond everything decoded so far, so the next sequence overwrites them before anything reads them.
    private static void CopyLiterals(byte[] packed, int input, byte[] decoded, int target, int count) {
#if NET8_0_OR_GREATER
        if (count <= 16 && input <= packed.Length - 16 && target <= decoded.Length - 16) {
            Unsafe.WriteUnaligned(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(decoded), target),
                Unsafe.ReadUnaligned<Vector128<byte>>(ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(packed), input)));
            return;
        }
#endif
        Buffer.BlockCopy(packed, input, decoded, target, count);
    }

    // A match whose distance is at least the word size never reads a word it is still writing.
    private static bool TryCopyShortMatch(byte[] decoded, int target, int distance, int count) {
#if NET8_0_OR_GREATER
        if (count > 64 || target > decoded.Length - 64) return false;
        ref byte output = ref Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(decoded), target);
        if (distance >= 16) {
            for (int offset = 0; offset < count; offset += 16)
                Unsafe.WriteUnaligned(ref Unsafe.Add(ref output, offset), Unsafe.ReadUnaligned<Vector128<byte>>(ref Unsafe.Add(ref output, offset - distance)));
            return true;
        }
        if (distance >= 8) {
            for (int offset = 0; offset < count; offset += 8)
                Unsafe.WriteUnaligned(ref Unsafe.Add(ref output, offset), Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref output, offset - distance)));
            return true;
        }
        return false;
#else
        return false;
#endif
    }

    private static void Overflow(Action<int, int, long> overflow, int produced, int count, long offset) {
        overflow(produced, count, offset);
        throw new InvalidOperationException("The LZ4 output bound was exceeded without a limit error.");
    }

    private static int ReadLength(int length, ref int input, int packedLength, long packedOffset, byte[] packed, CancellationToken token) {
        if (length != 15) return length;
        int next;
        do {
            if (input == packedLength) throw Corrupt(packedOffset + input, "a terminating length byte");
            if ((input & (WindowSize - 1)) == 0) token.ThrowIfCancellationRequested();
            next = packed[input++];
            if (next > int.MaxValue - length - 4) throw Corrupt(packedOffset + input, "a bounded sequence length");
            length += next;
        } while (next == 255);
        return length;
    }

    private static void CopyMatch(byte[] decoded, int destination, int distance, int count, CancellationToken token) {
        int copied = Math.Min(distance, count);
        Buffer.BlockCopy(decoded, destination - distance, decoded, destination, copied);
        // The seed establishes the period; double the available prefix until the overlap is complete.
        while (copied < count) {
            token.ThrowIfCancellationRequested();
            int take = Math.Min(copied, count - copied);
            Buffer.BlockCopy(decoded, destination, decoded, destination + copied, take);
            copied += take;
        }
    }

    private void CheckOutput(int produced, int count, Frame frame, long initial, long offset) {
        int blockTotal = produced + count;
        if (blockTotal > frame.BlockSize) throw Corrupt(offset, "output within the block size");
        if (frame.ContentSize is long declared && blockTotal > declared - (_total - initial))
            throw Corrupt(offset, "output within the declared frame content size");
        if (blockTotal > _settings.MaximumOutput - _total) ThrowOutputLimit();
    }

    private void VerifyBlock(XxHash32? hash, byte[] buffer, int offset, int count) {
        if (hash == null) return;
        // A block checksum has its own state, independent of the frame's decoded-content checksum.
        hash.Reset();
        hash.Append(buffer, offset, count);
        VerifyChecksum(hash.GetCurrentHash(), "the block checksum");
    }

    private void VerifyChecksum(uint expected, string field) {
        long offset = Offset;
        if (ReadUInt32(field) != expected) throw Corrupt(offset, field);
    }

    private void ThrowOutputLimit() => throw ArchiveLimits.Exceeded(_settings.OutputLimitName, _settings.MaximumOutput);

    private void Charge(long expanded, long work) {
        _token.ThrowIfCancellationRequested();
        _settings.Budget.Charge(expanded, work);
    }

    private uint ReadUInt32(string field) {
        Read(_header, 0, 4, field);
        return ArchiveLittleEndian.Read32(_header, 0);
    }

    private void Read(byte[] bytes, int offset, int count, string field) {
        while (count > 0) {
            _token.ThrowIfCancellationRequested();
            int read = _source.Read(bytes, offset, Math.Min(WindowSize, count));
            if (read == 0) throw Corrupt(Offset, field);
            offset += read;
            count -= read;
        }
    }

    private void EnsureDecodedBuffer(int outputCapacity, int history) {
        int length = WindowSize + outputCapacity;
        if (_decoded.Length >= length) return;
        if (history > 0) Charge(0, history);
        var replacement = new byte[length + WordSlack];
        // Linked blocks store live history immediately before the shared output offset.
        if (history > 0)
            Buffer.BlockCopy(_decoded, WindowSize - history, replacement, WindowSize - history, history);
        _decoded = replacement;
    }

    private static OfficeInvalidFileException Corrupt(long offset, string field) => ArchiveCorruption.Create(FormatName, offset, field);

    private readonly struct Frame {
        internal Frame(int blockSize, bool independent, bool blockChecksum, bool contentChecksum, long? contentSize) {
            BlockSize = blockSize;
            Independent = independent;
            BlockChecksum = blockChecksum;
            ContentChecksum = contentChecksum;
            ContentSize = contentSize;
        }

        internal int BlockSize { get; }
        internal bool Independent { get; }
        internal bool BlockChecksum { get; }
        internal bool ContentChecksum { get; }
        internal long? ContentSize { get; }
    }
}
