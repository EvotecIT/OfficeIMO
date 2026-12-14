using System.Buffers.Binary;

namespace OfficeIMO.Archives;

/// <summary>Reads the UDF file system of a disc image: ECMA-167 volume structures under the OSTA UDF profile, revisions 1.02
/// to 2.01, on physical partitions. Sparable, virtual and metadata partitions are unsupported, so a hybrid image keeps its
/// ISO 9660 tree instead. Members are published only after the whole tree has been validated.</summary>
internal sealed partial class UdfArchiveDirectory {
    internal const string FormatName = "UDF";
    private const int RecognitionSector = 2048;
    private static readonly int[] CandidateBlockSizes = { 2048, 512, 1024, 4096 };

    private readonly PackageArchiveIndex _index;
    private readonly CancellationToken _token;
    private readonly Dictionary<ushort, (uint Start, uint Length)> _partitions = new();
    private readonly List<ushort> _partitionMaps = new();
    private int _blockSize;

    private UdfArchiveDirectory(PackageArchiveIndex index, CancellationToken token) {
        _index = index; _token = token;
    }

    /// <summary>Whether the volume recognition sequence starting at <paramref name="start"/> holds an NSR02 or NSR03
    /// descriptor inside a BEA01 to TEA01 extended area.</summary>
    internal static bool Recognizes(PackageArchiveIndex index, long start, CancellationToken token) {
        var descriptor = new byte[7];
        bool extended = false, nsr = false;
        for (long offset = start; offset + RecognitionSector <= index.Length && offset < start + 64L * RecognitionSector;
             offset += RecognitionSector) {
            token.ThrowIfCancellationRequested();
            index.ChargeMetadata(descriptor.Length);
            index.Position = offset;
            index.Fill(descriptor, descriptor.Length, token);
            string identifier = System.Text.Encoding.ASCII.GetString(descriptor, 1, 5);
            if (identifier == "BEA01") extended = true;
            else if (identifier is "NSR02" or "NSR03") nsr |= extended;
            else if (identifier == "TEA01") return nsr;
            else if (identifier is not ("CD001" or "BOOT2" or "CDW02")) return false;
        }
        return false;
    }

    /// <summary>Reads and validates the whole tree, then returns its members in directory order without adding them.</summary>
    internal static List<(ArchiveEntry Entry, IReadOnlyList<(long Offset, long Length)> Extents)> Read(
        PackageArchiveIndex index, CancellationToken token) {
        var directory = new UdfArchiveDirectory(index, token);
        UdfLongAddress fileSet = directory.ReadVolume();
        return directory.ReadTree(fileSet);
    }

    private UdfLongAddress ReadVolume() {
        (uint mainLocation, uint mainLength, uint reserveLocation, uint reserveLength) = ReadAnchor();
        try {
            return ReadDescriptorSequence(mainLocation, mainLength);
        } catch (OfficeInvalidFileException) when (reserveLength != 0) {
            _partitions.Clear();
            _partitionMaps.Clear();
            return ReadDescriptorSequence(reserveLocation, reserveLength);
        }
    }

    private (uint, uint, uint, uint) ReadAnchor() {
        foreach (int blockSize in CandidateBlockSizes) {
            long blocks = _index.Length / blockSize;
            foreach (long location in new[] { 256L, blocks - 1, blocks - 257 }) {
                if (location < 256 || location >= blocks || location > uint.MaxValue) continue;
                var block = new byte[512];
                Fill(location * blockSize, block, block.Length);
                if (TryTag(block, 0, block.Length, (uint)location) != 2) continue;
                _blockSize = blockSize;
                return (U32(block, 20), U32(block, 16), U32(block, 28), U32(block, 24));
            }
        }
        throw Corrupt(256L * 2048, "an anchor volume descriptor pointer");
    }

    private UdfLongAddress ReadDescriptorSequence(uint location, uint length) {
        if (length < _blockSize) throw Corrupt(location * (long)_blockSize, "a nonempty volume descriptor sequence");
        var partitions = new Dictionary<ushort, (uint Sequence, uint Start, uint Length)>();
        byte[]? logical = null;
        uint logicalSequence = 0;
        for (uint index = 0; index < length / _blockSize; index++) {
            _token.ThrowIfCancellationRequested();
            uint block = checked(location + index);
            byte[] data = ReadAbsoluteBlock(block);
            ushort tag = Tag(data, 0, data.Length, block, block * (long)_blockSize);
            if (tag == 8) break;
            switch (tag) {
                case 1:
                    if (U16(data, 42) > 1) throw new NotSupportedException("UDF volume sets spanning several discs are unsupported.");
                    break;
                case 3:
                    throw new NotSupportedException("UDF volume descriptor pointers are unsupported.");
                case 5: {
                    string contents = System.Text.Encoding.ASCII.GetString(data, 25, 6);
                    if (contents is not ("+NSR02" or "+NSR03")) throw new NotSupportedException("UDF partitions with " + contents.TrimEnd('\0') + " contents are unsupported.");
                    ushort number = U16(data, 22);
                    uint sequence = U32(data, 16);
                    if (!partitions.TryGetValue(number, out var prior) || sequence >= prior.Sequence)
                        partitions[number] = (sequence, U32(data, 188), U32(data, 192));
                    break;
                }
                case 6: {
                    uint sequence = U32(data, 16);
                    if (logical == null || sequence >= logicalSequence) { logical = data; logicalSequence = sequence; }
                    break;
                }
            }
        }
        if (logical == null) throw Corrupt(location * (long)_blockSize, "a logical volume descriptor");
        if (U32(logical, 212) != _blockSize) throw Corrupt(location * (long)_blockSize + 212, "a logical block size matching the anchor");
        foreach (var pair in partitions) {
            if (((long)pair.Value.Start + pair.Value.Length) * _blockSize > _index.Length)
                throw Corrupt(location * (long)_blockSize, "a partition within the image");
            _partitions[pair.Key] = (pair.Value.Start, pair.Value.Length);
        }
        ReadPartitionMaps(logical, location * (long)_blockSize);
        return UdfLongAddress.Read(logical, 248);
    }

    private void ReadPartitionMaps(byte[] logical, long offset) {
        uint tableLength = U32(logical, 264), count = U32(logical, 268);
        if (tableLength > logical.Length - 440) throw Corrupt(offset + 264, "a partition map table within its descriptor");
        int position = 440, end = 440 + (int)tableLength;
        for (uint map = 0; map < count; map++) {
            if (position + 2 > end || logical[position + 1] < 2 || position + logical[position + 1] > end)
                throw Corrupt(offset + position, "a complete partition map");
            int type = logical[position], length = logical[position + 1];
            if (type == 2 && length == 64) {
                string kind = System.Text.Encoding.ASCII.GetString(logical, position + 5, 23).TrimEnd('\0', ' ');
                throw new NotSupportedException("UDF " + kind.TrimStart('*') + " maps are unsupported.");
            }
            if (type != 1 || length != 6) throw Corrupt(offset + position, "a type 1 or type 2 partition map");
            ushort number = U16(logical, position + 4);
            if (!_partitions.ContainsKey(number)) throw Corrupt(offset + position + 4, "a partition map naming a described partition");
            _partitionMaps.Add(number);
            position += length;
        }
        if (_partitionMaps.Count == 0) throw Corrupt(offset + 268, "at least one partition map");
    }

    /// <summary>The absolute byte offset of a logical block, checked against its partition.</summary>
    private long Address(ushort reference, uint block, long blocks, long source) {
        if (reference >= _partitionMaps.Count) throw Corrupt(source, "a partition reference with a partition map");
        var (start, length) = _partitions[_partitionMaps[reference]];
        if (block > length || blocks > length - block) throw Corrupt(source, "an extent within its partition");
        return ((long)start + block) * _blockSize;
    }

    private byte[] ReadAbsoluteBlock(uint block) {
        var data = new byte[_blockSize];
        Fill(block * (long)_blockSize, data, data.Length);
        return data;
    }

    private byte[] ReadBlock(UdfLongAddress address, ushort expectedTag, long source) {
        long offset = Address(address.Partition, address.Block, 1, source);
        var data = new byte[_blockSize];
        Fill(offset, data, data.Length);
        ushort tag = Tag(data, 0, data.Length, address.Block, offset);
        if (tag != expectedTag) throw Corrupt(offset, "descriptor tag " + expectedTag);
        return data;
    }

    private void Fill(long offset, byte[] buffer, int length) {
        _index.CheckSpan(offset, length);
        _index.ChargeMetadata(length);
        _index.ChargeWork(length);
        _index.Position = offset;
        _index.Fill(buffer, length, _token);
    }

    /// <summary>Validates a descriptor tag (ECMA-167 3/7.2) and returns its identifier.</summary>
    private static ushort Tag(byte[] data, int start, int available, uint? location, long offset) =>
        TryTag(data, start, available, location) ?? throw Corrupt(offset, "a descriptor tag with a valid checksum, CRC and location");

    private static ushort? TryTag(byte[] data, int start, int available, uint? location) {
        if (available < 16) return null;
        byte sum = 0;
        for (int i = 0; i < 16; i++) if (i != 4) sum = unchecked((byte)(sum + data[start + i]));
        if (sum != data[start + 4]) return null;
        ushort version = U16(data, start + 2);
        if (version is not (2 or 3)) return null;
        int crcLength = U16(data, start + 10);
        if (crcLength > available - 16) return null;
        if (Crc(data, start + 16, crcLength) != U16(data, start + 8)) return null;
        if (location.HasValue && U32(data, start + 12) != location.Value) return null;
        return U16(data, start);
    }

    private static readonly ushort[] CrcTable = BuildCrcTable();

    private static ushort[] BuildCrcTable() {
        var table = new ushort[256];
        for (int value = 0; value < 256; value++) {
            int crc = value << 8;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 0x8000) != 0 ? (crc << 1) ^ 0x1021 : crc << 1;
            table[value] = (ushort)crc;
        }
        return table;
    }

    private static ushort Crc(byte[] data, int start, int length) {
        ushort crc = 0;
        for (int i = 0; i < length; i++) crc = (ushort)((crc << 8) ^ CrcTable[((crc >> 8) ^ data[start + i]) & 0xFF]);
        return crc;
    }

    private static ushort U16(byte[] data, int offset) => BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(offset));
    private static uint U32(byte[] data, int offset) => BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset));
    private static ulong U64(byte[] data, int offset) => BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(offset));
    internal static OfficeInvalidFileException Corrupt(long offset, string expected) => ArchiveCorruption.Create(FormatName, offset, expected);

    private readonly record struct UdfLongAddress(uint Length, uint Block, ushort Partition) {
        internal static UdfLongAddress Read(byte[] data, int offset) => new(U32(data, offset), U32(data, offset + 4), U16(data, offset + 8));
    }
}
