namespace OfficeIMO.Archives;

/// <summary>Reads Windows Imaging files as described in Microsoft's "Windows Imaging File Format (WIM)" paper: one file, or
/// the joined parts of a split set. Members are published in image order after the lookup table and directory tree have been
/// checked. Integrity tables, XML data, security descriptors and short names are not reported.</summary>
internal sealed partial class WimArchiveDirectory {
    internal const string FormatName = "WIM";
    private const int HeaderSize = 208, LookupEntrySize = 50;
    private const int XpressBlock = Compression.XpressHuffmanDecoder.MaximumBlock;
    private const uint Version = 0x10D00, SolidVersion = 0xE00;

    private readonly PackageArchiveIndex _index;
    private readonly CancellationToken _token;
    private readonly Dictionary<WimHash, WimResource> _resources = new();
    private readonly List<WimResource> _images = new();
    private readonly List<WimResource?> _payloads = new();
    private WimResourceReader _reader = null!;

    private WimArchiveDirectory(PackageArchiveIndex index, CancellationToken token) {
        _index = index; _token = token;
    }

    internal static bool HasSignature(byte[] bytes, int length) => length >= 8 && bytes.AsSpan(0, 8).SequenceEqual("MSWIM\0\0\0"u8);

    /// <summary>Adds every member to the index and returns its payload, or null for a member without one, by ordinal.</summary>
    internal static (WimResourceReader Reader, IReadOnlyList<WimResource?> Payloads) Read(PackageArchiveIndex index, CancellationToken token) {
        var directory = new WimArchiveDirectory(index, token);
        int images = directory.ReadParts();
        if (directory._images.Count != images) throw index.Corrupt(44, "one metadata resource for each image");
        for (int image = 0; image < images; image++) directory.ReadImage(image, images > 1 ? image + 1 + "/" : string.Empty);
        return (directory._reader, directory._payloads);
    }

    /// <summary>Reads the header and lookup table of each part. Joined parts follow each other, so a part starts where the last
    /// resource of the previous one ends.</summary>
    private int ReadParts() {
        byte[] first = ReadHeader(0);
        int parts = ArchiveLittleEndian.Read16(first, 42);
        _reader = CreateReader(first);
        if (parts == 0) throw _index.Corrupt(42, "a part count of at least one");
        long start = 0;
        for (int part = 1; part <= parts; part++) {
            _token.ThrowIfCancellationRequested();
            if (part > 1 && start == _index.Length) throw MissingParts(parts);
            byte[] header = part == 1 ? first : ReadHeader(start);
            if (ArchiveLittleEndian.Read16(header, 40) != part) {
                if (part == 1) throw MissingParts(parts);
                throw _index.Corrupt(start + 40, "part " + part + " of the split set");
            }
            // The flags, chunk size, set identifier and part count agree across a set.
            if (!header.AsSpan(24, 16).SequenceEqual(first.AsSpan(24, 16)) || ArchiveLittleEndian.Read16(header, 42) != parts
                || !header.AsSpan(20, 4).SequenceEqual(first.AsSpan(20, 4)) || CompressionFlags(header) != CompressionFlags(first))
                throw _index.Corrupt(start + 24, "a part of the same split set");
            start = ReadLookupTable(header, start, part);
        }
        uint images = ArchiveLittleEndian.Read32(first, 44);
        return images <= int.MaxValue ? (int)images : throw _index.Corrupt(44, "a representable image count");
    }

    private static NotSupportedException MissingParts(int parts) =>
        new("The file belongs to a split WIM set of " + parts + " parts. Open all of them together, in order.");

    private byte[] ReadHeader(long start) {
        var header = new byte[HeaderSize];
        Fill(start, header, header.Length);
        if (!HasSignature(header, header.Length)) throw _index.Corrupt(start, "a WIM header");
        uint size = ArchiveLittleEndian.Read32(header, 8), version = ArchiveLittleEndian.Read32(header, 12);
        if (version == SolidVersion) throw new NotSupportedException("Solid WIM (ESD) files with LZMS compression are unsupported.");
        if (version != Version) throw new NotSupportedException("WIM version 0x" + version.ToString("X") + " is unsupported.");
        return size == HeaderSize ? header : throw _index.Corrupt(start + 8, "a 208-byte header");
    }

    private static uint CompressionFlags(byte[] header) => ArchiveLittleEndian.Read32(header, 16) & 0xFFFF0002;

    private WimResourceReader CreateReader(byte[] header) {
        uint flags = CompressionFlags(header), chunk = ArchiveLittleEndian.Read32(header, 20);
        if ((flags & 2) == 0) return new WimResourceReader(_index, ArchiveCompression.Stored, 65536);
        if (chunk == 0) chunk = WimResourceReader.LzxChunk;
        ArchiveLimits.Check(chunk, _index.WindowLimit, nameof(ArchiveReaderOptions.MaxWindowBytes));
        switch (flags >> 16) {
            case 2:
                if (chunk is not (4096 or 8192 or 16384 or 32768 or XpressBlock))
                    throw new NotSupportedException("WIM XPRESS chunks of " + chunk + " bytes are unsupported.");
                return new WimResourceReader(_index, ArchiveCompression.Xpress, (int)chunk);
            case 4:
                if (chunk != WimResourceReader.LzxChunk)
                    throw new NotSupportedException("WIM LZX chunks of " + chunk + " bytes are unsupported.");
                return new WimResourceReader(_index, ArchiveCompression.Lzx, (int)chunk);
            case 8: throw new NotSupportedException("WIM LZMS compression is unsupported.");
            default: throw new NotSupportedException("WIM compression flags 0x" + flags.ToString("X") + " are unsupported.");
        }
    }

    /// <summary>Indexes the resources of one part and returns the offset after its last resource.</summary>
    private long ReadLookupTable(byte[] header, long start, int part) {
        long end = start + HeaderSize;
        WimResource lookup = ReadResourceHeader(header, 48, start, start + 48, null, ref end);
        // The XML data and the optional integrity table only mark where the part ends.
        ReadResourceHeader(header, 72, start, start + 72, null, ref end);
        ReadResourceHeader(header, 124, start, start + 124, null, ref end);
        if (lookup.Size % LookupEntrySize != 0) throw _index.Corrupt(start + 48, "a lookup table of whole entries");
        byte[] table = ReadSmall(lookup, out int length);
        for (int position = 0; position < length; position += LookupEntrySize) {
            _token.ThrowIfCancellationRequested();
            byte flags = table[position + 7];
            // A table may also list resources that other parts of the set hold.
            if ((flags & 1) != 0 || ArchiveLittleEndian.Read16(table, position + 24) != part) continue;
            WimHash hash = WimHash.Read(table, position + 30);
            WimResource resource = ReadResourceHeader(table, position, start, lookup.Offset + position, hash, ref end);
            if ((flags & 2) != 0) _images.Add(resource);
            else if (!_resources.ContainsKey(hash)) _resources.Add(hash, resource);
        }
        return end;
    }

    /// <summary>Reads a resource header: a 56-bit packed size, flags, an offset within the part and the original size.</summary>
    private WimResource ReadResourceHeader(byte[] data, int position, long start, long source, WimHash? hash, ref long end) {
        byte flags = data[position + 7];
        if ((flags & 0x10) != 0) throw new NotSupportedException("Solid WIM resources are unsupported.");
        if ((flags & 8) != 0) throw new NotSupportedException("WIM resources spanning several parts are unsupported.");
        long packed = (long)(ArchiveLittleEndian.Read64(data, position) & 0x00FFFFFFFFFFFFFF);
        ulong offset = ArchiveLittleEndian.Read64(data, position + 8), size = ArchiveLittleEndian.Read64(data, position + 16);
        bool compressed = (flags & 4) != 0;
        long available = _index.Length - start;
        if (offset > (ulong)available || packed > available - (long)offset) throw _index.Corrupt(source, "a resource within the file");
        if (size > long.MaxValue || !compressed && (long)size != packed || compressed && (size == 0) != (packed == 0))
            throw _index.Corrupt(source + 16, "matching resource sizes");
        if (compressed && _reader.Compression == ArchiveCompression.Stored)
            throw _index.Corrupt(source + 7, "no compressed resource in an uncompressed file");
        end = Math.Max(end, start + (long)offset + packed);
        return new WimResource(start + (long)offset, packed, (long)size, compressed && size != 0, hash);
    }

    /// <summary>Decodes metadata into memory after charging its declared size. The buffer grows with what decodes.</summary>
    private byte[] ReadSmall(WimResource resource, out int length) {
        if (resource.Size > int.MaxValue / 2) throw _index.Corrupt(resource.Offset, "metadata no larger than 1 GiB");
        _index.ChargeMetadata(resource.Size);
        _index.ChargeWork(resource.Size);
        using var output = new MemoryStream((int)Math.Min(resource.Size, 1 << 20));
        _reader.Copy(resource, output, _token);
        length = (int)output.Length;
        return output.GetBuffer();
    }

    private void Fill(long offset, byte[] buffer, int length) {
        _index.ChargeMetadata(length);
        _index.ChargeWork(length);
        _index.Position = offset;
        _index.Fill(buffer, length, _token);
    }
}
