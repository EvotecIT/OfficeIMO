using System.IO.Compression;

namespace OfficeIMO.Core.Internal;

internal static partial class OfficeArchiveSafety {
    internal static bool HasSupportedZipFlags(ushort flags, ushort method) =>
        HasSupportedZipFlags(flags, method, allowZstandard: false, allowBZip2: false);

    internal static bool HasSupportedZipFlags(ushort flags, ushort method, bool allowZstandard) =>
        HasSupportedZipFlags(flags, method, allowZstandard, allowBZip2: false);

    internal static bool HasSupportedZipFlags(ushort flags, ushort method, bool allowZstandard, bool allowBZip2) =>
        HasSupportedZipFlags(flags, method, allowZstandard, allowBZip2, allowDeflate64: false);

    internal static bool HasSupportedZipFlags(ushort flags, ushort method, bool allowZstandard, bool allowBZip2, bool allowDeflate64) =>
        HasSupportedZipFlags(flags, method, allowZstandard, allowBZip2, allowDeflate64, allowLzma: false, allowXz: false);

    /// <summary>Supports UTF-8 names and descriptors, plus method-specific flags for Deflate, Deflate64 and LZMA.</summary>
    internal static bool HasSupportedZipFlags(ushort flags, ushort method, bool allowZstandard, bool allowBZip2,
        bool allowDeflate64, bool allowLzma, bool allowXz, bool allowLegacy = false, bool allowPpmd = false) =>
        ((allowLegacy && method is >= 1 and <= 6) || method == 0 || method == 8 || (allowDeflate64 && method == 9) ||
            (allowZstandard && method == 93) || (allowBZip2 && method == 12) || (allowLzma && method == 14) || (allowXz && method == 95) || (allowPpmd && method == 98)) &&
        (flags & ~(method switch { 6 or 8 or 9 => 0x080e, 14 => 0x080a, _ => 0x0808 })) == 0;

    private readonly struct ZipEntryCoordinates(ulong compressed, ulong expanded, ulong offset, uint disk, bool zip64) {
        internal ulong Compressed { get; } = compressed;
        internal ulong Expanded { get; } = expanded;
        internal ulong Offset { get; } = offset;
        internal uint Disk { get; } = disk;
        internal bool Zip64 { get; } = zip64;
    }

    private static bool TryReadZipEntryCoordinates(byte[] header, int headerOffset, byte[] extra, int extraOffset, int extraLength,
        out ZipEntryCoordinates coordinates) => TryResolveZip64Coordinates(
            ReadZipUInt32(header, headerOffset + 20), ReadZipUInt32(header, headerOffset + 24),
            ReadZipUInt32(header, headerOffset + 42), ReadZipUInt16(header, headerOffset + 34), extra, extraOffset, extraLength, out coordinates);

    private static ZipCentralDirectoryRecord CreateZipCentralRecord(byte[] header, ZipEntryCoordinates coordinates,
        byte[] name, byte[] extra, long localOffset, long memberBound, long centralOffset, int centralLength) {
        ushort method = ReadZipUInt16(header, 10);
        bool zip64Compressed = ReadZipUInt32(header, 20) == uint.MaxValue;
        bool zip64Uncompressed = ReadZipUInt32(header, 24) == uint.MaxValue;
        ushort flags = ReadZipUInt16(header, 8);
        // Only WinZip AES members, UTC times and unflagged names that may take an Info-ZIP Unicode Path need their extra
        // field after the directory scan. The fallback name can be ASCII (cafe.txt for café.txt), so the field decides.
        bool keepExtra = method == 99 || OfficeZipUnicodeExtraFields.HasField(extra, OfficeZipUnicodeExtraFields.ExtendedTimestampId)
            || OfficeZipUnicodeExtraFields.HasField(extra, OfficeZipUnicodeExtraFields.NtfsId) || ((flags & 0x0800) == 0 &&
            (HasNonAsciiByte(name) || OfficeZipUnicodeExtraFields.HasField(extra, OfficeZipUnicodeExtraFields.UnicodePathId)));
        return new ZipCentralDirectoryRecord(flags, method, ReadZipUInt32(header, 16),
            (long)coordinates.Compressed, (long)coordinates.Expanded, name, localOffset, memberBound, coordinates.Zip64,
            ReadZipUInt16(header, 12), ReadZipUInt16(header, 14), keepExtra ? extra : null,
            ReadZipUInt16(header, 4), ReadZipUInt32(header, 38), centralOffset, centralLength,
            usesZip64Sizes: zip64Compressed || zip64Uncompressed,
            usesZip64Offset: ReadZipUInt32(header, 42) == uint.MaxValue);
    }

    private static bool HasNonAsciiByte(byte[] bytes) {
        foreach (byte value in bytes) if (value > 0x7F) return true;
        return false;
    }

    private static bool TryResolveZip64Coordinates(ulong compressed, ulong expanded, ulong offset, uint disk,
        byte[] extra, int extraOffset, int extraLength, out ZipEntryCoordinates coordinates) {
        coordinates = default;
        if (!TryFindZip64Extra(extra, extraOffset, extraLength, out int zip64Offset, out int zip64Length)) return false;
        if (compressed == uint.MaxValue || expanded == uint.MaxValue || offset == uint.MaxValue || disk == ushort.MaxValue) {
            if (zip64Offset < 0) return false;
            int valueEnd = zip64Offset + zip64Length;
            if (expanded == uint.MaxValue) { if (zip64Offset > valueEnd - 8) return false; expanded = ReadZipUInt64(extra, zip64Offset); zip64Offset += 8; }
            if (compressed == uint.MaxValue) { if (zip64Offset > valueEnd - 8) return false; compressed = ReadZipUInt64(extra, zip64Offset); zip64Offset += 8; }
            if (offset == uint.MaxValue) { if (zip64Offset > valueEnd - 8) return false; offset = ReadZipUInt64(extra, zip64Offset); zip64Offset += 8; }
            if (disk == ushort.MaxValue) { if (zip64Offset > valueEnd - 4) return false; disk = ReadZipUInt32(extra, zip64Offset); }
        }
        if (compressed > long.MaxValue || expanded > long.MaxValue || offset > long.MaxValue) return false;
        coordinates = new ZipEntryCoordinates(compressed, expanded, offset, disk, zip64Offset >= 0);
        return true;
    }

    /// <summary>Resolves the size fields of a local header through its ZIP64 extra field. False means that the extra field is
    /// malformed, repeated or lacks a size that the header masks.</summary>
    internal static bool TryResolveZipLocalSizes(uint compressed, uint expanded, byte[] extra, out long compressedSize,
        out long expandedSize, out bool hasZip64Extra) {
        bool resolved = TryResolveZip64Coordinates(compressed, expanded, 0, 0, extra, 0, extra.Length, out var sizes);
        compressedSize = (long)sizes.Compressed; expandedSize = (long)sizes.Expanded; hasZip64Extra = sizes.Zip64;
        return resolved;
    }

    private static bool TryFindZip64Extra(byte[] extra, int offset, int length, out int zip64Offset, out int zip64Length) {
        zip64Offset = -1; zip64Length = 0;
        int end = offset + length;
        while (offset < end) {
            // zipalign and similar tools pad an extra field with fewer zero bytes than another field header takes.
            if (offset > end - 4) return IsZipExtraPadding(extra, offset, end);
            ushort id = ReadZipUInt16(extra, offset), size = ReadZipUInt16(extra, offset + 2);
            offset += 4;
            if (size > end - offset) return false;
            if (id == 1) {
                if (zip64Offset >= 0) return false;
                zip64Offset = offset; zip64Length = size;
            }
            offset += size;
        }
        return true;
    }

    /// <summary>Whether an extra field ends at <paramref name="offset"/>, followed at most by one to three zero bytes.</summary>
    internal static bool IsZipExtraPadding(byte[] extra, int offset, int end) {
        if (offset < end - 3) return false;
        for (; offset < end; offset++) if (extra[offset] != 0) return false;
        return true;
    }

    /// <summary>Checks the local header and bounded compressed range even when a member is excluded.</summary>
    internal static long ValidateEntryPayload(Stream source, ZipCentralDirectoryRecord record) =>
        ValidateEntryPayload(source, record, encrypted: false);

    /// <summary>Checks the local header and bounded payload range. With <paramref name="encrypted"/> the caller has
    /// already accepted the member's encryption flags and method and checks the payload length against the
    /// encryption overhead itself.</summary>
    internal static long ValidateEntryPayload(Stream source, ZipCentralDirectoryRecord record, bool encrypted) =>
        ValidateEntryPayload(source, record, encrypted, out _);

    /// <summary>As <see cref="ValidateEntryPayload(Stream, ZipCentralDirectoryRecord, bool)"/>, also returning the local
    /// header's validated extra field, which encrypted members compare with the central one.</summary>
    internal static long ValidateEntryPayload(Stream source, ZipCentralDirectoryRecord record, bool encrypted, out byte[] localExtra,
        bool requireZeroLocalCrc = false) =>
        ValidateEntryPayload(source, record, encrypted, out localExtra, out _, requireZeroLocalCrc);

    internal static long ValidateEntryPayload(Stream source, ZipCentralDirectoryRecord record, bool encrypted, out byte[] localExtra,
        out long localEnd, bool requireZeroLocalCrc, long? nextRecordOffset) =>
        ValidateEntryPayload(source, record, encrypted, out localExtra, out localEnd, requireZeroLocalCrc,
            nextRecordOffset, allowZstandard: false, allowBZip2: false);

    internal static long ValidateEntryPayload(Stream source, ZipCentralDirectoryRecord record, bool encrypted, out byte[] localExtra,
        out long localEnd, bool requireZeroLocalCrc = false, long? nextRecordOffset = null, bool allowZstandard = false) =>
        ValidateEntryPayload(source, record, encrypted, out localExtra, out localEnd, requireZeroLocalCrc,
            nextRecordOffset, allowZstandard, allowBZip2: false);

    internal static long ValidateEntryPayload(Stream source, ZipCentralDirectoryRecord record, bool encrypted, out byte[] localExtra,
        out long localEnd, bool requireZeroLocalCrc, long? nextRecordOffset, bool allowZstandard, bool allowBZip2) =>
        ValidateEntryPayload(source, record, encrypted, out localExtra, out localEnd, requireZeroLocalCrc,
            nextRecordOffset, allowZstandard, allowBZip2, allowDeflate64: false);

    internal static long ValidateEntryPayload(Stream source, ZipCentralDirectoryRecord record, bool encrypted, out byte[] localExtra,
        out long localEnd, bool requireZeroLocalCrc, long? nextRecordOffset, bool allowZstandard, bool allowBZip2, bool allowDeflate64) =>
        ValidateEntryPayload(source, record, encrypted, out localExtra, out localEnd, requireZeroLocalCrc,
            nextRecordOffset, allowZstandard, allowBZip2, allowDeflate64, allowLzma: false, allowXz: false);

    internal static long ValidateEntryPayload(Stream source, ZipCentralDirectoryRecord record, bool encrypted, out byte[] localExtra,
        out long localEnd, bool requireZeroLocalCrc, long? nextRecordOffset, bool allowZstandard, bool allowBZip2, bool allowDeflate64,
        bool allowLzma, bool allowXz, bool allowLegacy = false, bool allowPpmd = false) {
        try {
            return ValidateEntryPayloadAt(source, record, encrypted, out localExtra, out localEnd, requireZeroLocalCrc,
                nextRecordOffset, allowZstandard, allowBZip2, allowDeflate64, allowLzma, allowXz, allowLegacy, allowPpmd);
        } catch (InvalidDataException error) when (!error.Data.Contains(OfficeCorruptData.OffsetKey)) {
            // Every check concerns the member whose local header starts here.
            throw OfficeCorruptData.At("ZIP", record.LocalHeaderOffset, error.Message);
        }
    }

    private static long ValidateEntryPayloadAt(Stream source, ZipCentralDirectoryRecord record, bool encrypted, out byte[] localExtra,
        out long localEnd, bool requireZeroLocalCrc, long? nextRecordOffset, bool allowZstandard, bool allowBZip2, bool allowDeflate64,
        bool allowLzma, bool allowXz, bool allowLegacy = false, bool allowPpmd = false) {
        if (!encrypted && !HasSupportedZipFlags(record.SupportFlags, record.CompressionMethod, allowZstandard, allowBZip2, allowDeflate64, allowLzma, allowXz, allowLegacy, allowPpmd))
            throw new InvalidDataException("ZIP entry uses unsupported compression flags.");
        long offset = record.LocalHeaderOffset;
        long bound = Math.Min(nextRecordOffset ?? record.PayloadUpperBound, record.PayloadUpperBound);
        var header = new byte[30];
        ReadZipLocalHeader(source, offset, bound, header);
        long payload = ValidateZipLocalHeader(source, record, header, bound, requireZeroLocalCrc);
        bool strictDescriptorSizes = !encrypted && RequiresExactZipDescriptor(record.CompressionMethod);
        localExtra = ValidateLocalIntegrity(source, header, offset, payload, bound, record.Crc32,
            record.CompressedSize, record.UncompressedSize, record.UsesZip64Sizes, out localEnd, encrypted,
            nextRecordOffset.HasValue, strictDescriptorSizes,
            allowWideDescriptorForZip64Offset: !encrypted && record.CompressionMethod == 14 && record.UsesZip64Offset);
        return payload;
    }

    private static void ReadZipLocalHeader(Stream source, long offset, long bound, byte[] header) {
        if (offset < 0 || offset > bound - 30 || bound > source.Length)
            throw new InvalidDataException("ZIP local header is outside its package bounds.");
        ReadExactlyAt(source, offset, header, header.Length);
    }

    private static long ValidateZipLocalHeader(Stream source, ZipCentralDirectoryRecord record, byte[] header,
        long bound, bool requireZeroLocalCrc) {
        // Some writers set the UTF-8 name flag in only one of the two headers. The names are compared byte for byte
        // below, and an ASCII name decodes the same either way, so only that flag may differ, and only for ASCII names.
        if (requireZeroLocalCrc && ReadZipUInt32(header, 14) != 0)
            throw new InvalidDataException("The local ZIP header must declare a zero CRC.");
        ushort localFlags = ReadZipUInt16(header, 6);
        if (ReadZipUInt32(header, 0) != 0x04034b50U
            || localFlags != record.Flags && ((localFlags ^ record.Flags) != 0x0800 || !IsAsciiName(record.NameBytes))
            || ReadZipUInt16(header, 8) != record.CompressionMethod)
            throw new InvalidDataException("ZIP local and central compression metadata disagree.");
        int nameLength = ReadZipUInt16(header, 26);
        long offset = record.LocalHeaderOffset;
        int headerLength = 30 + nameLength + ReadZipUInt16(header, 28);
        if (headerLength > bound - offset || record.CompressedSize > bound - offset - headerLength
            || nameLength != record.NameBytes.Length)
            throw new InvalidDataException("ZIP compressed payload or name is outside its package bounds.");
        var name = new byte[nameLength];
        ReadExactlyAt(source, offset + 30, name, name.Length);
        if (!name.AsSpan().SequenceEqual(record.NameBytes)) throw new InvalidDataException("ZIP local and central names disagree.");
        return offset + headerLength;
    }

    /// <summary>Reads the local extra field of a member whose local header has been validated.</summary>
    internal static byte[] ReadZipLocalExtra(Stream source, ZipCentralDirectoryRecord record) {
        var lengths = new byte[4];
        ReadExactlyAt(source, record.LocalHeaderOffset + 26, lengths, lengths.Length);
        byte[] extra = NewBytes(ReadZipUInt16(lengths, 2));
        ReadExactlyAt(source, record.LocalHeaderOffset + 30 + ReadZipUInt16(lengths, 0), extra, extra.Length);
        return extra;
    }

    private static bool IsAsciiName(byte[] name) {
        foreach (byte value in name) if (value >= 0x80) return false;
        return true;
    }

    private static byte[] ValidateLocalIntegrity(Stream source, byte[] header, long offset, long payload, long bound,
        uint checksum, long compressedSize, long expandedSize, bool centralZip64, out long localEnd,
        bool encrypted = false, bool exactDescriptorWidth = false, bool strictDescriptorSizes = false,
        bool volumeProfile = false, bool allowWideDescriptorForZip64Offset = false) {
        if (!encrypted && ReadZipUInt16(header, 8) == 0 && compressedSize != expandedSize)
            throw new InvalidDataException("A stored ZIP member has inconsistent compressed and expanded sizes.");
        byte[] extra = NewBytes(ReadZipUInt16(header, 28));
        ReadExactlyAt(source, offset + 30 + ReadZipUInt16(header, 26), extra, extra.Length);
        if (!TryFindZip64Extra(extra, 0, extra.Length, out int zip64Offset, out int zip64Length))
            throw new InvalidDataException("ZIP local extra fields are malformed or repeat ZIP64 metadata.");
        localEnd = payload + compressedSize;
        bool descriptor = (ReadZipUInt16(header, 6) & 8) != 0;
        if (volumeProfile) {
            bool packedSentinel = ReadZipUInt32(header, 18) == uint.MaxValue;
            bool expandedSentinel = ReadZipUInt32(header, 22) == uint.MaxValue;
            if (packedSentinel != expandedSentinel || packedSentinel && zip64Length != 16)
                throw new InvalidDataException("A ZIP64 local size extra must replace both local sizes.");
            // The ordinary member reader treats a local ZIP64 extra as a size declaration when opening a descriptor.
            if (descriptor && zip64Offset >= 0 && !packedSentinel)
                throw new InvalidDataException("ZIP64 descriptor sizing must agree with the member's size fields.");
        }
        if (!descriptor) {
            uint compressed = ReadZipUInt32(header, 18), expanded = ReadZipUInt32(header, 22);
            if (ReadZipUInt32(header, 14) != checksum
                || !TryResolveZip64Coordinates(compressed, expanded, 0, 0, extra, 0, extra.Length, out var local)
                || local.Compressed != (ulong)compressedSize || local.Expanded != (ulong)expandedSize)
                throw new InvalidDataException("ZIP local and central checksums or sizes disagree.");
        } else {
            bool localZip64 = strictDescriptorSizes || volumeProfile
                ? ValidateZipDescriptorLocalSizes(header, extra, checksum, compressedSize, expandedSize)
                : zip64Offset >= 0;
            localEnd += ValidateZipDataDescriptor(source, localEnd, bound, checksum, compressedSize, expandedSize,
                centralZip64 || localZip64, exactDescriptorWidth, strictLayout: strictDescriptorSizes,
                volumeDescriptor: volumeProfile, allowWideDescriptorForZip64Offset: allowWideDescriptorForZip64Offset);
        }
        return extra;
    }

    /// <summary>Opens the bounded raw compressed range without a declared-size decoded-output clamp.</summary>
    internal static Stream OpenEntryPayload(Stream source, ZipCentralDirectoryRecord record, CancellationToken cancellationToken = default) {
        long payload = ValidateEntryPayload(source, record);
        var compressed = new SeekableReadWindowStream(source, payload, record.CompressedSize);
        if (record.CompressionMethod == 0) return compressed;
        if (record.CompressionMethod == 8) {
            try {
                if (!OfficeDeflateStreamValidator.TryValidateExact(compressed, record.UncompressedSize, cancellationToken))
                    throw new InvalidDataException("ZIP member has invalid or incomplete Deflate framing.");
                return new DeflateStream(compressed, CompressionMode.Decompress);
            } catch {
                compressed.Dispose();
                throw;
            }
        }
        compressed.Dispose();
        throw new NotSupportedException("ZIP members must be stored or Deflate-compressed.");
    }
}
