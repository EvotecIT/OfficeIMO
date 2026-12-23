using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives;

internal static partial class ZipArchiveContent {
    /// <summary>Checks a plain stored member in a shared range of the archive, instead of copying it out. False means
    /// that the ordinary path has to read it, which also reports what is wrong with a damaged one.</summary>
    internal static bool TryShareStored(Stream source, ArchiveMemberRanges ranges, OfficeArchiveSafety.ZipCentralDirectoryRecord record,
        CancellationToken token, out ArraySegment<byte> bytes) {
        bytes = default;
        if ((record.Flags & 1) != 0 || record.CompressionMethod != 0 || record.CompressedSize != record.UncompressedSize) return false;
        long payload = ZipEncryption.ValidatePayload(source, record, ZipEncryption.Describe(record, allowReadOnlyMethods: true), out _);
        token.ThrowIfCancellationRequested();
        return ranges.TryGet(payload, record.CompressedSize, token, out bytes)
            && OfficeCrc32.Compute(bytes.Array!, bytes.Offset, bytes.Count) == record.Crc32;
    }

    /// <summary>Decodes a plain stored or Deflate member straight from an archive held in memory, so a small member needs
    /// no decoder window or stream of its own. Returns null when the member does not qualify or anything about it is wrong;
    /// the ordinary path then decodes it again and reports what is wrong and where.</summary>
    private static byte[]? ReadDirect(Stream source, OfficeArchiveSafety.ZipCentralDirectoryRecord record, CancellationToken token) {
        if ((record.Flags & 1) != 0 || record.CompressionMethod is not (0 or 8) || record.CompressedSize > int.MaxValue
            || record.UncompressedSize > ArchiveDecompressionOptions.DefaultMaxEntryBytes
            || source is not MemoryStream memory || !memory.TryGetBuffer(out ArraySegment<byte> archive)) return null;
#if !NET8_0_OR_GREATER
        if (record.CompressionMethod == 8) return null;
#endif
        ZipMemberScheme scheme = ZipEncryption.Describe(record, allowReadOnlyMethods: true);
        long payload = ZipEncryption.ValidatePayload(source, record, scheme, out _);
        int packed = (int)record.CompressedSize, size = (int)record.UncompressedSize;
        if (payload < 0 || payload > archive.Count - packed) return null;
        int start = archive.Offset + (int)payload;
        byte[] result = ArchiveBuffers.Allocate(size);
        if (record.CompressionMethod == 0) {
            if (packed != size) return null;
            token.ThrowIfCancellationRequested();
            Buffer.BlockCopy(archive.Array!, start, result, 0, size);
        }
#if NET8_0_OR_GREATER
        else if (!OfficeDeflateStreamValidator.TryInflateExact(archive.Array!, start, packed, result, size, publish: null, token)) return null;
#endif
        return OfficeCrc32.Compute(result, 0, size) == record.Crc32 ? result : null;
    }
}
