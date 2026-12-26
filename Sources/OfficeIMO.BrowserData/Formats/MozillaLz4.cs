using OfficeIMO.Archives;
using OfficeIMO.Archives.Compression;

namespace OfficeIMO.BrowserData;

/// <summary>Mozilla's wrapper around one LZ4 block: an eight byte signature, the unpacked size and the block.</summary>
internal static class MozillaLz4 {
    private static readonly byte[] Signature = { (byte)'m', (byte)'o', (byte)'z', (byte)'L', (byte)'z', (byte)'4', (byte)'0', 0 };
    private const int HeaderLength = 12, LargestArray = 0x7FFFFFC7;

    internal static bool HasHeader(byte[] bytes) => BookmarkReader.StartsWith(bytes, Signature);

    internal static byte[] Decode(byte[] bytes, long maximum, CancellationToken cancellationToken) {
        if (!HasHeader(bytes) || bytes.Length <= HeaderLength) throw new InvalidDataException("The file isn't a Mozilla LZ4 file.");
        long size = bytes[8] | (long)bytes[9] << 8 | (long)bytes[10] << 16 | (long)bytes[11] << 24;
        if (size > maximum) {
            throw new OfficeLimitExceededException(BrowserBookmarks.LimitOwner, nameof(BrowserBookmarksLoadOptions.MaxInputBytes), maximum, size,
                "The compressed bookmark backup unpacks to more than the configured limit.");
        }
        var packed = new byte[bytes.Length - HeaderLength];
        Buffer.BlockCopy(bytes, HeaderLength, packed, 0, packed.Length);
        // One LZ4 byte stands for at most 255 bytes, so a larger claim is damage and not worth the memory.
        if (size > packed.Length * 255L || size > LargestArray) throw new InvalidDataException("The compressed bookmark backup states a size its content can't have.");
        return Lz4FrameDecoder.DecodeRaw(packed, (int)size, cancellationToken);
    }

    internal static byte[] Encode(byte[] content, CancellationToken cancellationToken) {
        var encoder = new Lz4BlockEncoder(content.Length, linked: false, ArchiveCompressionLevel.Default);
        ArraySegment<byte> input = encoder.Input;
        Buffer.BlockCopy(content, 0, input.Array!, input.Offset, content.Length);
        var packed = new byte[content.Length + content.Length / 255 + 16];
        int length = encoder.Encode(content.Length, packed, cancellationToken);
        var output = new byte[HeaderLength + length];
        Buffer.BlockCopy(Signature, 0, output, 0, Signature.Length);
        for (int index = 0; index < 4; index++) output[Signature.Length + index] = (byte)(content.Length >> (index * 8));
        Buffer.BlockCopy(packed, 0, output, HeaderLength, length);
        return output;
    }
}
