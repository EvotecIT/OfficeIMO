using OfficeIMO.Core.Internal;
using static OfficeIMO.Mobi.PalmDatabase;

namespace OfficeIMO.Mobi;

/// <summary>Reads and writes embedded SFNT payloads in KF8 FONT records.</summary>
internal static class Kf8FontRecord {
    private const int HeaderSize = 24;
    internal const int MaximumFontBytes = 8 * 1024 * 1024;

    internal static string? MediaType(ReadOnlySpan<byte> data) {
        if (data.Length < 12) return null;
        if (HasSignature(data, "OTTO")) return "font/otf";
        if (U32(data, 0) == 0x00010000 || HasSignature(data, "true")) return "font/ttf";
        return null;
    }

    internal static byte[] Read(ReadOnlySpan<byte> record, int availableBytes, CancellationToken token) {
        int length = Number(record, 4);
        uint flags = U32(record, 8);
        int start = Number(record, 12);
        if (length < 12 || length > MaximumFontBytes || length > availableBytes ||
            start < HeaderSize || start > record.Length || record.Length - start > MaximumFontBytes)
            throw new InvalidDataException("A Kindle FONT payload exceeds its record or expansion limits.");
        if ((flags & ~3U) != 0)
            throw new InvalidDataException("A Kindle FONT record has unrecognized flags.");
        ReadOnlySpan<byte> payload = record.Slice(start);
        if ((flags & 1) == 0) {
            if (payload.Length < length || !IsAlignmentPadding(payload.Slice(length), record.Length))
                throw new InvalidDataException("A Kindle FONT payload length does not match its header.");
            payload = payload.Slice(0, length);
        }
        byte[] bytes = payload.ToArray();
        if ((flags & 2) != 0) {
            int keyLength = Number(record, 16);
            int keyStart = Number(record, 20);
            if (keyLength == 0 || keyStart < HeaderSize || keyStart > start - keyLength)
                throw new InvalidDataException("A Kindle FONT obfuscation key lies outside its header.");
            ReadOnlySpan<byte> key = record.Slice(keyStart, keyLength);
            // The font-only obfuscation applies to the stored payload before decompression.
            for (int i = 0; i < Math.Min(bytes.Length, 1040); i++)
                bytes[i] ^= key[i % keyLength];
        }
        if ((flags & 1) == 0) return bytes;

        // KindleGen can align the record with up to three zero bytes after
        // the zlib checksum. Accept only an exactly validated zlib member.
        for (int end = bytes.Length; end >= Math.Max(6, bytes.Length - 3); end--) {
            if (!IsAlignmentPadding(payload.Slice(end), record.Length)) break;
            if (OfficeZlibCodec.TryValidateExact(bytes, 0, end, length, token))
                return OfficeZlibCodec.Decompress(end == bytes.Length ? bytes : bytes.AsSpan(0, end).ToArray(),
                    availableBytes, length, token);
        }
        throw new InvalidDataException("A Kindle FONT zlib stream is invalid.");
    }

    private static bool IsAlignmentPadding(ReadOnlySpan<byte> padding, int recordLength) {
        if (padding.IsEmpty) return true;
        if (padding.Length > 3 || recordLength % 4 != 0) return false;
        foreach (byte value in padding)
            if (value != 0) return false;
        return true;
    }

    internal static byte[] Write(byte[] data) {
        byte[] record = Kf8Binary.Header("FONT", HeaderSize + data.Length);
        Kf8Binary.Number(record, 4, data.Length);
        Kf8Binary.Number(record, 12, HeaderSize);
        Kf8Binary.Number(record, 20, HeaderSize);
        data.CopyTo(record, HeaderSize);
        return record;
    }
}
