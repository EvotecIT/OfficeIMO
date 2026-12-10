using System.Text;
using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal;

/// <summary>Reads the Info-ZIP Unicode Path (0x7075) and Unicode Comment (0x6375) extra fields.</summary>
/// <remarks>Windows archivers write a legacy code-page name without the UTF-8 flag and add these fields with the
/// UTF-8 text. A field applies only when its CRC-32 matches the raw header bytes, so a stale field written before a
/// rename is ignored.</remarks>
internal static class OfficeZipUnicodeExtraFields {
    internal const ushort UnicodePathId = 0x7075;
    internal const ushort UnicodeCommentId = 0x6375;

    internal static bool TryReadUnicodePath(byte[] extraField, byte[] rawName, out string? name) {
        name = null;
        if (!TryFind(extraField, UnicodePathId, rawName, out int offset, out int length)) return false;
        try {
            name = new UTF8Encoding(false, true).GetString(extraField, offset, length);
            return name.Length > 0;
        } catch (DecoderFallbackException) { return false; }
    }

    internal static bool TryReadUnicodeComment(byte[] extraField, byte[] rawComment, out byte[]? comment) {
        comment = null;
        if (!TryFind(extraField, UnicodeCommentId, rawComment, out int offset, out int length)) return false;
        try { new UTF8Encoding(false, true).GetCharCount(extraField, offset, length); }
        catch (DecoderFallbackException) { return false; }
        comment = new byte[length];
        Buffer.BlockCopy(extraField, offset, comment, 0, length);
        return true;
    }

    internal static bool HasField(byte[]? extraField, ushort id) {
        if (extraField == null) return false;
        int cursor = 0;
        while (cursor <= extraField.Length - 4) {
            ushort fieldId = (ushort)(extraField[cursor] | extraField[cursor + 1] << 8);
            int dataLength = extraField[cursor + 2] | extraField[cursor + 3] << 8;
            if (fieldId == id) return true;
            cursor += 4 + dataLength;
        }
        return false;
    }

    private static bool TryFind(byte[] extraField, ushort id, byte[] raw, out int valueOffset, out int valueLength) {
        valueOffset = 0;
        valueLength = 0;
        uint? rawCrc = null;
        int cursor = 0;
        while (cursor <= extraField.Length - 4) {
            ushort fieldId = (ushort)(extraField[cursor] | extraField[cursor + 1] << 8);
            int dataLength = extraField[cursor + 2] | extraField[cursor + 3] << 8;
            cursor += 4;
            if (dataLength > extraField.Length - cursor) return false;
            if (fieldId == id && dataLength >= 5 && extraField[cursor] == 1) {
                uint crc = (uint)(extraField[cursor + 1] | extraField[cursor + 2] << 8 |
                    extraField[cursor + 3] << 16 | extraField[cursor + 4] << 24);
                // A stale field from before a rename can precede the current one, so keep looking.
                rawCrc ??= OfficeCrc32.Compute(raw, 0, raw.Length);
                if (crc == rawCrc.Value) {
                    valueOffset = cursor + 5;
                    valueLength = dataLength - 5;
                    return true;
                }
            }
            cursor += dataLength;
        }
        return false;
    }
}
