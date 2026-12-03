namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the framing shared by the definition envelope and logical report records.</summary>
internal readonly struct CrystalRecordFrame {
    internal const int MaximumHeaderLength = 10;

    private CrystalRecordFrame(ushort type, ushort? schema, int headerLength, uint payloadLength, byte mask) {
        Type = type;
        Schema = schema;
        HeaderLength = headerLength;
        PayloadLength = payloadLength;
        Mask = mask;
    }

    internal ushort Type { get; }
    internal ushort? Schema { get; }
    internal int HeaderLength { get; }
    internal uint PayloadLength { get; }
    internal byte Mask { get; }
    internal long Length => HeaderLength + (long)PayloadLength;

    // The prefix may contain only the header. availableBytes also accounts for the complete payload.
    internal static bool TryRead(byte[] bytes, int start, long availableBytes, byte parentMask, out CrystalRecordFrame frame) {
        frame = default;
        if ((uint)start > (uint)bytes.Length || bytes.Length - start < 2 || availableBytes < 2) return false;

        int flags = bytes[start] ^ parentMask;
        bool hasExtendedType = (flags & 0x04) != 0;
        bool hasSchema = (flags & 0x20) != 0;
        int widthCode = flags >> 6;
        int lengthWidth = widthCode == 3 ? 4 : widthCode;
        int headerLength = 2 + (hasExtendedType ? 2 : 0) + (hasSchema ? 2 : 0) + lengthWidth;
        if (bytes.Length - start < headerLength || availableBytes < headerLength) return false;

        int position = start + 2;
        ushort type = hasExtendedType
            ? (ushort)((bytes[position] ^ parentMask) | ((bytes[position + 1] ^ parentMask) << 8))
            : (ushort)(((flags & 0x03) << 8) | (bytes[start + 1] ^ parentMask));
        if (hasExtendedType) position += 2;

        ushort? schema = null;
        if (hasSchema) {
            schema = (ushort)(((bytes[position] ^ parentMask) << 8) | (bytes[position + 1] ^ parentMask));
            position += 2;
        }

        uint payloadLength = 0;
        for (; position < start + headerLength; position++) {
            payloadLength = (payloadLength << 8) | (uint)(bytes[position] ^ parentMask);
        }
        if (payloadLength > availableBytes - headerLength) return false;

        byte mask = (flags & 0x08) != 0 ? (byte)(parentMask ^ (type & 0xff)) : parentMask;
        frame = new CrystalRecordFrame(type, schema, headerLength, payloadLength, mask);
        return true;
    }
}
