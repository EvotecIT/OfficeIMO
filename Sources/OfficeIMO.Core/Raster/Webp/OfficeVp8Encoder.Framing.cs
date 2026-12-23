namespace OfficeIMO.Drawing;

internal sealed partial class OfficeVp8Encoder {
    // The frame tag, the start code and the dimensions of a key frame (RFC 6386 section 9.1).
    private const int FramePrefixLength = 10;

    private static void WriteFramePrefix(byte[] payload, int firstPartitionLength, int width, int height) {
        // Key frame, version 0, shown.
        int tag = (firstPartitionLength << 5) | (1 << 4);
        payload[0] = (byte)tag;
        payload[1] = (byte)(tag >> 8);
        payload[2] = (byte)(tag >> 16);
        payload[3] = 0x9D;
        payload[4] = 0x01;
        payload[5] = 0x2A;
        payload[6] = (byte)width;
        payload[7] = (byte)(width >> 8);
        payload[8] = (byte)height;
        payload[9] = (byte)(height >> 8);
    }

    private static byte[] PadToTwoBytes(byte[] data) {
        if (data.Length >= 2) return data;
        var padded = new byte[2];
        Buffer.BlockCopy(data, 0, padded, 0, data.Length);
        return padded;
    }
}
