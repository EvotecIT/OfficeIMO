using OfficeIMO.Drawing;

namespace OfficeIMO;

public static partial class OfficeImageReader {
    private const int EmfHeaderMinimumSizeBytes = 88;
    private const int EmfRecordHeaderSizeBytes = 8;

    private static bool TryReadEmf(byte[] data, out OfficeImageInfo info) {
        info = new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0);
        if (data.Length < EmfHeaderMinimumSizeBytes) {
            return false;
        }

        int recordType = ReadInt32LittleEndian(data, 0);
        int headerSize = ReadInt32LittleEndian(data, 4);
        int signature = ReadInt32LittleEndian(data, 40);
        if (recordType != 1 ||
            headerSize < EmfHeaderMinimumSizeBytes ||
            (headerSize & 3) != 0 ||
            headerSize > data.Length ||
            signature != 0x464D4520 ||
            !HasEmfRecord(data, headerSize)) {
            return false;
        }

        int frameLeft = ReadInt32LittleEndian(data, 24);
        int frameTop = ReadInt32LittleEndian(data, 28);
        int frameRight = ReadInt32LittleEndian(data, 32);
        int frameBottom = ReadInt32LittleEndian(data, 36);
        int deviceWidth = ReadInt32LittleEndian(data, 72);
        int deviceHeight = ReadInt32LittleEndian(data, 76);
        int millimetersWidth = ReadInt32LittleEndian(data, 80);
        int millimetersHeight = ReadInt32LittleEndian(data, 84);

        double dpiX = millimetersWidth > 0 && deviceWidth > 0 ? deviceWidth * 25.4 / millimetersWidth : 96.0;
        double dpiY = millimetersHeight > 0 && deviceHeight > 0 ? deviceHeight * 25.4 / millimetersHeight : 96.0;
        bool hasFrameWidth = TryConvertPixelDimension(
            Math.Abs((long)frameRight - frameLeft) / 2540.0 * dpiX,
            out int width);
        bool hasFrameHeight = TryConvertPixelDimension(
            Math.Abs((long)frameBottom - frameTop) / 2540.0 * dpiY,
            out int height);

        if (!hasFrameWidth || !hasFrameHeight) {
            int boundsLeft = ReadInt32LittleEndian(data, 8);
            int boundsTop = ReadInt32LittleEndian(data, 12);
            int boundsRight = ReadInt32LittleEndian(data, 16);
            int boundsBottom = ReadInt32LittleEndian(data, 20);
            if (!TryConvertPixelDimension(Math.Abs((long)boundsRight - boundsLeft), out width) ||
                !TryConvertPixelDimension(Math.Abs((long)boundsBottom - boundsTop), out height)) {
                return false;
            }
        }

        info = new OfficeImageInfo(OfficeImageFormat.Emf, width, height, dpiX, dpiY);
        return width > 0 && height > 0;
    }

    // Files written by real applications often give a wrong record count or file size, or are cut short.
    // Like other programs, the reader relies on the signature and on the first record after the header.
    private static bool HasEmfRecord(byte[] data, int offset) {
        if (data.Length - offset < EmfRecordHeaderSizeBytes) return false;
        uint size = ReadUInt32LittleEndian(data, offset + 4);
        return ReadInt32LittleEndian(data, offset) > 0 && size >= EmfRecordHeaderSizeBytes && (size & 3) == 0 && size <= data.Length - offset;
    }
}
