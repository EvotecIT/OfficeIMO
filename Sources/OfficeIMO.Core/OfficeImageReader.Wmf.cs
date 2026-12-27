using OfficeIMO.Drawing;

namespace OfficeIMO;

public static partial class OfficeImageReader {
    private const int PlaceableWmfHeaderSizeBytes = 22;
    private const int StandardWmfHeaderSizeBytes = 18;
    private const int StandardWmfRecordHeaderSizeBytes = 6;

    private static bool TryReadWmf(byte[] data, out OfficeImageInfo info) {
        info = new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0);
        if (data.Length >= PlaceableWmfHeaderSizeBytes &&
            ReadInt32LittleEndian(data, 0) == unchecked((int)0x9AC6CDD7)) {
            return TryReadPlaceableWmf(data, out info);
        }

        if (!TryReadStandardWmf(data, headerOffset: 0, out info)) return false;
        if (OfficeMetafileSvgConverter.TryReadStandardWmfSize(data, out int width, out int height)) {
            info = new OfficeImageInfo(OfficeImageFormat.Wmf, width, height);
        }
        return true;
    }

    private static bool TryReadPlaceableWmf(byte[] data, out OfficeImageInfo info) {
        info = new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0);
        if (!TryReadStandardWmf(data, PlaceableWmfHeaderSizeBytes, out _)) {
            return false;
        }

        int left = ReadInt16LittleEndian(data, 6);
        int top = ReadInt16LittleEndian(data, 8);
        int right = ReadInt16LittleEndian(data, 10);
        int bottom = ReadInt16LittleEndian(data, 12);
        int unitsPerInch = ReadUInt16LittleEndian(data, 14);
        if (unitsPerInch <= 0) {
            return false;
        }

        int width = (int)Math.Round(Math.Abs(right - left) * 96.0 / unitsPerInch);
        int height = (int)Math.Round(Math.Abs(bottom - top) * 96.0 / unitsPerInch);
        info = new OfficeImageInfo(OfficeImageFormat.Wmf, width, height);
        return width > 0 && height > 0;
    }

    private static bool TryReadStandardWmf(byte[] data, int headerOffset, out OfficeImageInfo info) {
        info = new OfficeImageInfo(OfficeImageFormat.Unknown, 0, 0);
        if (headerOffset < 0 ||
            data.Length - headerOffset < StandardWmfHeaderSizeBytes + StandardWmfRecordHeaderSizeBytes) {
            return false;
        }

        int type = ReadUInt16LittleEndian(data, headerOffset);
        int headerSizeWords = ReadUInt16LittleEndian(data, headerOffset + 2);
        int version = ReadUInt16LittleEndian(data, headerOffset + 4);
        if (type is not (1 or 2) || headerSizeWords != StandardWmfHeaderSizeBytes / 2 || version is not (0x0100 or 0x0300)) return false;

        // The checksum, file size and largest record in the headers are often wrong in real files, so only the first record is checked.
        int offset = headerOffset + StandardWmfHeaderSizeBytes;
        uint recordSizeWords = ReadUInt32LittleEndian(data, offset);
        if (recordSizeWords < 3U || recordSizeWords * 2L > data.Length - offset) return false;

        info = new OfficeImageInfo(OfficeImageFormat.Wmf, 0, 0);
        return true;
    }
}
