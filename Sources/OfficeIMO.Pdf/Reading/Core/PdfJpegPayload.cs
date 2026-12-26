using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Prepares the JPEG data of a PDF stream for the image decoder, which only accepts complete files.</summary>
internal static class PdfJpegPayload {
    /// <summary>
    /// Leaves out bytes after the end marker, corrects the spectral selection of a baseline scan and completes data that
    /// ends inside its last scan. Returns the same array when the data needs no change or cannot be repaired.
    /// </summary>
    internal static byte[] Repair(byte[] data, CancellationToken cancellationToken) {
        if (data.Length < 4 || data[0] != 0xFF || data[1] != 0xD8) return data;
        int offset = 2, wrongSelection = -1;
        bool baseline = false, inScan = false, hasScan = false;
        while (offset < data.Length - 1) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (data[offset] != 0xFF) {
                if (!inScan) return data;
                offset++;
                continue;
            }
            byte marker = data[offset + 1];
            if (marker == 0xFF) {
                offset++;
            } else if (inScan && (marker == 0 || marker is >= 0xD0 and <= 0xD7)) {
                offset += 2;
            } else if (marker == 0xD9) {
                return !hasScan || offset + 2 == data.Length && wrongSelection < 0 ? data : Copy(offset);
            } else if (offset + 4 > data.Length) {
                break;
            } else {
                int length = data[offset + 2] << 8 | data[offset + 3];
                if (length < 2 || offset + 2 + length > data.Length) {
                    if (!inScan) return data;
                    break;
                }
                if (marker is >= 0xC0 and <= 0xCF and not (0xC4 or 0xC8 or 0xCC)) baseline = marker is 0xC0 or 0xC1;
                inScan = marker == 0xDA;
                hasScan |= inScan;
                // The last three bytes of a scan header select coefficients: always 0, 63 and 0 in a baseline scan.
                if (inScan && baseline && length >= 6 && data[offset + length] != 63) wrongSelection = offset + length;
                offset += 2 + length;
            }
        }
        if (!hasScan) return data;
        byte[] partial = Copy(data.Length);
        return OfficeJpegCodec.TryDecode(partial, cancellationToken, out _)
            ? partial
            : OfficeJpegCodec.TryDecode(partial, cancellationToken, out OfficeRasterImage? image, new OfficeJpegDecodeOptions(highQualityChroma: false, allowTruncated: true, ignoreExifOrientation: true)) && image != null
                ? OfficeRasterImageEncoder.Encode(image, OfficeImageExportFormat.Jpeg, null, long.MaxValue, cancellationToken)
                : data;

        byte[] Copy(int length) {
            var copy = new byte[length + 2];
            Buffer.BlockCopy(data, 0, copy, 0, length);
            copy[length] = 0xFF;
            copy[length + 1] = 0xD9;
            if (wrongSelection >= 0) copy[wrongSelection] = 63;
            return copy;
        }
    }
}
