namespace OfficeIMO.Pdf.Filters;

internal static class PngPredictorDecoder {
    public static byte[] Decode(
        byte[] data,
        int columns,
        int colors,
        int bitsPerComponent,
        int maxOutputBytes,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (maxOutputBytes <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxOutputBytes), maxOutputBytes, "Maximum decoded stream bytes must be positive.");
        }

        if (data == null || data.Length == 0) {
            return Array.Empty<byte>();
        }

        colors = Math.Max(1, colors);
        bitsPerComponent = Math.Max(1, bitsPerComponent);
        columns = Math.Max(1, columns);

        long bitsPerPixel = ((long)colors * bitsPerComponent) + 7L;
        long rowBits;
        try {
            rowBits = checked((long)columns * colors * bitsPerComponent);
        } catch (OverflowException) {
            throw CreateDecodedLimitException(maxOutputBytes, (long)maxOutputBytes + 1L);
        }

        long rowLengthValue = (rowBits + 7L) / 8L;
        if (rowLengthValue <= 0L || rowLengthValue > maxOutputBytes) {
            throw CreateDecodedLimitException(maxOutputBytes, Math.Max(rowLengthValue, (long)maxOutputBytes + 1L));
        }

        int rowLength = (int)rowLengthValue;
        int bytesPerPixel = (int)Math.Max(1L, bitsPerPixel / 8L);
        long encodedRowLength = rowLengthValue + 1L;
        if (data.LongLength % encodedRowLength != 0L) {
            throw new FormatException("PNG predictor row exceeds decoded stream length.");
        }

        long outputLength = (data.LongLength / encodedRowLength) * rowLengthValue;
        if (outputLength > maxOutputBytes) {
            throw CreateDecodedLimitException(maxOutputBytes, outputLength);
        }

        var output = new byte[(int)outputLength];
        // Rows are restored in place. The row above is the previous output row, or zeros for the first one.
        byte[] above = new byte[rowLength];
        int aboveOffset = 0;
        int row = 0;
        for (int inputOffset = 0; inputOffset < data.Length; inputOffset += rowLength) {
            cancellationToken.ThrowIfCancellationRequested();
            int filterType = data[inputOffset++];
            if (filterType > 4) throw new FormatException($"Unsupported PNG predictor filter type '{filterType}'.");
            Buffer.BlockCopy(data, inputOffset, output, row, rowLength);
            // Only the first pixel of a row has nothing to its left.
            int firstPixelEnd = row + Math.Min(bytesPerPixel, rowLength);
            for (int start = row; filterType != 0 && start < row + rowLength; start += 4096) {
                cancellationToken.ThrowIfCancellationRequested();
                int end = Math.Min(row + rowLength, start + 4096);
                int i = start;
                switch (filterType) {
                    case 1:
                        for (i = Math.Max(i, firstPixelEnd); i < end; i++) output[i] = unchecked((byte)(output[i] + output[i - bytesPerPixel]));
                        break;
                    case 2:
                        OfficeIMO.Drawing.OfficePngReader.AddBytes(output, i, above, aboveOffset + i - row, end - i);
                        break;
                    case 3:
                        for (; i < end && i < firstPixelEnd; i++) output[i] = unchecked((byte)(output[i] + above[aboveOffset + i - row] / 2));
                        for (; i < end; i++) output[i] = unchecked((byte)(output[i] + (output[i - bytesPerPixel] + above[aboveOffset + i - row]) / 2));
                        break;
                    default:
                        for (; i < end && i < firstPixelEnd; i++) output[i] = unchecked((byte)(output[i] + above[aboveOffset + i - row]));
                        for (; i < end; i++) {
                            int up = aboveOffset + i - row;
                            output[i] = unchecked((byte)(output[i] + PaethPredictor(output[i - bytesPerPixel], above[up], above[up - bytesPerPixel])));
                        }
                        break;
                }
            }
            above = output;
            aboveOffset = row;
            row += rowLength;
        }

        return output;
    }

    private static OfficeLimitExceededException CreateDecodedLimitException(int maximum, long actual) =>
        PdfReadLimit.Exceeded(nameof(PdfReadLimits.MaxDecodedStreamBytes), maximum, actual);

    private static int PaethPredictor(int left, int up, int upLeft) {
        int prediction = left + up - upLeft;
        int distanceLeft = Math.Abs(prediction - left);
        int distanceUp = Math.Abs(prediction - up);
        int distanceUpLeft = Math.Abs(prediction - upLeft);

        if (distanceLeft <= distanceUp && distanceLeft <= distanceUpLeft) {
            return left;
        }

        return distanceUp <= distanceUpLeft ? up : upLeft;
    }
}
