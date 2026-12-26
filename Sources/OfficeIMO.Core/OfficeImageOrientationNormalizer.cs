namespace OfficeIMO.Drawing;

/// <summary>EXIF/TIFF image orientation values used by managed image normalization.</summary>
public enum OfficeImageOrientation {
    /// <summary>Rows run top to bottom and columns run left to right.</summary>
    Normal = 1,
    /// <summary>The image is mirrored horizontally.</summary>
    MirrorHorizontal = 2,
    /// <summary>The image is rotated 180 degrees.</summary>
    Rotate180 = 3,
    /// <summary>The image is mirrored vertically.</summary>
    MirrorVertical = 4,
    /// <summary>The image is transposed across its top-left to bottom-right axis.</summary>
    Transpose = 5,
    /// <summary>The image is rotated 90 degrees clockwise.</summary>
    Rotate90Clockwise = 6,
    /// <summary>The image is transposed across its top-right to bottom-left axis.</summary>
    Transverse = 7,
    /// <summary>The image is rotated 90 degrees counter-clockwise.</summary>
    Rotate90CounterClockwise = 8
}

/// <summary>Reads and normalizes embedded JPEG EXIF and classic-TIFF orientation without platform imaging dependencies.</summary>
internal static class OfficeImageOrientationNormalizer {
    /// <summary>Attempts to read an explicit non-default or default orientation from JPEG EXIF or classic TIFF bytes.</summary>
    public static bool TryRead(byte[]? imageBytes, out OfficeImageOrientation orientation) {
        return TryRead(imageBytes, CancellationToken.None, out orientation);
    }

    internal static bool TryRead(
        byte[]? imageBytes,
        CancellationToken cancellationToken,
        out OfficeImageOrientation orientation) {
        orientation = OfficeImageOrientation.Normal;
        cancellationToken.ThrowIfCancellationRequested();
        if (imageBytes == null || imageBytes.Length < 8) return false;
        if (imageBytes[0] == 0xFF && imageBytes[1] == 0xD8) {
            return TryReadJpeg(imageBytes, cancellationToken, out orientation);
        }
        if (OfficeTiffCodec.IsBigTiff(imageBytes)) {
            if (!OfficeTiffCodec.TryFindBigTiffTag(imageBytes, 274, cancellationToken, out int type, out int count, out int offset) || type != 3 || count != 1) return false;
            int value = ReadUInt16(imageBytes, offset, imageBytes[0] == (byte)'I');
            if (value < 1 || value > 8) return false;
            orientation = (OfficeImageOrientation)value;
            return true;
        }
        return TryReadTiffOrientation(new OfficeByteView(imageBytes), cancellationToken, out orientation);
    }

    /// <summary>
    /// Converts an explicitly rotated or mirrored JPEG/TIFF source to orientation-neutral PNG bytes.
    /// Returns false when orientation is absent/default or the managed decoder cannot normalize the payload.
    /// </summary>
    public static bool TryNormalizeToPng(
        byte[]? imageBytes,
        out byte[] normalizedPng,
        out OfficeImageInfo? normalizedInfo) {
        return TryNormalizeToPng(imageBytes, applyEmbeddedOrientation: true, out normalizedPng, out normalizedInfo);
    }

    /// <summary>
    /// Converts an explicitly oriented JPEG/TIFF source to PNG while either applying or ignoring its metadata.
    /// This supports static renderers that implement CSS <c>image-orientation</c> consistently across outputs.
    /// </summary>
    public static bool TryNormalizeToPng(
        byte[]? imageBytes,
        bool applyEmbeddedOrientation,
        out byte[] normalizedPng,
        out OfficeImageInfo? normalizedInfo) {
        return TryNormalizeToPng(
            imageBytes,
            applyEmbeddedOrientation,
            CancellationToken.None,
            out normalizedPng,
            out normalizedInfo);
    }

    internal static bool TryNormalizeToPng(
        byte[]? imageBytes,
        bool applyEmbeddedOrientation,
        CancellationToken cancellationToken,
        out byte[] normalizedPng,
        out OfficeImageInfo? normalizedInfo) {
        normalizedPng = Array.Empty<byte>();
        normalizedInfo = null;
        cancellationToken.ThrowIfCancellationRequested();
        if (!TryRead(imageBytes, cancellationToken, out OfficeImageOrientation orientation)
            || orientation == OfficeImageOrientation.Normal) {
            return false;
        }
        byte[] source = imageBytes!;
        // BigTIFF pixels are decoded with the tag ignored; the other formats reset it in a copy.
        bool ignoreTiffOrientation = !applyEmbeddedOrientation && OfficeTiffCodec.IsBigTiff(source);
        if (!applyEmbeddedOrientation && !ignoreTiffOrientation) {
            source = CloneWithCancellation(imageBytes!, cancellationToken);
            if (!TryNeutralizeOrientation(source, cancellationToken)) return false;
        }
        if (!OfficeImageReader.TryIdentify(source, null, cancellationToken, out OfficeImageInfo sourceInfo)
            || !OfficeImagePngConverter.TryConvertToPng(
                source,
                new OfficeRasterDecodeOptions { CancellationToken = cancellationToken, IgnoreTiffOrientation = ignoreTiffOrientation },
                out normalizedPng,
                out _)) {
            normalizedPng = Array.Empty<byte>();
            return false;
        }
        if (applyEmbeddedOrientation
            && SwapsPhysicalAxes(orientation)
            && sourceInfo.Format != OfficeImageFormat.Tiff) {
            if (!OfficePngReader.TryDecode(normalizedPng, cancellationToken, out OfficeRasterImage? normalizedRaster) || normalizedRaster == null) {
                normalizedPng = Array.Empty<byte>();
                return false;
            }
            using var output = new System.IO.MemoryStream();
            OfficePngWriter.EncodeTo(normalizedRaster, output, new OfficePngEncodeOptions {
                DpiX = sourceInfo.DpiY,
                DpiY = sourceInfo.DpiX
            }, cancellationToken);
            normalizedPng = CopyOutput(output, cancellationToken);
        }
        if (!OfficeImageReader.TryIdentify(normalizedPng, null, cancellationToken, out OfficeImageInfo identified)) {
            normalizedPng = Array.Empty<byte>();
            return false;
        }
        normalizedInfo = identified;
        return true;
    }

    /// <summary>Copies encoded JPEG/TIFF bytes and resets only their orientation fields without recompressing pixels.</summary>
    internal static bool TryCreateOrientationNeutralCopy(byte[] source, CancellationToken cancellationToken, out byte[] neutralized) {
        neutralized = CloneWithCancellation(source, cancellationToken);
        if (TryNeutralizeOrientation(neutralized, cancellationToken)) return true;
        neutralized = Array.Empty<byte>();
        return false;
    }

    private static bool SwapsPhysicalAxes(OfficeImageOrientation orientation) =>
        orientation == OfficeImageOrientation.Transpose
        || orientation == OfficeImageOrientation.Rotate90Clockwise
        || orientation == OfficeImageOrientation.Transverse
        || orientation == OfficeImageOrientation.Rotate90CounterClockwise;

    private static bool TryNeutralizeOrientation(byte[] data, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (data.Length < 8) return false;
        if (data[0] != 0xFF || data[1] != 0xD8) {
            return TryWriteTiffOrientation(data, 0, data.Length);
        }
        int offset = 2;
        bool inScan = false;
        bool rewrittenOrientation = false;
        while (offset < data.Length) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (inScan && data[offset] != 0xFF) {
                offset++;
                continue;
            }
            if (data[offset] != 0xFF) return false;
            while (offset < data.Length && data[offset] == 0xFF) offset++;
            if (offset >= data.Length) return false;
            byte marker = data[offset++];
            if (inScan) {
                if (marker == 0x00 || marker is >= 0xD0 and <= 0xD7) continue;
                inScan = false;
            }
            if (marker == 0xD9) return rewrittenOrientation;
            if (marker == 0x01 || marker is >= 0xD0 and <= 0xD7) continue;
            if (marker == 0x00 || offset > data.Length - 2) return false;
            int segmentLength = (data[offset] << 8) | data[offset + 1];
            if (segmentLength < 2 || offset > data.Length - segmentLength) return false;
            if (marker == 0xE1
                && segmentLength >= 8
                && data[offset + 2] == (byte)'E' && data[offset + 3] == (byte)'x'
                && data[offset + 4] == (byte)'i' && data[offset + 5] == (byte)'f'
                && data[offset + 6] == 0 && data[offset + 7] == 0) {
                if (!OfficeTiffStructureValidator.TryValidateExif(
                        data, offset + 8, segmentLength - 8)) return false;
                bool rewritten = TryWriteTiffOrientation(
                    data, offset + 8, segmentLength - 8, out bool foundOrientation);
                if (foundOrientation && !rewritten) return false;
                rewrittenOrientation |= rewritten;
            }
            if (marker == 0xDA) inScan = true;
            offset += segmentLength;
        }
        return false;
    }

    private static byte[] CloneWithCancellation(byte[] source, CancellationToken cancellationToken) {
        var copy = new byte[source.Length];
        const int chunkSize = 64 * 1024;
        for (int offset = 0; offset < source.Length; offset += chunkSize) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(chunkSize, source.Length - offset);
            Buffer.BlockCopy(source, offset, copy, offset, count);
        }
        return copy;
    }

    private static byte[] CopyOutput(System.IO.MemoryStream output, CancellationToken cancellationToken) {
        if (!output.TryGetBuffer(out ArraySegment<byte> segment)) return output.ToArray();
        var bytes = new byte[output.Length];
        const int chunkSize = 64 * 1024;
        for (int offset = 0; offset < bytes.Length; offset += chunkSize) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(chunkSize, bytes.Length - offset);
            Buffer.BlockCopy(segment.Array!, segment.Offset + offset, bytes, offset, count);
        }
        return bytes;
    }

    internal static bool TryNeutralizeExifOrientation(byte[] exif, out byte[] neutralized) {
        ArgumentNullException.ThrowIfNull(exif);
        neutralized = (byte[])exif.Clone();
        int offset = neutralized.Length >= 6 && neutralized[0] == (byte)'E' && neutralized[1] == (byte)'x' &&
                     neutralized[2] == (byte)'i' && neutralized[3] == (byte)'f' && neutralized[4] == 0 && neutralized[5] == 0
            ? 6
            : 0;
        if (!OfficeTiffStructureValidator.TryValidateExif(
                neutralized, offset, neutralized.Length - offset)) {
            neutralized = Array.Empty<byte>();
            return false;
        }
        bool rewritten = TryWriteTiffOrientation(
            neutralized, offset, neutralized.Length - offset, out bool foundOrientation);
        if (foundOrientation && !rewritten) {
            neutralized = Array.Empty<byte>();
            return false;
        }
        return true;
    }

    internal static bool TryReadExifOrientationPayload(byte[] exif, out OfficeImageOrientation orientation) {
        if (exif == null) {
            orientation = OfficeImageOrientation.Normal;
            return false;
        }
        return TryReadExifOrientationPayload(exif, 0, exif.Length, out orientation);
    }

    internal static bool TryReadExifOrientationPayload(
        byte[] exif,
        int offset,
        int count,
        out OfficeImageOrientation orientation) {
        orientation = OfficeImageOrientation.Normal;
        if (exif == null || offset < 0 || count < 0 || offset > exif.Length - count) return false;
        int tiffOffset = count >= 6 && exif[offset] == (byte)'E' && exif[offset + 1] == (byte)'x' &&
                         exif[offset + 2] == (byte)'i' && exif[offset + 3] == (byte)'f' &&
                         exif[offset + 4] == 0 && exif[offset + 5] == 0
            ? offset + 6
            : offset;
        return TryReadTiffOrientation(
            new OfficeByteView(exif).Slice(tiffOffset, count - (tiffOffset - offset)), out orientation);
    }

    private static bool TryWriteTiffOrientation(byte[] data, int tiffOffset, int tiffLength) =>
        TryWriteTiffOrientation(data, tiffOffset, tiffLength, out _);

    private static bool TryWriteTiffOrientation(
        byte[] data,
        int tiffOffset,
        int tiffLength,
        out bool foundOrientation) {
        foundOrientation = false;
        if (tiffOffset < 0 || tiffLength < 8 || tiffOffset > data.Length - tiffLength) return false;
        bool littleEndian = data[tiffOffset] == (byte)'I' && data[tiffOffset + 1] == (byte)'I';
        bool bigEndian = data[tiffOffset] == (byte)'M' && data[tiffOffset + 1] == (byte)'M';
        if ((!littleEndian && !bigEndian) || ReadUInt16(data, tiffOffset + 2, littleEndian) != 42) return false;
        uint relativeIfd = ReadUInt32(data, tiffOffset + 4, littleEndian);
        int tiffEnd = tiffOffset + tiffLength;
        if (relativeIfd < 8 || relativeIfd > (uint)(tiffLength - 2)) return false;
        int ifdOffset = tiffOffset + (int)relativeIfd;
        int entryCount = ReadUInt16(data, ifdOffset, littleEndian);
        if ((long)ifdOffset + 2L + (entryCount * 12L) > tiffEnd) return false;
        int orientationEntryOffset = -1;
        for (int index = 0; index < entryCount; index++) {
            int entryOffset = ifdOffset + 2 + (index * 12);
            if (ReadUInt16(data, entryOffset, littleEndian) != 274) continue;
            foundOrientation = true;
            if (orientationEntryOffset >= 0) return false;
            if (ReadUInt16(data, entryOffset + 2, littleEndian) != 3
                || ReadUInt32(data, entryOffset + 4, littleEndian) != 1
                || ReadUInt16(data, entryOffset + 8, littleEndian) is < 1 or > 8) return false;
            orientationEntryOffset = entryOffset;
        }
        if (orientationEntryOffset < 0 ||
            !OfficeTiffStructureValidator.TryValidateExclusiveWritableRanges(
                data, tiffOffset, tiffLength,
                orientationEntryOffset + 8, 2, orientationEntryOffset)) return false;
        data[orientationEntryOffset + 8] = littleEndian ? (byte)1 : (byte)0;
        data[orientationEntryOffset + 9] = littleEndian ? (byte)0 : (byte)1;
        return true;
    }

    internal static bool TryReadExifOrientation(OfficeByteView app1, out int orientation) {
        orientation = 1;
        if (app1.Length < 14
            || app1[0] != (byte)'E' || app1[1] != (byte)'x'
            || app1[2] != (byte)'i' || app1[3] != (byte)'f'
            || app1[4] != 0 || app1[5] != 0
            || !TryReadTiffOrientation(app1.Slice(6), out OfficeImageOrientation parsed)) {
            return false;
        }
        orientation = (int)parsed;
        return true;
    }

    private static bool TryReadJpeg(
        byte[] data,
        CancellationToken cancellationToken,
        out OfficeImageOrientation orientation) {
        orientation = OfficeImageOrientation.Normal;
        int offset = 2;
        bool inScan = false;
        bool foundOrientation = false;
        while (offset < data.Length) {
            if ((offset & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (inScan && data[offset] != 0xFF) {
                offset++;
                continue;
            }
            if (data[offset] != 0xFF) return false;
            int fillBytes = 0;
            while (offset < data.Length && data[offset] == 0xFF) {
                if ((fillBytes++ & 0xFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                offset++;
            }
            if (offset >= data.Length) return false;
            byte marker = data[offset++];
            if (inScan) {
                if (marker == 0x00 || marker is >= 0xD0 and <= 0xD7) continue;
                inScan = false;
            }
            if (marker == 0xD9) return foundOrientation;
            if (marker == 0x01 || marker is >= 0xD0 and <= 0xD7) continue;
            if (marker == 0x00 || offset > data.Length - 2) return false;
            int segmentLength = (data[offset] << 8) | data[offset + 1];
            if (segmentLength < 2 || offset > data.Length - segmentLength) return false;
            if (marker == 0xE1
                && TryReadExifOrientation(new OfficeByteView(data).Slice(offset + 2, segmentLength - 2), out int parsed)) {
                orientation = (OfficeImageOrientation)parsed;
                foundOrientation = true;
            }
            if (marker == 0xDA) inScan = true;
            offset += segmentLength;
        }
        return foundOrientation;
    }

    private static bool TryReadTiffOrientation(OfficeByteView tiff, out OfficeImageOrientation orientation) =>
        TryReadTiffOrientation(tiff, CancellationToken.None, out orientation);

    private static bool TryReadTiffOrientation(
        OfficeByteView tiff,
        CancellationToken cancellationToken,
        out OfficeImageOrientation orientation) {
        orientation = OfficeImageOrientation.Normal;
        cancellationToken.ThrowIfCancellationRequested();
        if (tiff.Length < 8) return false;
        bool littleEndian = tiff[0] == (byte)'I' && tiff[1] == (byte)'I';
        bool bigEndian = tiff[0] == (byte)'M' && tiff[1] == (byte)'M';
        if ((!littleEndian && !bigEndian) || ReadUInt16(tiff, 2, littleEndian) != 42) return false;
        uint ifdOffsetValue = ReadUInt32(tiff, 4, littleEndian);
        if (ifdOffsetValue > int.MaxValue) return false;
        int ifdOffset = (int)ifdOffsetValue;
        if (ifdOffset < 8 || ifdOffset > tiff.Length - 2) return false;
        int entryCount = ReadUInt16(tiff, ifdOffset, littleEndian);
        if ((long)ifdOffset + 2L + (entryCount * 12L) > tiff.Length) return false;
        for (int index = 0; index < entryCount; index++) {
            if ((index & 0xFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            int entryOffset = ifdOffset + 2 + (index * 12);
            if (ReadUInt16(tiff, entryOffset, littleEndian) != 274) continue;
            if (ReadUInt16(tiff, entryOffset + 2, littleEndian) != 3
                || ReadUInt32(tiff, entryOffset + 4, littleEndian) != 1) return false;
            int value = ReadUInt16(tiff, entryOffset + 8, littleEndian);
            if (value < 1 || value > 8) return false;
            orientation = (OfficeImageOrientation)value;
            return true;
        }
        return false;
    }

    private static ushort ReadUInt16(OfficeByteView data, int offset, bool littleEndian) {
        if (offset < 0 || offset > data.Length - 2) return 0;
        return littleEndian
            ? (ushort)(data[offset] | (data[offset + 1] << 8))
            : (ushort)((data[offset] << 8) | data[offset + 1]);
    }

    private static uint ReadUInt32(OfficeByteView data, int offset, bool littleEndian) {
        if (offset < 0 || offset > data.Length - 4) return 0;
        return littleEndian
            ? (uint)(data[offset] | (data[offset + 1] << 8) | (data[offset + 2] << 16) | (data[offset + 3] << 24))
            : (uint)((data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3]);
    }

    private static ushort ReadUInt16(byte[] data, int offset, bool littleEndian) {
        if (offset < 0 || offset > data.Length - 2) return 0;
        return littleEndian
            ? (ushort)(data[offset] | (data[offset + 1] << 8))
            : (ushort)((data[offset] << 8) | data[offset + 1]);
    }

    private static uint ReadUInt32(byte[] data, int offset, bool littleEndian) {
        if (offset < 0 || offset > data.Length - 4) return 0;
        return littleEndian
            ? (uint)(data[offset] | (data[offset + 1] << 8) | (data[offset + 2] << 16) | (data[offset + 3] << 24))
            : (uint)((data[offset] << 24) | (data[offset + 1] << 16) | (data[offset + 2] << 8) | data[offset + 3]);
    }
}
