namespace OfficeIMO.Drawing;

internal static partial class OfficeImageMetadataInspector {
    /// <summary>What a carrier without a category of its own may hold, such as an IPTC record, a private block or appended data.</summary>
    private const OfficeImageMetadataKinds UnknownContent =
        OfficeImageMetadataKinds.Exif | OfficeImageMetadataKinds.Xmp | OfficeImageMetadataKinds.Comments;

    /// <summary>
    /// Finds content that <see cref="Inspect(byte[], OfficeImageFormat, long, CancellationToken)"/> does not report and that is not needed
    /// to show the picture. A request to remove metadata has to rewrite such a file instead of returning it unchanged.
    /// </summary>
    internal static OfficeImageMetadataKinds FindUnlisted(byte[] data, OfficeImageFormat format, CancellationToken cancellationToken) => format switch {
        OfficeImageFormat.Jpeg => HasUnlistedJpegContent(data, cancellationToken) ? UnknownContent : OfficeImageMetadataKinds.None,
        OfficeImageFormat.Png => HasUnlistedPngContent(data, cancellationToken) ? UnknownContent : OfficeImageMetadataKinds.None,
        OfficeImageFormat.Webp => HasUnlistedWebpContent(data, cancellationToken) ? UnknownContent : OfficeImageMetadataKinds.None,
        OfficeImageFormat.Gif => HasUnlistedGifContent(data, cancellationToken) ? UnknownContent : OfficeImageMetadataKinds.None,
        OfficeImageFormat.Bmp => FindUnlistedBmpContent(data, cancellationToken),
        OfficeImageFormat.Tiff => FindUnlistedTiffContent(data, cancellationToken),
        _ => OfficeImageMetadataKinds.None
    };

    private static bool HasUnlistedJpegContent(byte[] data, CancellationToken cancellationToken) {
        int offset = 2;
        while (offset < data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            if (data[offset] != 0xFF) return true;
            while (offset < data.Length && data[offset] == 0xFF) offset++;
            if (offset == data.Length) return false;
            int marker = data[offset++];
            if (marker == 0xD9) return HasAppendedData(data, offset);
            if (marker >= 0xD0 && marker <= 0xD7 || marker == 0x01) continue;
            if (offset > data.Length - 2) return true;
            int length = data[offset] << 8 | data[offset + 1];
            if (length < 2 || offset > data.Length - length) return true;
            int payload = offset + 2, count = length - 2;
            bool known = marker switch {
                0xE0 => Matches(data, payload, count, "JFIF\0") && count <= 14, // a longer header carries a thumbnail
                0xE1 => StartsWith(data, payload, count, ExifPrefix) || StartsWith(data, payload, count, XmpPrefix) ||
                    StartsWith(data, payload, count, ExtendedXmpPrefix),
                0xE2 => StartsWith(data, payload, count, IccPrefix),
                0xEE => Matches(data, payload, count, "Adobe") && count == 12, // selects the color transform
                0xFE => true,
                _ => marker >= 0xC0 && marker <= 0xDF
            };
            if (!known) return true;
            offset += length;
            if (marker != 0xDA) continue;
            // Entropy-coded data ends at the next marker that is neither a stuffed byte nor a restart.
            int start = offset;
            while (offset < data.Length) {
                if ((offset - start & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (data[offset] == 0xFF && offset + 1 < data.Length && data[offset + 1] != 0 && (data[offset + 1] < 0xD0 || data[offset + 1] > 0xD7)) break;
                offset++;
            }
        }
        return false;
    }

    private static bool HasUnlistedPngContent(byte[] data, CancellationToken cancellationToken) {
        int offset = 8;
        while (offset <= data.Length - 12) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = ReadBigEndian(data, offset);
            if (length < 0 || offset > data.Length - 12 - length) return true;
            string type = ReadAscii(data, offset + 4, 4);
            offset += 12 + length;
            if (type == "IEND") return HasAppendedData(data, offset);
            bool known = type is "IHDR" or "PLTE" or "IDAT" or "tRNS" or "gAMA" or "cHRM" or "sRGB" or "iCCP" or "cICP" or "mDCV" or "cLLI" or
                "sBIT" or "bKGD" or "hIST" or "sPLT" or "pHYs" or "acTL" or "fcTL" or "fdAT" or "eXIf" or "tEXt" or "zTXt" or "iTXt";
            if (!known) return true;
        }
        return offset != data.Length;
    }

    private static bool HasUnlistedWebpContent(byte[] data, CancellationToken cancellationToken) {
        int offset = 12;
        while (offset <= data.Length - 8) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = ReadLittleEndian(data, offset + 4);
            if (length < 0 || offset > data.Length - 8 - length) return true;
            string type = ReadAscii(data, offset, 4);
            if (type is not ("VP8X" or "VP8 " or "VP8L" or "ALPH" or "ANIM" or "ANMF" or "ICCP" or "EXIF" or "XMP ")) return true;
            offset = checked(offset + 8 + length + (length & 1));
        }
        return offset < data.Length;
    }

    private static bool HasUnlistedGifContent(byte[] data, CancellationToken cancellationToken) {
        if (data.Length < 14) return true;
        int offset = 13;
        if ((data[10] & 0x80) != 0) offset += 3 << ((data[10] & 7) + 1);
        while (offset < data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int introducer = data[offset++];
            if (introducer == 0x3B) return HasAppendedData(data, offset);
            if (introducer == 0x21) {
                if (offset >= data.Length) return true;
                int label = data[offset++];
                bool known = label == 0xF9 || label == 0xFE || label == 0xFF && offset <= data.Length - 12 && data[offset] == 11 &&
                    (Matches(data, offset + 1, 11, "NETSCAPE2.0") || Matches(data, offset + 1, 11, "ANIMEXTS1.0") || Matches(data, offset + 1, 11, "ICCRGBG1012"));
                if (!known) return true;
            } else {
                if (introducer != 0x2C || offset > data.Length - 9) return true;
                int descriptor = data[offset + 8];
                offset += 10;
                if ((descriptor & 0x80) != 0) offset += 3 << ((descriptor & 7) + 1);
            }
            if (offset >= data.Length || !SkipGifSubBlocks(data, ref offset, cancellationToken)) return true;
        }
        return false;
    }

    private static OfficeImageMetadataKinds FindUnlistedBmpContent(byte[] data, CancellationToken cancellationToken) {
        if (!OfficeBmpStructureValidator.TryValidate(data, cancellationToken, out OfficeBmpStructureValidator.Layout layout)) return UnknownContent;
        long end = Math.Max(layout.PixelOffset + layout.PixelLength, (long)layout.ProfileOffset + layout.ProfileLength);
        OfficeImageMetadataKinds kinds = layout.ProfileLength != 0 ? OfficeImageMetadataKinds.Icc : OfficeImageMetadataKinds.None;
        return end < data.Length && HasAppendedData(data, (int)end) ? kinds | UnknownContent : kinds;
    }

    private static OfficeImageMetadataKinds FindUnlistedTiffContent(byte[] data, CancellationToken cancellationToken) {
        if (!OfficeTiffCodec.TryReadFirstDirectoryTags(data, cancellationToken, out IReadOnlyCollection<int> tags, out bool hasMorePages) || hasMorePages) return UnknownContent;
        OfficeImageMetadataKinds kinds = OfficeImageMetadataKinds.None;
        foreach (int tag in tags) {
            if (tag is 270 or 274 or 282 or 283 or 296 or 700 or 34665 or 34675) continue; // reported by Inspect
            if (tag == 33723) return UnknownContent;
            if (OfficeExifProfileCodec.IsTiffMetadataTag((ushort)tag)) kinds |= OfficeImageMetadataKinds.Exif;
            else if (!OfficeExifProfileCodec.IsTiffLayoutTag((ushort)tag) && !IsUnappliedTiffColorTag(tag)) return UnknownContent;
        }
        return kinds;
    }

    private static bool HasAppendedData(byte[] data, int offset) {
        for (int index = offset; index < data.Length; index++) if (data[index] != 0) return true;
        return false;
    }
}
