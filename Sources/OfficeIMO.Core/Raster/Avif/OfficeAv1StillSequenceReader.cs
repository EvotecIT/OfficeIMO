namespace OfficeIMO.Drawing;

/// <summary>Checks low-overhead OBU boundaries and still headers of every AV1 profile, without allocating planes.</summary>
internal static class OfficeAv1StillSequenceReader {
    internal static bool TryRead(byte[] bytes, OfficeAvifImageItem item, OfficeRasterDecodeOptions options,
        out OfficeAv1StillSequence? sequence) {
        ArgumentNullException.ThrowIfNull(options);
        options.Validate();
        options.CancellationToken.ThrowIfCancellationRequested();
        sequence = null;
        if (bytes == null || item == null || bytes.Length > options.MaxEncodedBytes) return false;
        try {
            Require(item.Offset >= 0 && item.Length > 0 && item.Offset <= bytes.Length - item.Length);
            int end = item.Offset + item.Length;
            int p = item.Offset, count = 0;
            OfficeAv1StillSequence? result = null;
            bool hasFrame = false;
            while (p < end) {
                options.CancellationToken.ThrowIfCancellationRequested();
                Require(++count <= 4096);
                int header = bytes[p++];
                Require((header & 0x81) == 0); // Forbidden and reserved bits.
                int type = (header >> 3) & 15;
                if ((header & 4) != 0) {
                    Require(p < end && bytes[p++] == 0); // Single temporal/spatial layer and reserved bits zero.
                }
                uint size = (header & 2) != 0 ? Leb128(bytes, ref p, end) : (uint)(end - p);
                Require(size <= (uint)(end - p));
                int next = checked(p + (int)size);
                switch (type) {
                    case 1:
                        Require(result == null && !hasFrame);
                        result = ReadSequence(bytes, p, (int)size, item, options);
                        break;
                    case 2:
                        Require(size == 0 && !hasFrame);
                        break;
                    case 6:
                    case 3: // The header alone, with its tiles in the tile groups that follow.
                        Require(result != null && !hasFrame && size > 0);
                        result!.FrameOffset = p;
                        result.FrameLength = (int)size;
                        if (type == 3) result.TileGroups = new List<(int, int)>();
                        hasFrame = true;
                        break;
                    case 4:
                        Require(result?.TileGroups != null && size > 0);
                        result!.TileGroups!.Add((p, (int)size));
                        break;
                    case 7:
                        Require(result?.TileGroups != null); // A copy of the frame header that was already read.
                        break;
                    case 8:
                        throw new FormatException("Tile lists belong to large-scale tile coding, not to pictures.");
                    // Metadata, padding and reserved OBUs do not change the pixels.
                }
                p = next;
            }
            Require(result != null && hasFrame);
            sequence = result;
            return true;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        }
    }

    private static uint Leb128(byte[] bytes, ref int p, int end) {
        ulong value = 0;
        for (int i = 0; i < 8; i++) {
            Require(p < end);
            int b = bytes[p++];
            value |= (ulong)(b & 127) << (i * 7);
            if ((b & 128) == 0) {
                Require(value <= uint.MaxValue);
                return (uint)value;
            }
        }
        throw new FormatException("Unterminated AV1 OBU size.");
    }

    private static OfficeAv1StillSequence ReadSequence(byte[] bytes, int offset, int length,
        OfficeAvifImageItem item, OfficeRasterDecodeOptions options) {
        var bits = new OfficeAv1Bits(bytes, offset, length, options.CancellationToken);
        int profile = bits.Read(3);
        Require(profile <= 2); // Main, High or Professional.
        // Encoders made for video leave still_picture unset. The one shown key frame is a complete picture either way.
        bool stillPicture = bits.Flag();
        var result = new OfficeAv1StillSequence { Profile = profile, ReducedStillHeader = bits.Flag() };
        Require(stillPicture || !result.ReducedStillHeader);
        if (!result.ReducedStillHeader) {
            Require(!bits.Flag()); // Timing/decoder-model syntax requires a separately qualified path.
            bool initialDisplayDelay = bits.Flag();
            Require(bits.Read(5) == 0 && bits.Read(12) == 0); // One unlayered operating point.
            result.Level = bits.Read(5);
            Require(result.Level <= 7 || !bits.Flag()); // Main tier matches the retained av1C contract.
            if (initialDisplayDelay && bits.Flag()) bits.Read(4);
        } else {
            result.Level = bits.Read(5);
        }
        result.WidthBits = bits.Read(4) + 1;
        result.HeightBits = bits.Read(4) + 1;
        result.MaximumWidth = bits.Read(result.WidthBits) + 1;
        result.MaximumHeight = bits.Read(result.HeightBits) + 1;
        Require(OfficeRasterGuards.TryEnsurePixelCount(result.MaximumWidth, result.MaximumHeight,
            options.MaxDecodedPixels, out _));
        // Actual UpscaledWidth/FrameHeight are checked against ispe by the frame parser, not inferred from maxima.
        Require(item.Width <= result.MaximumWidth && item.Height <= result.MaximumHeight);
        if (!result.ReducedStillHeader && bits.Flag()) {
            result.FrameIdBits = bits.Read(4) + 2 + bits.Read(3) + 1;
            Require(result.FrameIdBits <= 16);
        }
        result.Use128Superblock = bits.Flag();
        result.FilterIntra = bits.Flag();
        result.IntraEdgeFilter = bits.Flag();
        if (!result.ReducedStillHeader) {
            bits.Read(4); // Inter-intra, masked compound, warped motion and dual filter: unused by a shown key frame.
            bool orderHint = bits.Flag();
            if (orderHint) bits.Read(2); // Joint compound and reference-frame MVs: likewise inter-only.
            result.ForceScreenContentTools = bits.Flag() ? 2 : bits.Read(1);
            if (result.ForceScreenContentTools > 0) result.ForceIntegerMv = bits.Flag() ? 2 : bits.Read(1);
            if (orderHint) result.OrderHintBits = bits.Read(3) + 1;
        }
        result.SuperResolution = bits.Flag();
        result.Cdef = bits.Flag();
        result.Restoration = bits.Flag();
        bool highDepth = bits.Flag();
        result.BitDepth = !highDepth ? 8 : profile == 2 && bits.Flag() ? 12 : 10; // Only Professional has twelve_bit.
        result.Monochrome = profile != 1 && bits.Flag();
        int primaries = 2, transfer = 2, matrix = 2;
        if (bits.Flag()) { primaries = bits.Read(8); transfer = bits.Read(8); matrix = bits.Read(8); }
        bool fullRange;
        if (result.Monochrome) {
            fullRange = bits.Flag();
        } else {
            // sRGB declared with the identity matrix is always full range 4:4:4 and codes neither fact.
            bool srgb = primaries == 1 && transfer == 13 && matrix == 0;
            fullRange = srgb || bits.Flag();
            if (srgb) {
                Require(profile == 1 || result.BitDepth == 12);
                result.SubsamplingX = result.SubsamplingY = 0;
            } else if (profile != 0) {
                result.SubsamplingX = profile == 1 ? 0 : result.BitDepth == 12 ? bits.Read(1) : 1;
                result.SubsamplingY = result.BitDepth == 12 && result.SubsamplingX == 1 ? bits.Read(1) : 0;
            }
            if (result.SubsamplingX == 1 && result.SubsamplingY == 1) {
                result.ChromaSamplePosition = bits.Read(2);
                Require(result.ChromaSamplePosition != 3);
            }
            result.SeparateUvDeltaQ = bits.Flag();
        }
        // MC_IDENTITY requires both subsampling flags zero, including for monochrome streams.
        Require(matrix != 0 || (result.SubsamplingX == 0 && result.SubsamplingY == 0));
        result.Color = new OfficeAvifColorDescription(primaries, transfer, matrix, fullRange);
        result.FilmGrain = bits.Flag();
        bits.TrailingBits();
        byte[] config = item.Configuration;
        Require(config.Length == 4 && config[0] == 0x81 && config[1] == (profile << 5 | result.Level));
        int format = (highDepth ? 64 : 0) | (result.BitDepth == 12 ? 32 : 0) | (result.Monochrome ? 16 : 0) |
            result.SubsamplingX << 3 | result.SubsamplingY << 2 | result.ChromaSamplePosition;
        Require(config[2] == format && config[3] == 0);
        Require(result.BitDepth == item.BitDepth);
        Require(result.Monochrome == item.Monochrome && (!item.IsAlpha || (result.Monochrome && fullRange)));
        return result;
    }

    private static void Require(bool condition) {
        if (!condition) throw new FormatException("Invalid or unsupported AV1 still sequence.");
    }

}
