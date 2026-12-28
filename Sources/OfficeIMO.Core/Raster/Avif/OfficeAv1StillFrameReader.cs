namespace OfficeIMO.Drawing;

/// <summary>Reads shown-key-frame syntax and the complete set of tiles, stored with the header or in tile groups of their own.</summary>
internal static partial class OfficeAv1StillFrameReader {
    internal static bool TryRead(byte[] bytes, OfficeAvifImageItem item, OfficeAv1StillSequence sequence,
        OfficeRasterDecodeOptions options, out OfficeAv1StillFrame? frame) {
        ArgumentNullException.ThrowIfNull(options);
        options.Validate();
        options.CancellationToken.ThrowIfCancellationRequested();
        frame = null;
        if (bytes == null || item == null || sequence == null || bytes.Length > options.MaxEncodedBytes) return false;
        try {
            Require(sequence.BitDepth is 8 or 10 or 12 && sequence.BitDepth == item.BitDepth);
            Require(item.Offset >= 0 && item.Length > 0 && item.Offset <= bytes.Length - item.Length);
            Require(sequence.FrameOffset >= item.Offset && sequence.FrameLength > 0 &&
                sequence.FrameOffset <= item.Offset + item.Length - sequence.FrameLength);
            var bits = new OfficeAv1Bits(bytes, sequence.FrameOffset, sequence.FrameLength, options.CancellationToken);
            if (!sequence.ReducedStillHeader) {
                Require(!bits.Flag() && bits.Read(2) == 0 && bits.Flag()); // No show-existing, only a shown KEY_FRAME.
            }
            var result = new OfficeAv1StillFrame {
                BitDepth = sequence.BitDepth,
                SubsamplingX = sequence.SubsamplingX,
                SubsamplingY = sequence.SubsamplingY,
                DisableCdfUpdate = bits.Flag(),
                AllowScreenContentTools = sequence.ForceScreenContentTools == 2 ? bits.Flag() : sequence.ForceScreenContentTools != 0,
                UpscaledWidth = sequence.MaximumWidth,
                Height = sequence.MaximumHeight
            };
            // A shown key frame implies error resilience, PRIMARY_REF_NONE and refresh of all references.
            if (result.AllowScreenContentTools && sequence.ForceIntegerMv == 2) bits.Flag(); // Intra subsequently forces integer motion.
            if (sequence.FrameIdBits > 0) bits.Read(sequence.FrameIdBits);
            bool sizeOverride = !sequence.ReducedStillHeader && bits.Flag();
            bits.Read(sequence.OrderHintBits);
            if (sizeOverride) {
                result.UpscaledWidth = bits.Read(sequence.WidthBits) + 1;
                result.Height = bits.Read(sequence.HeightBits) + 1;
                Require(result.UpscaledWidth <= sequence.MaximumWidth && result.Height <= sequence.MaximumHeight);
            }
            Require(result.UpscaledWidth == item.Width && result.Height == item.Height);
            Require(OfficeRasterGuards.TryEnsurePixelCount(result.UpscaledWidth, result.Height, options.MaxDecodedPixels, out _));
            if (sequence.SuperResolution && bits.Flag()) result.SuperResolutionDenominator = bits.Read(3) + 9;
            result.Width = (result.UpscaledWidth * 8 + result.SuperResolutionDenominator / 2) / result.SuperResolutionDenominator;
            result.MiCols = 2 * ((result.Width + 7) >> 3);
            result.MiRows = 2 * ((result.Height + 7) >> 3);
            bool differentRenderSize = bits.Flag();
            result.RenderWidth = differentRenderSize ? bits.Read(16) + 1 : result.UpscaledWidth;
            result.RenderHeight = differentRenderSize ? bits.Read(16) + 1 : result.Height;
            if (result.AllowScreenContentTools && result.Width == result.UpscaledWidth) result.AllowIntraBlockCopy = bits.Flag();
            if (!sequence.ReducedStillHeader && !result.DisableCdfUpdate) bits.Flag(); // End-of-frame CDF update has no subsequent picture here.
            ReadTileInfo(bits, sequence, result);
            ReadQuantization(bits, sequence, result);
            ReadSegmentation(bits, result);
            ReadDeltaParameters(bits, result);
            ReadFilters(bits, sequence, result);
            result.TransformMode = result.CodedLossless ? 0 : (bits.Flag() ? 2 : 1);
            result.ReducedTransformSet = bits.Flag();
            // Applied grain needs synthesis as well as syntax; never silently produce an ungrained image.
            Require(!sequence.FilmGrain || !bits.Flag());
            result.Tiles = new OfficeAv1Tile[(result.MiColStarts.Length - 1) * (result.MiRowStarts.Length - 1)];
            int tiles = 0;
            if (sequence.TileGroups == null) {
                bits.AlignZero();
                result.HeaderBytes = bits.ByteOffset - sequence.FrameOffset;
                ReadTileGroup(bytes, bits, sequence.FrameOffset + sequence.FrameLength, separate: false, result, ref tiles, options);
                result.TileGroupHeaderBytes = result.Tiles[0].Offset - sequence.FrameOffset - result.HeaderBytes -
                    (result.Tiles.Length > 1 ? result.TileSizeBytes : 0);
            } else {
                bits.TrailingBits();
                result.HeaderBytes = sequence.FrameLength;
                foreach (var group in sequence.TileGroups) {
                    Require(group.Offset >= item.Offset && group.Offset <= item.Offset + item.Length - group.Length);
                    ReadTileGroup(bytes, new OfficeAv1Bits(bytes, group.Offset, group.Length, options.CancellationToken),
                        group.Offset + group.Length, separate: true, result, ref tiles, options);
                }
            }
            Require(tiles == result.Tiles.Length);
            frame = result;
            return true;
        } catch (FormatException) {
            return false;
        } catch (OverflowException) {
            return false;
        }
    }

    private static void Require(bool condition) {
        if (!condition) throw new FormatException("Invalid or unsupported AV1 still frame.");
    }
}
