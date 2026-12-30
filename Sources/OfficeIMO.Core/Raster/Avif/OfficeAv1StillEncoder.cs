namespace OfficeIMO.Drawing;

/// <summary>Encodes 8-bit 4:2:0, 4:4:4 or monochrome planes as one AV1 still picture.</summary>
/// <remarks>
/// The writer emits a reduced still-picture header with 64-pixel superblocks and only as many tiles as the format
/// requires. Search and size estimation are in <see cref="OfficeAv1BlockEncoder"/>; bitstream order, contexts and the
/// final reconstruction come from the decoder.
/// </remarks>
internal static class OfficeAv1StillEncoder {
    private const int SuperblockUnits = 16;

    /// <summary>Returns the sequence and frame units of one image item.</summary>
    /// <param name="planes">Samples padded to whole 64-pixel superblocks.</param>
    /// <param name="width">Image width.</param>
    /// <param name="height">Image height.</param>
    /// <param name="quantizer">Quantizer index from 1 to 255, or 0 for an exact picture. Exact color planes hold green, blue and red.</param>
    /// <param name="settings">Search settings.</param>
    /// <param name="options">Retained memory and cancellation.</param>
    /// <param name="level">Receives the sequence level for the container.</param>
    /// <param name="maximumBytes">Bytes still available for encoded tiles.</param>
    internal static byte[] Encode(byte[][] planes, int width, int height, int quantizer, OfficeAv1EncoderSettings settings,
        OfficeRasterDecodeOptions options, out int level, long maximumBytes = long.MaxValue) {
        bool monochrome = planes.Length == 1, lossless = quantizer == 0;
        int subsampling = lossless && !monochrome ? 0 : 1;
        level = Level(width, height);
        var sequence = new OfficeAv1StillSequence {
            MaximumWidth = width, MaximumHeight = height, Level = level, IntraEdgeFilter = true, Cdef = !lossless, Monochrome = monochrome,
            Profile = 1 - subsampling, SubsamplingX = subsampling, SubsamplingY = subsampling,
            WidthBits = Math.Max(1, Bits(width - 1)), HeightBits = Math.Max(1, Bits(height - 1))
        };
        var frame = new OfficeAv1StillFrame {
            Width = width, UpscaledWidth = width, RenderWidth = width, Height = height, RenderHeight = height,
            MiCols = 2 * ((width + 7) >> 3), MiRows = 2 * ((height + 7) >> 3), BaseQIndex = quantizer, TransformMode = lossless ? 0 : 2,
            SubsamplingX = subsampling, SubsamplingY = subsampling, CodedLossless = lossless, AllLossless = lossless
        };
        for (int i = 0; i < frame.LosslessSegments.Length; i++) frame.LosslessSegments[i] = lossless;
        if (!lossless) SetFilters(frame, monochrome);
        LayOutTiles(frame);
        bool palettes = lossless || OfficeAv1BlockEncoder.IsScreenContent(planes[0], width, height, (width + 63) & ~63, options.CancellationToken);
        frame.AllowScreenContentTools = palettes;

        var context = new OfficeAv1EncoderContext(frame.MiRows, frame.MiCols, palettes, subsampling);
        options = options.WithAdditionalRetainedManagedBytes(OfficeAv1EncoderContext.Bytes(frame.MiRows, frame.MiCols, palettes));
        var reconstruction = OfficeAv1FrameReconstructor.CreateForEncoding(sequence, frame, options);
        if (lossless) reconstruction.FillPlanes(planes);
        var payloads = new List<byte[]>(frame.Tiles.Length);
        foreach (OfficeAv1Tile tile in frame.Tiles) {
            var reader = new OfficeAv1TileReader(frame, sequence, tile, options);
            var blocks = new OfficeAv1BlockEncoder(reconstruction, frame, tile, reader, planes, context, settings, options.CancellationToken);
            int row = tile.MiRowStart, col = tile.MiColStart;
            OfficeAv1SymbolWriter? symbols = null;
            symbols = new OfficeAv1SymbolWriter(() => {
                blocks.EncodeSuperblock(row, col, symbols!);
                col += SuperblockUnits;
                if (col >= tile.MiColEnd) {
                    col = tile.MiColStart;
                    row += SuperblockUnits;
                }
            }, maximumBytes, options.CancellationToken);
            reconstruction.EncodeTile(tile, reader, symbols);
            payloads.Add(symbols.ToArray());
            maximumBytes -= payloads[payloads.Count - 1].LongLength;
        }
        return Assemble(sequence, frame, payloads);
    }

    private static void SetFilters(OfficeAv1StillFrame frame, bool monochrome) {
        int step = OfficeAv1QuantizationTables.Ac[frame.BaseQIndex];
        int level = Math.Min(63, (int)(step * 0.04F));
        frame.LoopFilterLevels[0] = frame.LoopFilterLevels[1] = level;
        if (!monochrome && level > 0) frame.LoopFilterLevels[2] = frame.LoopFilterLevels[3] = level;
        frame.LoopFilterDeltaEnabled = false;
        int primary = Math.Min(15, (int)(step * 0.02F));
        int secondary = Math.Min(2, (int)(step * 0.008F));
        frame.CdefDamping = Math.Min(6, 3 + (frame.BaseQIndex >> 6));
        frame.CdefStrengths[0, 0] = frame.CdefStrengths[0, 2] = primary;
        frame.CdefStrengths[0, 1] = frame.CdefStrengths[0, 3] = secondary;
    }

    private static void LayOutTiles(OfficeAv1StillFrame frame) {
        int columns = (frame.MiCols + SuperblockUnits - 1) / SuperblockUnits, rows = (frame.MiRows + SuperblockUnits - 1) / SuperblockUnits;
        TileLimits(columns, rows, out int minimumColumns, out int minimumTiles);
        frame.TileColsLog2 = minimumColumns;
        frame.TileRowsLog2 = Math.Max(minimumTiles - minimumColumns, 0);
        frame.MiColStarts = Starts(columns, frame.TileColsLog2, frame.MiCols);
        frame.MiRowStarts = Starts(rows, frame.TileRowsLog2, frame.MiRows);
        frame.TileSizeBytes = 4;
        var tiles = new List<OfficeAv1Tile>();
        for (int row = 0; row < frame.MiRowStarts.Length - 1; row++)
            for (int col = 0; col < frame.MiColStarts.Length - 1; col++)
                tiles.Add(new OfficeAv1Tile(0, 1, frame.MiRowStarts[row], frame.MiRowStarts[row + 1], frame.MiColStarts[col], frame.MiColStarts[col + 1]));
        frame.Tiles = tiles.ToArray();
    }

    /// <summary>AV1 limits tiles to 4096 pixels in width and 4096 by 2304 pixels in area.</summary>
    private static void TileLimits(int columns, int rows, out int minimumColumns, out int minimumTiles) {
        minimumColumns = 0;
        while ((64 << minimumColumns) < columns) minimumColumns++;
        minimumTiles = minimumColumns;
        while ((2304L << minimumTiles) < (long)columns * rows) minimumTiles++;
    }

    private static int[] Starts(int superblocks, int log2, int end) {
        int size = (superblocks + (1 << log2) - 1) >> log2;
        var result = new List<int>();
        for (int start = 0; start < superblocks; start += size) result.Add(start * SuperblockUnits);
        result.Add(end);
        return result.ToArray();
    }

    private static byte[] Assemble(OfficeAv1StillSequence sequence, OfficeAv1StillFrame frame, List<byte[]> tiles) {
        byte[] sequenceHeader = WriteSequence(sequence), frameHeader = WriteFrame(sequence, frame);
        long length = frameHeader.LongLength;
        for (int i = 0; i < tiles.Count; i++) length += tiles[i].LongLength + (i < tiles.Count - 1 ? 4 : 0);
        if (length > OfficeRasterGuards.MaxEncodedBytes) throw new InvalidOperationException("The AVIF image exceeds the managed encoded-size limit.");
        using var output = new MemoryStream((int)length + sequenceHeader.Length + 16);
        WriteUnit(output, 1, sequenceHeader.Length);
        output.Write(sequenceHeader, 0, sequenceHeader.Length);
        WriteUnit(output, 6, (int)length);
        output.Write(frameHeader, 0, frameHeader.Length);
        for (int i = 0; i < tiles.Count; i++) {
            if (i < tiles.Count - 1) {
                int size = tiles[i].Length - 1;
                for (int shift = 0; shift < 32; shift += 8) output.WriteByte((byte)(size >> shift));
            }
            output.Write(tiles[i], 0, tiles[i].Length);
        }
        return output.ToArray();
    }

    private static void WriteUnit(MemoryStream output, int type, int length) {
        output.WriteByte((byte)(type << 3 | 2));
        uint rest = (uint)length;
        while (rest > 127) {
            output.WriteByte((byte)(rest | 128));
            rest >>= 7;
        }
        output.WriteByte((byte)rest);
    }

    /// <summary>Sequence header (AV1 5.5) of a reduced still picture.</summary>
    private static byte[] WriteSequence(OfficeAv1StillSequence sequence) {
        var bits = new OfficeAv1BitWriter();
        bits.Write(sequence.Profile, 3); // Main, or High for 4:4:4
        bits.Flag(true); // still picture
        bits.Flag(true); // reduced header
        bits.Write(sequence.Level, 5);
        bits.Write(sequence.WidthBits - 1, 4);
        bits.Write(sequence.HeightBits - 1, 4);
        bits.Write(sequence.MaximumWidth - 1, sequence.WidthBits);
        bits.Write(sequence.MaximumHeight - 1, sequence.HeightBits);
        bits.Flag(sequence.Use128Superblock);
        bits.Flag(sequence.FilterIntra);
        bits.Flag(sequence.IntraEdgeFilter);
        bits.Flag(sequence.SuperResolution);
        bits.Flag(sequence.Cdef);
        bits.Flag(sequence.Restoration);
        bits.Flag(false); // eight bits
        bool rgb = sequence.Profile == 1;
        if (!rgb) bits.Flag(sequence.Monochrome);
        bits.Flag(!sequence.Monochrome);
        if (!sequence.Monochrome) {
            bits.Write(OfficeAvifWriter.Primaries, 8);
            bits.Write(OfficeAvifWriter.Transfer, 8);
            bits.Write(rgb ? 0 : OfficeAvifWriter.Matrix, 8);
        }
        if (!rgb) bits.Flag(true); // full range, which RGB planes always have
        if (!sequence.Monochrome) {
            if (!rgb) bits.Write(0, 2); // unspecified chroma position
            bits.Flag(false); // one chroma quantizer
        }
        bits.Flag(false); // no film grain
        bits.Flag(true); // trailing bit
        return bits.ToArray();
    }

    /// <summary>Frame header (AV1 5.9) and the empty tile group header.</summary>
    private static byte[] WriteFrame(OfficeAv1StillSequence sequence, OfficeAv1StillFrame frame) {
        var bits = new OfficeAv1BitWriter();
        bits.Flag(frame.DisableCdfUpdate);
        bits.Flag(frame.AllowScreenContentTools);
        if (frame.AllowScreenContentTools) bits.Flag(false); // integer motion
        bits.Flag(false); // render size equals frame size
        if (frame.AllowScreenContentTools) bits.Flag(false); // no intra block copy
        WriteTiles(bits, frame);
        bits.Write(frame.BaseQIndex, 8);
        bits.Flag(false); // luma DC delta
        if (!sequence.Monochrome) bits.Write(0, 2); // chroma deltas
        bits.Flag(false); // quantizer matrices
        bits.Flag(false); // segmentation
        if (frame.BaseQIndex > 0) bits.Flag(false); // block quantizer deltas
        if (!frame.CodedLossless) {
            bits.Write(frame.LoopFilterLevels[0], 6);
            bits.Write(frame.LoopFilterLevels[1], 6);
            if (!sequence.Monochrome && (frame.LoopFilterLevels[0] | frame.LoopFilterLevels[1]) != 0) {
                bits.Write(frame.LoopFilterLevels[2], 6);
                bits.Write(frame.LoopFilterLevels[3], 6);
            }
            bits.Write(frame.LoopFilterSharpness, 3);
            bits.Flag(false); // reference deltas
            bits.Write(frame.CdefDamping - 3, 2);
            bits.Write(frame.CdefBits, 2);
            for (int i = 0; i < 1 << frame.CdefBits; i++)
                for (int plane = 0; plane < (sequence.Monochrome ? 1 : 2); plane++) {
                    bits.Write(frame.CdefStrengths[i, plane * 2], 4);
                    bits.Write(Math.Min(3, frame.CdefStrengths[i, plane * 2 + 1]), 2);
                }
            bits.Flag(true); // transform size per block
        }
        bits.Flag(frame.ReducedTransformSet);
        bits.Align();
        if (frame.Tiles.Length > 1) {
            bits.Flag(false); // the group holds every tile
            bits.Align();
        }
        return bits.ToArray();
    }

    private static void WriteTiles(OfficeAv1BitWriter bits, OfficeAv1StillFrame frame) {
        int columns = (frame.MiCols + SuperblockUnits - 1) / SuperblockUnits, rows = (frame.MiRows + SuperblockUnits - 1) / SuperblockUnits;
        TileLimits(columns, rows, out int minimumColumns, out int minimumTiles);
        bits.Flag(true); // uniform spacing
        WriteIncrement(bits, frame.TileColsLog2, minimumColumns, columns);
        WriteIncrement(bits, frame.TileRowsLog2, Math.Max(minimumTiles - frame.TileColsLog2, 0), rows);
        if (frame.TileColsLog2 + frame.TileRowsLog2 == 0) return;
        bits.Write(0, frame.TileColsLog2 + frame.TileRowsLog2);
        bits.Write(frame.TileSizeBytes - 1, 2);
    }

    private static void WriteIncrement(OfficeAv1BitWriter bits, int value, int minimum, int superblocks) {
        int maximum = Bits(Math.Min(superblocks, 64) - 1);
        for (int i = minimum; i < value; i++) bits.Flag(true);
        if (value < maximum) bits.Flag(false);
    }

    /// <summary>Smallest level (AV1 A.3) for the picture size, or the unconstrained level.</summary>
    private static int Level(int width, int height) {
        long area = (long)width * height;
        if (area <= 147456 && width <= 2048 && height <= 1152) return 0;
        if (area <= 278784 && width <= 2816 && height <= 1584) return 1;
        if (area <= 665856 && width <= 4352 && height <= 2448) return 4;
        if (area <= 1065024 && width <= 5504 && height <= 3096) return 5;
        if (area <= 2359296 && width <= 6144 && height <= 3456) return 8;
        if (area <= 8912896 && width <= 8192 && height <= 4352) return 12;
        if (area <= 35651584 && width <= 16384 && height <= 8704) return 16;
        return 31;
    }

    private static int Bits(int value) {
        int bits = 0;
        while (value > 0) { bits++; value >>= 1; }
        return bits;
    }
}
