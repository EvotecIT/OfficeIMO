namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    // Copies reach about a million pixels back, so larger bands would find few more of them.
    private const int Vp8lBandPixels = 2_000_000;
    // Band heights are whole tiles of the color transform.
    private const int Vp8lBandRowStep = 64;
    private const int Vp8lBandSamplePixels = 1 << 20;

    /// <summary>The finished bits of one part of a stream, which the final writer appends.</summary>
    private readonly struct Vp8lBits {
        internal Vp8lBits(byte[] bytes, long count) {
            Bytes = bytes;
            Count = count;
        }

        internal byte[] Bytes { get; }
        internal long Count { get; }

        internal void AppendTo(ILsbBitWriter writer, CancellationToken cancellationToken) {
            byte[] bytes = Bytes;
            int whole = (int)(Count >> 3), index = 0;
            for (; index + 4 <= whole; index += 4) {
                if ((index & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                writer.WriteBits((uint)(bytes[index] | bytes[index + 1] << 8 | bytes[index + 2] << 16 | bytes[index + 3] << 24), 32);
            }
            for (; index < whole; index++) writer.WriteBits(bytes[index], 8);
            if ((Count & 7) != 0) writer.WriteBits(bytes[whole], (int)(Count & 7));
        }
    }

    /// <summary>How an image is cut into bands: rows per band and the size of the tiles that select prefix codes.</summary>
    private readonly struct Vp8lBandLayout {
        internal Vp8lBandLayout(int rows, int tileBits) {
            Rows = rows;
            TileBits = tileBits;
        }

        internal int Rows { get; }
        internal int TileBits { get; }
    }

    /// <summary>The tallest bands whose working memory fits the limit, or null when not even the lowest do.</summary>
    private static Vp8lBandLayout? LayOutVp8lBands(int width, int height, int entropyTiles, long availableBytes) {
        for (int rows = (int)Math.Min(height, Math.Max(Vp8lBandRowStep, Vp8lBandPixels / width)); ; rows -= Vp8lBandRowStep) {
            if (rows < height) rows &= ~(Vp8lBandRowStep - 1);
            if (rows < 1) return null;
            int bits = 2;
            while (bits < 9 && (long)DivideRoundUp(width, 1 << bits) * DivideRoundUp(rows, 1 << bits) > Math.Max(1, entropyTiles)) bits++;
            // A tile must not reach into the next band.
            int whole = rows;
            if (rows < height) {
                while (1 << bits > rows) bits--;
                whole = rows >> bits << bits;
            }
            if (GetVp8lWorkingBytes(width, whole, entropyTiles) <= availableBytes) return new Vp8lBandLayout(whole, bits);
        }
    }

    /// <summary>
    /// Encodes an image band by band. Each band has its own parse and prefix codes, so only one band's pixels and
    /// the finished bits of the earlier ones are held at a time. The prediction, the color cache size and the color
    /// transform apply to the whole stream and are chosen on a sample of rows. <paramref name="availableBytes"/> is the
    /// memory left beside the source image, for the bands and for the finished stream, which the caller copies once more.
    /// </summary>
    private static byte[]? EncodeVp8lBands(byte[] rgba, int width, int height, bool hasAlpha, Vp8lEncoderSettings settings,
        long availableBytes, int maximumBytes, CancellationToken cancellationToken, Action<OfficeRasterEncodingCheckpoint>? checkpointObserver) {
        if (LayOutVp8lBands(width, height, settings.EntropyTiles, availableBytes / 2) is not Vp8lBandLayout bands) return null;
        int bandRows = bands.Rows, count = DivideRoundUp(height, bandRows);
        long bandBytes = GetVp8lWorkingBytes(width, bandRows, settings.EntropyTiles);

        Vp8lLayout layout;
        bool subtractGreen;
        int cacheBits;
        uint uniformColor = 0;
        using var workspace = new Vp8lWorkspace(checked(bandRows * width));
        {
            uint[] sample = SampleVp8lRows(rgba, width, height, Math.Min(bandRows * width, Vp8lBandSamplePixels), cancellationToken, out int sampleRows);
            Vp8lPrediction prediction = ChooseVp8lPrediction(sample, width, sampleRows, settings, workspace, cancellationToken);
            layout = prediction.Layout;
            subtractGreen = prediction.SubtractGreen;
            uint[] residuals = prediction.Residuals;
            if (settings.ColorBits > 0 && layout != Vp8lLayout.Untransformed && layout != Vp8lLayout.PerTile) {
                // One set of multipliers for every pixel keeps the repeats that a single predictor leaves intact.
                uint[] color = SelectVp8lColorTransform(residuals, width, sampleRows, 14, settings.ColorSampleStep, cancellationToken);
                if (color.Length != 0) uniformColor = color[0];
            }
            Vp8lTokens? tokens = ParseVp8lResiduals(residuals, width, settings, prediction.LiteralsPay, null, workspace, cancellationToken, out cacheBits);
            workspace.Return(tokens);
            workspace.ReturnResiduals(residuals);
        }

        bool perTile = layout == Vp8lLayout.PerTile;
        int predictorBits = perTile ? Vp8lPerTileBits : 9, tileColumns = DivideRoundUp(width, 1 << bands.TileBits);
        int colorBits = perTile ? settings.ColorBits : 9;
        uint[] predictors = perTile ? new uint[DivideRoundUp(width, 1 << predictorBits) * DivideRoundUp(height, 1 << predictorBits)] : Array.Empty<uint>();
        uint[] colors = perTile && colorBits > 0 ? new uint[DivideRoundUp(width, 1 << colorBits) * DivideRoundUp(height, 1 << colorBits)] : Array.Empty<uint>();
        bool anyColor = false;
        var tileGroups = new int[tileColumns * DivideRoundUp(height, 1 << bands.TileBits)];
        var cache = cacheBits == 0 ? Array.Empty<uint>() : new uint[1 << cacheBits];
        var codes = new Vp8lBits[count];
        var bodies = new Vp8lBits[count];
        long fixedBytes = (predictors.LongLength + colors.LongLength + tileGroups.LongLength) * 4L, finished = 0;
        int groupCount = 0;
        var pixels = new uint[(bandRows + 1) * width];
        for (int band = 0; band < count; band++) {
            // The caller keeps the stream while it copies it into the file.
            if (fixedBytes + finished + bandBytes > availableBytes || fixedBytes + 2 * finished > availableBytes) return null;
            int top = band * bandRows, rows = Math.Min(bandRows, height - top);
            // The row above the band is only there to predict from.
            int context = band == 0 ? 0 : 1;
            FillVp8lSourcePixels(rgba, (top - context) * width, pixels, 0, (rows + context) * width, cancellationToken, checkpointObserver);
            uint[] residuals = workspace.TakeResiduals(rows * width);
            if (perTile) {
                uint[] map = SelectVp8lPredictors(pixels, residuals, width, rows, predictorBits, Vp8lPredictorModes, subtractGreen, cancellationToken, context);
                Array.Copy(map, 0, predictors, (top >> predictorBits) * DivideRoundUp(width, 1 << predictorBits), map.Length);
                if (colorBits > 0) {
                    map = SelectVp8lColorTransform(residuals, width, rows, colorBits, settings.ColorSampleStep, cancellationToken);
                    int start = (top >> colorBits) * DivideRoundUp(width, 1 << colorBits), length = DivideRoundUp(width, 1 << colorBits) * DivideRoundUp(rows, 1 << colorBits);
                    anyColor |= map.Length != 0;
                    for (int index = 0; index < length; index++) colors[start + index] = map.Length == 0 ? 0xFF000000U : map[index];
                }
            } else if (layout == Vp8lLayout.Untransformed) {
                for (int index = 0; index < residuals.Length; index++) {
                    if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    uint color = pixels[context * width + index];
                    residuals[index] = subtractGreen ? SubtractGreenFromResidual(color) : color;
                }
            } else {
                PredictVp8lRows(pixels, residuals, width, rows, (int)layout, subtractGreen, cancellationToken, context);
                if (uniformColor != 0) ApplyVp8lColorTransform(residuals, width, rows, 14, new[] { uniformColor }, cancellationToken);
            }

            bool literalsPay = false;
            EstimateVp8lLayoutBits(residuals, width, settings, ref literalsPay, workspace, cancellationToken);
            Vp8lTokens? tokens = ParseVp8lResiduals(residuals, width, settings, literalsPay, cacheBits, workspace, cancellationToken, out _);
            Vp8lEntropyPlan plan = settings.EntropyTiles > 1
                ? CreateVp8lEntropyPlan(tokens, residuals, width, rows, cacheBits, settings.EntropyTiles, settings.ExactClusters, cancellationToken, cache, bands.TileBits)
                : CreateVp8lSingleGroupPlan(tokens, residuals, cacheBits, cancellationToken, cache);
            int firstTile = (top >> bands.TileBits) * tileColumns, tiles = tileColumns * DivideRoundUp(rows, 1 << bands.TileBits);
            for (int index = 0; index < tiles; index++) tileGroups[firstTile + index] = groupCount + (plan.TileGroups?[index] ?? 0);
            groupCount += plan.Groups.Length;

            var writer = new Vp8lBitWriter(4096, maximumBytes);
            Vp8lCodebook[] books = WriteVp8lCodes(writer, plan.Groups, cancellationToken);
            codes[band] = writer.ToBits();
            writer = new Vp8lBitWriter(Math.Max(4096, residuals.Length / 4), maximumBytes);
            var visitor = new Vp8lTokenWriter(writer, plan, width, books);
            ReplayVp8lTokens(tokens, residuals, cacheBits, ref visitor, cancellationToken, cache, keepCache: true);
            bodies[band] = writer.ToBits();
            finished += codes[band].Bytes.LongLength + bodies[band].Bytes.LongLength;
            workspace.Return(tokens);
            workspace.ReturnResiduals(residuals);
        }

        // The maps are images of their own and are compressed after the bands' memory is no longer used.
        workspace.Dispose();
        if (fixedBytes + 2 * finished > availableBytes || finished > maximumBytes) return null;
        var stream = new Vp8lBitWriter((int)Math.Min(maximumBytes, finished + fixedBytes / 8 + 4096), maximumBytes);
        WriteVp8lHeader(stream, width, height, hasAlpha);
        if (layout != Vp8lLayout.Untransformed) {
            if (!perTile) predictors = UniformVp8lMap(width, height, 0xFF000000U | (uint)layout << 8);
            WriteVp8lMapTransform(stream, 0, predictors, width, predictorBits, cancellationToken);
        }
        if (subtractGreen) WriteVp8lTransform(stream, 2);
        if (anyColor || uniformColor != 0) {
            if (!perTile) colors = UniformVp8lMap(width, height, uniformColor);
            WriteVp8lMapTransform(stream, 1, colors, width, colorBits, cancellationToken);
        }
        stream.WriteBits(0, 1);
        WriteVp8lCacheBits(stream, cacheBits);
        WriteVp8lTileGroups(stream, groupCount == 1 ? null : tileGroups, bands.TileBits, tileColumns, cancellationToken);
        foreach (Vp8lBits part in codes) part.AppendTo(stream, cancellationToken);
        for (int band = 0; band < count; band++) {
            bodies[band].AppendTo(stream, cancellationToken);
            bodies[band] = default;
        }
        return stream.ToArray();
    }

    private static uint[] UniformVp8lMap(int width, int height, uint value) {
        var map = new uint[DivideRoundUp(width, 512) * DivideRoundUp(height, 512)];
        for (int index = 0; index < map.Length; index++) map[index] = value;
        return map;
    }

    /// <summary>Groups of rows from the whole height, each tall enough to keep the copies between its rows.</summary>
    private static uint[] SampleVp8lRows(byte[] rgba, int width, int height, int maximumPixels, CancellationToken cancellationToken, out int rows) {
        const int groupRows = 64;
        rows = Math.Min(height, Math.Max(1, maximumPixels / width));
        var sample = new uint[rows * width];
        int groups = Math.Max(1, rows / groupRows);
        for (int group = 0; group < groups; group++) {
            int start = (int)((long)rows * group / groups), end = (int)((long)rows * (group + 1) / groups);
            int from = groups == 1 ? (height - rows) / 2 : (int)((long)(height - (end - start)) * group / (groups - 1));
            FillVp8lSourcePixels(rgba, from * width, sample, start * width, (end - start) * width, cancellationToken);
        }
        return sample;
    }
}
