namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    private const int Vp8lCompressionMaximumPixels = 4_000_000;
    private static readonly int[] Vp8lPredictorModes = { 11, 12, 13, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 0 };

    /// <summary>How much search each effort spends; every setting changes only the size of the stream.</summary>
    private sealed class Vp8lEncoderSettings {
        internal int ColorBits { get; private set; }
        internal int ColorSampleStep { get; private set; } = 1;
        internal int MatchAttempts { get; private set; }
        // Whether an image whose copies cost more than its literals, as in photographs, skips most of the search for copies.
        internal bool SkipCostlyCopies { get; private set; } = true;
        // Zero keeps the greedy parse; otherwise the number of cost-based passes.
        internal int ParsePasses { get; private set; }
        internal bool TryBothParseStarts { get; private set; }
        internal int MaximumCacheBits { get; private set; }
        // Fast compares only no cache against the largest one.
        internal bool QuickCacheChoice { get; private set; }
        internal int EntropyTiles { get; private set; }
        internal int ExactClusters { get; private set; } = 64;
        // Layouts compared over the whole image; with a row sample, its best single predictor joins them.
        internal Vp8lLayout[] Layouts { get; private set; } = { Vp8lLayout.PerTile, Vp8lLayout.Untransformed };
        internal int TrialPixels { get; private set; }
        internal int TrialAttempts { get; private set; } = 8;
        internal bool CompareOnRowSample { get; private set; }

        /// <summary>
        /// Balanced effort for the alpha of a lossy image. It has one channel, so colour transforms, caches and separate
        /// codes per tile gain little for their time. The cost-based parse matters: soft edges match far away for a few
        /// pixels, and those distances would take more bits than all the rest.
        /// </summary>
        internal static Vp8lEncoderSettings ForAlphaPlane() => new Vp8lEncoderSettings {
            MatchAttempts = 8, ParsePasses = 2, Layouts = new[] { Vp8lLayout.Untransformed }, TrialPixels = 1 << 15, TrialAttempts = 1
        };

        internal static Vp8lEncoderSettings For(OfficeImageEncodingEffort effort) => effort switch {
            OfficeImageEncodingEffort.Fast => new Vp8lEncoderSettings {
                MatchAttempts = 4, MaximumCacheBits = 8, QuickCacheChoice = true,
                Layouts = Vp8lFastLayouts, TrialAttempts = 1, CompareOnRowSample = true
            },
            OfficeImageEncodingEffort.Smallest => new Vp8lEncoderSettings {
                ColorBits = 6, MatchAttempts = 256, ParsePasses = 2, TryBothParseStarts = true, SkipCostlyCopies = false,
                MaximumCacheBits = Vp8lMaximumCacheBits, EntropyTiles = 2048, ExactClusters = 192,
                TrialPixels = 1 << 20
            },
            _ => new Vp8lEncoderSettings {
                ColorBits = 6, ColorSampleStep = 2, MatchAttempts = 16, ParsePasses = 2,
                MaximumCacheBits = Vp8lMaximumCacheBits, EntropyTiles = 512, TrialPixels = 1 << 17
            }
        };
    }

    /// <summary>How the main image is predicted: one mode everywhere (the value), a mode per tile, or not at all.</summary>
    private enum Vp8lLayout {
        Left = 1,
        Top = 2,
        TopRight = 3,
        TopLeft = 4,
        Select = 11,
        Gradient = 12,
        HalfGradient = 13,
        PerTile = 100,
        Untransformed = 101
    }

    // Single-mode predictors compared on a row sample; the best of them meets the full-image candidates. The gradient
    // comes first because it shows best whether copies pay.
    private static readonly Vp8lLayout[] Vp8lSampleLayouts = {
        Vp8lLayout.Gradient, Vp8lLayout.Select, Vp8lLayout.HalfGradient, Vp8lLayout.Left, Vp8lLayout.Top,
        Vp8lLayout.TopRight, Vp8lLayout.TopLeft
    };
    private static readonly Vp8lLayout[] Vp8lFastLayouts = { Vp8lLayout.Select, Vp8lLayout.Untransformed };

    /// <summary>The residuals of one layout over the whole image, with its predictor map and subtract-green choice.</summary>
    private sealed class Vp8lPrediction {
        internal Vp8lPrediction(Vp8lLayout layout, uint[] residuals, uint[] map, bool subtractGreen) {
            Layout = layout;
            Residuals = residuals;
            Map = map;
            SubtractGreen = subtractGreen;
        }

        internal Vp8lLayout Layout { get; }
        internal uint[] Residuals { get; }
        internal uint[] Map { get; }
        internal bool SubtractGreen { get; }
        /// <summary>Whether a quick parse showed that copies cost clearly more than coding every pixel as a literal.</summary>
        internal bool LiteralsPay { get; set; }
        // Map tile size; one predictor everywhere uses the largest tiles, so its map is a handful of pixels.
        internal int Bits => Layout == Vp8lLayout.PerTile ? Vp8lPerTileBits : 9;
    }

    private const int Vp8lPerTileBits = 3;

    private static Vp8lPrediction PredictVp8lLayout(uint[] pixels, int width, int height, Vp8lLayout layout,
        Vp8lWorkspace workspace, CancellationToken cancellationToken) {
        uint[] residuals = workspace.TakeResiduals(pixels.Length);
        if (layout == Vp8lLayout.Untransformed) {
            bool rawGreen = ShouldSubtractVp8lGreenFromPixels(pixels, cancellationToken);
            for (int index = 0; index < pixels.Length; index++) {
                if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                residuals[index] = rawGreen ? SubtractGreenFromResidual(pixels[index]) : pixels[index];
            }
            return new Vp8lPrediction(layout, residuals, Array.Empty<uint>(), rawGreen);
        }
        bool subtractGreen = workspace.ShouldSubtractGreen(pixels, width, height, cancellationToken);
        uint[] map = layout == Vp8lLayout.PerTile
            ? SelectVp8lPredictors(pixels, residuals, width, height, Vp8lPerTileBits, Vp8lPredictorModes,
                subtractGreen, cancellationToken)
            : ApplyVp8lUniformPredictor(pixels, residuals, width, height, 9, (int)layout, subtractGreen,
                cancellationToken);
        return new Vp8lPrediction(layout, residuals, map, subtractGreen);
    }

    // A quick parse's estimate. A costed parse can fall back to coding everything as literals, so for it
    // the all-literal estimate counts too when that is cheaper; the greedy parse keeps its copies unless they clearly cost more.
    // Once literals clearly pay for one layout of an image they do for the others, so those are not parsed.
    private static double EstimateVp8lLayoutBits(uint[] residuals, int width, Vp8lEncoderSettings settings, ref bool literalsPay,
        Vp8lWorkspace workspace, CancellationToken cancellationToken) {
        double parsedBits = double.MaxValue, literalBits;
        if (!literalsPay) {
            Vp8lTokens tokens = CreateVp8lTokens(residuals, width, settings.TrialAttempts, workspace, cancellationToken);
            SelectVp8lCacheBits(tokens, residuals, settings.MaximumCacheBits, workspace, cancellationToken, out parsedBits, onlyLargest: true);
            // The greedy parse only wants to know about images that are mostly literals already.
            bool copiesSettled = settings.ParsePasses == 0 && tokens.Count < residuals.Length / 2;
            workspace.Return(tokens);
            if (copiesSettled || LiteralsTakeAtLeast(parsedBits, residuals)) return parsedBits;
        }
        SelectVp8lCacheBits(null, residuals, settings.MaximumCacheBits, workspace, cancellationToken, out literalBits, onlyLargest: true);
        // On a small image a few copies decide the size, and the full search costs little.
        literalsPay |= settings.SkipCostlyCopies && residuals.Length > 1 << 16 && literalBits < parsedBits * 0.95;
        return settings.ParsePasses > 0 || literalsPay ? Math.Min(parsedBits, literalBits) : parsedBits;
    }

    /// <summary>
    /// Chooses how to predict the image by the estimated size of a quick parse. Residual entropy alone favours
    /// the mode with the smallest residuals, but simple modes often keep repeats intact that copies then code
    /// almost for free, and screenshots and document pages often code best unpredicted. Single-mode predictors
    /// are ranked on bands of rows; the best of them, a predictor per tile and the unpredicted pixels are then
    /// compared over the whole image, because a page repeats its glyphs and shapes far beyond any sample.
    /// </summary>
    private static Vp8lPrediction ChooseVp8lPrediction(uint[] pixels, int width, int height, Vp8lEncoderSettings settings,
        Vp8lWorkspace workspace, CancellationToken cancellationToken) {
        // The best single predictor first, then unpredicted pixels, then a predictor per tile.
        var candidates = new List<Vp8lLayout>();
        foreach (Vp8lLayout layout in settings.Layouts) {
            if (layout != Vp8lLayout.Untransformed && layout != Vp8lLayout.PerTile) candidates.Add(layout);
        }
        if (settings.TrialPixels > 0) {
            candidates.Add(ChooseVp8lSampleLayout(pixels, width, height, settings, workspace, cancellationToken));
        }
        if (Array.IndexOf(settings.Layouts, Vp8lLayout.Untransformed) >= 0) candidates.Add(Vp8lLayout.Untransformed);
        bool perTile = Array.IndexOf(settings.Layouts, Vp8lLayout.PerTile) >= 0;
        if (perTile) candidates.Add(Vp8lLayout.PerTile);
        if (candidates.Count == 1) return PredictVp8lLayout(pixels, width, height, candidates[0], workspace, cancellationToken);

        // Fast compares on every third band of rows and predicts only the winner over the whole image.
        uint[] compared = pixels;
        int comparedRows = height;
        if (settings.CompareOnRowSample && height >= 96) {
            const int bandRows = 16;
            const int period = 3;
            int bands = height / (bandRows * period);
            compared = new uint[bands * bandRows * width];
            for (int band = 0; band < bands; band++) {
                Array.Copy(pixels, band * bandRows * period * width, compared, band * bandRows * width, bandRows * width);
            }
            comparedRows = bands * bandRows;
        }
        Vp8lPrediction? best = null;
        double bestBits = double.MaxValue, untransformedBits = double.MaxValue, singleBits = double.MaxValue;
        bool literalsPay = false;
        foreach (Vp8lLayout layout in candidates) {
            cancellationToken.ThrowIfCancellationRequested();
            // Unpredicted pixels only win by copies.
            if (layout == Vp8lLayout.Untransformed && literalsPay) continue;
            if (layout == Vp8lLayout.PerTile && untransformedBits <= singleBits * 0.85) {
                // Per-tile prediction gains a few percent over the best single predictor, rarely the
                // 15% it would need to beat the unpredicted pixels here.
                break;
            }
            Vp8lPrediction prediction = PredictVp8lLayout(compared, width, comparedRows, layout, workspace, cancellationToken);
            double bits = EstimateVp8lLayoutBits(prediction.Residuals, width, settings, ref literalsPay, workspace, cancellationToken);
            prediction.LiteralsPay = literalsPay;
            if (layout == Vp8lLayout.Untransformed) untransformedBits = bits;
            else if (layout != Vp8lLayout.PerTile) singleBits = Math.Min(singleBits, bits);
            // Per-tile prediction also gets per-tile colour multipliers, which the estimate leaves out, so
            // another layout has to win clearly.
            if (layout != Vp8lLayout.PerTile && perTile) bits *= 1.03;
            if (bits < bestBits || bits == bestBits && layout == Vp8lLayout.Untransformed) {
                bestBits = bits;
                if (best != null) workspace.ReturnResiduals(best.Residuals);
                best = prediction;
            } else {
                workspace.ReturnResiduals(prediction.Residuals);
            }
        }
        if (compared == pixels) return best!;
        Vp8lPrediction whole = PredictVp8lLayout(pixels, width, height, best!.Layout, workspace, cancellationToken);
        whole.LiteralsPay = literalsPay;
        return whole;
    }

    private static Vp8lLayout ChooseVp8lSampleLayout(uint[] pixels, int width, int height, Vp8lEncoderSettings settings,
        Vp8lWorkspace workspace, CancellationToken cancellationToken) {
        int sampleRows = Math.Max(1, Math.Min(height, settings.TrialPixels / width));
        uint[] sample;
        if (sampleRows >= height) {
            sample = pixels;
            sampleRows = height;
        } else {
            // Two contiguous bands, at a third and two thirds of the height, keep copies between rows as
            // they are in the whole image.
            int rowsPerBand = Math.Max(1, sampleRows / 2);
            sampleRows = rowsPerBand * 2;
            sample = new uint[sampleRows * width];
            for (int band = 0; band < 2; band++) {
                int start = Math.Max(0, Math.Min(height - rowsPerBand, (height * (band + 1) / 3) - rowsPerBand / 2));
                Array.Copy(pixels, start * width, sample, band * rowsPerBand * width, rowsPerBand * width);
            }
        }
        uint[] residuals = workspace.TakeResiduals(sample.Length);
        bool subtractGreen = workspace.ShouldSubtractGreen(sample, width, sampleRows, cancellationToken);
        Vp8lLayout best = Vp8lSampleLayouts[0];
        double bestBits = double.MaxValue;
        bool literalsPay = false;
        foreach (Vp8lLayout layout in Vp8lSampleLayouts) {
            cancellationToken.ThrowIfCancellationRequested();
            ApplyVp8lUniformPredictor(sample, residuals, width, sampleRows, 9, (int)layout, subtractGreen, cancellationToken);
            double bits = EstimateVp8lLayoutBits(residuals, width, settings, ref literalsPay, workspace, cancellationToken);
            if (bits < bestBits) {
                bestBits = bits;
                best = layout;
            }
        }
        workspace.ReturnResiduals(residuals);
        return best;
    }

    private static byte[]? TryEncodeCompressedVp8l(
        int width,
        int height,
        bool hasAlpha,
        byte[] rgba,
        int literalFileLength,
        long metadataBytes,
        long additionalRetainedManagedBytes,
        CancellationToken cancellationToken,
        Action<OfficeRasterEncodingCheckpoint>? checkpointObserver = null,
        OfficeImageEncodingEffort effort = OfficeImageEncodingEffort.Balanced,
        bool alphaPlane = false) {
        try {
            int pixelCount = rgba.Length / 4;
            cancellationToken.ThrowIfCancellationRequested();
            Vp8lEncoderSettings settings = alphaPlane && effort == OfficeImageEncodingEffort.Balanced
                ? Vp8lEncoderSettings.ForAlphaPlane() : Vp8lEncoderSettings.For(effort);
            // A stream no smaller than the literal one is useless, so that size bounds the writer.
            int maximumBytes = checked(rgba.Length + 1024);
            bool small = pixelCount <= 1 << 16;
            if (pixelCount > Vp8lCompressionMaximumPixels || !FitsWorkingSet(settings)) {
                // Larger than one parse may be, or little memory left.
                long available = OfficeRasterGuards.MaxDecodedBytes - 4096L -
                    checked(rgba.LongLength + metadataBytes + additionalRetainedManagedBytes);
                // Smallest keeps more tile histograms; when only those do not fit, Balanced may.
                if (effort == OfficeImageEncodingEffort.Smallest && LayOutVp8lBands(width, height, settings.EntropyTiles, available / 2) == null)
                    settings = Vp8lEncoderSettings.For(OfficeImageEncodingEffort.Balanced);
                return EncodeVp8lBands(rgba, width, height, hasAlpha, settings, available, maximumBytes, cancellationToken, checkpointObserver);
            }

            using var workspace = new Vp8lWorkspace(pixelCount);
            var pixels = new uint[pixelCount];
            FillVp8lSourcePixels(rgba, 0, pixels, 0, pixelCount, cancellationToken, checkpointObserver);
            byte[]? best = EncodeVp8lEffort(pixels, width, height, hasAlpha, settings,
                effort == OfficeImageEncodingEffort.Balanced && small, maximumBytes, workspace, cancellationToken, out Vp8lLayout layout);
            if (effort == OfficeImageEncodingEffort.Smallest) {
                // The wider search is estimated, not exact, so Smallest also keeps the unpredicted stream and
                // every Balanced stream when they are smaller.
                if (layout != Vp8lLayout.Untransformed) {
                    Keep(EncodeVp8lCandidate(width, height, hasAlpha, settings,
                        PredictVp8lLayout(pixels, width, height, Vp8lLayout.Untransformed, workspace, cancellationToken),
                        best?.Length ?? maximumBytes, workspace, cancellationToken));
                }
                Keep(EncodeVp8lEffort(pixels, width, height, hasAlpha,
                    Vp8lEncoderSettings.For(OfficeImageEncodingEffort.Balanced), small, best?.Length ?? maximumBytes,
                    workspace, cancellationToken, out _));
            }
            return best;

            void Keep(byte[]? candidate) {
                if (candidate != null && (best == null || candidate.Length < best.Length)) best = candidate;
            }

            bool FitsWorkingSet(Vp8lEncoderSettings candidate) {
                return IsEncodingWorkingSetWithinLimit(rgba.LongLength, literalFileLength, GetVp8lWorkingBytes(width, height, candidate.EntropyTiles),
                    metadataBytes, additionalRetainedManagedBytes);
            }
        } catch (OverflowException) {
            return null;
        }
    }

    // Peak, during the cost-based parse: source and residual pixels (8 bytes a pixel), per-pixel matches (6), path costs and
    // steps (10), the parse (8) and a finished candidate (4), with margin; the stream writer later needs less. Tile histograms
    // and their clusters, the hash chain heads and the distance-code table come on top.
    private static long GetVp8lWorkingBytes(int width, int height, int entropyTiles) {
        int pixels = checked(width * height);
        long tiles = entropyTiles <= 1 ? 1 : Math.Min(entropyTiles, (long)DivideRoundUp(width, 4) * DivideRoundUp(height, 4));
        return checked(40L * pixels + tiles * 18_500L + (4L << GetVp8lMatchHashBits(pixels)) + 32L * width + 256L * 1024L);
    }

    /// <summary>
    /// Encodes the layout one effort chooses and, when <paramref name="allLayouts"/> is set, its other
    /// whole-image layouts too, keeping the smallest stream. <paramref name="layout"/> is the chosen layout.
    /// </summary>
    private static byte[]? EncodeVp8lEffort(uint[] pixels, int width, int height, bool hasAlpha,
        Vp8lEncoderSettings settings, bool allLayouts, int maximumBytes, Vp8lWorkspace workspace, CancellationToken cancellationToken,
        out Vp8lLayout layout) {
        Vp8lPrediction? prediction = ChooseVp8lPrediction(pixels, width, height, settings, workspace, cancellationToken);
        layout = prediction.Layout;
        byte[]? best = EncodeVp8lCandidate(width, height, hasAlpha, settings, prediction, maximumBytes, workspace,
            cancellationToken);
        prediction = null;
        if (!allLayouts) return best;
        // Small images cost little to encode, and their map and header overhead is easy to misjudge,
        // so the other whole-image candidates are encoded too and the smallest stream kept.
        foreach (Vp8lLayout other in settings.Layouts) {
            if (other == layout) continue;
            byte[]? candidate = EncodeVp8lCandidate(width, height, hasAlpha, settings,
                PredictVp8lLayout(pixels, width, height, other, workspace, cancellationToken), best?.Length ?? maximumBytes,
                workspace, cancellationToken);
            if (candidate != null && (best == null || candidate.Length < best.Length)) best = candidate;
        }
        return best;
    }

    private static byte[]? EncodeVp8lCandidate(int width, int height, bool hasAlpha, Vp8lEncoderSettings settings,
        Vp8lPrediction prediction, int maximumBytes, Vp8lWorkspace workspace, CancellationToken cancellationToken) {
        Vp8lLayout layout = prediction.Layout;
        bool transformed = layout != Vp8lLayout.Untransformed;
        int predictorBits = prediction.Bits;
        // The colour transform rewrites the residuals in place, so a prediction is encoded once.
        uint[] residuals = prediction.Residuals;
        uint[] predictors = prediction.Map, colors = Array.Empty<uint>();
        bool subtractGreen = prediction.SubtractGreen;
        // One predictor everywhere keeps repeats intact; per-tile colour multipliers would break them again.
        int colorBits = !transformed || settings.ColorBits == 0 ? 0 : layout == Vp8lLayout.PerTile ? settings.ColorBits : 9;
        if (colorBits > 0) {
            colors = SelectVp8lColorTransform(residuals, width, height, colorBits, settings.ColorSampleStep,
                cancellationToken);
        }

        Vp8lTokens? tokens = ParseVp8lResiduals(residuals, width, settings, prediction.LiteralsPay, null, workspace, cancellationToken, out int cacheBits);
        Vp8lEntropyPlan plan = settings.EntropyTiles > 1
            ? CreateVp8lEntropyPlan(tokens, residuals, width, height, cacheBits, settings.EntropyTiles,
                settings.ExactClusters, cancellationToken)
            : CreateVp8lSingleGroupPlan(tokens, residuals, cacheBits, cancellationToken);

        byte[]? stream = WriteStream(plan, maximumBytes);
        // On small images the group headers are a large share of the stream and their estimate is rough, so
        // the single-group stream is written as well and the smaller one kept.
        if (plan.TileGroups != null && residuals.Length <= 1 << 16) {
            byte[]? single = WriteStream(CreateVp8lSingleGroupPlan(tokens, residuals, cacheBits, cancellationToken),
                stream?.Length ?? maximumBytes);
            if (single != null && (stream == null || single.Length < stream.Length)) stream = single;
        }
        workspace.Return(tokens);
        workspace.ReturnResiduals(residuals);
        return stream;

        byte[]? WriteStream(Vp8lEntropyPlan streamPlan, int limit) {
            try {
                var writer = new Vp8lBitWriter(Math.Min(limit, Math.Max(4096, (tokens?.Count ?? residuals.Length) * 2)), limit);
                WriteVp8lHeader(writer, width, height, hasAlpha);
                // Transforms are listed in encoding order; the decoder undoes them in reverse.
                if (transformed) WriteVp8lMapTransform(writer, 0, predictors, width, predictorBits, cancellationToken);
                if (subtractGreen) WriteVp8lTransform(writer, 2);
                if (colors.Length != 0) WriteVp8lMapTransform(writer, 1, colors, width, colorBits, cancellationToken);
                writer.WriteBits(0, 1);
                WriteVp8lImage(writer, residuals, width, tokens, cacheBits, streamPlan, mainImage: true, cancellationToken);
                return writer.ToArray();
            } catch (OverflowException) {
                return null;
            }
        }
    }

    /// <summary>Copies and literals for the residuals; null stands for one literal per pixel.</summary>
    private static Vp8lTokens? ParseVp8lResiduals(uint[] residuals, int width, Vp8lEncoderSettings settings, bool literalsPay, int? fixedCacheBits,
        Vp8lWorkspace workspace, CancellationToken cancellationToken, out int cacheBits) {
        if (settings.ParsePasses > 0) {
            return CreateVp8lCostedTokens(residuals, width, settings, literalsPay, workspace, cancellationToken, out cacheBits, fixedCacheBits);
        }
        Vp8lTokens? tokens = literalsPay ? null : CreateVp8lTokens(residuals, width, settings.MatchAttempts, workspace, cancellationToken);
        cacheBits = fixedCacheBits ?? SelectVp8lCacheBits(tokens, residuals, settings.MaximumCacheBits, workspace, cancellationToken, out _,
            settings.QuickCacheChoice);
        return tokens;
    }

    private static void WriteVp8lHeader(ILsbBitWriter writer, int width, int height, bool hasAlpha) {
        writer.WriteBits(0x2F, 8);
        writer.WriteBits((uint)(width - 1), 14);
        writer.WriteBits((uint)(height - 1), 14);
        writer.WriteBits(hasAlpha ? 1U : 0U, 1);
        writer.WriteBits(0, 3);
    }

    private static void WriteVp8lTransform(ILsbBitWriter writer, uint type) {
        writer.WriteBits(1, 1);
        writer.WriteBits(type, 2);
    }

    /// <summary>Writes a predictor (0) or color (1) transform with its map of one pixel per tile.</summary>
    private static void WriteVp8lMapTransform(ILsbBitWriter writer, uint type, uint[] map, int width, int bits, CancellationToken cancellationToken) {
        WriteVp8lTransform(writer, type);
        writer.WriteBits((uint)(bits - 2), 3);
        WriteVp8lSubImage(writer, map, DivideRoundUp(width, 1 << bits), cancellationToken);
    }

    private static bool ShouldSubtractVp8lGreenFromPixels(uint[] pixels, CancellationToken cancellationToken) {
        var counts = new int[4 * 256];
        int step = Math.Max(1, pixels.Length / 65536);
        for (int index = 0; index < pixels.Length; index += step) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            uint color = pixels[index];
            int red = (int)(color >> 16) & 255, green = (int)(color >> 8) & 255, blue = (int)color & 255;
            counts[red]++;
            counts[256 + blue]++;
            counts[512 + ((red - green) & 255)]++;
            counts[768 + ((blue - green) & 255)]++;
        }
        return Vp8lShannonBits(counts, 512, 256) + Vp8lShannonBits(counts, 768, 256) + 16 <
            Vp8lShannonBits(counts, 0, 256) + Vp8lShannonBits(counts, 256, 256);
    }

    // Transform maps are small images in their own right: one group, a short parse and a cache if it pays.
    private static void WriteVp8lSubImage(ILsbBitWriter writer, uint[] pixels, int width, CancellationToken cancellationToken) {
        using var workspace = new Vp8lWorkspace(pixels.Length);
        Vp8lTokens tokens = CreateVp8lTokens(pixels, width, 16, workspace, cancellationToken);
        int cacheBits = SelectVp8lCacheBits(tokens, pixels, 6, workspace, cancellationToken, out _);
        Vp8lEntropyPlan plan = CreateVp8lSingleGroupPlan(tokens, pixels, cacheBits, cancellationToken);
        WriteVp8lImage(writer, pixels, width, tokens, cacheBits, plan, mainImage: false, cancellationToken);
    }

    private static void WriteVp8lImage(ILsbBitWriter writer, uint[] pixels, int width, Vp8lTokens? tokens, int cacheBits,
        Vp8lEntropyPlan plan, bool mainImage, CancellationToken cancellationToken) {
        WriteVp8lCacheBits(writer, cacheBits);
        if (mainImage) WriteVp8lTileGroups(writer, plan.TileGroups, plan.Bits, plan.Columns, cancellationToken);
        Vp8lCodebook[] codes = WriteVp8lCodes(writer, plan.Groups, cancellationToken);
        var visitor = new Vp8lTokenWriter(writer, plan, width, codes);
        ReplayVp8lTokens(tokens, pixels, cacheBits, ref visitor, cancellationToken);
    }

    private static void WriteVp8lCacheBits(ILsbBitWriter writer, int cacheBits) {
        writer.WriteBits(cacheBits == 0 ? 0U : 1U, 1);
        if (cacheBits != 0) writer.WriteBits((uint)cacheBits, 4);
    }

    /// <summary>Writes the image that names the prefix-code group of each tile, or that there is only one group.</summary>
    private static void WriteVp8lTileGroups(ILsbBitWriter writer, int[]? tileGroups, int bits, int columns, CancellationToken cancellationToken) {
        if (tileGroups == null) {
            writer.WriteBits(0, 1);
            return;
        }
        writer.WriteBits(1, 1);
        writer.WriteBits((uint)(bits - 2), 3);
        var groupImage = new uint[tileGroups.Length];
        for (int index = 0; index < groupImage.Length; index++) {
            int group = tileGroups[index];
            groupImage[index] = 0xFF000000U | (uint)(group >> 8) << 16 | (uint)(group & 255) << 8;
        }
        WriteVp8lSubImage(writer, groupImage, columns, cancellationToken);
    }

    private static Vp8lCodebook[] WriteVp8lCodes(ILsbBitWriter writer, Vp8lHistogram[] groups, CancellationToken cancellationToken) {
        var codes = new Vp8lCodebook[groups.Length * 5];
        for (int group = 0; group < groups.Length; group++) {
            cancellationToken.ThrowIfCancellationRequested();
            for (int alphabet = 0; alphabet < 5; alphabet++) {
                byte[] lengths = OfficeHuffmanCodeLengths.Create(groups[group].Alphabet(alphabet), 15);
                WriteVp8lHuffmanTree(writer, lengths);
                codes[group * 5 + alphabet] = new Vp8lCodebook(lengths);
            }
        }
        return codes;
    }

    private struct Vp8lTokenWriter : IVp8lTokenVisitor {
        private readonly ILsbBitWriter _writer;
        private readonly Vp8lCodebook[] _codes;
        private Vp8lTileCursor _tile;

        internal Vp8lTokenWriter(ILsbBitWriter writer, Vp8lEntropyPlan plan, int width, Vp8lCodebook[] codes) {
            _writer = writer;
            _codes = codes;
            _tile = new Vp8lTileCursor(plan.TileGroups, plan.Bits, plan.Columns, width);
        }

        public void Visit(int position, ulong token, int cacheIndex) {
            int baseCode = _tile.ValueAt(position) * 5;
            if (Vp8lTokens.IsCopy(token)) {
                GetVp8lPrefix(Vp8lTokens.Length(token), Vp8lLengthPrefixCount, out int prefix, out int extra, out int value);
                _codes[baseCode].Write(_writer, 256 + prefix);
                _writer.WriteBits((uint)value, extra);
                GetVp8lPrefix(Vp8lTokens.DistanceCode(token), Vp8lDistancePrefixCount,
                    out int distancePrefix, out int distanceExtra, out int distanceValue);
                _codes[baseCode + 4].Write(_writer, distancePrefix);
                _writer.WriteBits((uint)distanceValue, distanceExtra);
            } else if (cacheIndex >= 0) {
                _codes[baseCode].Write(_writer, 256 + Vp8lLengthPrefixCount + cacheIndex);
            } else {
                uint color = Vp8lTokens.Color(token);
                _codes[baseCode].Write(_writer, (int)(color >> 8) & 255);
                _codes[baseCode + 1].Write(_writer, (int)(color >> 16) & 255);
                _codes[baseCode + 2].Write(_writer, (int)color & 255);
                _codes[baseCode + 3].Write(_writer, (int)(color >> 24));
            }
        }
    }

    private static void WriteSingleSymbolTree(ILsbBitWriter writer, int symbol) {
        writer.WriteBits(1, 1);
        writer.WriteBits(0, 1);
        writer.WriteBits(symbol > 1 ? 1U : 0U, 1);
        writer.WriteBits((uint)symbol, symbol > 1 ? 8 : 1);
    }

    private sealed class Vp8lCodebook {
        private readonly uint[] _codes;
        private readonly byte[] _lengths;
        private readonly int _singleSymbol;

        internal Vp8lCodebook(byte[] lengths) {
            _lengths = lengths;
            _codes = new uint[lengths.Length];
            var counts = new int[16];
            for (int index = 0; index < lengths.Length; index++) counts[lengths[index]]++;
            int symbols = lengths.Length - counts[0];
            counts[0] = 0;
            _singleSymbol = -1;
            var next = new int[16];
            int code = 0;
            for (int length = 1; length <= 15; length++) {
                code = (code + counts[length - 1]) << 1;
                next[length] = code;
            }
            for (int symbol = 0; symbol < lengths.Length; symbol++) {
                int length = lengths[symbol];
                if (length == 0) continue;
                if (symbols == 1) _singleSymbol = symbol;
                _codes[symbol] = ReverseBits((uint)next[length]++, length);
            }
        }

        internal void Write(ILsbBitWriter writer, int symbol) {
            if (symbol == _singleSymbol) return;
            int length = _lengths[symbol];
            if (length == 0) throw new InvalidOperationException("Cannot emit an unused WebP Huffman symbol.");
            writer.WriteBits(_codes[symbol], length);
        }
    }

    private static uint ReverseBits(uint value, int length) {
        uint reversed = 0;
        for (int index = 0; index < length; index++) {
            reversed = (reversed << 1) | (value & 1U);
            value >>= 1;
        }
        return reversed;
    }

    /// <summary>Least-significant-bit-first writer into one growing array, capped at the useful size.</summary>
    private sealed class Vp8lBitWriter : ILsbBitWriter {
        private readonly int _maximumBytes;
        private byte[] _bytes;
        private int _count;
        private ulong _buffer;
        private int _bitCount;

        internal Vp8lBitWriter(int capacity, int maximumBytes) {
            _bytes = new byte[Math.Max(16, capacity)];
            _maximumBytes = maximumBytes;
        }

        public void WriteBits(uint value, int count) {
            ulong mask = count == 32 ? uint.MaxValue : (1UL << count) - 1UL;
            _buffer |= ((ulong)value & mask) << _bitCount;
            _bitCount += count;
            while (_bitCount >= 8) {
                AddByte((byte)_buffer);
                _buffer >>= 8;
                _bitCount -= 8;
            }
        }

        public void Flush() {
            if (_bitCount == 0) return;
            AddByte((byte)_buffer);
            _buffer = 0;
            _bitCount = 0;
        }

        internal Vp8lBits ToBits() {
            long bits = _count * 8L + _bitCount;
            return new Vp8lBits(ToArray(), bits);
        }

        internal byte[] ToArray() {
            Flush();
            var result = new byte[_count];
            Buffer.BlockCopy(_bytes, 0, result, 0, _count);
            return result;
        }

        private void AddByte(byte value) {
            if (_count == _bytes.Length) {
                if (_count >= _maximumBytes) throw new OverflowException("The WebP stream is no smaller than the literal one.");
                var grown = new byte[Math.Min(_maximumBytes, checked(_bytes.Length * 2))];
                Buffer.BlockCopy(_bytes, 0, grown, 0, _count);
                _bytes = grown;
            }
            _bytes[_count++] = value;
        }
    }
}
