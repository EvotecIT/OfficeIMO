namespace OfficeIMO.Drawing;

internal sealed partial class OfficeAv1BlockEncoder {
    private readonly int[] _lumaDetail = new int[32 * 32];
    private readonly int[] _hadamard = new int[64];

    /// <summary>Orders luma modes by transformed prediction error; the caller codes only the first ones.</summary>
    private void RankLumaModes(OfficeAv1BlockRegion region, int size) {
        _candidates.Clear();
        var block = new OfficeAv1TransformBlock(0, region.MiCol * 4, region.MiRow * 4, size);
        OfficeAv1PredictionEdges edges = _frame.TrialEdges(block);
        bool smooth = _frame.TrialSmoothNeighbors(0);
        void Add(int mode, int angle) {
            _frame.Predictor.Predict(size, (OfficeAv1IntraMode)mode, angle, edges, true, smooth, -1, _prediction);
            float bits = LumaModeBits(region, mode, angle);
            Insert(new Candidate { Mode = mode, Angle = angle, Bits = bits, Score = Difference(block) + _modeLambda * bits });
        }
        for (int mode = 0; mode <= 12; mode++) Add(mode, 0);
        if (!_settings.RefineAngles || region.Width * region.Height < 64) return;
        int refined = 0;
        for (int i = 0; i < 4 && refined < 2; i++) {
            Candidate candidate = _candidates[i];
            if (candidate.Mode is < 1 or > 8 || candidate.Angle != 0) continue;
            refined++;
            for (int step = 1; step <= 3; step++) {
                Add(candidate.Mode, step);
                Add(candidate.Mode, -step);
            }
        }
    }

    private void RankChromaModes(Leaf leaf, OfficeAv1TransformBlock blue, OfficeAv1TransformBlock red) {
        _candidates.Clear();
        OfficeAv1BlockRegion region = leaf.Region;
        for (int mode = 0; mode <= 12; mode++) {
            // The luma direction is the only diagonal worth testing.
            if (mode is >= 3 and <= 8 && mode != leaf.LumaMode) continue;
            var candidate = new Candidate { Mode = mode, Angle = mode == leaf.LumaMode ? leaf.LumaAngle : 0 };
            candidate.Bits = ChromaModeBits(leaf, mode, candidate.Angle, 0, 0);
            PredictChroma(region, blue, candidate);
            candidate.Score = Difference(blue) + _modeLambda * candidate.Bits;
            PredictChroma(region, red, candidate);
            candidate.Score += Difference(red);
            Insert(candidate);
        }
        if (region.Width > 32 || region.Height > 32) return;
        PrepareLumaDetail(blue);
        var luma = new Candidate { Mode = (int)OfficeAv1IntraMode.ChromaFromLuma };
        luma.AlphaU = FindAlpha(blue);
        luma.AlphaV = FindAlpha(red);
        if (luma.AlphaU == 0 && luma.AlphaV == 0) return;
        luma.Bits = ChromaModeBits(leaf, luma.Mode, 0, luma.AlphaU, luma.AlphaV);
        PredictChroma(region, blue, luma);
        luma.Score = Difference(blue) + _modeLambda * luma.Bits;
        PredictChroma(region, red, luma);
        luma.Score += Difference(red);
        Insert(luma);
    }

    private void Insert(Candidate candidate) {
        int at = _candidates.Count;
        while (at > 0 && _candidates[at - 1].Score > candidate.Score) at--;
        _candidates.Insert(at, candidate);
    }

    /// <summary>Reconstructed luma below the chroma block, without its average, in eighths of a sample.</summary>
    private void PrepareLumaDetail(OfficeAv1TransformBlock block) {
        int stride = _frame.Stride, width = block.Width, height = block.Height, sum = 0;
        ushort[] luma = _frame.Planes[0];
        int lastX = Math.Min(block.X * 2 + width * 2, _lumaEndX) - 2, lastY = Math.Min(block.Y * 2 + height * 2, _lumaEndY) - 2;
        if (_subsampling == 0) {
            for (int y = 0; y < height; y++)
                for (int x = 0; x < width; x++) sum += _lumaDetail[y * width + x] = luma[(block.Y + y) * stride + block.X + x] << 3;
        } else {
            sum = HalveLuma(block, stride, lastX, lastY);
        }
        int average = (sum + width * height / 2) / (width * height);
        for (int i = 0; i < width * height; i++) _lumaDetail[i] -= average;
    }

    private int HalveLuma(OfficeAv1TransformBlock block, int stride, int lastX, int lastY) {
        int width = block.Width, height = block.Height, sum = 0;
        ushort[] luma = _frame.Planes[0];
        for (int y = 0; y < height; y++) {
            int row = Math.Min(block.Y * 2 + y * 2, lastY) * stride;
            for (int x = 0; x < width; x++) {
                int at = row + Math.Min(block.X * 2 + x * 2, lastX);
                int value = (luma[at] + luma[at + 1] + luma[at + stride] + luma[at + stride + 1]) << 1;
                _lumaDetail[y * width + x] = value;
                sum += value;
            }
        }
        return sum;
    }

    private int FindAlpha(OfficeAv1TransformBlock block) {
        _frame.Predictor.Predict(block.Size, OfficeAv1IntraMode.Dc, 0, _frame.TrialEdges(block), true, false, -1, _prediction);
        int stride = _frame.Stride >> _subsampling, width = block.Width;
        byte[] source = _source[block.Plane];
        double product = 0, square = 0;
        for (int y = 0; y < block.Height; y++)
            for (int x = 0; x < width; x++) {
                int detail = _lumaDetail[y * width + x], residual = source[(block.Y + y) * stride + block.X + x] - _prediction[0];
                product += (double)detail * residual;
                square += (double)detail * detail;
            }
        // The prediction adds alpha * detail / 64.
        return square == 0 ? 0 : (int)Math.Max(-16, Math.Min(16, Math.Round(64 * product / square)));
    }

    /// <summary>Sum of absolute Hadamard coefficients of the prediction error, scaled like an orthonormal transform.</summary>
    private float Difference(OfficeAv1TransformBlock block) {
        int stride = _frame.Stride >> (block.Plane == 0 ? 0 : 1), width = block.Width, height = block.Height;
        byte[] source = _source[block.Plane];
        int size = Math.Min(width, height) >= 8 ? 8 : 4;
        long total = 0;
        int[] t = _hadamard;
        for (int top = 0; top < height; top += size)
            for (int left = 0; left < width; left += size) {
                for (int y = 0; y < size; y++) {
                    int at = (block.Y + top + y) * stride + block.X + left, from = (top + y) * width + left;
                    for (int x = 0; x < size; x++) t[y * size + x] = source[at + x] - _prediction[from + x];
                }
                total += size == 8 ? Hadamard8(t) : Hadamard4(t);
            }
        return total / (float)size;
    }

    private static int Hadamard8(int[] t) {
        int total = 0;
        for (int pass = 0; pass < 2; pass++) {
            int step = pass == 0 ? 1 : 8;
            for (int line = 0; line < 8; line++) {
                int p = pass == 0 ? line * 8 : line;
                int a = t[p], b = t[p + step], c = t[p + 2 * step], d = t[p + 3 * step];
                int e = t[p + 4 * step], f = t[p + 5 * step], g = t[p + 6 * step], h = t[p + 7 * step];
                int a1 = a + e, b1 = b + f, c1 = c + g, d1 = d + h, e1 = a - e, f1 = b - f, g1 = c - g, h1 = d - h;
                int a2 = a1 + c1, b2 = b1 + d1, c2 = a1 - c1, d2 = b1 - d1, e2 = e1 + g1, f2 = f1 + h1, g2 = e1 - g1, h2 = f1 - h1;
                if (pass == 0) {
                    t[p] = a2 + b2; t[p + 1] = a2 - b2; t[p + 2] = c2 + d2; t[p + 3] = c2 - d2;
                    t[p + 4] = e2 + f2; t[p + 5] = e2 - f2; t[p + 6] = g2 + h2; t[p + 7] = g2 - h2;
                } else {
                    // |x + y| + |x - y| is twice the larger magnitude.
                    total += 2 * (Math.Max(Math.Abs(a2), Math.Abs(b2)) + Math.Max(Math.Abs(c2), Math.Abs(d2)) +
                        Math.Max(Math.Abs(e2), Math.Abs(f2)) + Math.Max(Math.Abs(g2), Math.Abs(h2)));
                }
            }
        }
        return total;
    }

    private static int Hadamard4(int[] t) {
        int total = 0;
        for (int p = 0; p < 16; p += 4) {
            int s0 = t[p] + t[p + 2], s1 = t[p + 1] + t[p + 3], d0 = t[p] - t[p + 2], d1 = t[p + 1] - t[p + 3];
            t[p] = s0 + s1; t[p + 1] = s0 - s1; t[p + 2] = d0 + d1; t[p + 3] = d0 - d1;
        }
        for (int p = 0; p < 4; p++) {
            int s0 = t[p] + t[p + 8], s1 = t[p + 4] + t[p + 12], d0 = t[p] - t[p + 8], d1 = t[p + 4] - t[p + 12];
            total += 2 * (Math.Max(Math.Abs(s0), Math.Abs(s1)) + Math.Max(Math.Abs(d0), Math.Abs(d1)));
        }
        return total;
    }

    private float LumaModeBits(OfficeAv1BlockRegion region, int mode, int angle, Palette? palette = null) {
        int above = region.MiRow > _tile.MiRowStart ? _context.Cell(region.MiRow - 1, region.MiCol).LumaMode : 0;
        int left = region.MiCol > _tile.MiColStart ? _context.Cell(region.MiRow, region.MiCol - 1).LumaMode : 0;
        return OfficeAv1SymbolCost.Of(_reader.Modes.LumaCdf(above, left), mode) + AngleBits(region, mode, angle) + LumaPaletteBits(region, mode, palette);
    }

    private float AngleBits(OfficeAv1BlockRegion region, int mode, int angle) =>
        HasAngle(region, mode) ? OfficeAv1SymbolCost.Of(_reader.Modes.AngleCdfs[mode - 1], angle + 3) : 0F;

    private static bool HasAngle(OfficeAv1BlockRegion region, int mode) => mode is >= 1 and <= 8 && region.Width * region.Height >= 64;

    private float ChromaModeBits(Leaf leaf, int mode, int angle, int alphaU, int alphaV, Palette? palette = null) {
        OfficeAv1BlockRegion region = leaf.Region;
        float bits = OfficeAv1SymbolCost.Of(_reader.Modes.ChromaCdfs(AllowsLumaPrediction(region))[leaf.LumaMode], mode) + AngleBits(region, mode, angle) +
            ChromaPaletteBits(leaf, mode, palette);
        if (mode != (int)OfficeAv1IntraMode.ChromaFromLuma) return bits;
        int signU = Sign(alphaU), signV = Sign(alphaV);
        bits += OfficeAv1SymbolCost.Of(_reader.Modes.CflSignCdf, signU * 3 + signV - 1);
        if (signU != 0) bits += OfficeAv1SymbolCost.Of(_reader.Modes.CflAlphaCdfs[(signU - 1) * 3 + signV], Math.Abs(alphaU) - 1);
        if (signV != 0) bits += OfficeAv1SymbolCost.Of(_reader.Modes.CflAlphaCdfs[(signV - 1) * 3 + signU], Math.Abs(alphaV) - 1);
        return bits;
    }

    private bool AllowsLumaPrediction(OfficeAv1BlockRegion region) => Math.Max(region.Width, region.Height) <= (_lossless ? 4 : 32);
    private static int Sign(int alpha) => alpha == 0 ? 0 : alpha < 0 ? 1 : 2;

    private float DepthBits(OfficeAv1BlockRegion region, int depth) {
        int maximum = _lossless ? 0 : OfficeAv1TransformSize.Maximum(region.Width, region.Height);
        return maximum == 0 ? 0F : OfficeAv1SymbolCost.Of(DepthCdf(region, maximum), depth);
    }

    private int[] DepthCdf(OfficeAv1BlockRegion region, int maximum) =>
        _reader.Transforms.DepthCdfs[(OfficeAv1TransformSize.Depth(maximum) - 1) * 3 + _context.DepthContext(_tile, region.MiRow, region.MiCol, maximum)];
}
