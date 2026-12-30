namespace OfficeIMO.Drawing;

/// <summary>Exact coding: 4x4 Walsh-Hadamard transforms without quantization, where the size in bits is the whole cost.</summary>
/// <remarks>
/// Reconstructed samples equal the source, so the planes hold the source from the start and every trial predicts from final
/// samples. Prediction runs per 4x4 transform, which makes the quality of a mode independent of the block size: modes are scored
/// once per superblock and blocks of any size add the scores up.
/// </remarks>
internal sealed partial class OfficeAv1BlockEncoder {
    private static readonly int[] FastModes = { 0, 1, 2, 9, 12 };
    private static readonly int[] AllModes = { 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12 };
    // Scores of 13 modes for 256 transforms, luma first and then both chroma planes together.
    private readonly int[][] _modeScores = { new int[13 * 256], new int[13 * 256] };
    private readonly int[] _exactLevels = new int[16];
    private byte[] _states = new byte[512], _bestStates = new byte[512];

    /// <summary>Scores every mode for every 4x4 transform of a superblock.</summary>
    private void ScoreModes(int miRow, int miCol) {
        var region = new OfficeAv1BlockRegion(miRow, miCol, 64, 64);
        _frame.BeginTrialBlock(region);
        int[] modes = _settings.RefineAngles ? AllModes : FastModes;
        int rows = Math.Min(16, _miRows - miRow), columns = Math.Min(16, _miCols - miCol);
        for (int plane = 0; plane < _source.Length; plane++) {
            int[] scores = _modeScores[plane == 0 ? 0 : 1];
            if (plane < 2) Array.Clear(scores, 0, scores.Length);
            for (int row = 0; row < rows; row++)
                for (int col = 0; col < columns; col++) {
                    var block = new OfficeAv1TransformBlock(plane, (miCol + col) * 4, (miRow + row) * 4, 0);
                    if (!IsFlat(block)) {
                        OfficeAv1PredictionEdges edges = _frame.TrialEdges(block);
                        foreach (int mode in modes) {
                            _frame.Predictor.Predict(0, (OfficeAv1IntraMode)mode, 0, edges, true, false, -1, _prediction);
                            scores[mode * 256 + row * 16 + col] += Residual(block);
                        }
                    }
                    _frame.MarkTrial(block);
                }
        }
        _frame.BeginTrials(miRow, miCol);
    }

    /// <summary>Whether a transform and all samples it is predicted from have one value, so that every mode is exact.</summary>
    private bool IsFlat(OfficeAv1TransformBlock block) {
        if (block.X == 0 || block.Y == 0) return false;
        int stride = _frame.Stride, at = (block.Y - 1) * stride + block.X - 1;
        byte[] source = _source[block.Plane];
        byte value = source[at];
        int right = Math.Min(9, stride - block.X + 1), bottom = Math.Min(9, source.Length / stride - block.Y + 1);
        for (int x = 1; x < right; x++) if (source[at + x] != value) return false;
        for (int y = 1; y < bottom; y++) if (source[at + y * stride] != value) return false;
        for (int y = 1; y < 5; y++)
            for (int x = 1; x < 5; x++) if (source[at + y * stride + x] != value) return false;
        return true;
    }

    /// <summary>Sum of absolute Hadamard coefficients of the prediction error of a 4x4 block.</summary>
    private int Residual(OfficeAv1TransformBlock block) {
        int stride = _frame.Stride, at = block.Y * stride + block.X;
        byte[] source = _source[block.Plane];
        int[] t = _hadamard;
        for (int y = 0, i = 0; y < 4; y++, at += stride - 4)
            for (int x = 0; x < 4; x++, i++, at++) t[i] = source[at] - _prediction[i];
        return Hadamard4(t);
    }

    private Leaf EncodeExactLeaf(OfficeAv1BlockRegion region) {
        var leaf = new Leaf { Region = region, HasChroma = !_monochrome, Skip = true };
        _frame.BeginTrialBlock(region);
        float bits = EncodeExactPlanes(leaf, 0, 1);
        if (leaf.HasChroma) bits += EncodeExactPlanes(leaf, 1, 2);
        int[] skip = _reader.Preludes.SkipCdfs[_context.SkipContext(_tile, region.MiRow, region.MiCol)];
        // Without residual only the modes remain.
        leaf.Cost = (leaf.Skip ? OfficeAv1SymbolCost.Of(skip, 1) : bits + OfficeAv1SymbolCost.Of(skip, 0)) + ModeCost(leaf);
        Publish(leaf, 0);
        return leaf;
    }

    /// <summary>Chooses the mode of luma, or of both chroma planes, and returns the size of the residual.</summary>
    private float EncodeExactPlanes(Leaf leaf, int first, int count) {
        OfficeAv1BlockRegion region = leaf.Region;
        RankExactModes(leaf, first);
        int limit = Math.Min(first == 0 ? _settings.LumaCandidates : _settings.ChromaCandidates, _candidates.Count);
        if (AllowsPalette(region) && (first == 0 ? FindLumaPalette(region) : FindChromaPalette(leaf)) is { } palette) {
            _candidates.Insert(0, new Candidate { Palette = palette, Bits = first == 0 ? LumaModeBits(region, 0, 0, palette) : ChromaModeBits(leaf, 0, 0, 0, 0, palette) });
            limit++;
        }
        if (first != 0 && AllowsLumaPrediction(region)) {
            var blue = new OfficeAv1TransformBlock(1, region.MiCol * 4, region.MiRow * 4, 0);
            var red = new OfficeAv1TransformBlock(2, blue.X, blue.Y, 0);
            _lumaEndX = blue.X + 4;
            _lumaEndY = blue.Y + 4;
            PrepareLumaDetail(blue);
            var luma = new Candidate { Mode = (int)OfficeAv1IntraMode.ChromaFromLuma, AlphaU = FindAlpha(blue), AlphaV = FindAlpha(red) };
            if (luma.AlphaU != 0 || luma.AlphaV != 0) {
                luma.Bits = ChromaModeBits(leaf, luma.Mode, 0, luma.AlphaU, luma.AlphaV);
                _candidates.Insert(0, luma);
                limit++;
            }
        }
        float best = float.PositiveInfinity, bestResidual = 0F;
        bool bestCoded = false;
        for (int i = 0; i < limit; i++) {
            Candidate candidate = _candidates[i];
            float cost = candidate.Bits;
            bool coded = false;
            for (int plane = first; plane < first + count && cost < best; plane++) cost = CodeExact(region, candidate, plane, plane == 2 ? 256 : 0, cost, best, ref coded);
            if (cost >= best) continue;
            best = cost;
            bestResidual = cost - candidate.Bits;
            bestCoded = coded;
            (_states, _bestStates) = (_bestStates, _states);
            if (first == 0) {
                leaf.LumaMode = candidate.Mode;
                leaf.LumaPalette = candidate.Palette;
            } else {
                leaf.ChromaMode = candidate.Mode;
                leaf.ChromaPalette = candidate.Palette;
                leaf.AlphaU = candidate.AlphaU;
                leaf.AlphaV = candidate.AlphaV;
            }
        }
        leaf.Skip &= !bestCoded;
        for (int plane = first; plane < first + count; plane++) {
            int at = plane == 2 ? 256 : 0;
            foreach (OfficeAv1TransformBlock block in Transforms(region, plane)) {
                int state = _bestStates[at++];
                _context.SetCoefficients(block, state & 63, state >> 6);
                _frame.MarkTrial(block);
            }
        }
        return bestResidual;
    }

    private void RankExactModes(Leaf leaf, int first) {
        _candidates.Clear();
        OfficeAv1BlockRegion region = leaf.Region;
        int[] scores = _modeScores[first == 0 ? 0 : 1];
        int top = region.MiRow & 15, left = region.MiCol & 15, rows = region.Height / 4, columns = region.Width / 4;
        foreach (int mode in _settings.RefineAngles ? AllModes : FastModes) {
            long score = 0;
            for (int row = top; row < top + rows; row++)
                for (int col = left, at = mode * 256 + row * 16 + left; col < left + columns; col++) score += scores[at++];
            float bits = first == 0 ? LumaModeBits(region, mode, 0) : ChromaModeBits(leaf, mode, 0, 0, 0);
            Insert(new Candidate { Mode = mode, Bits = bits, Score = score * 0.25F + bits });
        }
    }

    /// <summary>The 4x4 transforms of one plane of a block that lie inside the picture, in coding order.</summary>
    private IEnumerable<OfficeAv1TransformBlock> Transforms(OfficeAv1BlockRegion region, int plane) {
        int right = Math.Min(_miCols, region.MiCol + region.Width / 4), bottom = Math.Min(_miRows, region.MiRow + region.Height / 4);
        for (int row = region.MiRow; row < bottom; row++)
            for (int col = region.MiCol; col < right; col++) yield return new OfficeAv1TransformBlock(plane, col * 4, row * 4, 0);
    }

    private float CodeExact(OfficeAv1BlockRegion region, Candidate candidate, int plane, int state, float cost, float limit, ref bool coded) {
        int right = Math.Min(_miCols, region.MiCol + region.Width / 4), bottom = Math.Min(_miRows, region.MiRow + region.Height / 4);
        _frame.ForgetTrials(plane, region.MiCol * 4, region.MiRow * 4, region.Width, region.Height);
        for (int row = region.MiRow; row < bottom; row++)
            for (int col = region.MiCol; col < right; col++) {
                var block = new OfficeAv1TransformBlock(plane, col * 4, row * 4, 0);
                PredictExact(region, block, candidate);
                _context.Coefficients(_tile, region, block, out int skipContext, out int signContext);
                int end = 0;
                if (TransformExact(block)) cost += _coefficientEncoder.Measure(_exactLevels, block, skipContext, signContext, out end);
                else cost += _coefficientEncoder.EmptyBits(block, skipContext);
                int sum = 0, category = 0;
                if (end > 0) {
                    coded = true;
                    foreach (int level in _exactLevels) sum += Math.Abs(level);
                    sum = Math.Min(63, sum);
                    category = _exactLevels[0] < 0 ? 1 : _exactLevels[0] > 0 ? 2 : 0;
                }
                _states[state++] = (byte)(sum | category << 6);
                if (cost >= limit) return cost;
                _context.SetCoefficients(block, sum, category);
                _frame.MarkTrial(block);
            }
        return cost;
    }

    private void PredictExact(OfficeAv1BlockRegion region, OfficeAv1TransformBlock block, Candidate candidate) {
        if (block.Plane != 0) PredictChroma(region, block, candidate);
        else if (candidate.Palette != null) PredictPalette(candidate.Palette, region, block);
        else _frame.Predictor.Predict(0, (OfficeAv1IntraMode)candidate.Mode, 0, _frame.TrialEdges(block), true, _frame.TrialSmoothNeighbors(0), -1, _prediction);
    }

    /// <summary>
    /// Transforms the prediction error of a block into levels. The steps undo those of the inverse transform (AV1 7.13.2.10) in
    /// reverse, columns before rows, so the result is exact. Returns false when there is no error.
    /// </summary>
    private bool TransformExact(OfficeAv1TransformBlock block) {
        int stride = _frame.Stride, at = block.Y * stride + block.X, any = 0;
        byte[] source = _source[block.Plane];
        int[] t = _exactLevels;
        for (int y = 0, i = 0; y < 4; y++, at += stride - 4)
            for (int x = 0; x < 4; x++, i++, at++) any |= t[i] = source[at] - _prediction[i];
        if (any == 0) return false;
        for (int i = 0; i < 4; i++) Lift(t, i, 4);
        for (int i = 0; i < 16; i += 4) Lift(t, i, 1);
        return true;
    }

    private static void Lift(int[] t, int at, int step) {
        int second = t[at + step], third = t[at + 2 * step];
        int a = t[at] + second, d = t[at + 3 * step] - third, half = (a - d) >> 1;
        int b = half - second, c = half - third;
        t[at] = a - c;
        t[at + step] = c;
        t[at + 2 * step] = d + b;
        t[at + 3 * step] = b;
    }

    /// <summary>Queues the residual of a chosen block, whose trials left only its modes.</summary>
    private void WriteExact(Leaf leaf, OfficeAv1SymbolWriter symbols) {
        OfficeAv1BlockRegion region = leaf.Region;
        _frame.BeginTrialBlock(region);
        for (int plane = 0; plane < (leaf.HasChroma ? 3 : 1); plane++) {
            var candidate = plane == 0 ? new Candidate { Mode = leaf.LumaMode, Palette = leaf.LumaPalette }
                : new Candidate { Mode = leaf.ChromaMode, Palette = leaf.ChromaPalette, AlphaU = leaf.AlphaU, AlphaV = leaf.AlphaV };
            if (plane == 1 && leaf.ChromaMode == (int)OfficeAv1IntraMode.ChromaFromLuma) {
                _lumaEndX = region.MiCol * 4 + 4;
                _lumaEndY = region.MiRow * 4 + 4;
                PrepareLumaDetail(new OfficeAv1TransformBlock(1, region.MiCol * 4, region.MiRow * 4, 0));
            }
            foreach (OfficeAv1TransformBlock block in Transforms(region, plane)) {
                if (!leaf.Skip) {
                    PredictExact(region, block, candidate);
                    _coefficientEncoder.Write(symbols, block, 0, 0, 0, _exactLevels, TransformExact(block) ? OfficeAv1CoefficientEncoder.End(_exactLevels, block) : 0);
                }
                _frame.MarkTrial(block);
            }
        }
    }
}
