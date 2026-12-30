namespace OfficeIMO.Drawing;

internal sealed partial class OfficeAv1BlockEncoder {
    private static readonly int[] TypeCandidates16 = { 0, 3, 1, 2, 9 };
    private static readonly int[] TypeCandidates8 = { 0, 3, 1, 2, 9, 10, 11 };
    private readonly ushort[] _prediction = new ushort[64 * 64], _chromaDc = new ushort[32 * 32], _cflLuma = new ushort[64 * 64];
    private readonly int[] _residual = new int[64 * 64], _values = new int[64 * 64], _line = new int[64], _copy = new int[64];
    private readonly int[] _levels = new int[1024], _bestLevels = new int[1024];
    private readonly float[] _coefficients = new float[1024];
    private readonly float[][] _typeCoefficients = CreateTypeBuffers();
    private readonly float[] _typeScores = new float[16];
    private readonly ushort[] _keptLuma = new ushort[64 * 64], _keptBlue = new ushort[32 * 32], _keptRed = new ushort[32 * 32];
    private readonly OfficeAv1ForwardTransform _transform = new();
    private readonly List<Candidate> _candidates = new();
    private float _error;
    private int _lumaEndX, _lumaEndY;

    private static float[][] CreateTypeBuffers() {
        var result = new float[7][];
        for (int i = 0; i < result.Length; i++) result[i] = new float[256];
        return result;
    }

    private struct Candidate {
        internal int Mode, Angle, AlphaU, AlphaV;
        internal float Score, Bits;
        internal Palette? Palette;
    }

    /// <summary>One coded transform. Levels are null when the block is all zero.</summary>
    private sealed class CodedTransform {
        internal OfficeAv1TransformBlock Block;
        internal int Type, End;
        internal int[]? Levels;
    }

    private sealed class Leaf {
        internal OfficeAv1BlockRegion Region;
        internal int LumaMode, LumaAngle, ChromaMode, ChromaAngle, AlphaU, AlphaV, TransformDepth;
        internal bool Skip, HasChroma;
        internal Palette? LumaPalette, ChromaPalette;
        internal float Cost;
        internal List<CodedTransform> Transforms = new();
    }

    /// <summary>Codes one block with its best modes. The planes and cells then hold the result.</summary>
    private Leaf EncodeLeaf(OfficeAv1BlockRegion region) {
        if (_lossless) return EncodeExactLeaf(region);
        var leaf = new Leaf { Region = region };
        leaf.HasChroma = !_monochrome && !(region.Height == 4 && (region.MiRow & 1) == 0) && !(region.Width == 4 && (region.MiCol & 1) == 0);
        _frame.BeginTrialBlock(region);
        float error = 0F;
        float cost = EncodeLuma(leaf, ref error);
        if (leaf.HasChroma) cost += EncodeChroma(leaf, ref error);

        int[] skip = _reader.Preludes.SkipCdfs[_context.SkipContext(_tile, region.MiRow, region.MiCol)];
        leaf.Skip = true;
        foreach (CodedTransform transform in leaf.Transforms) leaf.Skip &= transform.End == 0;
        // A skipped block writes no all-zero flags.
        leaf.Cost = leaf.Skip ? error + _lambda * OfficeAv1SymbolCost.Of(skip, 1) + ModeCost(leaf) : cost + _lambda * OfficeAv1SymbolCost.Of(skip, 0) + ModeCost(leaf);

        Publish(leaf, LumaTransform(region, leaf.TransformDepth));
        return leaf;
    }

    /// <summary>Makes a block visible to the contexts of later blocks.</summary>
    private void Publish(Leaf leaf, int transformSize) {
        OfficeAv1BlockRegion region = leaf.Region;
        int endRow = Math.Min(_miRows, region.MiRow + region.Height / 4), endCol = Math.Min(_miCols, region.MiCol + region.Width / 4);
        for (int r = region.MiRow; r < endRow; r++)
            for (int c = region.MiCol; c < endCol; c++) {
                ref OfficeAv1EncoderCell cell = ref _context.Cell(r, c);
                cell.LumaMode = (byte)leaf.LumaMode;
                cell.ChromaMode = (byte)leaf.ChromaMode;
                cell.Skip = leaf.Skip ? (byte)1 : (byte)0;
                cell.Width = (byte)(region.Width / 4);
                cell.Height = (byte)(region.Height / 4);
                cell.Transform = (byte)transformSize;
            }
        _frame.SetTrialModes(region, leaf.LumaMode, leaf.ChromaMode);
        StorePalettes(leaf);
    }

    private float ModeCost(Leaf leaf) {
        float bits = LumaModeBits(leaf.Region, leaf.LumaMode, leaf.LumaAngle, leaf.LumaPalette) + DepthBits(leaf.Region, leaf.TransformDepth);
        if (leaf.HasChroma) bits += ChromaModeBits(leaf, leaf.ChromaMode, leaf.ChromaAngle, leaf.AlphaU, leaf.AlphaV, leaf.ChromaPalette);
        return _lambda * bits;
    }

    private float EncodeLuma(Leaf leaf, ref float error) {
        OfficeAv1BlockRegion region = leaf.Region;
        int x = region.MiCol * 4, y = region.MiRow * 4, maximum = OfficeAv1TransformSize.Maximum(region.Width, region.Height);
        _frame.ForgetTrials(0, x, y, region.Width, region.Height);
        RankLumaModes(region, maximum);

        List<CodedTransform>? bestTransforms = null;
        float best = float.PositiveInfinity, bestError = 0F;
        int limit = Math.Min(_settings.LumaCandidates, _candidates.Count);
        var trial = new List<CodedTransform>();
        void Try(Candidate candidate, int depth) {
            trial.Clear();
            float cost = _lambda * (candidate.Bits + DepthBits(region, depth));
            _error = 0F;
            cost = CodeLuma(region, candidate, LumaTransform(region, depth), trial, cost, best);
            if (cost >= best) return;
            best = cost;
            bestError = _error;
            leaf.LumaMode = candidate.Mode;
            leaf.LumaAngle = candidate.Angle;
            leaf.TransformDepth = depth;
            leaf.LumaPalette = candidate.Palette;
            (bestTransforms, trial) = (trial, bestTransforms ?? new List<CodedTransform>());
            CopyBlock(0, x, y, region.Width, region.Height, _keptLuma, save: true);
        }
        // An exact palette leaves little for the predictions to win, so it goes first.
        if (AllowsPalette(region) && FindLumaPalette(region) is { } palette) {
            Try(new Candidate { Palette = palette, Bits = LumaModeBits(region, 0, 0, palette) }, 0);
            if (bestError == 0F) limit = Math.Min(limit, 1);
        }
        for (int i = 0; i < limit; i++) Try(_candidates[i], 0);
        var chosen = new Candidate { Mode = leaf.LumaMode, Angle = leaf.LumaAngle, Bits = LumaModeBits(region, leaf.LumaMode, leaf.LumaAngle, leaf.LumaPalette), Palette = leaf.LumaPalette };
        int deepest = maximum == 0 ? 0 : Math.Min(_settings.MaximumTransformDepth, OfficeAv1TransformSize.Depth(maximum));
        for (int depth = 1; depth <= deepest && leaf.TransformDepth == depth - 1; depth++) {
            bool coded = false;
            foreach (CodedTransform transform in bestTransforms!) coded |= transform.End > 0;
            if (!coded && (depth > 1 || chosen.Palette != null)) break;
            Try(chosen, depth);
        }

        CopyBlock(0, x, y, region.Width, region.Height, _keptLuma, save: false);
        foreach (CodedTransform transform in bestTransforms!) {
            leaf.Transforms.Add(transform);
            StoreContext(transform);
            _frame.MarkTrial(transform.Block);
        }
        OfficeAv1TransformBlock last = leaf.Transforms[leaf.Transforms.Count - 1].Block;
        _lumaEndX = last.X + last.Width;
        _lumaEndY = last.Y + last.Height;
        error += bestError;
        return best - _lambda * (LumaModeBits(region, leaf.LumaMode, leaf.LumaAngle, leaf.LumaPalette) + DepthBits(region, leaf.TransformDepth));
    }

    private float CodeLuma(OfficeAv1BlockRegion region, Candidate candidate, int size, List<CodedTransform> output, float cost, float limit) {
        int width = OfficeAv1TransformSize.Width(size), height = OfficeAv1TransformSize.Height(size);
        int left = region.MiCol * 4, top = region.MiRow * 4;
        _frame.ForgetTrials(0, left, top, region.Width, region.Height);
        for (int y = 0; y < region.Height; y += height)
            for (int x = 0; x < region.Width; x += width) {
                if (left + x >= _miCols * 4 || top + y >= _miRows * 4) continue;
                var block = new OfficeAv1TransformBlock(0, left + x, top + y, size);
                if (candidate.Palette != null) PredictPalette(candidate.Palette, region, block);
                else _frame.Predictor.Predict(size, (OfficeAv1IntraMode)candidate.Mode, candidate.Angle, _frame.TrialEdges(block), true,
                    _frame.TrialSmoothNeighbors(0), -1, _prediction);
                CodedTransform coded = CodeTransform(region, block, candidate.Mode, _prediction, ref cost, limit);
                output.Add(coded);
                if (cost >= limit) return cost;
                StoreContext(coded);
                _frame.MarkTrial(block);
            }
        return cost;
    }

    private float EncodeChroma(Leaf leaf, ref float error) {
        OfficeAv1BlockRegion region = leaf.Region;
        int size = OfficeAv1TransformReader.ChromaSize(region);
        int x = (region.MiCol >> 1) * 4, y = (region.MiRow >> 1) * 4, width = OfficeAv1TransformSize.Width(size), height = OfficeAv1TransformSize.Height(size);
        var blue = new OfficeAv1TransformBlock(1, x, y, size);
        var red = new OfficeAv1TransformBlock(2, x, y, size);
        _frame.ForgetTrials(1, x, y, width, height);
        _frame.ForgetTrials(2, x, y, width, height);
        RankChromaModes(leaf, blue, red);
        float best = float.PositiveInfinity, bestError = 0F, bestBits = 0F;
        CodedTransform? bestBlue = null, bestRed = null;
        int count = Math.Min(_settings.ChromaCandidates, _candidates.Count);
        if (AllowsPalette(region) && FindChromaPalette(leaf) is { } palette) {
            _candidates.Insert(0, new Candidate { Palette = palette, Bits = ChromaModeBits(leaf, 0, 0, 0, 0, palette) });
            count++;
        }
        for (int i = 0; i < count; i++) {
            Candidate candidate = _candidates[i];
            float cost = _lambda * candidate.Bits;
            _error = 0F;
            PredictChroma(region, blue, candidate);
            CodedTransform first = CodeTransform(region, blue, candidate.Mode, _prediction, ref cost, best);
            if (cost >= best) continue;
            PredictChroma(region, red, candidate);
            CodedTransform second = CodeTransform(region, red, candidate.Mode, _prediction, ref cost, best);
            if (cost >= best) continue;
            best = cost;
            bestError = _error;
            bestBits = candidate.Bits;
            bestBlue = first;
            bestRed = second;
            leaf.ChromaMode = candidate.Mode;
            leaf.ChromaAngle = candidate.Angle;
            leaf.ChromaPalette = candidate.Palette;
            leaf.AlphaU = candidate.AlphaU;
            leaf.AlphaV = candidate.AlphaV;
            CopyBlock(1, x, y, width, height, _keptBlue, save: true);
            CopyBlock(2, x, y, width, height, _keptRed, save: true);
        }
        CopyBlock(1, x, y, width, height, _keptBlue, save: false);
        CopyBlock(2, x, y, width, height, _keptRed, save: false);
        leaf.Transforms.Add(bestBlue!);
        leaf.Transforms.Add(bestRed!);
        StoreContext(bestBlue!);
        StoreContext(bestRed!);
        _frame.MarkTrial(blue);
        _frame.MarkTrial(red);
        error += bestError;
        return best - _lambda * bestBits;
    }

    private void PredictChroma(OfficeAv1BlockRegion region, OfficeAv1TransformBlock block, Candidate candidate) {
        if (candidate.Palette != null) {
            PredictPalette(candidate.Palette, region, block);
            return;
        }
        if (candidate.Mode != (int)OfficeAv1IntraMode.ChromaFromLuma) {
            _frame.Predictor.Predict(block.Size, (OfficeAv1IntraMode)candidate.Mode, candidate.Angle, _frame.TrialEdges(block), true,
                _frame.TrialSmoothNeighbors(block.Plane), -1, _prediction);
            return;
        }
        int alpha = block.Plane == 1 ? candidate.AlphaU : candidate.AlphaV;
        _frame.Predictor.Predict(block.Size, OfficeAv1IntraMode.Dc, 0, _frame.TrialEdges(block), true, false, -1, _prediction);
        int dc = _prediction[0], count = block.Width * block.Height;
        for (int i = 0; i < count; i++) {
            int scaled = alpha * _lumaDetail[i];
            scaled = scaled < 0 ? -((-scaled + 32) >> 6) : (scaled + 32) >> 6;
            _prediction[i] = (ushort)Math.Max(0, Math.Min(255, dc + scaled));
        }
    }

    /// <summary>Transforms, quantizes and reconstructs one block, and adds its error and size to the cost.</summary>
    private CodedTransform CodeTransform(OfficeAv1BlockRegion region, OfficeAv1TransformBlock block, int mode, ushort[] prediction, ref float cost, float limit) {
        int plane = block.Plane, sub = plane == 0 ? 0 : 1, stride = _frame.Stride >> sub, width = block.Width, height = block.Height;
        byte[] source = _source[plane];
        long squares = 0;
        for (int y = 0; y < height; y++) {
            int at = (block.Y + y) * stride + block.X, to = y * width;
            for (int x = 0; x < width; x++) {
                int difference = source[at + x] - prediction[to + x];
                _residual[to + x] = difference;
                squares += difference * difference;
            }
        }
        _context.Coefficients(_tile, region, block, out int skipContext, out int signContext);
        int set = TypeSet(block.Size), count = Math.Min(32, width) * Math.Min(32, height), bestEnd = 0, bestType = 0;
        float best = float.PositiveInfinity;
        if (plane != 0 || set == 0) {
            int type = plane == 0 ? 0 : ChromaType(mode, set);
            _transform.Apply(_residual, width, height, type, _coefficients);
            best = _coefficientEncoder.Quantize(_coefficients, block, type, _dc, _ac, _lambda, skipContext, signContext, 0F, _bestLevels, out bestEnd);
            bestType = type;
        } else {
            int[] types = set == 1 ? TypeCandidates8 : TypeCandidates16;
            int[] cdf = _reader.Coefficients.IntraTypeCdfs[(set * 4 + OfficeAv1CoefficientReader.Square(block.Size)) * 13 + mode];
            for (int i = 0; i < types.Length; i++) {
                _transform.Apply(_residual, width, height, types[i], _typeCoefficients[i]);
                _typeScores[i] = Complexity(_typeCoefficients[i], count) + TypeBits(cdf, set, types[i]);
            }
            for (int pass = 0; pass < Math.Min(_settings.TypeCandidates, types.Length); pass++) {
                int index = 0;
                for (int i = 1; i < types.Length; i++) if (_typeScores[i] < _typeScores[index]) index = i;
                _typeScores[index] = float.PositiveInfinity;
                float value = _coefficientEncoder.Quantize(_typeCoefficients[index], block, types[index], _dc, _ac, _lambda, skipContext, signContext,
                    TypeBits(cdf, set, types[index]), _levels, out int end);
                if (value >= best) continue;
                best = value;
                bestEnd = end;
                bestType = end == 0 ? 0 : types[index];
                Array.Copy(_levels, _bestLevels, count);
            }
        }
        cost += best + squares;
        var result = new CodedTransform { Block = block, Type = bestType, End = bestEnd };
        // A choice that already lost needs no samples.
        if (cost >= limit) return result;
        ushort[] pixels = _frame.Planes[plane];
        if (bestEnd == 0) {
            for (int y = 0; y < height; y++) Array.Copy(prediction, y * width, pixels, (block.Y + y) * stride + block.X, width);
            _error += squares;
            return result;
        }
        result.Levels = new int[count];
        Array.Copy(_bestLevels, result.Levels, count);
        Reconstruct(result);
        for (int y = 0; y < height; y++) {
            int at = (block.Y + y) * stride + block.X, from = y * width;
            for (int x = 0; x < width; x++) pixels[at + x] = (ushort)Math.Max(0, Math.Min(255, prediction[from + x] + _values[from + x]));
        }
        return result;
    }

    private void Reconstruct(CodedTransform transform) {
        int width = transform.Block.Width, height = transform.Block.Height, codedWidth = Math.Min(32, width), codedHeight = Math.Min(32, height);
        int divisor = width * height > 1024 ? 4 : width * height > 256 ? 2 : 1;
        int[] levels = transform.Levels!;
        Array.Clear(_values, 0, width * height);
        for (int i = 0; i < levels.Length; i++) {
            if (levels[i] == 0) continue;
            int value = (int)(((long)Math.Abs(levels[i]) * (i == 0 ? _dc : _ac) & 0xFFFFFF) / divisor);
            _values[i / codedWidth * width + i % codedWidth] = levels[i] < 0 ? Math.Max(-32768, -value) : Math.Min(32767, value);
        }
        OfficeAv1InverseTransform.Apply(_values, transform.Block.Size, transform.Type, false, 8, _line, _copy, _cancellation);
    }

    private void StoreContext(CodedTransform transform) {
        int sum = 0, category = 0;
        if (transform.Levels != null) {
            foreach (int level in transform.Levels) {
                sum += Math.Abs(level);
                if (sum > 63) { sum = 63; break; }
            }
            category = transform.Levels[0] < 0 ? 1 : transform.Levels[0] > 0 ? 2 : 0;
        }
        _context.SetCoefficients(transform.Block, sum, category);
    }

    // Approximate size in bits: coefficients far above the quantizer step cost their logarithm.
    private float Complexity(float[] coefficients, int count) {
        float scale = 1F / _ac, product = 1F, total = 0F;
        for (int i = 0; i < count; i++) {
            float magnitude = Math.Abs(coefficients[i]) * scale;
            product *= 1F + magnitude * magnitude;
            if (product > 1e20F) { total += (float)Math.Log(product); product = 1F; }
        }
        return (total + (float)Math.Log(product)) * 1.1F;
    }

    private void CopyBlock(int plane, int x, int y, int width, int height, ushort[] buffer, bool save) {
        int stride = _frame.Stride >> (plane == 0 ? 0 : 1);
        ushort[] pixels = _frame.Planes[plane];
        for (int row = 0; row < height; row++) {
            if (save) Array.Copy(pixels, (y + row) * stride + x, buffer, row * width, width);
            else Array.Copy(buffer, row * width, pixels, (y + row) * stride + x, width);
        }
    }

    private static int LumaTransform(OfficeAv1BlockRegion region, int depth) {
        int size = OfficeAv1TransformSize.Maximum(region.Width, region.Height);
        while (depth-- > 0) size = OfficeAv1TransformSize.Split(size);
        return size;
    }

    /// <summary>Intra transform set: none, seven types, or five types.</summary>
    private static int TypeSet(int size) =>
        OfficeAv1TransformSize.SquareUp(size) >= 3 ? 0 : OfficeAv1CoefficientReader.Square(size) == 2 ? 2 : 1;

    private static int ChromaType(int mode, int set) {
        int type = OfficeAv1CoefficientReader.ModeTypes[mode];
        return set == 0 ? 0 : type;
    }

    private static float TypeBits(int[] cdf, int set, int type) =>
        OfficeAv1SymbolCost.Of(cdf, Array.IndexOf(OfficeAv1CoefficientReader.IntraInverse[set], type));
}
