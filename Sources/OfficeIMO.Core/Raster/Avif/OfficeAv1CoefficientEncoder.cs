namespace OfficeIMO.Drawing;

/// <summary>Chooses quantized levels by size and error, and queues them in AV1 coefficient order.</summary>
internal sealed class OfficeAv1CoefficientEncoder {
    private static readonly int[][] Scans = new int[6 * 6 * 3][];
    private static readonly byte[]?[] PositionTables = new byte[]?[19 * 3];
    private readonly OfficeAv1CoefficientReader _probabilities;
    private const int Pad = 4;
    private readonly int[] _levels = new int[1024];
    // Levels up to 15 with a zero border to the right and below, so neighbor sums need no bounds.
    private readonly byte[] _grid = new byte[(32 + Pad) * (32 + Pad)];

    internal OfficeAv1CoefficientEncoder(OfficeAv1CoefficientReader probabilities) => _probabilities = probabilities;

    /// <summary>Quantizes one transform and returns its rate-distortion cost relative to coding nothing.</summary>
    /// <param name="coefficients">Transform output, eight times orthonormal.</param>
    /// <param name="block">Transform block that owns the coefficients.</param>
    /// <param name="type">Transform type.</param>
    /// <param name="dc">Quantizer step of the first coefficient.</param>
    /// <param name="ac">Quantizer step of the other coefficients.</param>
    /// <param name="lambda">Squared error per bit.</param>
    /// <param name="skipContext">Context of the all-zero flag.</param>
    /// <param name="dcContext">Context of the first sign.</param>
    /// <param name="typeBits">Size of the transform type symbol, which is only written for coded blocks.</param>
    /// <param name="signed">Receives the signed levels.</param>
    /// <param name="end">Receives the number of scan positions that are coded, or zero.</param>
    internal float Quantize(float[] coefficients, OfficeAv1TransformBlock block, int type, int dc, int ac, float lambda,
        int skipContext, int dcContext, float typeBits, int[] signed, out int end) {
        int width = Math.Min(32, block.Width), height = Math.Min(32, block.Height), count = width * height;
        int transformClass = OfficeAv1CoefficientReader.TransformClass(type);
        int[] scan = Scan(width, height, transformClass);
        int sizeContext = SizeContext(block.Size), plane = block.Plane == 0 ? 0 : 1;
        int[] skip = _probabilities.SkipCdfs[sizeContext * 13 + skipContext];
        float zeroCost = lambda * OfficeAv1SymbolCost.Of(skip, 1);
        int[] levels = _levels;
        Array.Clear(levels, 0, count);
        end = 0;

        int last = count - 1;
        float half = ac * 0.5F;
        while (last > 0 && Math.Abs(coefficients[scan[last]]) < half) last--;
        if (last == 0 && Math.Abs(coefficients[0]) < dc * 0.5F) {
            Array.Clear(signed, 0, count);
            return zeroCost;
        }

        int gridStride = width + Pad;
        byte[] grid = _grid;
        Array.Clear(grid, 0, gridStride * (height + Pad));
        byte[] positionContexts = PositionContexts(block.Size, width, height, transformClass);

        int[][] baseCdfs = _probabilities.BaseCdfs, rangeCdfs = _probabilities.RangeCdfs;
        int baseOffset = (sizeContext * 2 + plane) * 42, rangeOffset = (Math.Min(sizeContext, 3) * 2 + plane) * 21;
        float running = float.PositiveInfinity;
        for (int c = last; c >= 0; c--) {
            int position = scan[c];
            int at = position / width * gridStride + position % width;
            float magnitude = Math.Abs(coefficients[position]);
            int step = position == 0 ? dc : ac;
            int high = (int)(magnitude / step + 0.5F);
            float signBits = c == 0 ? OfficeAv1SymbolCost.Of(_probabilities.DcSignCdfs[plane * 3 + dcContext], coefficients[position] < 0 ? 1 : 0) : 1F;
            float best = float.PositiveInfinity;
            int bestLevel = 0;
            if (end != 0) {
                int[] cdf = baseCdfs[baseOffset + BaseContext(grid, at, gridStride, position, transformClass, positionContexts)];
                best = lambda * OfficeAv1SymbolCost.Of(cdf, 0);
                if (high > 0) {
                    int[]? range = high > 2
                        ? rangeCdfs[rangeOffset + RangeContext(grid, at, gridStride, position, width, transformClass)]
                        : null;
                    for (int level = Math.Max(1, high - 1); level <= high; level++) {
                        float cost = lambda * (OfficeAv1SymbolCost.Of(cdf, Math.Min(level, 3)) + signBits + (level > 2 ? RangeBits(range!, level) : 0F)) +
                            Distortion(magnitude, level * step);
                        if (cost < best) { best = cost; bestLevel = level; }
                    }
                }
                running += best;
            }
            if (high > 0) {
                // Alternatively drop everything above this position and end the block here.
                int[] cdf = _probabilities.LastCdfs[(sizeContext * 2 + plane) * 4 + OfficeAv1CoefficientReader.LastContext(c, count)];
                float start = lambda * EndBits(c + 1, width, height, sizeContext, plane, transformClass);
                int[]? range = high > 2 ? rangeCdfs[rangeOffset + (position == 0 ? 0 : RangePositionContext(position, width, transformClass))] : null;
                float restart = float.PositiveInfinity;
                int restartLevel = 0;
                for (int level = Math.Max(1, high - 1); level <= high; level++) {
                    float cost = start + lambda * (OfficeAv1SymbolCost.Of(cdf, Math.Min(level, 3) - 1) + signBits + (level > 2 ? RangeBits(range!, level) : 0F)) +
                        Distortion(magnitude, level * step);
                    if (cost < restart) { restart = cost; restartLevel = level; }
                }
                if (restart < running) {
                    for (int i = c + 1; i < end; i++) {
                        levels[scan[i]] = 0;
                        grid[scan[i] / width * gridStride + scan[i] % width] = 0;
                    }
                    running = restart;
                    bestLevel = restartLevel;
                    end = c + 1;
                }
            }
            levels[position] = bestLevel;
            grid[at] = (byte)Math.Min(15, bestLevel);
        }

        running += lambda * (OfficeAv1SymbolCost.Of(skip, 0) + typeBits);
        if (end == 0 || running >= zeroCost) {
            end = 0;
            Array.Clear(signed, 0, count);
            return zeroCost;
        }
        for (int i = 0; i < count; i++) signed[i] = coefficients[i] < 0 ? -levels[i] : levels[i];
        return running;
    }

    /// <summary>Size in bits of a block without coefficients.</summary>
    internal float EmptyBits(OfficeAv1TransformBlock block, int skipContext) =>
        OfficeAv1SymbolCost.Of(_probabilities.SkipCdfs[SizeContext(block.Size) * 13 + skipContext], 1);

    /// <summary>Number of scan positions up to the last level that is not zero.</summary>
    internal static int End(int[] levels, OfficeAv1TransformBlock block) {
        int[] scan = Scan(block.Width, block.Height, 0);
        int end = scan.Length;
        while (end > 0 && levels[scan[end - 1]] == 0) end--;
        return end;
    }

    /// <summary>Size in bits of given levels of a small transform, which are coded as they are.</summary>
    internal float Measure(int[] levels, OfficeAv1TransformBlock block, int skipContext, int dcContext, out int end) {
        end = End(levels, block);
        if (end == 0) return EmptyBits(block, skipContext);
        int width = block.Width, height = block.Height, count = width * height;
        int[] scan = Scan(width, height, 0);
        int sizeContext = SizeContext(block.Size), plane = block.Plane == 0 ? 0 : 1, gridStride = width + Pad;
        byte[] grid = _grid, positionContexts = PositionContexts(block.Size, width, height, 0);
        Array.Clear(grid, 0, gridStride * (height + Pad));
        int baseOffset = (sizeContext * 2 + plane) * 42, rangeOffset = (Math.Min(sizeContext, 3) * 2 + plane) * 21;
        float bits = OfficeAv1SymbolCost.Of(_probabilities.SkipCdfs[sizeContext * 13 + skipContext], 0) + EndBits(end, width, height, sizeContext, plane, 0);
        for (int c = end - 1; c >= 0; c--) {
            int position = scan[c], at = position / width * gridStride + position % width, level = Math.Abs(levels[position]);
            bits += c == end - 1
                ? OfficeAv1SymbolCost.Of(_probabilities.LastCdfs[(sizeContext * 2 + plane) * 4 + OfficeAv1CoefficientReader.LastContext(c, count)], Math.Min(level, 3) - 1)
                : OfficeAv1SymbolCost.Of(_probabilities.BaseCdfs[baseOffset + BaseContext(grid, at, gridStride, position, 0, positionContexts)], Math.Min(level, 3));
            if (level == 0) continue;
            if (level > 2) bits += RangeBits(_probabilities.RangeCdfs[rangeOffset + RangeContext(grid, at, gridStride, position, width, 0)], level);
            bits += c == 0 ? OfficeAv1SymbolCost.Of(_probabilities.DcSignCdfs[plane * 3 + dcContext], levels[0] < 0 ? 1 : 0) : 1F;
            grid[at] = (byte)Math.Min(15, level);
        }
        return bits;
    }

    internal void Write(OfficeAv1SymbolWriter symbols, OfficeAv1TransformBlock block, int type, int typeSymbol, int typeCount, int[] levels, int end) {
        symbols.Bool(end == 0);
        if (end == 0) return;
        if (typeCount > 0) symbols.Symbol(typeSymbol, typeCount);
        int width = Math.Min(32, block.Width), height = Math.Min(32, block.Height);
        int[] scan = Scan(width, height, OfficeAv1CoefficientReader.TransformClass(type));
        int multiple = OfficeAv1CoefficientReader.Log2(width) + OfficeAv1CoefficientReader.Log2(height) - 4;
        int point = EndPoint(end);
        symbols.Symbol(point - 1, 5 + multiple);
        if (point >= 3) {
            int rest = end - 1 - (1 << (point - 2));
            symbols.Symbol((rest >> (point - 3)) & 1, 2);
            symbols.Literal(rest & ((1 << (point - 3)) - 1), point - 3);
        }
        for (int c = end - 1; c >= 0; c--) {
            int level = Math.Abs(levels[scan[c]]);
            if (c == end - 1) symbols.Symbol(Math.Min(level, 3) - 1, 3);
            else symbols.Symbol(Math.Min(level, 3), 4);
            if (level <= 2) continue;
            int rest = Math.Min(level, 15) - 3;
            for (int i = 0; i < 4; i++) {
                int increment = Math.Min(rest, 3);
                symbols.Symbol(increment, 4);
                rest -= increment;
                if (increment < 3) break;
            }
        }
        for (int c = 0; c < end; c++) {
            int level = levels[scan[c]];
            if (level == 0) continue;
            symbols.Bool(level < 0);
            int golomb = Math.Abs(level) - 14;
            if (golomb <= 0) continue;
            int length = OfficeAv1CoefficientReader.Log2(golomb);
            symbols.Literal(0, length);
            symbols.Literal(golomb, length + 1);
        }
    }

    internal static int SizeContext(int size) =>
        (OfficeAv1CoefficientReader.Square(size) + OfficeAv1TransformSize.SquareUp(size) + 1) >> 1;

    /// <summary>Error of a level relative to coding zero, in squared samples.</summary>
    private static float Distortion(float magnitude, float value) => value * (value - 2F * magnitude) * (1F / 64F);

    private float EndBits(int end, int width, int height, int sizeContext, int plane, int transformClass) {
        int multiple = OfficeAv1CoefficientReader.Log2(width) + OfficeAv1CoefficientReader.Log2(height) - 4;
        int point = EndPoint(end);
        float bits = OfficeAv1SymbolCost.Of(_probabilities.EndCdfs[multiple][plane * 2 + (transformClass == 0 ? 0 : 1)], point - 1);
        if (point >= 3) {
            int rest = end - 1 - (1 << (point - 2));
            bits += OfficeAv1SymbolCost.Of(_probabilities.ExtraCdfs[(sizeContext * 2 + plane) * 9 + point - 3], (rest >> (point - 3)) & 1) + point - 3;
        }
        return bits;
    }

    private static int EndPoint(int end) => end <= 1 ? 1 : OfficeAv1CoefficientReader.Log2(end - 1) + 2;

    private static float RangeBits(int[] cdf, int level) {
        float bits = 0F;
        int rest = Math.Min(level, 15) - 3;
        for (int i = 0; i < 4; i++) {
            int increment = Math.Min(rest, 3);
            bits += OfficeAv1SymbolCost.Of(cdf, increment);
            rest -= increment;
            if (increment < 3) break;
        }
        return level < 15 ? bits : bits + 2 * OfficeAv1CoefficientReader.Log2(level - 14) + 1;
    }

    /// <summary>The same context as <see cref="OfficeAv1CoefficientReader.BaseContext"/>, from the padded grid.</summary>
    private static int BaseContext(byte[] grid, int at, int stride, int position, int transformClass, byte[] positionContexts) {
        if (position == 0 && transformClass == 0) return 0;
        int sum = Math.Min(grid[at + 1], (byte)3) + Math.Min(grid[at + stride], (byte)3);
        if (transformClass == 0) sum += Math.Min(grid[at + stride + 1], (byte)3) + Math.Min(grid[at + 2], (byte)3) + Math.Min(grid[at + 2 * stride], (byte)3);
        else if (transformClass == 1) sum += Math.Min(grid[at + 2], (byte)3) + Math.Min(grid[at + 3], (byte)3) + Math.Min(grid[at + 4], (byte)3);
        else sum += Math.Min(grid[at + 2 * stride], (byte)3) + Math.Min(grid[at + 3 * stride], (byte)3) + Math.Min(grid[at + 4 * stride], (byte)3);
        return Math.Min((sum + 1) >> 1, 4) + positionContexts[position];
    }

    private static int RangeContext(byte[] grid, int at, int stride, int position, int width, int transformClass) {
        int sum = grid[at + 1] + grid[at + stride] + grid[transformClass == 0 ? at + stride + 1 : transformClass == 1 ? at + 2 : at + 2 * stride];
        return Math.Min((sum + 1) >> 1, 6) + (position == 0 ? 0 : RangePositionContext(position, width, transformClass));
    }

    /// <summary>The part of the base context that depends only on the position, derived from the reader's rule for empty neighbors.</summary>
    private static byte[] PositionContexts(int size, int width, int height, int transformClass) {
        int index = size * 3 + transformClass;
        byte[]? result = PositionTables[index];
        if (result != null) return result;
        result = new byte[width * height];
        var empty = new int[result.Length];
        for (int i = 0; i < result.Length; i++) result[i] = (byte)OfficeAv1CoefficientReader.BaseContext(size, empty, width, height, i, transformClass);
        return PositionTables[index] = result;
    }

    private static int RangePositionContext(int position, int width, int transformClass) {
        int row = position / width, column = position % width;
        return (transformClass == 0 ? row < 2 && column < 2 : transformClass == 1 ? column == 0 : row == 0) ? 7 : 14;
    }

    private static int[] Scan(int width, int height, int transformClass) {
        int index = (OfficeAv1CoefficientReader.Log2(width) * 6 + OfficeAv1CoefficientReader.Log2(height)) * 3 + transformClass;
        return Scans[index] ??= OfficeAv1CoefficientReader.CreateScan(width, height, transformClass);
    }
}
